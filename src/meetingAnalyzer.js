// ─────────────────────────────────────────────
//  meetingAnalyzer.js
//  Gemini 텍스트 기반 회의록 생성 파이프라인
// ─────────────────────────────────────────────

import { FALLBACK_MODELS, buildModelFallbackChain } from './utils/geminiModels.js';

// 초고속 1회 통합 분석 상한 (약 5시간 분량 녹취록까지 단일 호출로 5~15초 내 처리)
const MAX_FAST_SINGLE_PASS_CHARS = 120000;
// 초대형 문서(>12만 자) 초고속 병렬 요약 시 청크 크기
const MAX_FAST_CHUNK_CHARS = 40000;
// 선택 옵션(발언록 AI 문장 교정) 활성화 시 청크 크기 (10,000자 단위 최대 4병렬 처리)
const MAX_AI_REWRITE_CHUNK_CHARS = 10000;

// ── 사용량 기록 ──────────────────────────────
function recordUsage(modelName) {
    try {
        const usage = JSON.parse(localStorage.getItem('gemini_model_usage') || '{}');
        usage[modelName] = (usage[modelName] || 0) + 1;
        localStorage.setItem('gemini_model_usage', JSON.stringify(usage));
        window.dispatchEvent(new CustomEvent('gemini_usage_updated'));
    } catch (e) {
        console.error('Usage recording failed:', e);
    }
}

// ─────────────────────────────────────────────
//  Gemini 호출 공통 유틸 (키/모델 폴백 + 백오프)
//  extractTermsFromText / analyzeMeeting / askMeetingQuestion 이 각자
//  거의 동일한 재시도 로직을 중복 구현하고 있던 것을 하나로 통합.
// ─────────────────────────────────────────────
export async function callGeminiWithFallback(keys, contents, {
    systemInstruction = null,
    generationConfig = { temperature: 0.2 },
    onProgress = null,
    progressLabel = 'AI 분석',
    showElapsed = false,
    preferredModel = null,
    thinkingLevel = null,
    startKeyIndex = 0,
} = {}) {
    const MODELS = preferredModel ? buildModelFallbackChain(preferredModel) : FALLBACK_MODELS;
    let currentKeyIndex = keys.length > 0 ? (startKeyIndex % keys.length) : 0;
    let triedKeysForCurrentModel = 0;
    let currentModelIndex = 0;
    let modelRetries = 0;
    let disableThinkingForCurrentModel = false;
    const maxModelRetries = MODELS.length;

    while (modelRetries < maxModelRetries) {
        const activeKey = keys[currentKeyIndex];
        const modelId = MODELS[currentModelIndex];
        const url = `https://generativelanguage.googleapis.com/v1beta/${modelId}:generateContent`;

        let elapsedTimer = null;
        if (onProgress) {
            const keyInfo = keys.length > 1 ? ` (키 ${currentKeyIndex + 1}/${keys.length})` : '';
            let elapsed = 0;
            onProgress(`${progressLabel}: ${modelId.split('/').pop()} 로 처리 중...${keyInfo}`);
            if (showElapsed) {
                elapsedTimer = setInterval(() => {
                    elapsed++;
                    onProgress(`${progressLabel}: ${modelId.split('/').pop()} 로 처리 중...${keyInfo} (${elapsed}초 경과)`);
                }, 1000);
            }
        }

        const effectiveGenConfig = { ...generationConfig };
        // gemini-3.5-flash-lite는 기본 minimal thinking으로 최고 속도이므로 불필요한 thinkingLevel 주입 제외
        const isLiteModel = /flash-lite/i.test(modelId);
        const supportsThinkingLevel = /gemini-(3|4)/i.test(modelId) && !isLiteModel;
        if (thinkingLevel && supportsThinkingLevel && !disableThinkingForCurrentModel && !effectiveGenConfig.thinkingConfig) {
            effectiveGenConfig.thinkingConfig = { thinkingLevel };
        }

        const body = { contents, generationConfig: effectiveGenConfig };
        if (systemInstruction) body.systemInstruction = { parts: [{ text: systemInstruction }] };

        let res;
        try {
            res = await fetch(url, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'x-goog-api-key': activeKey },
                body: JSON.stringify(body),
            });
        } catch (netErr) {
            triedKeysForCurrentModel++;
            if (keys.length > 1 && triedKeysForCurrentModel < keys.length) {
                currentKeyIndex = (currentKeyIndex + 1) % keys.length;
                continue;
            }
            triedKeysForCurrentModel = 0;
            disableThinkingForCurrentModel = false;
            modelRetries++;
            if (modelRetries >= maxModelRetries) throw netErr;
            currentModelIndex = (currentModelIndex + 1) % MODELS.length;
            continue;
        } finally {
            if (elapsedTimer) clearInterval(elapsedTimer);
        }

        if (res.ok) {
            if (onProgress) onProgress(`${progressLabel}: 응답 처리 중...`);
            recordUsage(modelId);
            const data = await res.json();
            return { text: data.candidates?.[0]?.content?.parts?.[0]?.text || '', modelUsed: modelId.split('/').pop() };
        }

        const errData = await res.json().catch(() => ({}));
        const errMsg = errData.error?.message || res.statusText || '';

        // thinkingConfig 파라미터를 미지원하는 모델이면 동일 모델에서 해당 옵션만 빼고 즉시 1회 재시도
        if (res.status === 400 && thinkingLevel && !disableThinkingForCurrentModel && /thinking/i.test(errMsg)) {
            disableThinkingForCurrentModel = true;
            continue;
        }

        const isModelUnsupported = res.status === 404 || res.status === 400
            || errMsg.toLowerCase().includes('not found')
            || errMsg.toLowerCase().includes('not supported')
            || errMsg.toLowerCase().includes('deprecated');
        const isOverloaded = res.status === 429 || res.status >= 500
            || errMsg.toLowerCase().includes('high demand')
            || errMsg.toLowerCase().includes('overloaded');

        // 1. 모델 미지원(404/400)이 아닌 에러(429/5xx/인증)는 다음 API 키를 먼저 시도
        if (!isModelUnsupported) {
            triedKeysForCurrentModel++;
            if (keys.length > 1 && triedKeysForCurrentModel < keys.length) {
                currentKeyIndex = (currentKeyIndex + 1) % keys.length;
                const reasonStr = res.status === 429 ? '할당량 초과' : (res.status >= 500 ? '서버 지연' : 'API 오류');
                if (onProgress) onProgress(`[${reasonStr}] 다음 키로 전환 (${currentKeyIndex + 1}/${keys.length})`);
                continue;
            }
        }

        // 2. 모든 키를 다 썼거나 모델 미지원이면 다음 모델로 전환
        triedKeysForCurrentModel = 0;
        disableThinkingForCurrentModel = false;
        if (isOverloaded || isModelUnsupported) {
            modelRetries++;
            if (modelRetries < maxModelRetries) {
                currentModelIndex = (currentModelIndex + 1) % MODELS.length;
                const nextModel = MODELS[currentModelIndex].split('/').pop();
                const reason = isModelUnsupported ? '미지원 모델/오류' : (res.status === 429 ? '할당량 소진' : '서버 혼잡');
                const currentModelName = modelId.split('/').pop();
                const waitMs = isModelUnsupported ? 300 : 2500;
                if (onProgress) onProgress(`[${reason}] [${currentModelName}] → [${nextModel}](으)로 전환 중...`);
                await new Promise(r => setTimeout(r, waitMs));
                continue;
            }
            throw new Error('모든 API 키와 모델을 시도했으나 실패했습니다.');
        }

        throw new Error(errMsg || res.statusText);
    }
    throw new Error('모든 모델 시도 후 응답 없음');
}

// ── JSON 코드펜스(```json ... ```) 제거 ──────────
export function stripJsonFence(content) {
    if (!content || !content.includes('```')) return content || '';
    const match = content.match(/```(?:json)?\s*([\s\S]*?)\s*```/);
    if (match?.[1]) return match[1];
    return content.replace(/```(json)?/g, '').trim(); // 잘려서 안 닫힌 경우
}

// ── JSON 파싱 + 잘린 응답에 대한 점진적 복구 시도 ──
function tryParseJsonLoose(content) {
    try { return JSON.parse(content); } catch { /* fallthrough */ }
    const fixAttempts = [
        content + ']', content + '}', content + ']}',
        content + '"]}', content + '}]}', content + '"]}]}',
        content + '"}'
    ];
    for (const fixed of fixAttempts) {
        try { return JSON.parse(fixed); } catch { /* try next */ }
    }
    return null;
}

// ── JSON 파싱이 끝내 실패했을 때, 정규식으로 알아볼 수 있는 필드만 복구 ──
function regexRecoverFields(content) {
    const result = {};

    const mTitle = content.match(/"meetingTitle"\s*:\s*"((?:[^"\\]|\\.)*)"/i);
    if (mTitle) result.meetingTitle = mTitle[1].replace(/\\"/g, '"');

    const mAgenda = content.match(/"agenda"\s*:\s*"((?:[^"\\]|\\.)*)"/i);
    if (mAgenda) result.agenda = mAgenda[1].replace(/\\"/g, '"');

    const mSummary = content.match(/"summary"\s*:\s*"((?:[^"\\]|\\.)*)"/i);
    if (mSummary) result.summary = mSummary[1].replace(/\\"/g, '"');

    const mChunkSummary = content.match(/"chunkSummary"\s*:\s*"((?:[^"\\]|\\.)*)"/i);
    if (mChunkSummary) result.chunkSummary = mChunkSummary[1].replace(/\\"/g, '"');

    const mSpeaker = content.match(/"speakerCount"\s*:\s*(\d+)/i);
    if (mSpeaker) result.speakerCount = parseInt(mSpeaker[1], 10);

    const dMatch = content.match(/"decisions"\s*:\s*\[(.*?)\]/s);
    if (dMatch) {
        const items = dMatch[1].match(/"((?:[^"\\]|\\.)*)"/g);
        if (items) result.decisions = items.map(s => s.replace(/^"|"$/g, '').replace(/\\"/g, '"'));
    }

    const kMatch = content.match(/"keywords"\s*:\s*\[(.*?)\]/s);
    if (kMatch) {
        const items = kMatch[1].match(/"((?:[^"\\]|\\.)*)"/g);
        if (items) result.keywords = items.map(s => s.replace(/^"|"$/g, '').replace(/\\"/g, '"'));
    }

    const actionItems = [];
    const aMatches = content.matchAll(/"task"\s*:\s*"((?:[^"\\]|\\.)*)",\s*"owner"\s*:\s*"((?:[^"\\]|\\.)*)",\s*"deadline"\s*:\s*"((?:[^"\\]|\\.)*)"/g);
    for (const m of aMatches) {
        actionItems.push({ task: m[1].replace(/\\"/g, '"'), owner: m[2].replace(/\\"/g, '"'), deadline: m[3].replace(/\\"/g, '"') });
    }
    if (actionItems.length > 0) result.actionItems = actionItems;

    const transcript = [];
    const tMatches = content.matchAll(/"speaker"\s*:\s*"([^"]+)",\s*"text"\s*:\s*"((?:[^"\\]|\\.)*)",\s*"tag"\s*:\s*"([^"]+)"/g);
    for (const m of tMatches) {
        transcript.push({ speaker: m[1], text: m[2].replace(/\\"/g, '"'), tag: m[3] });
    }
    if (transcript.length > 0) result.transcript = transcript;

    return result;
}

// ── 브라우저 즉시 발언록 파서 (0.01초, 원문 수치 100% 보존) ──
// 클로바노트/다글로("참석자 1 00:00\n내용"), Zoom/Teams("[화자] 내용", "화자: 내용"), 일반 문단 모두 지원.
export function parseRawTranscript(text) {
    const raw = String(text || '').replace(/\r\n/g, '\n').trim();
    if (!raw) return { transcript: [], speakerCount: 0, detectedSpeakers: [] };

    const lines = raw.split('\n');
    // 패턴 1: 클로바노트/다글로 블록 헤더 ("참석자 1 00:00", "김과장 01:23:45", "Speaker A 12:34")
    const blockSpeakerHeader = /^(참석자\s*\d+|화자\s*[A-Za-z0-9가-힣]+|Speaker\s*[A-Za-z0-9]+|[가-힣A-Za-z0-9_.-]{1,15}(?:\s*(?:님|과장|팀장|부장|차장|대리|사원|이사|상무|전무|대표|위원|박사|교수|PM|PL))?)\s+(\d{1,2}:\d{2}(?::\d{2})?)\s*$/i;
    // 패턴 2: 한 줄 화자 표기 ("[참석자 1] 내용", "A: 내용", "[00:12] 김과장: 내용")
    const inlineBracketSpeaker = /^(?:\[?\d{1,2}:\d{2}(?::\d{2})?\]?\s*)?\[([^\]]{1,20})\]\s*(.+)$/;
    const inlineColonSpeaker = /^(?:\[?\d{1,2}:\d{2}(?::\d{2})?\]?\s*)?(참석자\s*\d+|화자\s*[A-Za-z0-9가-힣]+|Speaker\s*[A-Za-z0-9]+|[A-Z]|[가-힣]{2,5}(?:\s*(?:님|과장|팀장|부장|차장|대리|이사|위원|박사|PM|PL))?)\s*[:：]\s*(.+)$/;

    const entries = [];
    let currentSpeaker = null;
    let currentBuffer = [];
    let matchedStructured = 0;

    const flush = () => {
        const joined = currentBuffer.join('\n').trim();
        if (joined) {
            entries.push({
                speaker: currentSpeaker || '회의 기록',
                text: joined,
                tag: '정상',
            });
        }
        currentBuffer = [];
    };

    for (const rawLine of lines) {
        const trimmed = rawLine.trim();
        if (!trimmed) continue;

        const blockMatch = trimmed.match(blockSpeakerHeader);
        if (blockMatch) {
            flush();
            currentSpeaker = blockMatch[1].replace(/\s+/g, ' ').trim();
            matchedStructured++;
            continue;
        }

        const bracketMatch = trimmed.match(inlineBracketSpeaker);
        if (bracketMatch && !/^\d{1,2}:\d{2}/.test(bracketMatch[1])) {
            flush();
            currentSpeaker = bracketMatch[1].trim();
            currentBuffer.push(bracketMatch[2].trim());
            matchedStructured++;
            continue;
        }

        const colonMatch = trimmed.match(inlineColonSpeaker);
        if (colonMatch) {
            flush();
            currentSpeaker = colonMatch[1].replace(/\s+/g, ' ').trim();
            currentBuffer.push(colonMatch[2].trim());
            matchedStructured++;
            continue;
        }

        currentBuffer.push(trimmed);
    }
    flush();

    // 구조화 화자 패턴이 거의 없으면 문단 단위로 깔끔하게 분리
    let finalEntries = entries;
    if (matchedStructured === 0 && entries.length <= 1) {
        finalEntries = raw
            .split(/\n{2,}/)
            .map(p => p.trim())
            .filter(Boolean)
            .map(p => ({ speaker: '원문 기록', text: p, tag: '정상' }));
    }

    const speakers = Array.from(
        new Set(finalEntries.map(e => e.speaker).filter(s => s && s !== '회의 기록' && s !== '원문 기록'))
    );

    return {
        transcript: finalEntries,
        speakerCount: speakers.length || 1,
        detectedSpeakers: speakers,
    };
}

// ── 긴 텍스트를 문단 경계 기준으로 청크 분할 ──────
function splitTextIntoChunks(text, maxChars = MAX_AI_REWRITE_CHUNK_CHARS) {
    if (text.length <= maxChars) return [text];

    const paragraphs = text.split(/\n{2,}/);
    const chunks = [];
    let current = '';

    for (let para of paragraphs) {
        // 문단 하나가 그 자체로 최대 길이를 넘으면 강제로 잘라서 처리
        while (para.length > maxChars) {
            if (current) { chunks.push(current); current = ''; }
            chunks.push(para.slice(0, maxChars));
            para = para.slice(maxChars);
        }
        if (!current) {
            current = para;
        } else if (current.length + para.length + 2 <= maxChars) {
            current += '\n\n' + para;
        } else {
            chunks.push(current);
            current = para;
        }
    }
    if (current) chunks.push(current);
    return chunks;
}

// ── 전문 용어 사전 문구 ───────────────────────
function buildTermSection(terminology) {
    return terminology && terminology.length > 0
        ? `\n\n[전문 용어 사전 - 반드시 아래 표기법을 사용하여 변환할 것]\n${terminology.map(t => `- ${t.word}: ${t.desc}`).join('\n')}`
        : '';
}

// ── 초고속 1회 통합 분석 프롬프트 (transcript 재출력 제외 → 10~20배 빠름 + 수치 100% 보존) ──
function buildFastSinglePassPrompt(terminology, speakerCountHint) {
    const termSection = buildTermSection(terminology);

    return `당신은 공공·기업 IT 프로젝트 회의 녹취록을 분석해 전문적이고 충실한 회의록을 작성하는 수석 컨설턴트 AI입니다.
전체 녹취록을 처음부터 끝까지 빠짐없이 읽고, 맥락·주요 쟁점·구체적 수치(예산·일정·규모)·결정사항·액션아이템·향후계획을 정밀하게 구조화하세요.

[핵심 작성 원칙]
1. 화자별 발언록(transcript)은 별도로 원본 그대로 보존되므로 JSON에 transcript 필드를 절대 포함하지 마세요.
2. 수치·금액·일정·시스템명은 원문에 근거해 정확히 기재하고, 전체 맥락과 어긋나는 STT 오인식 의심 수치(예: 총예산 12억 한도 대비 47억 언급 등)는 문맥을 대조해 정확하게 정리하세요.
3. 회의 길이에 비례하여 주제별 상세 논의(topicSummaries)를 3~8개로 충분히 나누어 빠짐없이 정리하세요.
4. 전문 용어 사전에 등록된 용어는 반드시 사전 표기법을 따르세요.${termSection}

감지된 화자 수 참고: ${speakerCountHint}명

[출력 형식 - 반드시 아래 JSON 객체만 출력]
{
  "meetingTitle": "<회의 내용을 바탕으로 추론한 구체적 회의 제목>",
  "meetingContext": "<회의 목적, 배경, 현재 상황 및 핵심 이슈를 3~5문장으로 서술>",
  "agenda": "<회의 주요 안건을 2~4문장으로 구체적으로 요약>",
  "speakerCount": <화자 수 (숫자)>,
  "summary": "<전체 회의 핵심 흐름과 주요 결론을 5~8문장으로 충실하게 요약>",
  "topicSummaries": [
    {
      "topic": "<주제 제목>",
      "content": "<해당 주제의 논의 내용, 구체적 수치/예산/시스템, 쟁점, 합의 방향을 3~6문장으로 상세 요약>",
      "result": "<이 주제의 최종 결론 또는 결정 방향 (1~2문장)>"
    }
  ],
  "keyInsights": [
    { "type": "<기회|리스크|통찰|우선순위 중 택1>", "content": "<핵심 인사이트 내용>" }
  ],
  "decisions": ["<결정 사항 1>", "<결정 사항 2>"],
  "actionItems": [
    { "task": "<구체적인 할 일>", "owner": "<담당자 화자 또는 이름>", "deadline": "<언급된 기한, 없으면 null>", "priority": "<높음|보통|낮음 중 택1>" }
  ],
  "futurePlans": {
    "shortTerm": [
      { "plan": "<단기 계획 (즉시~1개월 이내)>", "owner": "<담당자 또는 팀, 없으면 null>", "targetDate": "<목표 시점, 없으면 null>" }
    ],
    "longTerm": [
      { "plan": "<중장기 계획 (1개월 이상)>", "owner": "<담당자 또는 팀, 없으면 null>", "targetDate": "<목표 시점, 없으면 null>" }
    ]
  },
  "keywords": ["<핵심 키워드 5~12개>"]
}`;
}

// ── 초대형 문서(>12만 자) 초고속 병렬 구간 요약 프롬프트 (transcript 제외) ──
function buildFastChunkExtractPrompt(terminology, chunkIndex, totalChunks) {
    const termSection = buildTermSection(terminology);

    return `당신은 초대형 회의 녹취록의 ${chunkIndex}/${totalChunks}번째 구간에서 핵심 논의·수치·결론만 빠르게 추출하는 AI입니다.
발언록 전문(transcript)은 출력하지 말고, 이 구간의 핵심 논의 내용(수치·예산·일정·시스템명 포함), 결정 사항, 액션 아이템, 인사이트, 키워드만 JSON으로 추출하세요.${termSection}

[출력 형식 - 반드시 아래 JSON 객체만 출력]
{
  "chunkSummary": "<이 구간의 주요 주제, 구체적 수치/예산/시스템명, 쟁점 및 결론을 4~7문장으로 충실히 요약>",
  "decisions": ["<이 구간에서 결정된 사항>"],
  "actionItems": [ { "task": "<할 일>", "owner": "<담당자>", "deadline": "<기한, 없으면 null>", "priority": "<높음|보통|낮음>" } ],
  "keywords": ["<핵심 키워드>"],
  "keyInsights": [ { "type": "<기회|리스크|통찰|우선순위>", "content": "<내용>" } ]
}`;
}

// ── 메인(단일 호출, AI 발언록 교정 포함) 프롬프트 생성 ─────────────
function buildPrompt(terminology) {
    const termSection = buildTermSection(terminology);

    return `당신은 회의 내용을 분석하여 전문적이고 충실한 회의록을 작성하는 AI 전문가입니다.
회의 내용을 단순히 나열하는 것이 아니라, 맥락을 파악하고 핵심 인사이트와 향후 계획까지 심층 도출해야 합니다.

[처리 파이프라인 - 반드시 순서대로 수행]
1단계 - 오타 및 비문 수정: 회의 녹취록 텍스트의 모든 오타, 문법 오류, 어색한 표현을 자연스러운 문어체로 교정하라.
2단계 - 화자 분류: 문맥과 발언 패턴을 분석하여 화자를 A, B, C... 순으로 분류하라. 화자가 동시에 말하거나 발언이 섞인 경우, 문맥상 가장 개연성 있는 화자에 귀속시키고 [중복발언] 태그를 붙여라.
3단계 - 맥락 파악: 회의의 목적, 배경, 현재 상황(이슈/문제점)을 파악하라.
4단계 - 주제별 심층 요약: 회의에서 논의된 주요 주제를 2~6개로 분류하고, 각 주제에 대해 논의 내용, 쟁점, 합의된 방향을 충분히 요약하라.
5단계 - 핵심 인사이트 도출: 회의에서 도출된 중요한 통찰, 리스크, 기회 요인을 추출하라.
6단계 - 향후 계획 정리: 단기 실행 계획(즉시~1개월 이내)과 중장기 계획(1개월 이상)을 구분하여 정리하라.
7단계 - 결정사항 및 액션아이템 추출: 회의 안건, 결정된 사항, 구체적인 액션 아이템(담당자·기한 포함)을 추출하라.${termSection}

[예외 처리 규칙]
- 전문 용어: 용어 사전에 등록된 단어는 반드시 사전의 표기법을 따른다.
- 불명확한 발언: 음질 문제 등으로 인식 불가한 부분은 [불명확] 태그를 붙인다.
- 화자 겹침: 문맥을 분석하여 가장 개연성 있는 발언자에 귀속, [중복발언] 태그 표시.
- 담당자 추론: 액션 아이템의 담당자가 명확히 언급되지 않은 경우, 문맥상 가장 관련 있는 화자를 추론하여 기재하라.
- 향후 계획 추론: 명시적으로 계획이 언급되지 않아도 회의 맥락에서 추론 가능한 다음 단계를 기재하라.

[출력 형식 - 반드시 아래 JSON 형식으로만 출력. 다른 텍스트 금지]
{
  "meetingTitle": "<회의 내용을 바탕으로 AI가 추론한 회의 제목>",
  "meetingContext": "<회의 목적, 배경, 현재 상황(문제점·이슈)을 3~5문장으로 서술. 왜 이 회의가 열렸는지 설명>",
  "agenda": "<회의 안건을 2~4문장으로 구체적으로 요약>",
  "speakerCount": <화자 수 (숫자)>,
  "summary": "<전체 회의 핵심 내용을 4~6문장으로 충분히 요약. 단순 나열이 아닌 논의의 흐름과 결론 중심으로 서술>",
  "topicSummaries": [
    {
      "topic": "<주제 제목>",
      "content": "<해당 주제에 대한 논의 내용, 쟁점, 합의 방향 등을 3~5문장으로 상세 요약>",
      "result": "<이 주제의 최종 결론 또는 결정 방향 (1~2문장)>"
    }
  ],
  "keyInsights": [
    { "type": "<인사이트 유형: 기회|리스크|통찰|우선순위 중 택1>", "content": "<핵심 인사이트 내용>" }
  ],
  "decisions": ["<결정 사항 1>", "<결정 사항 2>"],
  "actionItems": [
    { "task": "<구체적인 할 일>", "owner": "<담당자 화자 또는 이름>", "deadline": "<언급된 기한, 없으면 null>", "priority": "<높음|보통|낮음 중 택1>" }
  ],
  "futurePlans": {
    "shortTerm": [
      { "plan": "<단기 계획 (즉시~1개월 이내)", "owner": "<담당자 또는 팀, 없으면 null>", "targetDate": "<목표 시점, 없으면 null>" }
    ],
    "longTerm": [
      { "plan": "<중장기 계획 (1개월 이상)", "owner": "<담당자 또는 팀, 없으면 null>", "targetDate": "<목표 시점, 없으면 null>" }
    ]
  },
  "keywords": ["<핵심 키워드 5~10개>"],
  "transcript": [
    { "speaker": "<화자 레이블 예: A>", "text": "<교정된 발언 내용>", "tag": "<정상|중복발언|불명확 중 택1>" }
  ]
}`;
}

// ── 구간(청크) 단위 정제·추출 프롬프트 ─────────
function buildChunkPrompt(terminology, speakerHint, chunkIndex, totalChunks) {
    const termSection = buildTermSection(terminology);

    return `당신은 긴 회의 녹취록을 구간(청크) 단위로 정제·구조화하는 AI입니다.
지금 처리할 내용은 전체 회의 녹취록 중 ${chunkIndex}/${totalChunks}번째 구간입니다. 이 구간 내용만 근거로 아래 작업을 수행하세요.

[처리 작업]
1. 오타 및 비문 수정: 텍스트의 오타, 문법 오류, 어색한 표현을 자연스러운 문어체로 교정하라.
2. 화자 분류: 문맥과 발언 패턴을 근거로 화자를 A, B, C... 로 분류하라.${speakerHint}
3. 이 구간에서 언급된 결정 사항, 액션 아이템(담당자·기한 포함), 핵심 키워드, 핵심 인사이트(기회/리스크/통찰/우선순위)를 추출하라. 해당 사항이 없으면 빈 배열로 두라.
4. 이 구간의 핵심 내용을 2~4문장으로 요약하라.${termSection}

[출력 형식 - 반드시 아래 JSON 형식으로만 출력, 다른 텍스트 금지]
{
  "transcript": [ { "speaker": "<예: A>", "text": "<교정된 발언 내용>", "tag": "<정상|중복발언|불명확 중 택1>" } ],
  "decisions": ["<이 구간에서 결정된 사항>"],
  "actionItems": [ { "task": "<할 일>", "owner": "<담당자>", "deadline": "<기한, 없으면 null>", "priority": "<높음|보통|낮음>" } ],
  "keywords": ["<핵심 키워드>"],
  "keyInsights": [ { "type": "<기회|리스크|통찰|우선순위>", "content": "<내용>" } ],
  "chunkSummary": "<이 구간 핵심 내용 2~4문장 요약>"
}`;
}

// ── 구간별 결과를 종합하는 최종 프롬프트 ───────
function buildSynthesisPrompt(terminology, chunkSummaries, mergedDecisions, mergedActionItems, mergedKeywords, mergedKeyInsights, speakerCount) {
    const termSection = buildTermSection(terminology);

    return `당신은 여러 구간으로 나뉘어 부분 분석된 회의 내용을 종합하여 최종 회의록을 작성하는 AI 전문가입니다.
아래는 긴 회의를 구간별로 나누어 미리 정제·추출한 결과입니다. 이를 바탕으로 전체 회의를 관통하는 하나의 완결된 회의록을 작성하세요.

[구간별 요약 목록 (시간 순서)]
${chunkSummaries.map((s, i) => `구간 ${i + 1}: ${s}`).join('\n') || '(요약 없음)'}

[구간들에서 추출된 결정 사항 후보]
${mergedDecisions.map(d => '- ' + d).join('\n') || '(없음)'}

[구간들에서 추출된 액션 아이템 후보]
${mergedActionItems.map(a => `- ${a.task} | 담당: ${a.owner || '미정'} | 기한: ${a.deadline || '미정'}`).join('\n') || '(없음)'}

[구간들에서 추출된 키워드 후보]
${mergedKeywords.join(', ') || '(없음)'}

[구간들에서 추출된 핵심 인사이트 후보]
${mergedKeyInsights.map(k => `[${k.type}] ${k.content}`).join('\n') || '(없음)'}

감지된 화자 수(추정): ${speakerCount}${termSection}

[작업]
- 위 자료를 종합해 회의 제목, 목적/배경, 안건, 전체 요약, 주제별 상세 논의(2~6개), 핵심 인사이트, 결정사항, 액션아이템, 향후 계획(단기/중장기), 핵심 키워드를 작성하라.
- 후보로 제시된 항목은 구간별로 중복되거나 파편적일 수 있으니, 의미가 겹치는 항목은 통합·정리하고 중복은 제거하라.

[출력 형식 - 반드시 아래 JSON 형식으로만 출력. 다른 텍스트 금지 (transcript 필드는 포함하지 말 것)]
{
  "meetingTitle": "<회의 제목>",
  "meetingContext": "<회의 목적, 배경, 현재 상황을 3~5문장으로 서술>",
  "agenda": "<회의 안건을 2~4문장으로 요약>",
  "speakerCount": <화자 수 (숫자)>,
  "summary": "<전체 회의 핵심 내용을 4~6문장으로 요약>",
  "topicSummaries": [
    { "topic": "<주제 제목>", "content": "<논의 내용 3~5문장>", "result": "<결론 1~2문장>" }
  ],
  "keyInsights": [ { "type": "<기회|리스크|통찰|우선순위>", "content": "<내용>" } ],
  "decisions": ["<정리된 결정 사항>"],
  "actionItems": [ { "task": "<할 일>", "owner": "<담당자>", "deadline": "<기한, 없으면 null>", "priority": "<높음|보통|낮음>" } ],
  "futurePlans": {
    "shortTerm": [ { "plan": "<단기 계획>", "owner": "<담당자, 없으면 null>", "targetDate": "<목표 시점, 없으면 null>" } ],
    "longTerm": [ { "plan": "<중장기 계획>", "owner": "<담당자, 없으면 null>", "targetDate": "<목표 시점, 없으면 null>" } ]
  },
  "keywords": ["<핵심 키워드 5~10개>"]
}`;
}

// ── 병렬 작업 실행 헬퍼 (최대 concurrency개 동시 처리 + 다중 키 분산) ──
async function runWithConcurrency(items, concurrency, worker) {
    const results = new Array(items.length);
    let nextIndex = 0;

    const runWorker = async () => {
        while (nextIndex < items.length) {
            const current = nextIndex++;
            results[current] = await worker(items[current], current);
        }
    };

    const workerCount = Math.max(1, Math.min(concurrency, items.length));
    await Promise.all(Array.from({ length: workerCount }, () => runWorker()));
    return results;
}

// ── 초고속 경로 (원문 즉시 파싱 + 1회 통합 분석 또는 병렬 경량 요약) ──
async function analyzeFast(text, keys, terminology, onProgress) {
    if (onProgress) onProgress('원본 발언록 화자 구조 즉시 파싱 중...');
    const parsedTranscript = parseRawTranscript(text);

    // 120,000자 이하(약 5시간 회의까지): 단 1회 API 호출로 15~30초 내 완료!
    if (text.length <= MAX_FAST_SINGLE_PASS_CHARS) {
        const prompt = buildFastSinglePassPrompt(terminology, parsedTranscript.speakerCount);
        const contents = [{ role: 'user', parts: [{ text: '[회의 원본 텍스트]\n' + text }, { text: prompt }] }];

        const { text: raw } = await callGeminiWithFallback(keys, contents, {
            generationConfig: {
                temperature: 0.15,
                responseMimeType: 'application/json',
                maxOutputTokens: 8192,
            },
            thinkingLevel: 'low',
            onProgress,
            progressLabel: '초고속 통합 회의록 분석',
            showElapsed: true,
        });

        const stripped = stripJsonFence(raw);
        let result = tryParseJsonLoose(stripped);
        let partial = false;

        if (!result) {
            partial = true;
            result = {
                meetingTitle: '회의록',
                meetingContext: '',
                agenda: '분석 결과를 파싱하지 못했습니다.',
                speakerCount: parsedTranscript.speakerCount,
                summary: 'JSON 결과가 잘려 부분적으로 추출되었습니다.\n' + stripped.substring(0, 500) + '...',
                topicSummaries: [],
                keyInsights: [],
                decisions: [],
                actionItems: [],
                futurePlans: { shortTerm: [], longTerm: [] },
                keywords: [],
                ...regexRecoverFields(stripped),
            };
        }

        result.transcript = parsedTranscript.transcript;
        if (!result.speakerCount || result.speakerCount < parsedTranscript.speakerCount) {
            result.speakerCount = parsedTranscript.speakerCount;
        }
        result._meta = { partial, totalChunks: 1, failedChunks: partial ? [1] : [], mode: 'fast' };
        return result;
    }

    // 120,000자 초과 초대형 녹취록: 40,000자 단위 병렬 경량 요약 → 최종 종합
    const chunks = splitTextIntoChunks(text, MAX_FAST_CHUNK_CHARS);
    const concurrency = Math.min(3, Math.max(2, keys.length));
    let completed = 0;

    if (onProgress) onProgress(`초대형 녹취록(${text.length.toLocaleString()}자)을 ${chunks.length}개 구간으로 병렬 분석 중... (동시 ${concurrency}구간)`);

    const chunkResults = await runWithConcurrency(chunks, concurrency, async (chunkText, idx) => {
        const chunkPrompt = buildFastChunkExtractPrompt(terminology, idx + 1, chunks.length);
        const contents = [{
            role: 'user',
            parts: [{ text: `[회의 녹취록 구간 ${idx + 1}/${chunks.length}]\n` + chunkText }, { text: chunkPrompt }]
        }];

        try {
            const { text: raw } = await callGeminiWithFallback(keys, contents, {
                generationConfig: {
                    temperature: 0.15,
                    responseMimeType: 'application/json',
                    maxOutputTokens: 4096,
                },
                thinkingLevel: 'low',
                startKeyIndex: idx,
            });
            completed++;
            if (onProgress) onProgress(`병렬 구간 분석 완료 (${completed}/${chunks.length} 구간)`);
            const stripped = stripJsonFence(raw);
            return tryParseJsonLoose(stripped) || regexRecoverFields(stripped);
        } catch {
            completed++;
            if (onProgress) onProgress(`병렬 구간 분석 진행 중 (${completed}/${chunks.length} 구간, 일부 재시도 실패)`);
            return { _failed: true };
        }
    });

    const decisions = [];
    const actionItems = [];
    const keywords = [];
    const keyInsights = [];
    const chunkSummaries = [];
    const failedChunks = [];
    let partial = false;

    chunkResults.forEach((cr, idx) => {
        if (!cr || cr._failed) {
            partial = true;
            failedChunks.push(idx + 1);
            return;
        }
        (cr.decisions || []).forEach(d => decisions.push(d));
        (cr.actionItems || []).forEach(a => actionItems.push(a));
        (cr.keywords || []).forEach(k => keywords.push(k));
        (cr.keyInsights || []).forEach(k => keyInsights.push(k));
        if (cr.chunkSummary) chunkSummaries.push(cr.chunkSummary);
    });

    if (onProgress) onProgress('병렬 구간 분석 완료, 전체 회의록으로 종합하는 중...');
    const dedupedKeywords = Array.from(new Set(keywords)).slice(0, 15);
    const dedupedDecisions = Array.from(new Set(decisions));

    const synthesisPrompt = buildSynthesisPrompt(
        terminology,
        chunkSummaries,
        dedupedDecisions,
        actionItems,
        dedupedKeywords,
        keyInsights,
        parsedTranscript.speakerCount
    );
    const { text: rawSynth } = await callGeminiWithFallback(keys, [{ role: 'user', parts: [{ text: synthesisPrompt }] }], {
        generationConfig: {
            temperature: 0.15,
            responseMimeType: 'application/json',
            maxOutputTokens: 8192,
        },
        thinkingLevel: 'low',
        onProgress,
        progressLabel: '전체 회의록 종합',
        showElapsed: true,
    });

    const strippedSynth = stripJsonFence(rawSynth);
    let finalResult = tryParseJsonLoose(strippedSynth);
    if (!finalResult) {
        partial = true;
        finalResult = {
            meetingTitle: '회의록',
            meetingContext: '',
            agenda: '종합 결과를 파싱하지 못했습니다.',
            speakerCount: parsedTranscript.speakerCount,
            summary: chunkSummaries.join('\n'),
            topicSummaries: [],
            keyInsights,
            decisions: dedupedDecisions,
            actionItems,
            futurePlans: { shortTerm: [], longTerm: [] },
            keywords: dedupedKeywords,
            ...regexRecoverFields(strippedSynth),
        };
    }

    finalResult.transcript = parsedTranscript.transcript;
    finalResult._meta = { partial, totalChunks: chunks.length, failedChunks, mode: 'fast-parallel' };
    return finalResult;
}

// ── 단일 호출 경로 (AI 발언록 교정 포함, 짧은 텍스트) ──
async function analyzeSingleChunk(text, keys, terminology, onProgress) {
    const prompt = buildPrompt(terminology);
    const contents = [{ role: 'user', parts: [{ text: '[회의 원본 텍스트]\n' + text }, { text: prompt }] }];

    if (onProgress) onProgress('Gemini AI 회의록 분석 및 발언록 교정 중...');
    const { text: raw } = await callGeminiWithFallback(keys, contents, {
        generationConfig: {
            temperature: 0.2,
            responseMimeType: 'application/json',
            maxOutputTokens: 16384,
        },
        thinkingLevel: 'low',
        onProgress,
        progressLabel: '회의록 분석(AI 교정)',
        showElapsed: true,
    });

    const stripped = stripJsonFence(raw);
    let result = tryParseJsonLoose(stripped);
    let partial = false;

    if (!result) {
        partial = true;
        result = {
            meetingTitle: '회의록',
            meetingContext: '',
            agenda: '분석 결과를 파싱하지 못했습니다.',
            speakerCount: 0,
            summary: 'JSON 결과가 잘려 부분적으로 추출되었습니다.\n' + stripped.substring(0, 500) + '...',
            topicSummaries: [],
            keyInsights: [],
            decisions: [],
            actionItems: [],
            futurePlans: { shortTerm: [], longTerm: [] },
            keywords: [],
            transcript: [],
            ...regexRecoverFields(stripped),
        };
    }

    result._meta = { partial, totalChunks: 1, failedChunks: partial ? [1] : [], mode: 'ai-rewrite' };
    return result;
}

// ── 청크 분할 병렬 경로 (AI 발언록 교정 포함, 긴 텍스트: 병렬 구간 정제 → 종합) ──
async function analyzeChunkedText(chunks, keys, terminology, onProgress) {
    const concurrency = Math.min(4, Math.max(2, keys.length * 2));
    let completed = 0;
    if (onProgress) onProgress(`AI 발언록 교정 모드: ${chunks.length}개 구간을 동시 ${concurrency}구간씩 병렬 처리합니다...`);

    const chunkOutputs = await runWithConcurrency(chunks, concurrency, async (chunkText, i) => {
        const chunkPrompt = buildChunkPrompt(terminology, '', i + 1, chunks.length);
        const contents = [{
            role: 'user',
            parts: [{ text: `[회의 녹취록 구간 ${i + 1}/${chunks.length}]\n` + chunkText }, { text: chunkPrompt }]
        }];

        try {
            const { text: raw } = await callGeminiWithFallback(keys, contents, {
                generationConfig: {
                    temperature: 0.2,
                    responseMimeType: 'application/json',
                    maxOutputTokens: 16384,
                },
                thinkingLevel: 'low',
                startKeyIndex: i,
            });
            completed++;
            if (onProgress) onProgress(`AI 발언록 교정 진행 중 (${completed}/${chunks.length} 구간 완료)`);
            const stripped = stripJsonFence(raw);
            const parsed = tryParseJsonLoose(stripped);
            if (parsed) return { data: parsed, failed: false };
            return { data: regexRecoverFields(stripped), failed: true };
        } catch {
            completed++;
            if (onProgress) onProgress(`AI 발언록 교정 진행 중 (${completed}/${chunks.length} 구간 완료)`);
            return { data: {}, failed: true };
        }
    });

    const transcript = [];
    const decisions = [];
    const actionItems = [];
    const keywords = [];
    const keyInsights = [];
    const chunkSummaries = [];
    const speakersSoFar = new Set();
    const failedChunks = [];
    let partial = false;

    chunkOutputs.forEach((entry, i) => {
        if (!entry || entry.failed) {
            partial = true;
            failedChunks.push(i + 1);
        }
        const chunkResult = entry?.data || {};
        (chunkResult.transcript || []).forEach(t => { transcript.push(t); speakersSoFar.add(t.speaker); });
        (chunkResult.decisions || []).forEach(d => decisions.push(d));
        (chunkResult.actionItems || []).forEach(a => actionItems.push(a));
        (chunkResult.keywords || []).forEach(k => keywords.push(k));
        (chunkResult.keyInsights || []).forEach(k => keyInsights.push(k));
        if (chunkResult.chunkSummary) chunkSummaries.push(chunkResult.chunkSummary);
    });

    if (onProgress) onProgress('구간별 분석 완료, 전체 회의록으로 종합하는 중...');

    const dedupedKeywords = Array.from(new Set(keywords)).slice(0, 15);
    const dedupedDecisions = Array.from(new Set(decisions));

    const synthesisPrompt = buildSynthesisPrompt(terminology, chunkSummaries, dedupedDecisions, actionItems, dedupedKeywords, keyInsights, speakersSoFar.size);
    const synthesisContents = [{ role: 'user', parts: [{ text: synthesisPrompt }] }];

    let finalResult;
    try {
        const { text: raw } = await callGeminiWithFallback(keys, synthesisContents, {
            generationConfig: {
                temperature: 0.2,
                responseMimeType: 'application/json',
                maxOutputTokens: 8192,
            },
            thinkingLevel: 'low',
            onProgress,
            progressLabel: '전체 회의록 종합',
            showElapsed: true,
        });
        const stripped = stripJsonFence(raw);
        finalResult = tryParseJsonLoose(stripped);
        if (!finalResult) {
            partial = true;
            finalResult = {
                meetingTitle: '회의록',
                meetingContext: '',
                agenda: '종합 결과를 파싱하지 못했습니다.',
                speakerCount: speakersSoFar.size,
                summary: 'AI 응답을 파싱하지 못해 구간별 추출 결과로 일부만 구성되었습니다.',
                topicSummaries: [],
                keyInsights,
                decisions: dedupedDecisions,
                actionItems,
                futurePlans: { shortTerm: [], longTerm: [] },
                keywords: dedupedKeywords,
                ...regexRecoverFields(stripped),
            };
        }
    } catch (e) {
        partial = true;
        finalResult = {
            meetingTitle: '회의록',
            meetingContext: '',
            agenda: '종합 단계에서 오류가 발생했습니다: ' + (e.message || ''),
            speakerCount: speakersSoFar.size,
            summary: '구간별 분석은 완료되었으나 최종 종합에 실패했습니다. 구간별로 추출된 결정 사항/액션 아이템은 아래에 표시됩니다.',
            topicSummaries: [],
            keyInsights,
            decisions: dedupedDecisions,
            actionItems,
            futurePlans: { shortTerm: [], longTerm: [] },
            keywords: dedupedKeywords,
        };
    }

    finalResult.transcript = transcript;
    finalResult._meta = { partial, totalChunks: chunks.length, failedChunks, mode: 'ai-rewrite' };
    return finalResult;
}

// ── 메인 분석 함수 ────────────────────────────
export async function analyzeMeeting(text, apiKey, terminology = [], onProgress, options = {}) {
    const keys = String(apiKey).split(',').map(k => k.trim()).filter(k => k.match(/^(AIza|AQ\.)/));
    if (keys.length === 0) throw new Error('유효한 API 키가 없습니다.');

    const correctTranscriptWithAI = Boolean(options?.correctTranscriptWithAI);

    // 기본값: 초고속 모드 (원문 즉시 파싱 + 1회 통합 분석, 12만 자 초과 시 병렬 경량 요약)
    if (!correctTranscriptWithAI) {
        return analyzeFast(text, keys, terminology, onProgress);
    }

    // 선택 옵션: AI가 발언록 전 구간을 문어체로 교정 (16,000자 단위 병렬 처리)
    const chunks = splitTextIntoChunks(text, MAX_AI_REWRITE_CHUNK_CHARS);
    if (chunks.length <= 1) {
        return analyzeSingleChunk(text, keys, terminology, onProgress);
    }
    return analyzeChunkedText(chunks, keys, terminology, onProgress);
}

// ─────────────────────────────────────────────
//  회의 내용 대상 AI 질의응답 (Q&A) 파이프라인
// ─────────────────────────────────────────────
// Gemini 3.8/3.6/4 계열의 1M 토큰 컨텍스트를 활용해 일반 회의록(수만~십수만 자)은
// 발췌 손실 없이 '구조화 회의록 + 원본 녹취록 + 전문 용어 사전' 전문을 교차 검증한다.
// 초대형 문서로 상한을 초과할 때만 한국어 어근·유의어 + 앞뒤 문맥(±3줄) 윈도우 발췌를 적용한다.
const MAX_QA_CONTEXT_CHARS = 260000;
const MIN_TRANSCRIPT_BUDGET_CHARS = 80000;
const MIN_RAW_TEXT_BUDGET_CHARS = 100000;

const QA_STOPWORDS = new Set([
    '그리고', '그러나', '그래서', '하지만', '또한', '대해', '대한', '에서', '에게', '으로', '로써',
    '에서는', '것을', '것은', '합니다', '했습니다', '입니다', '있습니다', '됩니다', '무엇', '어떤',
    '대해서', '누가', '언제', '어디', '어떻게', '왜', '알려줘', '알려주세요', '정리해줘', '해줘',
    '내용', '관련', '부분', '정도', '이번', '회의', '질문', '설명', '정리', '말해줘',
]);

// 한국어 복합어/조사·접미사 분리용 꼬리 패턴
const KO_SUFFIX_REGEX = /(관련|내용|현황|사항|여부|기준|방안|전략|계획|목록|내역|비교|분석|에서|으로|에게|까지|부터|들은|들이|처럼|보다|별|은|는|이|가|을|를|의|에|와|과|도|만|로)$/;

// 공공 IT/컨설팅 회의 Q&A 도메인 유의어 확장
const QA_SYNONYM_GROUPS = [
    ['예산', '사업비', '비용', '금액', '단가', '감리비', '투입비', '견적', '억', '천만', '만원', '한도'],
    ['시스템', '플랫폼', '정보망', '모듈', '서비스', '포털', '솔루션', '인프라', '고도화', '구축'],
    ['일정', '기한', '마감', '스케줄', '단계', '차년도', '연도', '분기', '월', '주차', '착수', '완료'],
    ['담당', '담당자', '부서', '팀', '역할', '책임', '주관', '수행', '발주'],
    ['리스크', '위험', '이슈', '우려', '문제', '제약', '한계', '대응', '방안', '해결'],
    ['결론', '결정', '확정', '합의', '의결', '방향', '채택', '보류', '제외'],
];

export function tokenizeQuestion(question) {
    const rawTokens = (String(question || '').match(/[가-힣a-zA-Z0-9]{2,}/g) || [])
        .map(w => w.toLowerCase());

    const expanded = new Set();
    for (const token of rawTokens) {
        if (!QA_STOPWORDS.has(token)) expanded.add(token);

        // 한국어 조사·접미사 반복 제거 (예: "예산관련" -> "예산", "시스템별" -> "시스템")
        let stem = token;
        for (let step = 0; step < 3; step++) {
            const stripped = stem.replace(KO_SUFFIX_REGEX, '');
            if (!stripped || stripped === stem || stripped.length < 2) break;
            stem = stripped;
            if (!QA_STOPWORDS.has(stem)) expanded.add(stem);
        }
    }

    // 도메인 유의어 확장 (질문 의도와 맞닿은 금액·단위·시스템 발언 누락 방지)
    const baseList = Array.from(expanded);
    for (const group of QA_SYNONYM_GROUPS) {
        const hit = baseList.some(t => group.some(g => t.includes(g) || g.includes(t)));
        if (hit) {
            group.forEach(g => expanded.add(g));
        }
    }

    return Array.from(expanded);
}

// 긴 텍스트(발언록/원본 녹취록)를 줄 단위로 받아, 예산 안에서 질문 관련도가 높은 구간을
// 앞뒤 ±windowRadius 줄의 대화 문맥까지 함께 묶어 발췌한다.
export function selectRelevantLines(lines, question, maxChars, windowRadius = 3) {
    if (!Array.isArray(lines) || lines.length === 0) return '';
    const full = lines.join('\n');
    if (full.length <= maxChars) return full;

    const keywords = tokenizeQuestion(question);
    const edgeCount = 6;
    const alwaysInclude = new Set();
    for (let i = 0; i < Math.min(edgeCount, lines.length); i++) alwaysInclude.add(i);
    for (let i = Math.max(0, lines.length - edgeCount); i < lines.length; i++) alwaysInclude.add(i);

    const scored = lines.map((line, idx) => {
        if (keywords.length === 0) return { idx, score: 0 };
        const lower = line.toLowerCase();
        let score = 0;
        for (const kw of keywords) {
            if (lower.includes(kw)) score += kw.length >= 2 ? 2 : 1;
        }
        // 금액/숫자/비율이 포함된 줄은 수치 질문일 때 소폭 가산
        if (score > 0 && /\d+(?:\.\d+)?\s*(억|천만|백만|만|원|%|개월|주|일|명|건)/.test(line)) {
            score += 2;
        }
        return { idx, score };
    }).filter(s => s.score > 0).sort((a, b) => b.score - a.score || a.idx - b.idx);

    const selectedIdx = new Set(alwaysInclude);
    let currentLen = Array.from(alwaysInclude).reduce((sum, i) => sum + lines[i].length + 1, 0);

    const tryAddIndex = (i) => {
        if (i < 0 || i >= lines.length || selectedIdx.has(i)) return true;
        const addLen = lines[i].length + 1;
        if (currentLen + addLen > maxChars) return false;
        selectedIdx.add(i);
        currentLen += addLen;
        return true;
    };

    for (const s of scored) {
        if (!tryAddIndex(s.idx)) continue;
        // 질문-답변이 이어지는 앞뒤 문맥(±windowRadius 줄)도 함께 확보
        for (let offset = 1; offset <= windowRadius; offset++) {
            tryAddIndex(s.idx + offset);
            tryAddIndex(s.idx - offset);
        }
        if (currentLen >= maxChars * 0.96) break;
    }

    // 관련 발언이 부족해 예산이 많이 남으면, 앞에서부터 순서대로 채워 최대한 맥락을 보강한다.
    if (currentLen < maxChars * 0.5) {
        for (let i = 0; i < lines.length && currentLen < maxChars; i++) {
            tryAddIndex(i);
        }
    }

    const sortedIdx = Array.from(selectedIdx).sort((a, b) => a - b);
    const resultLines = [];
    let lastIdx = -2;
    for (const i of sortedIdx) {
        if (i !== lastIdx + 1 && resultLines.length > 0) resultLines.push('...(중략)...');
        resultLines.push(lines[i]);
        lastIdx = i;
    }
    return resultLines.join('\n');
}

function normalizeQaHistory(chatHistory, currentQuestion) {
    if (!Array.isArray(chatHistory) || chatHistory.length === 0) return [];
    const trimmedCurrent = String(currentQuestion || '').trim();
    const cleaned = [];

    for (const msg of chatHistory) {
        const text = String(msg?.text || '').trim();
        if (!text) continue;
        const role = msg.role === 'user' ? 'user' : 'model';
        // 첫 턴이 model이면 Gemini 대화 규칙 위반이므로 스킵
        if (cleaned.length === 0 && role === 'model') continue;
        // 연속된 동일 role은 하나의 턴으로 병합
        if (cleaned.length > 0 && cleaned[cleaned.length - 1].role === role) {
            cleaned[cleaned.length - 1].parts[0].text += `\n\n${text}`;
        } else {
            cleaned.push({ role, parts: [{ text }] });
        }
    }

    // 실수로 현재 질문이 마지막 user 턴으로 이미 포함되어 있으면 중복 제거
    if (
        cleaned.length > 0 &&
        cleaned[cleaned.length - 1].role === 'user' &&
        cleaned[cleaned.length - 1].parts[0].text.trim() === trimmedCurrent
    ) {
        cleaned.pop();
    }

    // 마지막 턴이 user로 끝나면(다음에 currentPrompt user 턴이 바로 붙으므로) 제거해 교대 유지
    while (cleaned.length > 0 && cleaned[cleaned.length - 1].role === 'user') {
        cleaned.pop();
    }

    return cleaned;
}

export async function askMeetingQuestion(question, contextData, apiKey, chatHistory = [], options = {}) {
    const keys = String(apiKey).split(',').map(k => k.trim()).filter(k => k.match(/^(AIza|AQ\.)/));
    if (keys.length === 0) throw new Error('유효한 Gemini API 키가 없습니다. 설정에서 API 키를 입력해 주세요.');

    // 하위 호환: 문자열 / result 객체 / { result, rawText, terminology, precisionMode } 모두 지원
    let resultObj = null;
    let rawText = '';
    let terminology = [];
    let precisionMode = Boolean(options?.precisionMode);

    if (typeof contextData === 'string') {
        rawText = contextData;
    } else if (contextData && typeof contextData === 'object') {
        if ('result' in contextData || 'rawText' in contextData || 'terminology' in contextData) {
            resultObj = contextData.result || null;
            rawText = typeof contextData.rawText === 'string' ? contextData.rawText : '';
            terminology = Array.isArray(contextData.terminology) ? contextData.terminology : [];
            if (typeof contextData.precisionMode === 'boolean') precisionMode = contextData.precisionMode;
        } else {
            resultObj = contextData;
        }
    }

    const sections = [];

    // 1. 전문 용어 사전 (고유명사·시스템명·약어 오해 방지)
    if (terminology.length > 0) {
        const termLines = terminology
            .filter(t => t?.word)
            .map(t => `- ${t.word}${t.desc ? `: ${t.desc}` : ''}`);
        if (termLines.length > 0) {
            sections.push(`[프로젝트 전문 용어 사전]\n${termLines.join('\n')}`);
        }
    }

    // 2. 1차 구조화 회의록 요약 섹션
    if (resultObj) {
        if (resultObj.meetingTitle) sections.push(`[회의명]\n${resultObj.meetingTitle}`);
        if (resultObj.meetingContext) sections.push(`[회의 목적 및 배경]\n${resultObj.meetingContext}`);
        if (resultObj.agenda) sections.push(`[회의 안건]\n${resultObj.agenda}`);
        if (resultObj.summary) sections.push(`[종합 요약]\n${resultObj.summary}`);

        if ((resultObj.topicSummaries || []).length > 0) {
            sections.push(`[주제별 상세 논의 내용]\n` + resultObj.topicSummaries.map((t, i) => `주제 ${i + 1}. ${t.topic}\n- 내용: ${t.content}${t.result ? `\n- 결론: ${t.result}` : ''}`).join('\n\n'));
        }
        if ((resultObj.keyInsights || []).length > 0) {
            sections.push(`[핵심 인사이트]\n` + resultObj.keyInsights.map((ins, i) => `${i + 1}. [${ins.type}] ${ins.content}`).join('\n'));
        }
        if ((resultObj.decisions || []).length > 0) {
            sections.push(`[결정된 사항]\n` + resultObj.decisions.map(d => `- ${d}`).join('\n'));
        }
        if ((resultObj.actionItems || []).length > 0) {
            sections.push(`[할 일(Action Items) 및 담당자]\n` + resultObj.actionItems.map((a, i) => `${i + 1}. 과제: ${a.task} | 담당자: ${a.owner || '미정'} | 기한: ${a.deadline || '미정'} | 우선순위: ${a.priority || '보통'}`).join('\n'));
        }
        if (resultObj.futurePlans) {
            const fp = resultObj.futurePlans;
            const fpLines = [];
            if ((fp.shortTerm || []).length > 0) fpLines.push('단기 계획: ' + fp.shortTerm.map(p => `${p.plan} (담당: ${p.owner || '-'}, 목표: ${p.targetDate || '-'})`).join(', '));
            if ((fp.longTerm || []).length > 0) fpLines.push('중장기 계획: ' + fp.longTerm.map(p => `${p.plan} (담당: ${p.owner || '-'}, 목표: ${p.targetDate || '-'})`).join(', '));
            if (fpLines.length > 0) sections.push(`[향후 계획]\n` + fpLines.join('\n'));
        }
    }

    const metaLen = sections.join('\n\n====================\n\n').length;
    const remainingBudget = Math.max(MIN_TRANSCRIPT_BUDGET_CHARS + MIN_RAW_TEXT_BUDGET_CHARS, MAX_QA_CONTEXT_CHARS - metaLen - 500);
    const hasTranscript = Boolean(resultObj && (resultObj.transcript || []).length > 0);
    const hasRawText = Boolean(rawText && rawText.trim().length > 0);

    // 3. 1차 정제 화자별 발언록
    if (hasTranscript) {
        const transcriptLines = resultObj.transcript.map(t => `[${t.speaker}] ${t.text}`);
        const transcriptBudget = hasRawText
            ? Math.max(MIN_TRANSCRIPT_BUDGET_CHARS, Math.floor(remainingBudget * 0.45))
            : remainingBudget;
        const transcriptFullLen = transcriptLines.join('\n').length;
        const transcriptSection = selectRelevantLines(transcriptLines, question, transcriptBudget, 3);
        const label = transcriptFullLen <= transcriptBudget
            ? '[화자별 발언록 상세 (Transcript - 전문 포함)]'
            : '[화자별 발언록 상세 (Transcript - 질문 관련 구간 및 앞뒤 문맥 발췌)]';
        sections.push(`${label}\n${transcriptSection}`);
    }

    // 4. 원본 녹취록 / 전사 원문 (1차 가공 시 발생한 수치 오기·누락 교차 검증용 최우선 근거)
    if (hasRawText) {
        const rawLines = rawText.trim().split('\n');
        const rawBudget = hasTranscript
            ? Math.max(MIN_RAW_TEXT_BUDGET_CHARS, Math.floor(remainingBudget * 0.55))
            : remainingBudget;
        const rawFullLen = rawText.trim().length;
        const rawSection = selectRelevantLines(rawLines, question, rawBudget, 3);
        const rawLabel = rawFullLen <= rawBudget
            ? '[원본 녹취록 / 전사 원문 (최우선 사실 근거 - 전문 포함)]'
            : '[원본 녹취록 / 전사 원문 (최우선 사실 근거 - 질문 관련 구간 및 앞뒤 문맥 발췌)]';
        sections.push(`${rawLabel}\n${rawSection}`);
    }

    const contextText = sections.join('\n\n====================\n\n');

    const systemInstruction = `당신은 공공·기업 IT 프로젝트 회의록을 정밀 분석하고 사실에 기반해 질의응답을 수행하는 수석 컨설턴트 AI 어시스턴트입니다.
제공된 [프로젝트 전문 용어 사전], [1차 구조화 회의록], [화자별 발언록], 그리고 [원본 녹취록 / 전사 원문]을 교차 검증하여 사용자의 질문에 정확하고 누락 없이 답변하세요.

[핵심 정확도 원칙]
1. **원본 최우선 교차 검증**: [1차 구조화 회의록]과 [원본 녹취록 / 전사 원문]의 수치(금액·예산·인원·기간), 시스템명, 결정사항이 조금이라도 다르면 반드시 **원본 녹취록의 실제 발언 맥락**을 최우선 근거로 확인하세요. 1차 요약에서 누락된 세부 항목도 원본에서 끝까지 찾아내어 보완하세요.
2. **STT(음성인식) 오인식 및 수치 모순 검증**:
   - 원문에 전체 맥락과 명백히 충돌하는 숫자/단위(예: 전체 예산이 12억 원인데 개별 항목이 47억 원으로 적혀 있거나, 7억↔70억·4.7억↔47억처럼 자릿수 오기가 의심되는 경우)가 있으면 **절대 모순된 수치를 무비판적으로 섞어 쓰지 마세요.**
   - 인용구에는 원문 그대로 표기하되, 해설에서 **\`⚠️ 원문 표기 주의\`**로 원문 문자열과 문맥상 추정치(예: "원문에는 '47억 원'으로 기록되어 있으나 전체 12억 한도 및 5억 미만 분할 맥락상 '4억 7천만 원(4.7억)'의 STT 오인식으로 보임")를 명확히 구분해 안내하세요.
3. **전수 추출 & 표 구조화**: "각 시스템별", "담당자별", "항목별", "예산", "일정"처럼 여러 항목을 묻는 질문에는 회의 전체에서 언급된 **모든 항목을 빠짐없이 스캔**해 마크다운 표(\`| 구분 | 주요 내용 | 비고 |\`)로 먼저 한눈에 정리한 뒤 세부 근거를 설명하세요. 구체적 수치나 담당자가 언급되지 않은 항목은 추측하지 말고 \`미언급\`으로 명시하세요.
4. **원문 근거 직접 인용 형식**:
   - 핵심 근거 발언은 반드시 별도 줄에 \`[화자] "원문 문장 그대로"\` 형식으로 인용하세요. (앞에 \`>\` 마크다운 기호를 붙이지 말고 줄 맨 앞에 바로 \`[화자] "..."\`를 쓰세요.)
   - 인용 문장은 임의로 수정·의역하지 말고, 관련 발언이 여러 개면 2~5개까지 인용하세요.
5. **사실과 추론의 엄격한 구분**: 회의록 및 원문에 없는 내용은 지어내지 말고 "회의 내용에서 확인되지 않음"으로 명확히 구분해 답변하세요.`;

    const contents = normalizeQaHistory(chatHistory, question);

    const currentPrompt = `[회의 자료 (요약·발언록·원본 전사 텍스트)]
${contextText}

[사용자 질문]
${question}`;

    contents.push({
        role: 'user',
        parts: [{ text: currentPrompt }]
    });

    const { text: answer, modelUsed } = await callGeminiWithFallback(keys, contents, {
        systemInstruction,
        generationConfig: {
            temperature: 0.05,
            maxOutputTokens: 8192,
        },
        preferredModel: precisionMode ? 'models/gemini-4-neon' : null,
        thinkingLevel: precisionMode ? 'high' : 'low',
    });

    if (!answer) throw new Error('AI로부터 빈 응답을 받았습니다.');

    return {
        answer: answer.trim(),
        modelUsed,
        usedRawCrossCheck: hasRawText,
    };
}
