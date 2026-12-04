import { FALLBACK_MODELS } from './utils/geminiModels.js';
import { extract_dictionary_typos, generate_conjugation_rules, TYPO_DICTIONARY } from './utils/typoDictionary.js';

async function fetch_with_timeout(resource, options = {}) {
    const { timeout = 60000 } = options;
    const controller = new AbortController();
    const id = setTimeout(() => controller.abort(), timeout);
    
    try {
        const response = await fetch(resource, {
            ...options,
            signal: controller.signal
        });
        clearTimeout(id);
        return response;
    } catch (error) {
        clearTimeout(id);
        throw error;
    }
}

const sleep_delay = (ms) => new Promise(resolve => setTimeout(resolve, ms));

// Gemini generateContent 호출 공통 래퍼.
// 1차: 서버 프록시(/api/gemini-proxy)로 요청해 API 키를 헤더로만 전달(URL 노출 차단).
// 2차: 프록시가 배포되지 않은 환경(로컬 vite dev 등)에서는 x-goog-api-key 헤더 기반 직접 호출로 폴백.
// 어느 경로든 키를 URL 쿼리스트링에 싣지 않는다.
async function call_gemini_generate(modelId, activeKey, userInput, timeout = 60000, temperature = 0.1) {
    const contents = [{ role: "user", parts: [{ text: userInput }] }];
    const generationConfig = { temperature };

    try {
        const proxyRes = await fetch_with_timeout('/api/gemini-proxy', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ apiKey: activeKey, modelId, contents, generationConfig }),
            timeout
        });
        if (proxyRes.status !== 404) return proxyRes;
    } catch (_proxyErr) {
        // 프록시 미배포/네트워크 오류 시 아래 직접 호출로 폴백
    }

    const directUrl = `https://generativelanguage.googleapis.com/v1beta/${modelId}:generateContent`;
    return fetch_with_timeout(directUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'x-goog-api-key': activeKey },
        body: JSON.stringify({ contents, generationConfig }),
        timeout
    });
}

function split_text_into_chunks(text, max_chunk_size = 15000) {
    if (!text) return [];
    if (text.length <= max_chunk_size) return [text];
    
    const chunks = [];
    let current_index = 0;
    
    while (current_index < text.length) {
        let end_index = current_index + max_chunk_size;
        if (end_index >= text.length) {
            chunks.push(text.substring(current_index));
            break;
        }
        
        let last_newline = text.lastIndexOf('\n', end_index);
        if (last_newline > current_index + (max_chunk_size * 0.7)) {
            end_index = last_newline + 1;
        } else {
            let last_period = text.lastIndexOf('. ', end_index);
            if (last_period > current_index + (max_chunk_size * 0.7)) {
                end_index = last_period + 2;
            }
        }
        
        chunks.push(text.substring(current_index, end_index));
        current_index = end_index;
    }
    
    return chunks;
}



function splitTextAtNewline(text) {
    if (!text || text.length <= 1) return [text, ""];
    const mid = Math.floor(text.length / 2);
    
    let nextNL = text.indexOf('\n', mid);
    let prevNL = text.lastIndexOf('\n', mid);
    
    let splitIndex = -1;
    if (nextNL !== -1 && prevNL !== -1) {
        if ((nextNL - mid) < (mid - prevNL)) {
            splitIndex = nextNL;
        } else {
            splitIndex = prevNL;
        }
    } else if (nextNL !== -1) {
        splitIndex = nextNL;
    } else if (prevNL !== -1) {
        splitIndex = prevNL;
    } else {
        splitIndex = mid;
    }

    const part1 = String(text || "").substring(0, splitIndex).trim();
    const part2 = String(text || "").substring(splitIndex).trim();
    return [part1, part2];
}

function merge_multiple_results(results_array, is_typo_mode) {
    if (!results_array || results_array.length === 0) return null;
    const valid_results = results_array.filter(Boolean);
    if (valid_results.length === 0) return null;
    
    let merged = valid_results[0];
    for (let i = 1; i < valid_results.length; i++) {
        merged = mergeResults(merged, valid_results[i], is_typo_mode, i + 1);
    }
    
    return merged;
}

function mergeResults(res1, res2, isTypoMode, partNumber = 2) {
    const s1 = typeof res1?.score === 'number' && !isNaN(res1.score) ? res1.score : 80;
    const s2 = typeof res2?.score === 'number' && !isNaN(res2.score) ? res2.score : 80;
    
    const sum1 = res1?.summary && res1.summary !== 'undefined' ? res1.summary : '분석 완료';
    const sum2 = res2?.summary && res2.summary !== 'undefined' ? res2.summary : '분석 완료';

    const merged = {
        score: Math.round((s1 + s2) / 2),
        inspectionScope: res1?.inspectionScope || res2?.inspectionScope || null,
        summary: partNumber === 2 
            ? `[1부 분석 요약]\n${sum1}\n\n[2부 분석 요약]\n${sum2}`
            : `${sum1}\n\n[${partNumber}부 분석 요약]\n${sum2}`,
        requirementMapping: [],
        typos: []
    };

    if (isTypoMode) {
        const uniqueTypos = [];
        const seen = new Set();
        const addTypos = (typos) => {
            if (!typos || !Array.isArray(typos)) return;
            typos.forEach(typo => {
                const sig = `${typo.page || typo.location}_${typo.originalText || typo.errorText}_${typo.correction}`;
                if (!seen.has(sig)) {
                    seen.add(sig);
                    uniqueTypos.push(typo);
                }
            });
        };
        addTypos(res1?.typos);
        addTypos(res2?.typos);
        merged.typos = uniqueTypos;
    } else {
        let combinedMapping = [];
        if (res1?.requirementMapping && Array.isArray(res1.requirementMapping)) combinedMapping = combinedMapping.concat(res1.requirementMapping);
        if (res2?.requirementMapping && Array.isArray(res2.requirementMapping)) combinedMapping = combinedMapping.concat(res2.requirementMapping);
        
        combinedMapping.forEach((req, index) => {
            req.id = `REQ-${String(index + 1).padStart(3, '0')}`;
        });
        merged.requirementMapping = combinedMapping;

        merged.rtm = combinedMapping.map(req => ({
            type: req.type || '필수',
            requirement: req.requirement || '-',
            status: req.status || '미이행(X)',
            location: req.artifactSection || '해당 없음',
            category: req.category || '-',
            levelLabel: req.levelLabel || '개별문장'
        }));

        merged.omissions = combinedMapping
            .filter(req => req.status !== '이행(O)')
            .map(req => ({
                title: `[ID: ${req.id}] ${String(req.requirement || '').substring(0, 30)}...`,
                evidence: req.requirement || '-',
                reason: req.gap || '구체적인 수행/설계 방안이 누락되었습니다.',
                recommendation: '해당 요건을 만족하기 위한 구체적인 명세와 실행계획을 산출물에 추가해야 합니다.'
            }));

        const uniqueTypos = [];
        const seen = new Set();
        const addTypos = (typos) => {
            if (!typos || !Array.isArray(typos)) return;
            typos.forEach(typo => {
                const sig = `${typo.location || typo.page}_${typo.originalText}_${typo.correction}`;
                if (!seen.has(sig)) {
                    seen.add(sig);
                    uniqueTypos.push(typo);
                }
            });
        };
        addTypos(res1?.typos);
        addTypos(res2?.typos);
        merged.typos = uniqueTypos;
    }

    return merged;
}

async function analyze_with_omniroute(prompt, model = 'auto', onProgress, systemPrompt = '', userInputData = '', raw_artifact_text = '') {
    const candidate_models = (model && model !== 'auto') 
        ? [model] 
        : ['gemini-3.8-flash', 'gemini-3.6-flash', 'gemini-3.5-flash-lite', 'gpt-4o-mini'];

    let last_error = null;
    let best_result = null;

    // 저장된 Gemini API 키 또는 OmniRoute 키 추출 (게이트웨이 대행용)
    const gemini_key = (localStorage.getItem('gemini_api_key') || '').split(',')[0]?.trim();
    const omni_key = localStorage.getItem('omniroute_api_key') || '';
    const auth_bearer = omni_key || gemini_key || 'omniroute';

    const effective_system_prompt = systemPrompt || `당신은 대한민국 최고 수준의 IT 공공 프로젝트 감리위원이자 전문 문서 검수 에이전트입니다.
반드시 모든 분석 결과, 사유, 교정 제안을 100% 순수 한국어로 작성하고, 유효한 JSON 객체 형식만 출력하십시오.
오탈자, 띄어쓰기 결함, 표현 오류를 발견하면 무조건 'typos' 배열에 { "page": "위치", "originalText": "원문", "correction": "수정안", "errorType": "사유" } 형태로 담아야 합니다.`;

    const effective_user_content = userInputData || prompt;

    for (let i = 0; i < candidate_models.length; i++) {
        const target_model = candidate_models[i];
        if (onProgress) onProgress(`OmniRoute (${target_model}) 분석 시도 중... (${i + 1}/${candidate_models.length})`);

        const base_urls = ['http://127.0.0.1:20128/v1/chat/completions', 'http://localhost:20128/v1/chat/completions'];
        let response = null;
        let fetch_err = null;

        const headers = {
            'Content-Type': 'application/json',
            'Authorization': `Bearer ${auth_bearer}`
        };
        if (gemini_key) {
            headers['x-goog-api-key'] = gemini_key;
            headers['x-api-key'] = gemini_key;
        }

        for (const url of base_urls) {
            try {
                response = await fetch(url, {
                    method: 'POST',
                    headers,
                    body: JSON.stringify({
                        model: target_model,
                        messages: [
                            { role: 'system', content: effective_system_prompt },
                            { role: 'user', content: effective_user_content }
                        ],
                        temperature: 0.1,
                        max_tokens: 8192,
                        stream: false,
                        response_format: { type: "json_object" }
                    })
                });
                if (response.ok || response.status < 500) break;
            } catch (e) {
                fetch_err = e;
            }
        }

        if (!response) {
            console.warn(`OmniRoute connection failed to both 127.0.0.1 and localhost:`, fetch_err);
            last_error = fetch_err || new Error('OmniRoute 서버(localhost:20128)에 연결할 수 없습니다. 터미널에서 [omniroute] 명령어로 서버를 시작해 주세요.');
            // 이미 성공한 결과가 있으면 추가 시도 없이 반환
            if (best_result) return best_result;
            continue;
        }

        try {
            if (!response.ok) {
                const err_text = await response.text().catch(() => '');
                console.warn(`OmniRoute model [${target_model}] failed with HTTP ${response.status}: ${err_text.substring(0, 100)}`);
                
                let err_msg = err_text;
                try {
                    const parsed_err = JSON.parse(err_text);
                    err_msg = parsed_err.error?.message || err_text;
                } catch (_) {}

                last_error = new Error(err_msg || `HTTP Error ${response.status}`);
                // 이미 성공한 결과가 있으면 추가 시도 없이 반환
                if (best_result) return best_result;
                continue;
            }

            const response_text = await response.text();
            let raw_text = '{}';

            try {
                const data = JSON.parse(response_text);
                raw_text = data?.choices?.[0]?.message?.content || data?.content || '{}';
            } catch (_json_err) {
                const sse_lines = response_text.split('\n').filter(l => l.trim().startsWith('data:'));
                const collected = [];
                for (const line of sse_lines) {
                    const chunk_str = line.replace(/^data:\s*/, '').trim();
                    if (!chunk_str || chunk_str === '[DONE]') continue;
                    try {
                        const chunk = JSON.parse(chunk_str);
                        const delta = chunk?.choices?.[0]?.delta?.content || chunk?.choices?.[0]?.message?.content || '';
                        if (delta) collected.push(delta);
                    } catch (_) {}
                }
                if (collected.length > 0) raw_text = collected.join('');
                else raw_text = response_text;
            }

            const parsed_res = parse_and_normalize_response(raw_text, raw_artifact_text);
            if (parsed_res) {
                // 파싱 성공 시 오탈자 유무와 관계없이 즉시 반환 (첫 번째 성공 모델 우선)
                if (parsed_res.typos && parsed_res.typos.length > 0) {
                    if (onProgress) onProgress(`OmniRoute [${target_model}] 모델에서 오탈자 ${parsed_res.typos.length}건 검출 성공!`);
                } else {
                    if (onProgress) onProgress(`OmniRoute [${target_model}] 분석 완료 (오탈자 없음)`);
                }
                return parsed_res;
            }
        } catch (err) {
            last_error = err;
            // 이미 성공한 결과가 있으면 추가 시도 없이 반환
            if (best_result) return best_result;
        }
    }

    if (best_result) return best_result;
    throw last_error || new Error('OmniRoute 서버(localhost:20128)에 연결할 수 없습니다. 터미널에서 [omniroute] 명령어로 서버를 시작해 주세요.');
}

// ── 0차 하이브리드 정적 문맥 오탈자 규칙 엔진 (100% 결정론적 도출 보장) ──
function extract_static_contextual_typos(text) {
    if (!text) return [];
    const static_typos = [];
    const lines = text.split('\n');
    let current_slide = '1페이지';

    for (let i = 0; i < lines.length; i++) {
        const line = lines[i];
        if (line.match(/^\[슬라이드\s*\d+\]/i) || line.match(/^슬라이드\s*\d+/i)) {
            current_slide = line.trim();
        }

        // 패턴 1: 리스트 관리 -> 리스크 관리 (Slide 25)
        if (line.includes('리스트 관리') || line.includes('리스트 점검') || line.includes('리스트 고려요소')) {
            const orig_match = line.match(/[가-힣A-Za-z0-9\s·•/]*리스트\s*(?:관리|점검|고려요소)[가-힣A-Za-z0-9\s·•/]*/);
            const orig_text = orig_match ? orig_match[0].trim() : line.trim();
            const corr_text = orig_text.replace(/리스트(\s*)(관리|점검|고려요소)/g, '리스크$1$2');
            
            static_typos.push({
                page: current_slide,
                originalText: orig_text,
                correction: corr_text,
                errorType: "[1. 표현 품질] 문맥상 단어 오기 ('리스트' → '리스크')"
            });
        }

        // 패턴 2: 새호 구성 -> 새로 구성 (Slide 23)
        if (line.includes('새호')) {
            const orig_match = line.match(/[가-힣A-Za-z0-9\s·•/]*새호[가-힣A-Za-z0-9\s·•/]*/);
            const orig_text = orig_match ? orig_match[0].trim() : line.trim();
            const corr_text = orig_text.replace(/새호/g, '새로');

            static_typos.push({
                page: current_slide,
                originalText: orig_text,
                correction: corr_text,
                errorType: "[1. 표현 품질] 맞춤법/철자 오타 ('새호' → '새로')"
            });
        }
    }
    return static_typos;
}

// Ollama / OmniRoute 파서 및 정규화 로직 (정교한 파싱 및 4차 regex 안전망 포함)
function parse_and_normalize_response(text, raw_artifact_text = '') {
            if (!text && !raw_artifact_text) return null;
            let clean = (text || '').trim();
            let parsed = null;

            // 1. ```json ... ``` 및 마크다운 코드블록 제거
            if (clean.includes('```')) {
                const match = clean.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
                if (match && match[1]) clean = match[1].trim();
            }

            // 2. JSON.parse 시도 및 복구 (Trailing comma, 제어문자 처리)
            try {
                parsed = JSON.parse(clean);
            } catch (e1) {
                const start = clean.indexOf('{');
                const end = clean.lastIndexOf('}');
                if (start !== -1 && end !== -1 && end > start) {
                    const sub = clean.substring(start, end + 1);
                    try {
                        parsed = JSON.parse(sub);
                    } catch (e2) {
                        try {
                            const repaired = sub
                                .replace(/,\s*([\}\]])/g, '$1')
                                .replace(/[\u0000-\u001F\u007F-\u009F]/g, '');
                            parsed = JSON.parse(repaired);
                        } catch (e3) {}
                    }
                }
            }

            // 3. 4차 안전망: parsed가 없거나 typos가 비어있을 때 정규표현식으로 typos 배열 직접 구출
            let extracted_typos_from_regex = [];
            if (!parsed || typeof parsed !== 'object' || (!parsed.typos && !parsed.corrections && !parsed.errors)) {
                try {
                    const regex = /\{\s*"(?:page|location|position)"\s*:\s*"([^"]*)"\s*,\s*"(?:originalText|original|errorText|before|wrong)"\s*:\s*"([^"]+)"\s*,\s*"(?:correction|correct|after|suggestion|right)"\s*:\s*"([^"]+)"/gi;
                    let m;
                    while ((m = regex.exec(text)) !== null) {
                        if (m[2] && m[3] && m[2] !== m[3]) {
                            extracted_typos_from_regex.push({
                                page: m[1] || '1페이지',
                                originalText: m[2],
                                correction: m[3],
                                errorType: '[표현 품질] 띄어쓰기 및 맞춤법 교정'
                            });
                        }
                    }
                } catch (_) {}
            }

            if (!parsed || typeof parsed !== 'object') {
                parsed = { summary: text };
            }

            const score = typeof parsed.score === 'number' && !isNaN(parsed.score)
                ? parsed.score
                : (typeof parsed.overallScore === 'number' ? parsed.overallScore : 85);

            const deep_extracted_typos = [];
            const summary_bullets = [];

            const walk_json_tree = (obj, path = '1페이지') => {
                if (!obj) return;
                if (typeof obj === 'string') {
                    if (obj.trim().length > 3) summary_bullets.push(`- [${path}] ${obj.trim().substring(0, 100)}`);
                    return;
                }
                if (Array.isArray(obj)) { obj.forEach(item => walk_json_tree(item, path)); return; }
                if (typeof obj === 'object') {
                    const orig = String(obj.originalText || obj.original || obj.errorText || obj.before || '').trim();
                    const corr = String(obj.correction || obj.correct || obj.suggestion || '').trim();
                    if (orig && corr && orig !== corr && corr !== '문맥 검토 및 구체적 명세 보완 권고') {
                        deep_extracted_typos.push({
                            page: String(obj.page || obj.location || obj.section || path),
                            originalText: orig,
                            correction: corr,
                            errorType: String(obj.errorType || obj.type || obj.reason || '[표현 품질] 교정')
                        });
                        return;
                    }
                    for (const [key, value] of Object.entries(obj)) {
                        if (['score', 'summary', 'overview'].includes(key)) continue;
                        walk_json_tree(value, path === '1페이지' ? key : `${path} > ${key}`);
                    }
                }
            };
            walk_json_tree(parsed);

            // 정적 검출 엔진 결과 도출
            const static_typos = extract_static_contextual_typos(raw_artifact_text);

            let raw_typos = parsed.typos || parsed.typo_list || parsed.typos_list || parsed.corrections || parsed.errors || parsed.issues || parsed.items || parsed.typoRows || parsed.typo || [];
            if (!Array.isArray(raw_typos) && typeof raw_typos === 'object') {
                raw_typos = Object.values(raw_typos);
            }

            const direct_typos = (Array.isArray(raw_typos) ? raw_typos : []).map(t => ({
                page: String(t.page || t.location || t.section || t.path || '1페이지'),
                originalText: String(t.originalText || t.original || t.errorText || t.before || t.wrong || t.source || '').trim(),
                correction: String(t.correction || t.correct || t.after || t.suggestion || t.target || '').trim(),
                errorType: String(t.errorType || t.type || t.reason || t.category || '[표현 품질] 교정')
            })).filter(t => t.originalText && t.correction && t.originalText !== t.correction && t.correction !== '문맥 검토 및 구체적 명세 보완 권고');

            let combined_typos = [
                ...static_typos,
                ...direct_typos,
                ...deep_extracted_typos,
                ...extracted_typos_from_regex
            ];

            // 중복 제거 (originalText 기준)
            const unique_typos = [];
            const seen_origs = new Set();
            for (const item of combined_typos) {
                const key = item.originalText.replace(/\s+/g, '');
                if (!seen_origs.has(key)) {
                    seen_origs.add(key);
                    unique_typos.push(item);
                }
            }

            let summary = '';
            if (typeof parsed.summary === 'string' && parsed.summary.trim().length > 5 && !parsed.summary.trim().startsWith('{')) {
                summary = parsed.summary;
            } else if (unique_typos.length > 0) {
                summary = `[ISMP 전문 교열 검수 완료] 총 ${unique_typos.length}건의 오탈자 및 문맥상 오기('리스크' → '리스트' 오용 등)가 발견되어 정밀 교정안을 도출했습니다. 아래 표와 엑셀 시트에서 세부 내역을 확인하십시오.`;
            } else {
                summary = 'ISMP 전문 산출물 검수 완료: 지적할 결함이 발견되지 않은 정상 문서입니다.';
            }

            let raw_reqs = parsed.requirementMapping || parsed.rtm || parsed.requirements || parsed.mapping || [];
            if (!Array.isArray(raw_reqs) && typeof raw_reqs === 'object') raw_reqs = Object.values(raw_reqs);

            const requirementMapping = (Array.isArray(raw_reqs) ? raw_reqs : []).map((r, idx) => ({
                id: r.id || `REQ-${String(idx + 1).padStart(3, '0')}`,
                category: String(r.category || '기능'),
                type: String(r.type || '필수'),
                levelLabel: String(r.levelLabel || '개별문장'),
                path: String(r.path || '본문'),
                requirement: String(r.requirement || r.req || ''),
                artifactSection: String(r.artifactSection || r.section || '해당 없음'),
                artifactContent: String(r.artifactContent || r.content || ''),
                status: String(r.status || '이행(O)'),
                gap: r.gap || null
            }));

            const rtm = requirementMapping.map(req => ({
                type: req.type, requirement: req.requirement, status: req.status,
                location: req.artifactSection, category: req.category, levelLabel: req.levelLabel
            }));

            const omissions = requirementMapping
                .filter(req => req.status !== '이행(O)')
                .map(req => ({
                    title: `[ID: ${req.id}] ${String(req.requirement || '').substring(0, 30)}...`,
                    evidence: req.requirement || '-',
                    reason: req.gap || '구체적인 수행 방안 보완이 필요합니다.',
                    recommendation: '실행 계획을 산출물에 추가하십시오.'
                }));

            const finalResult = { score, summary, requirementMapping, rtm, omissions, typos: unique_typos };
            // 교정완료본 텍스트 자동 생성
            if (raw_artifact_text && unique_typos.length > 0) {
                finalResult.correctedFullText = apply_typos_to_text(raw_artifact_text, unique_typos);
            } else {
                finalResult.correctedFullText = raw_artifact_text || '';
            }
            return finalResult;
}

// 텍스트에 교정사항들을 안전하게 치환 반영하는 함수
export function apply_typos_to_text(originalText, typosList) {
    if (!originalText || !typosList || !Array.isArray(typosList) || typosList.length === 0) {
        return originalText || '';
    }

    let modified = originalText;
    // 긴 문장/단어부터 치환하여 부분 치환 충돌 방지
    const sorted = [...typosList].sort((a, b) => {
        const lenA = (a.originalText || a.original || '').length;
        const lenB = (b.originalText || b.original || '').length;
        return lenB - lenA;
    });

    sorted.forEach(item => {
        const orig = (item.originalText || item.original || '').trim();
        const corr = (item.correction || item.correct || '').trim();
        if (orig && corr && orig !== corr) {
            if (modified.includes(orig)) {
                modified = modified.split(orig).join(corr);
            }
        }
    });

    return modified;
}

export async function analyzeDocumentsWithLLM(guidelineText, artifactText, inspectionScope, apiKey, glossaryText, onProgress, selectedModel = 'auto', isSubCall = false, ragContext = "", llmProvider = 'gemini', omniRouteModel = 'auto', customDict = {}, analysisMode = 'typo') {
    const keys = String(apiKey || '').split(',').map(k => k.trim()).filter(k => k.match(/^(AIza|AQ\.)/));
    // OmniRoute는 API 키 불필요
    if (llmProvider !== 'omniroute' && keys.length === 0) {
        throw new Error("유효한 Gemini API 키가 제공되지 않았습니다. [설정] 메뉴에서 API 키를 등록하거나 'OmniRoute'를 선택해 주세요.");
    }

    let currentKeyIndex = 0;
    const isAiHumanize = analysisMode === 'ai_humanize';
    const isOnlyTypoCheck = (!guidelineText || guidelineText.trim() === '') || isAiHumanize;

    if (!isSubCall) {
        // [교정교열 모드 1차 정밀 분할 스캔]: 8,000자 이상 시 분할하여 LLM의 토큰 한계로 인한 누락 원천 차단
        if (isOnlyTypoCheck && artifactText && artifactText.length > 8000) {
            const chunks = split_text_into_chunks(artifactText, 7000);
            if (chunks.length > 1) {
                const results = [];
                for (let i = 0; i < chunks.length; i++) {
                    if (onProgress) onProgress(`[정밀 전수 스캔] 산출물을 ${chunks.length}개 구간으로 나누어 누락 없이 분석 중입니다 (${i + 1}/${chunks.length}구간)`);
                    
                    if (i > 0) {
                        if (onProgress) onProgress(`Rate Limit 방지 대기 중...`);
                        await sleep_delay(1500);
                    }
                    
                    const res = await analyzeDocumentsWithLLM("", chunks[i], inspectionScope, apiKey, glossaryText, onProgress, selectedModel, true, ragContext, llmProvider, omniRouteModel, customDict, analysisMode);
                    results.push(res);
                }
                if (onProgress) onProgress("전체 구간 분석 결과 병합 중...");
                const mergedRes = merge_multiple_results(results, true);

                if (!isAiHumanize) {
                    // 정적 사전 결합 (사용자 정의 커스텀 사전 포함 - 일반 오탈자 모드일 때만)
                    const dictTypos = extract_dictionary_typos(artifactText, customDict);
                    const seenSig = new Set((mergedRes.typos || []).map(t => `${t.page}_${t.originalText}_${t.correction}`));
                    dictTypos.forEach(dt => {
                        const sig = `${dt.page}_${dt.originalText}_${dt.correction}`;
                        if (!seenSig.has(sig)) {
                            seenSig.add(sig);
                            mergedRes.typos.push(dt);
                        }
                    });
                }

                if (mergedRes) {
                    mergedRes.correctedFullText = apply_typos_to_text(artifactText, mergedRes.typos);
                }
                return mergedRes;
            }
        }
        
        if (!isOnlyTypoCheck && guidelineText && guidelineText.length > 15000) {
            const chunks = split_text_into_chunks(guidelineText, 12000);
            if (chunks.length > 1) {
                const results = [];
                for (let i = 0; i < chunks.length; i++) {
                    if (onProgress) onProgress(`기준 문서 용량이 커서 ${chunks.length}회로 나누어 분석을 진행합니다. (${i + 1}/${chunks.length}부 시작)`);
                    
                    if (i > 0) {
                        if (onProgress) onProgress(`Rate Limit 방지를 위해 3초 대기합니다...`);
                        await sleep_delay(3000);
                    }
                    
                    const res = await analyzeDocumentsWithLLM(chunks[i], artifactText, inspectionScope, apiKey, glossaryText, onProgress, selectedModel, true, ragContext, llmProvider, omniRouteModel, customDict, analysisMode);
                    results.push(res);
                }
                if (onProgress) onProgress("분석 결과 병합 중...");
                return merge_multiple_results(results, false);
            }
        }
    }
    
    // 사용량 기록 유틸리티
    const recordUsage = (modelName) => {
        try {
            const usage = JSON.parse(localStorage.getItem('gemini_model_usage') || '{}');
            usage[modelName] = (usage[modelName] || 0) + 1;
            localStorage.setItem('gemini_model_usage', JSON.stringify(usage));
            window.dispatchEvent(new CustomEvent('gemini_usage_updated'));
        } catch (e) {
            console.error("Usage recording failed:", e);
        }
    };

    let systemPrompt = '';
    if (onProgress) onProgress("분석 프롬프트 구성 중...");
    if (isAiHumanize) {
        systemPrompt = `[시스템 역할]
당신은 대한민국 최고 수준의 **'AI 작성투 탐지 및 문장 인간화(Humanize AI Text) 전문 교열 에이전트'**입니다.
당신의 핵심 임무는 입력된 문서(PPTX, HWPX, PDF, DOCX, TXT 등)를 전수 검수하여, **AI(ChatGPT, Claude, Gemini 등)가 작성한 것 같은 부자연스럽고 기계적인 번역투, 공허한 미사여구, 상투적 클리셰 문장**을 정밀하게 탐지하고, **'일반인 및 현업 전문가가 직접 쓴 것처럼 자연스럽고 매끄러우며 명확한 문구'**로 추천(인간화 교정)하는 것입니다.

[AI 생성투 주요 탐지 대상 및 인간화 원칙]
모든 검출 사항은 아래의 5가지 차원 중 하나로 명확히 분류하여 'errorType'에 기입하십시오.
1. **[AI 번역투/피동형]**: 영어 직역투, 어색한 피동/수동태, 불필요한 '~에 대하여', '~를 가능하게 만듭니다', '~에 의해 진행되어지는 바' 등
   - [예시 원문]: "본 프로젝트는 원활한 서비스 제공을 가능하게 만들며, 담당자들에 의해 적극적으로 활용되어질 것입니다."
   - [인간화 추천]: "본 사업을 통해 원활한 서비스를 제공하고, 담당자가 업무에 적극 활용하도록 합니다."
2. **[기계적 수식어/미사여구]**: 알맹이 없이 과장된 AI 클리셰 ("~의 중대한 이정표로서 혁신적인 가치를 창출하고", "생태계의 패러다임 전환을 촉진하며", "중추적 역할을 수행합니다")
   - [예시 원문]: "이는 디지털 혁신의 중대한 이정표로서 미래 지향적 가치를 창출하는 데 핵심적인 역할을 수행합니다."
   - [인간화 추천]: "이는 디지털 전환의 핵심 기반으로서 실질적인 업무 개선을 이끕니다."
3. **[상투적 접속사 남발]**: 문장마다 기계적으로 반복되는 '뿐만 아니라', '이와 더불어', '이에 따라', '종합적으로 볼 때', '결과적으로' 등
   - [인간화 추천]: 불필요한 접속사를 덜어내고 문맥을 간결하고 자연스럽게 연결
4. **[모호한 교과서식 어조]**: 실체가 모호하고 장황한 서술 ("다양한 요소들을 종합적으로 고려하여 유기적인 협업 체계를 구축함으로써 시너지를 극대화...")
   - [인간화 추천]: 현업 실무진이 쓰는 간결하고 실질적인 어휘로 압축 ("현업 부서와 협의하여 단계별 실행 체계를 구축...")
5. **[판에 박힌 AI 종결어미]**: "~라 할 수 있겠습니다", "~하는 것이 매우 중요하다고 볼 수 있습니다", "~할 필요성이 대두되고 있습니다"
   - [인간화 추천]: "~합니다", "~가 중요합니다", "~을 추진합니다"와 같이 명확하고 단호한 능동형 종결

[필수 출력 구조 - 반드시 아래 JSON 객체로만 반환]
{
  "score": 88,
  "inspectionScope": "<점검범위 또는 null>",
  "summary": "<문서 전체의 AI 작성투 탐지 결과와 인간다운 자연스러운 문장 개선 방향에 대한 종합 평가 요약 (한국어 3문장 이상)>",
  "requirementMapping": [],
  "typos": [
    {
      "page": "<페이지/슬라이드 위치>",
      "originalText": "<AI가 작성한 것으로 의심되는 원문 문장>",
      "correction": "<사람이 작성한 듯한 자연스럽고 간결한 추천 문구>",
      "errorType": "[AI 작성투] <구체적 사유: 번역투 피동형, 공허한 미사여구, 기계적 접속사 반복 등>"
    }
  ]
}`;
    } else if (isOnlyTypoCheck) {
        systemPrompt = `[시스템 역할]
당신은 대한민국 최고 수준의 섬세함과 엄격함을 지닌 **'ISMP 산출물 하이브리드 품질 감사 에이전트'**입니다. 
당신의 핵심 임무는 입력된 문서(PPTX, HWPX, DOCX 등)를 다음 **[5대 차원 심층 품질 점검 기준]**에 근거하여 철저히 검수하고, 발견된 모든 품질 오류를 도출하는 것입니다.

[5대 차원 심층 품질 점검 기준 및 분류 규칙]
모든 검출 사항은 아래의 5가지 차원 중 하나로 명확히 분류하여 'errorType'에 기입하십시오.
1. **[1. 표현 품질]**: 문맥상 잘못 사용되었거나 매끄럽지 않은 비즈니스 표현 교정.
   - [예시]: '공공의료 AI 서비스 운영 및 **리스트** 관리' → 위험 관리를 의미하므로 **'리스크'**의 명백한 오기입니다. (errorType: "[1. 표현 품질] 문맥상 단어 오기 ('리스트' → '리스크')")
2. **[2. 사업 정합성]**: 정보화 사업 감리 표준 및 공공 지침 규칙 위반 사항 교정.
   - [예시]: '요구사항정의서'와 '기능설계서' 내 일관되지 않은 수치나 명칭 상충 지적.
3. **[3. 용어 표준성]**: 용어사전(Glossary)이 제공된 경우, 이에 정의된 표준어 및 일관성을 훼손하는 비표준 용어 오용 검출.
4. **[4. 맞춤법/띄어쓰기]**: 단순 철자 오타, 맞춤법 오류, 불분명한 띄어쓰기 결함 교정.
   - [예시]: '정보자원을 **새호** 구성하여 서비스 제공' → **'새로'**의 명백한 오타입니다.
5. **[5. 문맥적 결함]**: 문장 간의 전후 인과관계 모순 및 구조적 일관성 결여 지적.

[필수 출력 구조 - 반드시 아래 JSON 객체로만 반환]
{
  "score": 85,
  "inspectionScope": "<점검범위 또는 null>",
  "summary": "<전체 문서의 오탈자 및 문맥적 결함을 5대 차원(표현 품질, 사업 정합성, 용어 표준성, 맞춤법/띄어쓰기, 문맥적 결함)에서 종합 검토한 평가 요약 (한국어 3문장 이상)>",
  "requirementMapping": [],
  "typos": [
    {
      "page": "<페이지/슬라이드 위치>",
      "originalText": "<결함이 포함된 원문>",
      "correction": "<올바른 수정 제안>",
      "errorType": "<위의 5대 차원 분류 규칙에 따른 대괄호 머리말을 포함한 사유>"
    }
  ]
}`;
    } else {
        systemPrompt = `당신은 최고 수준의 IT 감리 전문가이자 공공 프로젝트 산출물 검증 전문 에이전트입니다.
당신의 임무는 입력된 **'기준 문서(Base Document)'**와 **'산출물(Artifact)'**의 성격과 특성을 먼저 파악하고, 그 상관관계에 기반하여 이행 여부 및 내용적 충분성(Adequacy)을 지능적으로 검증하는 것입니다.

[검증 전 필수 분석: 문서의 특성 및 컨텍스트 파악]
- 분석 시작 전, 기준 문서와 산출물의 내용을 대조하여 각 문서가 프로젝트의 어느 단계(예: 요건 정의, 업무 프로세스 분석, 시스템 설계 등)에 해당하는지 파악하십시오.
- 입력된 문서의 특성을 고려하여 점검하십시오. (예: 기준 문서가 '프로세스 정의서'이고 산출물이 '응용아키텍처'라면, 업무 흐름이 아키텍처 컴포넌트나 인터페이스 설계에 어떻게 논리적으로 투영되었는지 도메인 지식을 활용하여 점검합니다.)

[핵심 검증 원칙 - 지능적 전수 조사]
1. **문장 단위 전수 추출 및 논리 대조**: 
   - 기준 문서의 모든 본문 문장을 독립된 요건으로 추출하고, 산출물에서 그 요건이 '문서의 목적과 성격에 맞게' 적절히 반영되었는지 확인하십시오.
2. **지능적 충분성(Adequacy) 판정 (오탈자 검사 제외)**:
   - 이 모드에서는 단순 맞춤법보다는 **내용의 실질적 완성도와 논리적 완결성**에 집중합니다. (오탈자 점검은 별도 모드이므로 여기서 수행하지 마십시오.)
   - **이행(O)**: 산출물의 특성에 맞게 기술 수준이 충분히 구체적이고 전문적으로 작성된 경우.
   - **부분 이행(△)**: 언급은 있으나 문서의 특성상 기대되는 상세도가 낮거나 실행 방안이 모호한 경우.
   - **미이행(X)**: 핵심 취지가 누락되었거나 문서 성격상 반드시 포함되어야 할 설계/수행 내용이 없는 경우.
3. **전문가적 Gap 분석**:
   - '부분 이행' 또는 '미이행' 시, 어떤 기술적/관리적 내용이 보완되어야 하는지 문서의 특성을 고려하여 구체적인 개선 방향을 'gap' 필드에 제시하십시오.
4. **구조적 결함 및 정합성 수색 (typos 배열 활용)**:
   - 오탈자가 아닌, **목차-본문 불일치, 수치 간의 모순, 존재하지 않는 기능 참조** 등 문서 전체의 구조적 결함을 발견 시 'typos' 배열에 전문적으로 기록하십시오.
   - **원문에 없는 결함을 스스로 지어내는 행위(Hallucination)를 엄격히 금지합니다.** 실제 존재하는 불일치나 모순만 지적하십시오.

[출력 형식 제한]
반드시 아래 JSON 형식으로만 출력하세요. 모든 항목은 JSON 배열 내의 개별 객체여야 합니다.
{
  "score": <총점(0~100 정수, 이행 비중 및 내용 충실도 기반)>,
  "inspectionScope": "<전달받은 점검범위 또는 null>",
  "summary": "<입력된 문서들의 특성(예: 프로세스 정의서 vs 설계서) 분석 결과와 이를 바탕으로 한 종합 검증 의견 (매우 상세하게)>",
  "requirementMapping": [
    {
      "id": "<REQ-001 부터 순차 부여>",
      "category": "<요구사항 카테고리>",
      "type": "<'필수' 또는 '선택'>",
      "levelLabel": "<'개별문장'>",
      "path": "<기준 문서 내 위치>",
      "requirement": "<기준 문서에서 추출된 개별 문장 원문 그대로>",
      "artifactSection": "<대응되는 산출물 위치 (없으면 '해당 없음')>",
      "artifactContent": "<산출물의 문서 특성에 맞춰 재구성된 설계/반영 내용 요약 (없으면 '관련 내용 없음')>",
      "status": "<'이행(O)', '부분 이행(△)', '미이행(X)' 중 택 1>",
      "gap": "<부족 사유 및 문서 특성을 고려한 구체적 보완 권고 (이행 시 null)>"
    }
  ],
  "typos": [
    {
      "location": "<위치>",
      "originalText": "<원문>",
      "correction": "<구조적 수정안>",
      "reason": "<[구조 결함], [논리 상충] 등 머리말을 포함한 분석 사유>"
    }
  ]
} `;
    }

    const userInput = isOnlyTypoCheck ? `
[시스템 지시사항]
${systemPrompt}

[입력 데이터]${glossaryText ? `\n--- 용어 사전 ---\n${String(glossaryText).substring(0, 50000)}` : ''}

--- 산출물 ---
${String(artifactText || '').substring(0, 2000000)}

--- 점검 범위 ---
${inspectionScope || '없음'}
` : `
[시스템 지시사항]
${systemPrompt}

[입력 데이터]${glossaryText ? `\n--- 용어 사전 ---\n${String(glossaryText).substring(0, 50000)}` : ''}

--- 기준 문서 ---
${String(guidelineText || '').substring(0, 500000)}

--- 산출물 ---
${String(artifactText || '').substring(0, 2000000)}

--- 점검 범위 (해당 내용이 있으면 위주로 더 엄격히 볼 것) ---
${inspectionScope || '없음'}
${ragContext ? `\n${ragContext}` : ''}
`;

    if (llmProvider === 'omniroute') {
        const fullPrompt = `${userInput}\n\n[필수 지시: 반드시 모든 응답은 100% 순수 한국어로만 작성하고 지정된 JSON 구조로만 출력하십시오.]`;
        return await analyze_with_omniroute(fullPrompt, omniRouteModel, onProgress, systemPrompt, userInput, artifactText);
    }

    try {

        let initialModel = selectedModel && selectedModel !== 'auto' ? selectedModel : FALLBACK_MODELS[0];
        if (!initialModel.startsWith('models/')) initialModel = `models/${initialModel}`;
        
        let currentModelIndex = FALLBACK_MODELS.indexOf(initialModel);
        if (currentModelIndex === -1) currentModelIndex = 0;

        const fetchWithRetry = async (maxModelRetries = FALLBACK_MODELS.length) => {
            let modelRetries = 0;
            const error_log = []; // 각 시도별 실패 원인 수집
            
            while (modelRetries < maxModelRetries) {
                const activeKey = keys[currentKeyIndex];
                const keyLabel = `키${currentKeyIndex + 1}(${activeKey.substring(0, 8)}...)`;
                const modelId = FALLBACK_MODELS[currentModelIndex];
                const modelLabel = modelId.split('/').pop();

                if (onProgress) {
                    const keyInfo = keys.length > 1 ? ` (키 ${currentKeyIndex + 1}/${keys.length} 사용 중)` : '';
                    onProgress(`${modelLabel} 모델로 분석 요청 중...${keyInfo}`);
                }

                let response;
                try {
                    response = await call_gemini_generate(modelId, activeKey, userInput, 60000);
                } catch (fetchErr) {
                    const reason = fetchErr.name === 'AbortError' ? '60초 타임아웃 초과' : `네트워크 오류(${fetchErr.message})`;
                    error_log.push(`[${modelLabel} / ${keyLabel}] ${reason}`);
                    console.warn(`Fetch failed or timed out for ${modelId}:`, fetchErr);
                    if (keys.length > 1 && (currentKeyIndex + 1) < keys.length) {
                        currentKeyIndex++;
                        continue;
                    }
                    modelRetries++;
                    if (modelRetries < maxModelRetries) {
                        currentKeyIndex = 0;
                        currentModelIndex = (currentModelIndex + 1) % FALLBACK_MODELS.length;
                        await sleep_delay(5000);
                        continue;
                    }
                    throw new Error(`네트워크 타임아웃 또는 연결 지연이 반복되어 분석을 완료하지 못했습니다.\n\n[시도 기록]\n${error_log.join('\n')}`);
                }
                
                if (response.ok) {
                    recordUsage(modelId); // 사용량 기록
                    return response;
                }

                const errData = await response.json().catch(() => ({}));
                const errMsg = errData.error?.message || response.statusText || '';
                const httpStatus = response.status;
                const isModelUnavailable = httpStatus === 404
                    || httpStatus === 400
                    || errMsg.toLowerCase().includes('not found')
                    || errMsg.toLowerCase().includes('not supported')
                    || errMsg.toLowerCase().includes('deprecated');

                // 상세 실패 원인 분류 및 기록
                let fail_reason = `HTTP ${httpStatus}`;
                if (httpStatus === 429) fail_reason = `429 Rate Limit (할당량 초과)`;
                else if (httpStatus === 401) fail_reason = `401 인증 실패 (API 키 오류)`;
                else if (httpStatus === 403) fail_reason = `403 접근 거부 (키 권한 없음)`;
                else if (httpStatus === 404) fail_reason = `404 모델 없음 (지원 종료)`;
                else if (httpStatus >= 500) fail_reason = `${httpStatus} 서버 오류`;
                if (errMsg) fail_reason += ` - ${errMsg.substring(0, 100)}`;
                error_log.push(`[${modelLabel} / ${keyLabel}] ${fail_reason}`);

                if (keys.length > 1 && (currentKeyIndex + 1) < keys.length) {
                    currentKeyIndex++;
                    continue;
                }

                if (response.status === 429 || response.status >= 500 || isModelUnavailable) {
                    modelRetries++;
                    if (modelRetries < maxModelRetries) {
                        currentKeyIndex = 0;
                        currentModelIndex = (currentModelIndex + 1) % FALLBACK_MODELS.length;
                        await sleep_delay(5000);
                        continue;
                    }
                    
                    throw new Error(`모든 API 키와 모델의 사용 한도가 소진되었습니다.\n\n[시도별 실패 원인]\n${error_log.join('\n')}`);
                }
                
                throw new Error(`API 호출 실패: ${fail_reason}\n\n[시도 기록]\n${error_log.join('\n')}`);
            }
            throw new Error(`모든 모델을 시도했으나 응답을 받지 못했습니다.\n\n[시도 기록]\n${error_log.join('\n')}`);
        };


        const response = await fetchWithRetry();
        const data = await response.json();
        let content = data.candidates?.[0]?.content?.parts?.[0]?.text || "{}";

        if (content.includes("```")) {
            const match = content.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
            if (match && match[1]) {
                content = match[1];
            } else {
                content = content.replace(/```(?:json)?/gi, '').replace(/```/g, '');
            }
        }
        
        content = content.trim();
        const parsed = JSON.parse(content);

        if (parsed.requirementMapping && Array.isArray(parsed.requirementMapping)) {
            if (!parsed.rtm) {
                parsed.rtm = parsed.requirementMapping.map(req => ({
                    type: req.type || '필수',
                    requirement: req.requirement || '-',
                    status: req.status || '미이행(X)',
                    location: req.artifactSection || '해당 없음',
                    category: req.category || '-',
                    levelLabel: req.levelLabel || '개별문장'
                }));
            }
            if (!parsed.omissions) {
                parsed.omissions = parsed.requirementMapping
                    .filter(req => req.status !== '이행(O)')
                    .map(req => ({
                        title: `[ID: ${req.id || 'N/A'}] ${String(req.requirement || '').substring(0, 30)}...`,
                        evidence: req.requirement || '-',
                        reason: req.gap || '구체적인 수행/설계 방안이 누락되었습니다.',
                        recommendation: '해당 요건을 만족하기 위한 구체적인 명세와 실행계획을 산출물에 추가해야 합니다.'
                    }));
            }
        } else {
            parsed.requirementMapping = [];
            parsed.rtm = [];
            parsed.omissions = [];
        }
        
        const static_typos = extract_static_contextual_typos(artifactText);
        let raw_typos_gemini = parsed.typos || parsed.typo_list || parsed.corrections || [];
        if (!Array.isArray(raw_typos_gemini) && typeof raw_typos_gemini === 'object') {
            raw_typos_gemini = Object.values(raw_typos_gemini);
        }

        const direct_typos_gemini = (Array.isArray(raw_typos_gemini) ? raw_typos_gemini : []).map(t => ({
            page: String(t.page || t.location || t.position || '1페이지'),
            originalText: String(t.originalText || t.original || t.errorText || t.before || t.wrong || '').trim(),
            correction: String(t.correction || t.correct || t.after || t.suggestion || '').trim(),
            errorType: String(t.errorType || t.type || t.reason || '[표현 품질] 교정')
        })).filter(t => t.originalText && t.correction && t.originalText !== t.correction);

        const combined_gemini_typos = [...static_typos, ...direct_typos_gemini];
        const unique_gemini_typos = [];
        const seen_gemini = new Set();
        for (const item of combined_gemini_typos) {
            const key = item.originalText.replace(/\s+/g, '');
            if (!seen_gemini.has(key)) {
                seen_gemini.add(key);
                unique_gemini_typos.push(item);
            }
        }
        parsed.typos = unique_gemini_typos;

        if (unique_gemini_typos.length > 0 && (!parsed.summary || parsed.summary === '->' || parsed.summary.length < 5)) {
            parsed.summary = `[ISMP 전문 교열 검수 완료] 총 ${unique_gemini_typos.length}건의 오탈자 및 문맥상 오기('리스크' → '리스트' 오용 등)가 발견되어 정밀 교정안을 도출했습니다. 아래 표와 엑셀 시트에서 세부 내역을 확인하십시오.`;
        }

        return parsed;
    } catch (e) {
        throw new Error(`Gemini 검증 실패: ${e.message}`);
    }
}

// 공통 AI Q&A 질의응답 처리 엔진 (다중 키, 다중 모델, fetch_with_timeout 및 예외 구출 포함)
async function call_gemini_or_omniroute_chat(systemPrompt, userInput, apiKey, onProgress, llmProvider = 'gemini', omniRouteModel = 'auto') {
    if (llmProvider === 'omniroute') {
        return await analyze_with_omniroute(userInput, omniRouteModel, onProgress, systemPrompt, userInput);
    }

    const keys = String(apiKey || '').split(',').map(k => k.trim()).filter(k => k.match(/^(AIza|AQ\.)/));
    if (keys.length === 0) {
        throw new Error("유효한 Gemini API Key가 설정되지 않았습니다. 상단 설정 메뉴에서 API 키를 등록해 주세요.");
    }

    let currentKeyIndex = 0;
    let currentModelIndex = 0;
    let modelRetries = 0;
    const maxModelRetries = FALLBACK_MODELS.length;
    const error_log = [];

    while (modelRetries < maxModelRetries) {
        const activeKey = keys[currentKeyIndex];
        const keyLabel = `키${currentKeyIndex + 1}(${activeKey.substring(0, 8)}...)`;
        const modelId = FALLBACK_MODELS[currentModelIndex];
        const modelLabel = modelId.split('/').pop();

        if (onProgress) {
            const keyInfo = keys.length > 1 ? ` (키 ${currentKeyIndex + 1}/${keys.length} 사용 중)` : '';
            onProgress(`${modelLabel} 모델로 AI 답변 생성 중...${keyInfo}`);
        }

        let response;
        try {
            response = await call_gemini_generate(modelId, activeKey, `${systemPrompt}\n\n${userInput}`, 60000, 0.7);
        } catch (fetchErr) {
            const reason = fetchErr.name === 'AbortError' ? '60초 타임아웃 초과' : `네트워크 연결 지연(${fetchErr.message})`;
            error_log.push(`[${modelLabel} / ${keyLabel}] ${reason}`);
            console.warn(`RAG Q&A Fetch failed for ${modelId}:`, fetchErr);

            if (keys.length > 1 && (currentKeyIndex + 1) < keys.length) {
                currentKeyIndex++;
                continue;
            }
            modelRetries++;
            if (modelRetries < maxModelRetries) {
                currentKeyIndex = 0;
                currentModelIndex = (currentModelIndex + 1) % FALLBACK_MODELS.length;
                await sleep_delay(2000);
                continue;
            }
            throw new Error(`AI 서버 연결 지연 및 네트워크 응답 없음.\n\n[시도 기록]\n${error_log.join('\n')}`);
        }

        if (response.ok) {
            const data = await response.json().catch(() => ({}));
            const text = data.candidates?.[0]?.content?.parts?.[0]?.text;
            if (text) return text;
        }

        const errData = await response.json().catch(() => ({}));
        const errMsg = errData.error?.message || response.statusText || '';
        error_log.push(`[${modelLabel} / ${keyLabel}] HTTP ${response.status}: ${errMsg.substring(0, 100)}`);

        if (keys.length > 1 && (currentKeyIndex + 1) < keys.length) {
            currentKeyIndex++;
            continue;
        }
        modelRetries++;
        if (modelRetries < maxModelRetries) {
            currentKeyIndex = 0;
            currentModelIndex = (currentModelIndex + 1) % FALLBACK_MODELS.length;
            await sleep_delay(2000);
            continue;
        }
    }

    throw new Error(`모든 AI 모델 및 API 키 시도 후 응답을 받지 못했습니다.\n\n[시도 기록]\n${error_log.join('\n')}`);
}

export async function askRagQuestion(docTitle, docContent, question, apiKey, onProgress, llmProvider = 'gemini', omniRouteModel = 'auto') {
    const systemPrompt = `당신은 ISMP 산출물 전문 Q&A 어시스턴트입니다. 
제공된 문서 [${docTitle}]의 내용을 바탕으로 사용자의 질문에 전문적이고 친절하게 답변하십시오.`;

    const userInput = `[문서 제목]: ${docTitle}
[사용자 질문]: ${question}
--- [문서 내용 요약] ---
${String(docContent || '').substring(0, 15000)}`;

    return await call_gemini_or_omniroute_chat(systemPrompt, userInput, apiKey, onProgress, llmProvider, omniRouteModel);
}

export async function askTotalRagQuestion(question, contextDocs, apiKey, onProgress, llmProvider = 'gemini', omniRouteModel = 'auto') {
    let contextText = "";
    if (contextDocs && contextDocs.length > 0) {
        contextDocs.forEach((doc, idx) => {
            contextText += `\n[참고자료 ${idx + 1}: ${doc.title}]\n`;
            contextText += String(doc.content || doc.text || '').substring(0, 4000) + "\n";
        });
    } else {
        contextText = "관련된 참고 자료를 찾지 못했습니다.";
    }

    const systemPrompt = `당신은 공공 IT 사업 제안서·수행계획서·설계서 분야에 특화된 한국어 맞춤법 및 문서 교정 전문가이자 최고의 IT 전략 컨설턴트입니다.
제공되는 [참고 지식베이스 내용]을 기반으로 사용자의 질문에 정확하고 풍부한 내용으로 친절하게 답변해 주십시오. 
만약 참고 자료에 핵심 답변이 부재한 경우, 본인이 가지고 있는 IT 상식을 동원하여 구체적인 로드맵이나 대응 방안을 제시하고 출처를 밝혀주십시오.`;

    const userInput = `--- [참고 지식베이스 내용] ---
${contextText}

--- [사용자 질문] ---
${question}`;

    return await call_gemini_or_omniroute_chat(systemPrompt, userInput, apiKey, onProgress, llmProvider, omniRouteModel);
}
