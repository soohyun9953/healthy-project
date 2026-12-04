import React, { useState, useRef, useCallback, useEffect } from 'react';
import { analyzeMeeting, askMeetingQuestion, callGeminiWithFallback, stripJsonFence } from '../meetingAnalyzer';
import { processFile } from '../utils/fileExtractor';
import {
  Mic, Upload, Plus, Trash2, ChevronDown, ChevronUp,
  CheckCircle2, AlertCircle, BookOpen, Download, Copy, Loader2,
  Users, ClipboardList, ListChecks, Sparkles, Tag, Clock,
  FileSearch, CheckSquare, Square, TrendingUp, Lightbulb, Calendar,
  Target, ArrowRight, Zap, BarChart3, MapPin, MessageSquare, Send, RotateCcw, HelpCircle
} from 'lucide-react';

// ── 전문 용어 사전 로컬스토리지 키 ─────────────
const TERM_STORAGE_KEY = 'meeting_terminology';

function loadTerminology() {
  try { return JSON.parse(localStorage.getItem(TERM_STORAGE_KEY) || '[]'); }
  catch { return []; }
}
function saveTerminology(terms) {
  localStorage.setItem(TERM_STORAGE_KEY, JSON.stringify(terms));
}

// ── 화자 색상 팔레트 ─────────────────────────
const SPEAKER_COLORS = {
  A: { bg: 'rgba(99,102,241,0.15)',  border: 'rgba(99,102,241,0.5)',  label: '#818cf8' },
  B: { bg: 'rgba(16,185,129,0.15)',  border: 'rgba(16,185,129,0.5)',  label: '#34d399' },
  C: { bg: 'rgba(245,158,11,0.15)',  border: 'rgba(245,158,11,0.5)',  label: '#fbbf24' },
  D: { bg: 'rgba(239,68,68,0.15)',   border: 'rgba(239,68,68,0.5)',   label: '#f87171' },
  E: { bg: 'rgba(236,72,153,0.15)',  border: 'rgba(236,72,153,0.5)',  label: '#f472b6' },
};
const getSpeakerColor = (sp) =>
  SPEAKER_COLORS[sp] || { bg: 'rgba(255,255,255,0.05)', border: 'var(--glass-border)', label: 'var(--text-secondary)' };

// AI 답변 속 "[화자] "원문 인용"" 패턴을 찾아 일반 텍스트와 인용구를 분리한다.
function extractQuotesFromAnswer(text) {
  if (!text) return [];
  const quoteRegex = /\[([^[\]]{1,20})\]\s*"([^"]+)"/g;
  const quotes = [];
  let m;
  while ((m = quoteRegex.exec(text)) !== null) {
    quotes.push({ speaker: m[1].trim(), quote: m[2].trim() });
  }
  return quotes;
}

// 인라인 마크다운(**볼드**, `코드`)을 안전한 React 엘리먼트로 변환한다.
function renderInlineMarkdown(text, keyPrefix = 'in') {
  if (!text) return null;
  const parts = [];
  const regex = /(\*\*([^*]+)\*\*|`([^`]+)`)/g;
  let lastIndex = 0;
  let m;
  let idx = 0;

  while ((m = regex.exec(text)) !== null) {
    if (m.index > lastIndex) {
      parts.push(text.slice(lastIndex, m.index));
    }
    if (m[2] !== undefined) {
      parts.push(
        <strong key={`${keyPrefix}-b-${idx++}`} style={{ fontWeight: 700, color: '#ffffff' }}>
          {m[2]}
        </strong>
      );
    } else if (m[3] !== undefined) {
      parts.push(
        <code
          key={`${keyPrefix}-c-${idx++}`}
          style={{
            background: 'rgba(148, 163, 184, 0.18)',
            border: '1px solid rgba(148, 163, 184, 0.25)',
            borderRadius: '4px',
            padding: '1px 5px',
            fontSize: '12px',
            color: '#e2e8f0',
            fontFamily: 'monospace'
          }}
        >
          {m[3]}
        </code>
      );
    }
    lastIndex = regex.lastIndex;
  }

  if (lastIndex < text.length) {
    parts.push(text.slice(lastIndex));
  }
  return parts.length > 0 ? parts : text;
}

function splitMarkdownTableRow(line) {
  return line
    .trim()
    .replace(/^\|/, '')
    .replace(/\|$/, '')
    .split('|')
    .map(cell => cell.trim());
}

// AI 답변 텍스트를 마크다운(표·제목·리스트·구분선·볼드) + 화자별 인용 카드로 깔끔하게 렌더링한다.
function renderAnswerContent(text) {
  if (!text) return null;
  const lines = String(text).replace(/\r\n/g, '\n').split('\n');
  const nodes = [];
  const quoteLineRegex = /^(?:[-*•>]\s*)*\[([^[\]]{1,20})\]\s*"([^"]+)"\s*$/;
  const tableSepRegex = /^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)+\|?\s*$/;

  let i = 0;
  let key = 0;

  while (i < lines.length) {
    const rawLine = lines[i];
    const trimmed = rawLine.trim();

    if (!trimmed) {
      i++;
      continue;
    }

    // 1. 단독 '>' 라인(모델이 인용구 위에 빈 '>'를 넣는 경우) 무시
    if (trimmed === '>') {
      i++;
      continue;
    }

    // 2. 구분선 (---, ***)
    if (/^(-{3,}|\*{3,}|_{3,})$/.test(trimmed)) {
      nodes.push(
        <hr
          key={`hr-${key++}`}
          style={{ border: 'none', borderTop: '1px solid rgba(148, 163, 184, 0.2)', margin: '10px 0' }}
        />
      );
      i++;
      continue;
    }

    // 3. 마크다운 표 (헤더 줄 + 구분선 줄 + 데이터 줄)
    if (
      trimmed.includes('|') &&
      i + 1 < lines.length &&
      tableSepRegex.test(lines[i + 1])
    ) {
      const headers = splitMarkdownTableRow(trimmed);
      i += 2;
      const bodyRows = [];
      while (i < lines.length && lines[i].trim() && lines[i].includes('|')) {
        bodyRows.push(splitMarkdownTableRow(lines[i]));
        i++;
      }

      nodes.push(
        <div
          key={`tbl-${key++}`}
          style={{
            overflowX: 'auto',
            margin: '10px 0',
            borderRadius: '8px',
            border: '1px solid rgba(148, 163, 184, 0.25)',
            background: 'rgba(15, 23, 42, 0.55)'
          }}
        >
          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12.5px', lineHeight: 1.55 }}>
            <thead>
              <tr style={{ background: 'rgba(139, 92, 246, 0.16)', borderBottom: '1px solid rgba(148, 163, 184, 0.28)' }}>
                {headers.map((h, hIdx) => (
                  <th
                    key={hIdx}
                    style={{
                      padding: '8px 10px',
                      textAlign: 'left',
                      fontWeight: 700,
                      color: '#e2e8f0',
                      whiteSpace: 'nowrap'
                    }}
                  >
                    {renderInlineMarkdown(h, `th-${key}-${hIdx}`)}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {bodyRows.map((row, rIdx) => (
                <tr
                  key={rIdx}
                  style={{
                    borderBottom: rIdx < bodyRows.length - 1 ? '1px solid rgba(148, 163, 184, 0.14)' : 'none',
                    background: rIdx % 2 === 1 ? 'rgba(255, 255, 255, 0.02)' : 'transparent'
                  }}
                >
                  {headers.map((_, cIdx) => (
                    <td
                      key={cIdx}
                      style={{
                        padding: '7px 10px',
                        color: '#cbd5e1',
                        verticalAlign: 'top'
                      }}
                    >
                      {renderInlineMarkdown(row[cIdx] || '-', `td-${key}-${rIdx}-${cIdx}`)}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      );
      continue;
    }

    // 4. 화자별 원문 인용 카드 ([화자] "문장")
    const quoteMatch = trimmed.match(quoteLineRegex);
    if (quoteMatch) {
      const speaker = quoteMatch[1].trim();
      const quote = quoteMatch[2].trim();
      const color = getSpeakerColor(speaker);
      nodes.push(
        <div
          key={`q-${key++}`}
          style={{
            margin: '6px 0',
            padding: '8px 12px',
            borderLeft: `3px solid ${color.border}`,
            background: color.bg,
            borderRadius: '0 8px 8px 0',
            display: 'flex',
            gap: '8px',
            alignItems: 'flex-start'
          }}
        >
          <span style={{ fontWeight: 800, fontSize: '12px', color: color.label, flexShrink: 0 }}>{speaker}</span>
          <span style={{ fontStyle: 'italic', fontSize: '12.5px', color: '#e2e8f0' }}>&quot;{quote}&quot;</span>
        </div>
      );
      i++;
      continue;
    }

    // 5. 마크다운 제목 (### / ## / #)
    const headingMatch = trimmed.match(/^(#{1,4})\s+(.+)$/);
    if (headingMatch) {
      const level = headingMatch[1].length;
      const fontSize = level <= 2 ? '14.5px' : '13.5px';
      nodes.push(
        <div
          key={`h-${key++}`}
          style={{
            fontSize,
            fontWeight: 800,
            color: '#c4b5fd',
            marginTop: nodes.length > 0 ? '12px' : '2px',
            marginBottom: '4px',
            letterSpacing: '-0.01em'
          }}
        >
          {renderInlineMarkdown(headingMatch[2], `h-${key}`)}
        </div>
      );
      i++;
      continue;
    }

    // 6. 일반 인용구 (> ...)
    if (trimmed.startsWith('>')) {
      const quoteText = trimmed.replace(/^>\s*/, '');
      nodes.push(
        <div
          key={`bq-${key++}`}
          style={{
            margin: '5px 0',
            padding: '7px 12px',
            borderLeft: '3px solid rgba(167, 139, 250, 0.5)',
            background: 'rgba(139, 92, 246, 0.08)',
            borderRadius: '0 6px 6px 0',
            fontSize: '12.5px',
            color: '#cbd5e1'
          }}
        >
          {renderInlineMarkdown(quoteText, `bq-${key}`)}
        </div>
      );
      i++;
      continue;
    }

    // 7. 불릿 리스트 (- / * / •)
    const bulletMatch = trimmed.match(/^([-*•])\s+(.+)$/);
    if (bulletMatch) {
      nodes.push(
        <div
          key={`li-${key++}`}
          style={{
            display: 'flex',
            alignItems: 'flex-start',
            gap: '7px',
            margin: '3px 0',
            paddingLeft: '4px'
          }}
        >
          <span style={{ color: '#a78bfa', fontWeight: 700, flexShrink: 0 }}>•</span>
          <span style={{ flex: 1 }}>{renderInlineMarkdown(bulletMatch[2], `li-${key}`)}</span>
        </div>
      );
      i++;
      continue;
    }

    // 8. 번호 리스트 (1. ...)
    const numMatch = trimmed.match(/^(\d+\.)\s+(.+)$/);
    if (numMatch) {
      nodes.push(
        <div
          key={`ol-${key++}`}
          style={{
            display: 'flex',
            alignItems: 'flex-start',
            gap: '7px',
            margin: '4px 0',
            paddingLeft: '2px'
          }}
        >
          <span style={{ color: '#93c5fd', fontWeight: 700, flexShrink: 0 }}>{numMatch[1]}</span>
          <span style={{ flex: 1 }}>{renderInlineMarkdown(numMatch[2], `ol-${key}`)}</span>
        </div>
      );
      i++;
      continue;
    }

    // 9. 일반 문단 (문단 내 인라인 [화자] "..." 인용구 포함 시 분리 처리)
    const isWarningLine = trimmed.includes('⚠️');
    nodes.push(
      <p
        key={`p-${key++}`}
        style={{
          margin: '4px 0',
          padding: isWarningLine ? '6px 10px' : 0,
          borderRadius: isWarningLine ? '6px' : 0,
          background: isWarningLine ? 'rgba(245, 158, 11, 0.12)' : 'transparent',
          border: isWarningLine ? '1px solid rgba(245, 158, 11, 0.35)' : 'none',
          color: isWarningLine ? '#fde68a' : '#f1f5f9'
        }}
      >
        {renderInlineMarkdown(trimmed, `p-${key}`)}
      </p>
    );
    i++;
  }

  return <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>{nodes}</div>;
}

// AI 답변에 인용된 발언을, 실제 발언록(transcript)에서 찾아 원문 그대로 보여줄 수 있게 매칭한다.
function findRelatedTranscriptEntries(answerText, transcript) {
  const quotes = extractQuotesFromAnswer(answerText);
  if (quotes.length === 0 || !transcript || transcript.length === 0) return [];

  const related = [];
  const seenIdx = new Set();
  quotes.forEach(({ speaker, quote }) => {
    const normQuote = quote.replace(/\s+/g, '').toLowerCase();
    if (!normQuote) return;
    transcript.forEach((t, idx) => {
      if (seenIdx.has(idx) || t.speaker !== speaker) return;
      const normTextVal = (t.text || '').replace(/\s+/g, '').toLowerCase();
      if (!normTextVal) return;
      const matched = normTextVal.includes(normQuote) || normQuote.includes(normTextVal)
        || normTextVal.slice(0, 15) === normQuote.slice(0, 15);
      if (matched) {
        seenIdx.add(idx);
        related.push({ ...t, _idx: idx });
      }
    });
  });
  return related.sort((a, b) => a._idx - b._idx);
}

function buildPlainText(result) {
  if (!result) return '';
  const lines = [];
  lines.push(`\u25a0 회의명: ${result.meetingTitle || ''}`);
  lines.push(`\uFEFF\u25a0 회의 목적 및 배경: ${result.meetingContext || ''}`);
  lines.push(`\uFEFF\u25a0 회의 안건: ${result.agenda || ''}`);
  lines.push('');
  lines.push('\uFEFF\u25a0 종합 요약');
  lines.push(`  ${result.summary || ''}`);
  lines.push('');
  if ((result.topicSummaries || []).length > 0) {
    lines.push('\uFEFF\u25a0 주제별 상세 논의 내용');
    (result.topicSummaries || []).forEach((t, i) => {
      lines.push(`  [주제 ${i + 1}] ${t.topic}`);
      lines.push(`  ${t.content}`);
      if (t.result) lines.push(`  → 결론: ${t.result}`);
    });
    lines.push('');
  }
  if ((result.keyInsights || []).length > 0) {
    lines.push('\uFEFF\u25a0 핵심 인사이트');
    (result.keyInsights || []).forEach((ins, i) => {
      lines.push(`  ${i + 1}. [${ins.type}] ${ins.content}`);
    });
    lines.push('');
  }
  lines.push('\uFEFF\u25a0 결정된 사항');
  (result.decisions || []).forEach((d, i) => lines.push(`  ${i + 1}. ${d}`));
  lines.push('');
  lines.push('\uFEFF\u25a0 할 일(Action Items) 및 담당자');
  (result.actionItems || []).forEach((a, i) => {
    const priority = a.priority ? ` [우선순위: ${a.priority}]` : '';
    lines.push(`  ${i + 1}. ${a.task} / 담당: ${a.owner || '-'}${a.deadline ? ` / 기한: ${a.deadline}` : ''}${priority}`);
  });
  lines.push('');
  const fp = result.futurePlans;
  if (fp && ((fp.shortTerm || []).length > 0 || (fp.longTerm || []).length > 0)) {
    lines.push('\uFEFF\u25a0 향후 계획');
    if ((fp.shortTerm || []).length > 0) {
      lines.push('  [단기 계획]');
      (fp.shortTerm || []).forEach((p, i) => {
        lines.push(`    ${i + 1}. ${p.plan}${p.owner ? ` / 담당: ${p.owner}` : ''}${p.targetDate ? ` / 목표: ${p.targetDate}` : ''}`);
      });
    }
    if ((fp.longTerm || []).length > 0) {
      lines.push('  [중장기 계획]');
      (fp.longTerm || []).forEach((p, i) => {
        lines.push(`    ${i + 1}. ${p.plan}${p.owner ? ` / 담당: ${p.owner}` : ''}${p.targetDate ? ` / 목표: ${p.targetDate}` : ''}`);
      });
    }
    lines.push('');
  }
  lines.push('\uFEFF\u25a0 화자별 발언록');
  (result.transcript || []).forEach(t => {
    lines.push(`  [${t.speaker}] ${t.text}${t.tag && t.tag !== '\uc815\uc0c1' ? ` (${t.tag})` : ''}`);
  });
  return lines.join('\n');
}

// 전문 용어 추출 시 분석할 문서의 최대 글자 수 (이후는 잘려서 분석되지 않음)
const MAX_TERM_EXTRACT_CHARS = 80000;

// ── Gemini API로 문서에서 전문 용어 추출 ────────
async function extractTermsFromText(text, apiKey) {
  const keys = String(apiKey).split(',').map(k => k.trim()).filter(k => k.match(/^(AIza|AQ\.)/));
  if (keys.length === 0) throw new Error('유효한 API 키가 없습니다.');

  const truncated = text.length > MAX_TERM_EXTRACT_CHARS;
  const prompt = `아래 문서에서 자주 등장하거나 도메인에 특화된 전문 용어, 약어, 고유명사를 추출해줘.
일반적인 조사나 접속사, 너무 보편적인 단어(예: 회의, 업무, 내용 등)는 제외하고, 실제로 전문적이거나 프로젝트 고유의 맥락을 가진 단어만 추출해줘.

[출력 형식 - JSON만 출력, 다른 텍스트 절대 금지]
{
  "terms": [
    { "word": "<용어/약어>", "desc": "<한 줄 설명 또는 풀어쓰기. 불명확하면 빈 문자열>", "freq": <대략적 등장 빈도 추정 숫자> }
  ]
}

[분석할 문서]
${text.substring(0, MAX_TERM_EXTRACT_CHARS)}`;

  const { text: raw } = await callGeminiWithFallback(keys, [{ role: 'user', parts: [{ text: prompt }] }], {
    generationConfig: { temperature: 0.1 },
  });

  const content = stripJsonFence(raw);
  try {
    const parsed = JSON.parse(content);
    const terms = (parsed.terms || []).sort((a, b) => (b.freq || 0) - (a.freq || 0));
    return { terms, truncated };
  } catch {
    return { terms: [], truncated };
  }
}

// ── 인풋 공통 스타일 ──────────────────────────
const inputStyle = {
  padding: '7px 10px', borderRadius: '8px', border: '1px solid var(--glass-border)',
  background: 'rgba(255,255,255,0.04)', color: 'var(--text-primary)', fontSize: '12px', outline: 'none',
};

export default function MeetingMinutes({ apiKey }) {
  // ── 입력 상태 ──────────────────────────────
  const [textInput, setTextInput]   = useState('');
  const [isDragging, setIsDragging] = useState(false);
  const textFileInputRef = useRef(null);

  // 전문 용어 사전
  const [terminology, setTerminology]   = useState(loadTerminology);
  const [termWord, setTermWord]         = useState('');
  const [termDesc, setTermDesc]         = useState('');
  const [showTermPanel, setShowTermPanel] = useState(true);

  // 파일 기반 용어 추출
  const termFileRef = useRef(null);
  const [isExtractingTerms, setIsExtractingTerms] = useState(false);
  const [extractedTerms, setExtractedTerms]         = useState(null); // null | Term[]
  const [selectedTermIds, setSelectedTermIds]       = useState(new Set());
  const [extractError, setExtractError]             = useState('');
  const [extractNotice, setExtractNotice]           = useState(''); // 잘림 등 경고성 안내(에러 아님)
  const [isTermDragging, setIsTermDragging]         = useState(false);

  // 회의록 분석
  const [isLoading, setIsLoading] = useState(false);
  const [progress, setProgress]   = useState('');
  const [result, setResult]       = useState(null);
  const [error, setError]         = useState('');

  // UI
  const [showTranscript, setShowTranscript] = useState(true);
  const [correctTranscriptWithAI, setCorrectTranscriptWithAI] = useState(false); // false: 초고속 원문 즉시 파싱 + 1회 통합 분석(기본)
  const [copied, setCopied]                 = useState(false);

  // 💬 회의 내용 AI Q&A (질의응답) 상태
  const [qaMessages, setQaMessages]         = useState([]);
  const [qaInput, setQaInput]               = useState('');
  const [isQaLoading, setIsQaLoading]       = useState(false);
  const [qaError, setQaError]               = useState('');
  const [showQaPanel, setShowQaPanel]       = useState(true);
  const [qaPrecisionMode, setQaPrecisionMode] = useState(false); // false: 표준(3.8 Flash), true: 정밀 분석(4 Neon 우선)
  const [copiedQaId, setCopiedQaId]         = useState(null);
  const [expandedQuoteIds, setExpandedQuoteIds] = useState(new Set()); // 관련 발언(원문) 펼침 상태
  const qaChatEndRef = useRef(null);

  const toggleQuoteExpand = (id) => {
    setExpandedQuoteIds(prev => {
      const next = new Set(prev);
      next.has(id) ? next.delete(id) : next.add(id);
      return next;
    });
  };

  // 자동 스크롤
  useEffect(() => {
    if (qaMessages.length > 0) {
      qaChatEndRef.current?.scrollIntoView({ behavior: 'smooth' });
    }
  }, [qaMessages, isQaLoading]);

  // Q&A 질의 전송 핸들러
  const handleSendQa = async (questionText) => {
    const q = (typeof questionText === 'string' ? questionText : qaInput).trim();
    if (!q) return;

    if (!result && !textInput.trim()) {
      setQaError('회의록을 먼저 생성하거나 분석할 텍스트를 입력해 주세요.');
      return;
    }

    const keys = String(apiKey).split(',').map(k => k.trim()).filter(k => k.match(/^(AIza|AQ\.)/));
    if (keys.length === 0) {
      setQaError('상단 설정에서 Gemini API 키를 먼저 입력해 주세요.');
      return;
    }

    const userMsg = {
      id: Date.now(),
      role: 'user',
      text: q,
      time: new Date().toLocaleTimeString('ko-KR', { hour: '2-digit', minute: '2-digit' })
    };

    const newHistory = [...qaMessages, userMsg];
    setQaMessages(newHistory);
    setQaInput('');
    setIsQaLoading(true);
    setQaError('');

    try {
      // 구조화 회의록 + 원본 녹취록 + 전문 용어 사전을 함께 전달하여 수치·누락 교차 검증
      const contextPayload = {
        result: result || null,
        rawText: textInput || '',
        terminology,
        precisionMode: qaPrecisionMode,
      };
      // 현재 질문(userMsg) 추가 이전의 대화 히스토리만 전달 (중복 user 턴 방지)
      const historyForApi = qaMessages.slice(-6).map(m => ({ role: m.role, text: m.text }));
      const res = await askMeetingQuestion(q, contextPayload, apiKey, historyForApi, { precisionMode: qaPrecisionMode });
      const relatedQuotes = result ? findRelatedTranscriptEntries(res.answer, result.transcript || []) : [];

      const botMsg = {
        id: Date.now() + 1,
        role: 'model',
        text: res.answer,
        modelUsed: res.modelUsed,
        usedRawCrossCheck: res.usedRawCrossCheck,
        relatedQuotes,
        time: new Date().toLocaleTimeString('ko-KR', { hour: '2-digit', minute: '2-digit' })
      };
      setQaMessages([...newHistory, botMsg]);
    } catch (err) {
      setQaError(err.message || '답변 생성 중 오류가 발생했습니다.');
    } finally {
      setIsQaLoading(false);
    }
  };

  const handleCopyQa = (id, text) => {
    navigator.clipboard.writeText(text).then(() => {
      setCopiedQaId(id);
      setTimeout(() => setCopiedQaId(null), 2000);
    });
  };

  const handleClearQa = () => {
    if (window.confirm('질의응답 대화 기록을 초기화하시겠습니까?')) {
      setQaMessages([]);
      setQaError('');
    }
  };

  // ── 문서 드래그앤드롭 ───────────────────────
  const handleDragOver  = useCallback((e) => { e.preventDefault(); setIsDragging(true); }, []);
  const handleDragLeave = useCallback(() => setIsDragging(false), []);
  const handleDrop = useCallback((e) => {
    e.preventDefault(); setIsDragging(false);
    const file = e.dataTransfer.files[0];
    if (file) handleFileSelect(file);
  }, []);

  const handleFileSelect = async (file) => {
    setIsLoading(true);
    try {
      const result = await processFile(file);
      const text = result.text;
      if (!text || text.trim() === '') throw new Error('텍스트를 추출할 수 없습니다.');
      setTextInput(text);
      setResult(null); setError('');
    } catch (err) {
      setError(err.message || '파일 추출 중 오류가 발생했습니다.');
    } finally {
      setIsLoading(false);
    }
  };

  // ── 수동 용어 추가 ──────────────────────────
  const handleAddTerm = () => {
    if (!termWord.trim()) return;
    const newTerms = [...terminology, { id: Date.now(), word: termWord.trim(), desc: termDesc.trim() }];
    setTerminology(newTerms); saveTerminology(newTerms);
    setTermWord(''); setTermDesc('');
  };

  const handleRemoveTerm = (id) => {
    const newTerms = terminology.filter(t => t.id !== id);
    setTerminology(newTerms); saveTerminology(newTerms);
  };

  // ── 용어 파일 처리 (클릭/드롭 공통) ──────────
  const handleTermFilePick = useCallback(async (file) => {
    const keys = String(apiKey).split(',').map(k => k.trim()).filter(k => k.match(/^(AIza|AQ\.)/));
    if (keys.length === 0) { setExtractError('설정에서 Gemini API 키를 먼저 입력하세요.'); return; }

    setIsExtractingTerms(true);
    setExtractedTerms(null);
    setSelectedTermIds(new Set());
    setExtractError('');
    setExtractNotice('');

    try {
      const result = await processFile(file);
      const text = result.text;
      if (!text || text.trim().length < 10) throw new Error('파일에서 텍스트를 추출하지 못했습니다.');
      const { terms, truncated } = await extractTermsFromText(text, apiKey);
      const existing = new Set(terminology.map(t => t.word.toLowerCase()));
      const filtered = terms.filter(t => !existing.has(t.word.toLowerCase()));
      setExtractedTerms(filtered);
      setSelectedTermIds(new Set(filtered.map((_, i) => i)));
      if (truncated) {
        setExtractNotice(`문서가 길어 앞부분 ${MAX_TERM_EXTRACT_CHARS.toLocaleString()}자까지만 분석했습니다. 이후 내용에 등장하는 용어는 누락될 수 있습니다.`);
      }
    } catch (e) {
      setExtractError(e.message || '용어 추출에 실패했습니다.');
    } finally {
      setIsExtractingTerms(false);
    }
  }, [apiKey, terminology]);

  // ── 용어 추출 파일: 드래그앤드롭 핸들러 ────────
  const handleTermDragOver = useCallback((e) => {
    e.preventDefault(); e.stopPropagation(); setIsTermDragging(true);
  }, []);
  const handleTermDragLeave = useCallback((e) => {
    e.preventDefault(); e.stopPropagation(); setIsTermDragging(false);
  }, []);
  const handleTermDrop = useCallback((e) => {
    e.preventDefault(); e.stopPropagation(); setIsTermDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) handleTermFilePick(file);
  }, [handleTermFilePick]);

  // input[type=file] onChange
  const handleTermFileChange = useCallback((e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    e.target.value = '';
    handleTermFilePick(file);
  }, [handleTermFilePick]);

  const toggleSelect = (idx) => {
    setSelectedTermIds(prev => {
      const next = new Set(prev);
      next.has(idx) ? next.delete(idx) : next.add(idx);
      return next;
    });
  };

  const toggleSelectAll = () => {
    if (!extractedTerms) return;
    if (selectedTermIds.size === extractedTerms.length) {
      setSelectedTermIds(new Set());
    } else {
      setSelectedTermIds(new Set(extractedTerms.map((_, i) => i)));
    }
  };

  const handleRegisterSelected = () => {
    if (!extractedTerms) return;
    const toAdd = extractedTerms
      .filter((_, i) => selectedTermIds.has(i))
      .map(t => ({ id: Date.now() + Math.random(), word: t.word, desc: t.desc || '' }));
    const newTerms = [...terminology, ...toAdd];
    setTerminology(newTerms); saveTerminology(newTerms);
    setExtractedTerms(null); setSelectedTermIds(new Set());
  };

  // ── 회의록 분석 ────────────────────────────
  const handleAnalyze = async () => {
    if (!textInput.trim()) { setError('분석할 텍스트를 먼저 입력하세요.'); return; }

    const keys = String(apiKey).split(',').map(k => k.trim()).filter(k => k.match(/^(AIza|AQ\.)/));
    if (keys.length === 0) { setError('설정에서 Gemini API 키를 먼저 입력하세요.'); return; }

    setIsLoading(true); setError(''); setResult(null);
    try {
      const data = await analyzeMeeting(
        textInput,
        apiKey,
        terminology,
        (msg) => setProgress(msg),
        { correctTranscriptWithAI }
      );
      setResult(data);
    } catch (e) {
      setError(e.message || '분석 중 오류가 발생했습니다.');
    } finally {
      setIsLoading(false); setProgress('');
    }
  };

  const handleCopy = () => {
    navigator.clipboard.writeText(buildPlainText(result)).then(() => {
      setCopied(true); setTimeout(() => setCopied(false), 2000);
    });
  };

  const handleDownload = () => {
    const text = buildPlainText(result);
    const blob = new Blob([text], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `회의록_${(result?.meetingTitle || 'meeting').replace(/\s+/g, '_')}.txt`;
    a.click(); URL.revokeObjectURL(url);
  };

  // ────────────────────────────────────────────
  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '20px', maxWidth: '1100px', margin: '0 auto', padding: '8px 0' }}>

      {/* 헤더 */}
      <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
        <div style={{ width: '40px', height: '40px', borderRadius: '12px', background: 'linear-gradient(135deg, #6366f1, #8b5cf6)', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
          <Mic size={20} color="white" />
        </div>
        <div>
          <h2 style={{ fontSize: '18px', fontWeight: 700, color: 'var(--text-primary)', margin: 0, display: 'flex', alignItems: 'center', gap: '6px' }}>
            AI 회의록 생성기
            <Sparkles size={16} style={{ color: '#38bdf8', filter: 'drop-shadow(0 0 2px rgba(56, 189, 248, 0.5))' }} />
          </h2>
          <p style={{ fontSize: '12px', color: 'var(--text-muted)', margin: 0 }}>회의 녹취록/텍스트 입력 → 화자 분류 → 결정사항·액션아이템 자동 추출</p>
        </div>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: '1fr 330px', gap: '16px', alignItems: 'start' }}>

        {/* ── 왼쪽: 업로드 + 분석 ── */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '14px' }}>
        
          {/* 녹취록(문서/텍스트) 입력 */}
          <div
            onDragOver={handleDragOver} onDragLeave={handleDragLeave} onDrop={handleDrop}
            style={{
              border: `2px dashed ${isDragging ? '#34d399' : 'var(--glass-border)'}`,
              borderRadius: '14px', padding: '16px',
              background: isDragging ? 'rgba(16,185,129,0.08)' : 'rgba(255,255,255,0.02)',
              transition: 'all 0.2s ease', position: 'relative',
            }}
          >
            <textarea
              value={textInput}
              onChange={(e) => setTextInput(e.target.value)}
              placeholder="추출된 회의 기록 화면 텍스트를 화면에 직접 붙여넣거나, 문서 파일(PDF, PPTX, TXT, DOCX 등)을 바로 여기에 드래그앤드롭 하세요."
              style={{
                width: '100%', minHeight: '145px', background: 'rgba(0,0,0,0.2)', border: '1px solid var(--glass-border)',
                color: 'var(--text-primary)', padding: '12px', borderRadius: '8px', resize: 'vertical', fontSize: '13px', lineHeight: 1.6
              }}
            />
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginTop: '10px', flexWrap: 'wrap', gap: '8px' }}>
              <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>
                {textInput.length > 0 ? `현재 ${textInput.length.toLocaleString()} 글자 입력됨` : '문서 드래그앤드롭 지원'}
              </span>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                <div
                  style={{
                    display: 'inline-flex',
                    background: 'rgba(15, 23, 42, 0.55)',
                    border: '1px solid var(--glass-border)',
                    borderRadius: '8px',
                    padding: '2px',
                    gap: '2px'
                  }}
                >
                  <button
                    type="button"
                    onClick={() => setCorrectTranscriptWithAI(false)}
                    title="발언록은 원문 그대로 즉시 파싱(수치 100% 보존)하고 회의록만 1회 통합 분석 (약 5~15초)"
                    style={{
                      padding: '4px 9px',
                      borderRadius: '6px',
                      border: 'none',
                      cursor: 'pointer',
                      fontSize: '11px',
                      fontWeight: 700,
                      background: !correctTranscriptWithAI ? 'rgba(16, 185, 129, 0.25)' : 'transparent',
                      color: !correctTranscriptWithAI ? '#34d399' : 'var(--text-muted)',
                      transition: 'all 0.15s'
                    }}
                  >
                    ⚡ 초고속 분석 (추천)
                  </button>
                  <button
                    type="button"
                    onClick={() => setCorrectTranscriptWithAI(true)}
                    title="AI가 모든 발언록 문장까지 문어체로 교정합니다 (병렬 처리)"
                    style={{
                      padding: '4px 9px',
                      borderRadius: '6px',
                      border: 'none',
                      cursor: 'pointer',
                      fontSize: '11px',
                      fontWeight: 700,
                      background: correctTranscriptWithAI ? 'rgba(245, 158, 11, 0.22)' : 'transparent',
                      color: correctTranscriptWithAI ? '#fbbf24' : 'var(--text-muted)',
                      transition: 'all 0.15s'
                    }}
                  >
                    ✨ 발언록 AI 교정
                  </button>
                </div>
                <input ref={textFileInputRef} type="file" accept=".pdf,.txt,.md,.csv,.xlsx,.xls,.pptx,.hwpx,.json,.html,.xml"
                  style={{ display: 'none' }} onChange={(e) => e.target.files[0] && handleFileSelect(e.target.files[0])} />
                <button
                  onClick={() => textFileInputRef.current?.click()}
                  style={{ background: 'rgba(255,255,255,0.05)', border: '1px solid var(--glass-border)', borderRadius: '6px', padding: '5px 9px', fontSize: '11px', color: 'var(--text-secondary)', cursor: 'pointer' }}
                >
                  문서 업로드
                </button>
              </div>
            </div>
          </div>

          <button onClick={handleAnalyze} disabled={isLoading || !textInput.trim()}
            style={{
              width: '100%', padding: '14px', borderRadius: '12px', border: 'none',
              background: isLoading || !textInput.trim() ? 'rgba(255,255,255,0.05)' : 'linear-gradient(135deg, #10b981, #34d399)',
              color: isLoading || !textInput.trim() ? 'var(--text-muted)' : '#000',
              fontWeight: 700, fontSize: '15px', cursor: isLoading || !textInput.trim() ? 'not-allowed' : 'pointer',
              display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '8px',
              transition: 'all 0.2s ease',
              boxShadow: isLoading || !textInput.trim() ? 'none' : '0 4px 20px rgba(16,185,129,0.35)',
            }}>
            {isLoading
              ? <><Loader2 size={18} style={{ animation: 'spin 1s linear infinite' }} /> 분석 중...</>
              : <><Sparkles size={18} /> 회의록 생성 시작</>}
          </button>

          {isLoading && progress && (
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', padding: '10px 14px', background: 'rgba(99,102,241,0.08)', borderRadius: '10px', border: '1px solid rgba(99,102,241,0.2)', fontSize: '13px', color: '#818cf8' }}>
              <Loader2 size={14} style={{ animation: 'spin 1s linear infinite', flexShrink: 0 }} />
              {progress}
            </div>
          )}

          {error && (
            <div style={{ display: 'flex', alignItems: 'flex-start', gap: '8px', padding: '12px 14px', background: 'rgba(239,68,68,0.08)', borderRadius: '10px', border: '1px solid rgba(239,68,68,0.25)', fontSize: '13px', color: '#f87171' }}>
              <AlertCircle size={16} style={{ flexShrink: 0, marginTop: '1px' }} />{error}
            </div>
          )}
        </div>

        {/* ── 오른쪽: 전문 용어 사전 ── */}
        <div style={{ background: 'var(--glass-bg)', border: '1px solid var(--glass-border)', borderRadius: '14px', overflow: 'hidden' }}>

          {/* 헤더 토글 */}
          <button onClick={() => setShowTermPanel(!showTermPanel)}
            style={{ width: '100%', padding: '14px 16px', background: 'none', border: 'none', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '8px', color: 'var(--text-primary)' }}>
            <BookOpen size={16} color="#fbbf24" />
            <span style={{ fontWeight: 700, fontSize: '13px', flex: 1, textAlign: 'left' }}>전문 용어 사전</span>
            <span style={{ fontSize: '11px', color: 'var(--text-muted)', marginRight: '4px' }}>{terminology.length}개</span>
            {showTermPanel ? <ChevronUp size={14} /> : <ChevronDown size={14} />}
          </button>

          {showTermPanel && (
            <div style={{ padding: '0 14px 14px', display: 'flex', flexDirection: 'column', gap: '10px' }}>
              <p style={{ fontSize: '11px', color: 'var(--text-muted)', margin: 0 }}>등록한 단어는 회의록 작성 시 자동 적용됩니다.</p>

              {/* ── 파일에서 자동 추출 드롭존 ── */}
              <div
                onDragOver={handleTermDragOver}
                onDragLeave={handleTermDragLeave}
                onDrop={handleTermDrop}
                style={{
                  padding: '10px',
                  background: isTermDragging
                    ? 'rgba(251,191,36,0.12)'
                    : 'rgba(251,191,36,0.06)',
                  borderRadius: '10px',
                  border: isTermDragging
                    ? '2px dashed rgba(251,191,36,0.7)'
                    : '1px dashed rgba(251,191,36,0.3)',
                  transition: 'all 0.15s ease',
                }}
              >
                <p style={{ fontSize: '11px', color: '#fbbf24', fontWeight: 700, margin: '0 0 4px', display: 'flex', alignItems: 'center', gap: '5px' }}>
                  <FileSearch size={12} /> 파일에서 용어 자동 추출
                </p>
                <p style={{ fontSize: '10px', color: 'var(--text-muted)', margin: '0 0 8px', lineHeight: 1.5 }}>
                  문서를 이 영역에 <strong style={{ color: 'var(--text-secondary)' }}>드래그</strong>하거나 버튼으로 선택하세요.<br />
                  PDF·TXT·XLSX·PPTX·HWPX 지원
                </p>
                <input ref={termFileRef} type="file"
                  accept=".pdf,.txt,.md,.csv,.xlsx,.xls,.pptx,.hwpx,.json,.html,.xml"
                  style={{ display: 'none' }}
                  onChange={handleTermFileChange}
                />
                <button
                  onClick={() => termFileRef.current?.click()}
                  disabled={isExtractingTerms}
                  style={{
                    width: '100%', padding: '7px 10px', borderRadius: '8px',
                    background: isExtractingTerms ? 'rgba(255,255,255,0.03)' : 'rgba(251,191,36,0.12)',
                    border: '1px solid rgba(251,191,36,0.35)',
                    color: isExtractingTerms ? 'var(--text-muted)' : '#fbbf24',
                    cursor: isExtractingTerms ? 'not-allowed' : 'pointer',
                    display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '6px',
                    fontSize: '12px', fontWeight: 600,
                  }}
                >
                  {isExtractingTerms
                    ? <><Loader2 size={13} style={{ animation: 'spin 1s linear infinite' }} /> 분석 중...</>
                    : <><Upload size={13} /> 파일 선택하여 용어 추출</>}
                </button>
                {extractError && (
                  <p style={{ fontSize: '11px', color: '#f87171', margin: '6px 0 0' }}>{extractError}</p>
                )}
                {extractNotice && (
                  <p style={{ fontSize: '11px', color: '#fbbf24', margin: '6px 0 0' }}>⚠ {extractNotice}</p>
                )}
              </div>

              {/* ── 추출된 용어 목록 (체크박스 선택) ── */}
              {extractedTerms && extractedTerms.length > 0 && (
                <div style={{ background: 'rgba(255,255,255,0.02)', border: '1px solid var(--glass-border)', borderRadius: '10px', overflow: 'hidden' }}>
                  {/* 헤더 */}
                  <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '8px 10px', borderBottom: '1px solid var(--glass-border)' }}>
                    <button onClick={toggleSelectAll}
                      style={{ background: 'none', border: 'none', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '5px', color: 'var(--text-secondary)', fontSize: '11px', fontWeight: 600, padding: 0 }}>
                      {selectedTermIds.size === extractedTerms.length
                        ? <CheckSquare size={13} color="#818cf8" />
                        : <Square size={13} color="var(--text-muted)" />}
                      전체선택 ({selectedTermIds.size}/{extractedTerms.length})
                    </button>
                    <button onClick={handleRegisterSelected}
                      disabled={selectedTermIds.size === 0}
                      style={{
                        padding: '4px 10px', borderRadius: '6px', border: 'none',
                        background: selectedTermIds.size === 0 ? 'rgba(255,255,255,0.04)' : 'rgba(99,102,241,0.2)',
                        color: selectedTermIds.size === 0 ? 'var(--text-muted)' : '#818cf8',
                        cursor: selectedTermIds.size === 0 ? 'not-allowed' : 'pointer',
                        fontSize: '11px', fontWeight: 700,
                      }}>
                      선택 등록 ({selectedTermIds.size})
                    </button>
                  </div>

                  {/* 용어 체크박스 목록 */}
                  <div style={{ maxHeight: '200px', overflowY: 'auto' }}>
                    {extractedTerms.map((t, i) => (
                      <div key={i}
                        onClick={() => toggleSelect(i)}
                        style={{
                          display: 'flex', alignItems: 'center', gap: '7px',
                          padding: '6px 10px', cursor: 'pointer',
                          background: selectedTermIds.has(i) ? 'rgba(99,102,241,0.07)' : 'transparent',
                          borderBottom: '1px solid rgba(255,255,255,0.03)',
                          transition: 'background 0.15s',
                        }}>
                        {selectedTermIds.has(i)
                          ? <CheckSquare size={13} color="#818cf8" style={{ flexShrink: 0 }} />
                          : <Square size={13} color="var(--text-muted)" style={{ flexShrink: 0 }} />}
                        <span style={{ fontSize: '12px', fontWeight: 700, color: 'var(--text-primary)', minWidth: '50px' }}>{t.word}</span>
                        <span style={{ fontSize: '11px', color: 'var(--text-muted)', flex: 1, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{t.desc || '-'}</span>
                        {t.freq > 0 && (
                          <span style={{ fontSize: '10px', color: 'var(--text-muted)', background: 'rgba(255,255,255,0.05)', padding: '1px 5px', borderRadius: '4px', flexShrink: 0 }}>{t.freq}회</span>
                        )}
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {extractedTerms && extractedTerms.length === 0 && (
                <p style={{ fontSize: '12px', color: 'var(--text-muted)', textAlign: 'center', padding: '8px 0', margin: 0 }}>
                  추출된 새 전문 용어가 없습니다. (이미 모두 등록됨)
                </p>
              )}

              {/* ── 구분선 ── */}
              <div style={{ borderTop: '1px solid var(--glass-border)', paddingTop: '10px' }}>
                <p style={{ fontSize: '11px', color: 'var(--text-muted)', margin: '0 0 6px', fontWeight: 600 }}>직접 추가</p>
              </div>

              {/* ── 수동 추가 ── */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                <input value={termWord} onChange={e => setTermWord(e.target.value)}
                  onKeyDown={e => e.key === 'Enter' && handleAddTerm()}
                  placeholder="단어 / 약어 (예: RFP)" style={inputStyle} />
                <input value={termDesc} onChange={e => setTermDesc(e.target.value)}
                  onKeyDown={e => e.key === 'Enter' && handleAddTerm()}
                  placeholder="설명 (예: 제안요청서)" style={inputStyle} />
                <button onClick={handleAddTerm}
                  style={{ padding: '7px', borderRadius: '8px', background: 'rgba(251,191,36,0.15)', border: '1px solid rgba(251,191,36,0.35)', color: '#fbbf24', cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '4px', fontSize: '12px', fontWeight: 600 }}>
                  <Plus size={14} /> 용어 추가
                </button>
              </div>

              {/* ── 등록된 용어 목록 ── */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '5px', maxHeight: '200px', overflowY: 'auto' }}>
                {terminology.length === 0 && (
                  <div style={{ fontSize: '12px', color: 'var(--text-muted)', textAlign: 'center', padding: '12px 0' }}>등록된 용어가 없습니다.</div>
                )}
                {terminology.map(t => (
                  <div key={t.id} style={{ display: 'flex', alignItems: 'center', gap: '6px', padding: '6px 8px', background: 'rgba(255,255,255,0.03)', borderRadius: '7px', border: '1px solid var(--glass-border)' }}>
                    <Tag size={11} color="#fbbf24" style={{ flexShrink: 0 }} />
                    <span style={{ fontSize: '12px', fontWeight: 700, color: 'var(--text-primary)', minWidth: '50px' }}>{t.word}</span>
                    <span style={{ fontSize: '11px', color: 'var(--text-muted)', flex: 1 }}>{t.desc || '-'}</span>
                    <button onClick={() => handleRemoveTerm(t.id)}
                      style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#ef4444', padding: '2px', display: 'flex' }}>
                      <Trash2 size={12} />
                    </button>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
      </div>

      {/* ── 결과 섹션 ── */}
      {result && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '16px', marginTop: '4px' }}>

          {/* 불완전한 결과 경고 배지 */}
          {result._meta?.partial && (
            <div style={{ display: 'flex', alignItems: 'flex-start', gap: '10px', padding: '12px 16px', background: 'rgba(245,158,11,0.1)', border: '1px solid rgba(245,158,11,0.3)', borderRadius: '10px' }}>
              <AlertCircle size={16} color="#fbbf24" style={{ flexShrink: 0, marginTop: '1px' }} />
              <div style={{ fontSize: '12.5px', color: '#fbbf24', lineHeight: 1.6 }}>
                <strong>일부 결과가 불완전하게 생성되었습니다.</strong> AI 응답이 중간에 잘렸거나 처리에 실패한 구간이 있을 수 있습니다.
                {result._meta.totalChunks > 1 && (result._meta.failedChunks || []).length > 0 && (
                  <> (실패 구간: {result._meta.failedChunks.join(', ')} / 전체 {result._meta.totalChunks}구간)</>
                )}
                {' '}아래 내용을 검토하시고, 필요하면 텍스트를 나누어 다시 시도해 주세요.
              </div>
            </div>
          )}

          {/* 결과 헤더 */}
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '16px 20px', background: 'linear-gradient(135deg, rgba(99,102,241,0.1), rgba(139,92,246,0.08))', border: '1px solid rgba(99,102,241,0.25)', borderRadius: '14px' }}>
            <div>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '4px' }}>
                <CheckCircle2 size={16} color="#34d399" />
                <span style={{ fontSize: '11px', color: '#34d399', fontWeight: 700, textTransform: 'uppercase', letterSpacing: '0.5px' }}>회의록 생성 완료</span>
                {result._meta?.totalChunks > 1 && (
                  <span style={{ fontSize: '10px', color: 'var(--text-muted)', background: 'rgba(255,255,255,0.06)', padding: '1px 7px', borderRadius: '10px' }}>{result._meta.totalChunks}개 구간으로 분할 분석</span>
                )}
              </div>
              <h3 style={{ margin: 0, fontSize: '17px', fontWeight: 800, color: 'var(--text-primary)' }}>{result.meetingTitle || '회의록'}</h3>
              {result.speakerCount > 0 && (
                <div style={{ display: 'flex', alignItems: 'center', gap: '6px', marginTop: '4px' }}>
                  <Users size={12} color="var(--text-muted)" />
                  <span style={{ fontSize: '12px', color: 'var(--text-muted)' }}>화자 {result.speakerCount}명 감지</span>
                </div>
              )}
            </div>
            <div style={{ display: 'flex', gap: '8px' }}>
              <button onClick={handleCopy}
                style={{ display: 'flex', alignItems: 'center', gap: '6px', padding: '8px 14px', borderRadius: '9px', background: 'rgba(255,255,255,0.06)', border: '1px solid var(--glass-border)', color: copied ? '#34d399' : 'var(--text-secondary)', cursor: 'pointer', fontSize: '12px', fontWeight: 600 }}>
                <Copy size={13} /> {copied ? '복사됨!' : '복사'}
              </button>
              <button onClick={handleDownload}
                style={{ display: 'flex', alignItems: 'center', gap: '6px', padding: '8px 14px', borderRadius: '9px', background: 'rgba(99,102,241,0.15)', border: '1px solid rgba(99,102,241,0.35)', color: '#818cf8', cursor: 'pointer', fontSize: '12px', fontWeight: 600 }}>
                <Download size={13} /> TXT 저장
              </button>
            </div>
          </div>

          {/* 1영역: 회의 대활 */}
          {result.meetingContext && (
            <div style={{ padding: '16px 20px', background: 'rgba(99,102,241,0.06)', border: '1px solid rgba(99,102,241,0.2)', borderRadius: '12px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '10px' }}>
                <MapPin size={15} color="#818cf8" />
                <span style={{ fontSize: '13px', fontWeight: 700, color: 'var(--text-primary)' }}>회의 목적 및 배경</span>
              </div>
              <p style={{ margin: 0, fontSize: '14px', color: 'var(--text-secondary)', lineHeight: 1.8 }}>{result.meetingContext}</p>
            </div>
          )}

          {/* 2영역: 안건 + 요약 */}
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '14px' }}>
            <div style={{ padding: '16px 20px', background: 'var(--glass-bg)', border: '1px solid var(--glass-border)', borderRadius: '12px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '10px' }}>
                <ClipboardList size={15} color="#818cf8" />
                <span style={{ fontSize: '13px', fontWeight: 700, color: 'var(--text-primary)' }}>회의 안건</span>
              </div>
              <p style={{ margin: 0, fontSize: '13px', color: 'var(--text-secondary)', lineHeight: 1.8 }}>{result.agenda || '-'}</p>
            </div>
            <div style={{ padding: '16px 20px', background: 'var(--glass-bg)', border: '1px solid var(--glass-border)', borderRadius: '12px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '10px' }}>
                <BarChart3 size={15} color="#34d399" />
                <span style={{ fontSize: '13px', fontWeight: 700, color: 'var(--text-primary)' }}>종합 요약</span>
              </div>
              <p style={{ margin: 0, fontSize: '13px', color: 'var(--text-secondary)', lineHeight: 1.8 }}>{result.summary || '-'}</p>
            </div>
          </div>

          {/* 3영역: 주제별 상세 논의 */}
          {(result.topicSummaries || []).length > 0 && (
            <div style={{ background: 'var(--glass-bg)', border: '1px solid var(--glass-border)', borderRadius: '12px', overflow: 'hidden' }}>
              <div style={{ padding: '14px 18px', borderBottom: '1px solid var(--glass-border)', display: 'flex', alignItems: 'center', gap: '8px' }}>
                <BookOpen size={15} color="#a78bfa" />
                <span style={{ fontSize: '13px', fontWeight: 700, color: 'var(--text-primary)' }}>주제별 상세 논의 내용</span>
                <span style={{ fontSize: '11px', color: 'var(--text-muted)', marginLeft: '4px' }}>({result.topicSummaries.length}개 주제)</span>
              </div>
              <div style={{ padding: '14px 18px', display: 'flex', flexDirection: 'column', gap: '14px' }}>
                {result.topicSummaries.map((topic, i) => (
                  <div key={i} style={{ padding: '14px 16px', background: 'rgba(167,139,250,0.06)', borderRadius: '10px', borderLeft: '3px solid rgba(167,139,250,0.5)' }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '8px' }}>
                      <span style={{ fontSize: '11px', fontWeight: 800, color: '#a78bfa', background: 'rgba(167,139,250,0.15)', padding: '2px 8px', borderRadius: '20px' }}>TOPIC {i + 1}</span>
                      <span style={{ fontSize: '13px', fontWeight: 700, color: 'var(--text-primary)' }}>{topic.topic}</span>
                    </div>
                    <p style={{ margin: '0 0 8px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: 1.8 }}>{topic.content}</p>
                    {topic.result && (
                      <div style={{ display: 'flex', alignItems: 'flex-start', gap: '6px', padding: '8px 10px', background: 'rgba(52,211,153,0.08)', borderRadius: '6px', border: '1px solid rgba(52,211,153,0.2)' }}>
                        <ArrowRight size={13} color="#34d399" style={{ flexShrink: 0, marginTop: '2px' }} />
                        <span style={{ fontSize: '12px', color: '#34d399', fontWeight: 600 }}>{topic.result}</span>
                      </div>
                    )}
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* 4영역: 핵심 인사이트 */}
          {(result.keyInsights || []).length > 0 && (
            <div style={{ background: 'var(--glass-bg)', border: '1px solid var(--glass-border)', borderRadius: '12px', overflow: 'hidden' }}>
              <div style={{ padding: '14px 18px', borderBottom: '1px solid var(--glass-border)', display: 'flex', alignItems: 'center', gap: '8px' }}>
                <Lightbulb size={15} color="#fbbf24" />
                <span style={{ fontSize: '13px', fontWeight: 700, color: 'var(--text-primary)' }}>핵심 인사이트</span>
              </div>
              <div style={{ padding: '12px 16px', display: 'flex', flexDirection: 'column', gap: '8px' }}>
                {result.keyInsights.map((ins, i) => {
                  const typeConfig = {
                    '기회': { color: '#34d399', bg: 'rgba(52,211,153,0.08)', border: 'rgba(52,211,153,0.25)' },
                    '리스크': { color: '#f87171', bg: 'rgba(248,113,113,0.08)', border: 'rgba(248,113,113,0.25)' },
                    '통찰': { color: '#818cf8', bg: 'rgba(129,140,248,0.08)', border: 'rgba(129,140,248,0.25)' },
                    '우선순위': { color: '#fbbf24', bg: 'rgba(251,191,36,0.08)', border: 'rgba(251,191,36,0.25)' },
                  };
                  const cfg = typeConfig[ins.type] || typeConfig['통찰'];
                  return (
                    <div key={i} style={{ display: 'flex', alignItems: 'flex-start', gap: '10px', padding: '10px 12px', background: cfg.bg, borderRadius: '8px', border: `1px solid ${cfg.border}` }}>
                      <span style={{ fontSize: '10px', fontWeight: 800, color: cfg.color, background: `${cfg.border}`, padding: '2px 7px', borderRadius: '10px', flexShrink: 0, marginTop: '1px' }}>{ins.type}</span>
                      <span style={{ fontSize: '13px', color: 'var(--text-secondary)', lineHeight: 1.6 }}>{ins.content}</span>
                    </div>
                  );
                })}
              </div>
            </div>
          )}

          {/* 5영역: 결정 사항 + 액션 아이템 */}
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '14px' }}>
            <div style={{ padding: '16px 20px', background: 'var(--glass-bg)', border: '1px solid var(--glass-border)', borderRadius: '12px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '12px' }}>
                <CheckCircle2 size={15} color="#34d399" />
                <span style={{ fontSize: '13px', fontWeight: 700, color: 'var(--text-primary)' }}>결정된 사항</span>
              </div>
              {(result.decisions || []).length === 0
                ? <p style={{ fontSize: '13px', color: 'var(--text-muted)', margin: 0 }}>결정된 사항이 없습니다.</p>
                : (result.decisions || []).map((d, i) => (
                  <div key={i} style={{ display: 'flex', gap: '8px', padding: '8px 10px', marginBottom: '6px', background: 'rgba(16,185,129,0.06)', borderRadius: '8px', borderLeft: '3px solid rgba(16,185,129,0.5)' }}>
                    <span style={{ color: '#34d399', fontWeight: 700, fontSize: '12px', flexShrink: 0, marginTop: '1px' }}>•</span>
                    <span style={{ fontSize: '13px', color: 'var(--text-secondary)', lineHeight: 1.6 }}>{d}</span>
                  </div>
                ))}
            </div>

            <div style={{ padding: '16px 20px', background: 'var(--glass-bg)', border: '1px solid var(--glass-border)', borderRadius: '12px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '12px' }}>
                <ListChecks size={15} color="#fbbf24" />
                <span style={{ fontSize: '13px', fontWeight: 700, color: 'var(--text-primary)' }}>할 일 및 담당자</span>
              </div>
              {(result.actionItems || []).length === 0
                ? <p style={{ fontSize: '13px', color: 'var(--text-muted)', margin: 0 }}>추출된 액션 아이템이 없습니다.</p>
                : (result.actionItems || []).map((a, i) => {
                  const priorityColor = a.priority === '높음' ? '#f87171' : a.priority === '낙음' ? '#6ee7b7' : '#fbbf24';
                  const priorityBg = a.priority === '높음' ? 'rgba(248,113,113,0.1)' : a.priority === '낙음' ? 'rgba(110,231,183,0.1)' : 'rgba(251,191,36,0.08)';
                  return (
                    <div key={i} style={{ padding: '9px 12px', marginBottom: '6px', background: 'rgba(245,158,11,0.06)', borderRadius: '8px', borderLeft: '3px solid rgba(245,158,11,0.5)' }}>
                      <div style={{ display: 'flex', alignItems: 'flex-start', justifyContent: 'space-between', gap: '6px' }}>
                        <div style={{ fontSize: '13px', color: 'var(--text-secondary)', fontWeight: 500, lineHeight: 1.5, flex: 1 }}>{a.task}</div>
                        {a.priority && (
                          <span style={{ fontSize: '10px', fontWeight: 700, color: priorityColor, background: priorityBg, padding: '1px 6px', borderRadius: '8px', flexShrink: 0 }}>{a.priority}</span>
                        )}
                      </div>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '10px', marginTop: '4px' }}>
                        <span style={{ fontSize: '11px', color: '#fbbf24', fontWeight: 700 }}>👤 {a.owner || '미정'}</span>
                        {a.deadline && <span style={{ fontSize: '11px', color: 'var(--text-muted)', display: 'flex', alignItems: 'center', gap: '3px' }}><Clock size={10} /> {a.deadline}</span>}
                      </div>
                    </div>
                  );
                })}
            </div>
          </div>

          {/* 6영역: 향후 계획 */}
          {result.futurePlans && ((result.futurePlans.shortTerm || []).length > 0 || (result.futurePlans.longTerm || []).length > 0) && (
            <div style={{ background: 'var(--glass-bg)', border: '1px solid var(--glass-border)', borderRadius: '12px', overflow: 'hidden' }}>
              <div style={{ padding: '14px 18px', borderBottom: '1px solid var(--glass-border)', display: 'flex', alignItems: 'center', gap: '8px' }}>
                <TrendingUp size={15} color="#60a5fa" />
                <span style={{ fontSize: '13px', fontWeight: 700, color: 'var(--text-primary)' }}>향후 계획</span>
              </div>
              <div style={{ padding: '14px 18px', display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '14px' }}>
                {/* 단기 계획 */}
                {(result.futurePlans.shortTerm || []).length > 0 && (
                  <div>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '6px', marginBottom: '10px' }}>
                      <Zap size={13} color="#34d399" />
                      <span style={{ fontSize: '12px', fontWeight: 700, color: '#34d399' }}>단기 계획 (즉시 ~ 1개월)</span>
                    </div>
                    {result.futurePlans.shortTerm.map((p, i) => (
                      <div key={i} style={{ padding: '9px 12px', marginBottom: '6px', background: 'rgba(52,211,153,0.06)', borderRadius: '8px', border: '1px solid rgba(52,211,153,0.2)' }}>
                        <div style={{ fontSize: '13px', color: 'var(--text-secondary)', lineHeight: 1.6, marginBottom: '4px' }}>{p.plan}</div>
                        <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
                          {p.owner && <span style={{ fontSize: '11px', color: '#34d399', fontWeight: 600 }}>👤 {p.owner}</span>}
                          {p.targetDate && <span style={{ fontSize: '11px', color: 'var(--text-muted)', display: 'flex', alignItems: 'center', gap: '3px' }}><Calendar size={10} />{p.targetDate}</span>}
                        </div>
                      </div>
                    ))}
                  </div>
                )}
                {/* 중장기 계획 */}
                {(result.futurePlans.longTerm || []).length > 0 && (
                  <div>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '6px', marginBottom: '10px' }}>
                      <Target size={13} color="#60a5fa" />
                      <span style={{ fontSize: '12px', fontWeight: 700, color: '#60a5fa' }}>중장기 계획 (1개월 이상)</span>
                    </div>
                    {result.futurePlans.longTerm.map((p, i) => (
                      <div key={i} style={{ padding: '9px 12px', marginBottom: '6px', background: 'rgba(96,165,250,0.06)', borderRadius: '8px', border: '1px solid rgba(96,165,250,0.2)' }}>
                        <div style={{ fontSize: '13px', color: 'var(--text-secondary)', lineHeight: 1.6, marginBottom: '4px' }}>{p.plan}</div>
                        <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
                          {p.owner && <span style={{ fontSize: '11px', color: '#60a5fa', fontWeight: 600 }}>👤 {p.owner}</span>}
                          {p.targetDate && <span style={{ fontSize: '11px', color: 'var(--text-muted)', display: 'flex', alignItems: 'center', gap: '3px' }}><Calendar size={10} />{p.targetDate}</span>}
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </div>
          )}

          {/* 키워드 */}
          {(result.keywords || []).length > 0 && (
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: '6px', padding: '12px 16px', background: 'var(--glass-bg)', border: '1px solid var(--glass-border)', borderRadius: '10px' }}>
              <span style={{ fontSize: '11px', color: 'var(--text-muted)', fontWeight: 600, marginRight: '4px', alignSelf: 'center' }}>핵심 키워드</span>
              {result.keywords.map((kw, i) => (
                <span key={i} style={{ fontSize: '12px', padding: '3px 10px', background: 'rgba(99,102,241,0.1)', border: '1px solid rgba(99,102,241,0.25)', borderRadius: '20px', color: '#818cf8', fontWeight: 500 }}>{kw}</span>
              ))}
            </div>
          )}

          {/* 발언록 */}
          <div style={{ background: 'var(--glass-bg)', border: '1px solid var(--glass-border)', borderRadius: '12px', overflow: 'hidden' }}>
            <button onClick={() => setShowTranscript(!showTranscript)}
              style={{ width: '100%', padding: '14px 18px', background: 'none', border: 'none', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '8px', color: 'var(--text-primary)' }}>
              <Users size={15} color="#818cf8" />
              <span style={{ fontWeight: 700, fontSize: '13px', flex: 1, textAlign: 'left' }}>화자별 발언록 ({(result.transcript || []).length}건)</span>
              {showTranscript ? <ChevronUp size={14} /> : <ChevronDown size={14} />}
            </button>
            {showTranscript && (
              <div style={{ padding: '0 16px 16px', display: 'flex', flexDirection: 'column', gap: '6px', maxHeight: '420px', overflowY: 'auto' }}>
                {(result.transcript || []).map((t, i) => {
                  const color = getSpeakerColor(t.speaker);
                  return (
                    <div key={i} style={{ display: 'flex', gap: '10px', padding: '10px 12px', background: color.bg, borderRadius: '9px', border: `1px solid ${color.border}` }}>
                      <span style={{ fontWeight: 800, fontSize: '13px', color: color.label, flexShrink: 0, minWidth: '20px' }}>{t.speaker}</span>
                      <span style={{ fontSize: '13px', color: 'var(--text-secondary)', lineHeight: 1.6, flex: 1 }}>
                        {t.text}
                        {t.tag && t.tag !== '\uc815\uc0c1' && (
                          <span style={{ marginLeft: '6px', fontSize: '10px', color: '#f87171', background: 'rgba(239,68,68,0.1)', padding: '1px 6px', borderRadius: '4px' }}>{t.tag}</span>
                        )}
                      </span>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
          {/* 7영역: 💬 회의 내용 AI 질의응답 (Q&A 어시스턴트) */}
          <div style={{
            background: 'linear-gradient(135deg, rgba(30, 27, 75, 0.4), rgba(15, 23, 42, 0.6))',
            border: '1px solid rgba(139, 92, 246, 0.3)',
            borderRadius: '14px',
            overflow: 'hidden',
            boxShadow: '0 8px 32px rgba(0, 0, 0, 0.25)'
          }}>
            {/* Q&A 헤더 */}
            <div style={{
              padding: '16px 20px',
              borderBottom: '1px solid rgba(139, 92, 246, 0.2)',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              background: 'rgba(139, 92, 246, 0.08)'
            }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                <div style={{ padding: '8px', background: 'rgba(139, 92, 246, 0.2)', borderRadius: '8px' }}>
                  <MessageSquare size={18} color="#c084fc" />
                </div>
                <div>
                  <div style={{ fontSize: '14px', fontWeight: 800, color: 'var(--text-primary)', display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                    회의 내용 AI 질의응답 (Q&A)
                    <span style={{ fontSize: '11px', padding: '2px 8px', borderRadius: '10px', background: 'rgba(16, 185, 129, 0.16)', border: '1px solid rgba(16, 185, 129, 0.3)', color: '#34d399', fontWeight: 700 }}>
                      {textInput.trim() ? '원문 교차검증 ON' : '회의록 기반'}
                    </span>
                  </div>
                  <div style={{ fontSize: '12px', color: 'var(--text-secondary)', marginTop: '2px' }}>
                    생성된 회의록, 발언록, 원본 녹취록 및 용어사전을 교차 검증하여 답변합니다.
                  </div>
                </div>
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                {/* 표준 / 정밀 분석 모드 전환 토글 */}
                <div
                  style={{
                    display: 'inline-flex',
                    background: 'rgba(15, 23, 42, 0.5)',
                    border: '1px solid rgba(139, 92, 246, 0.3)',
                    borderRadius: '8px',
                    padding: '2px'
                  }}
                  title="정밀 분석 모드는 Gemini 4 Neon을 우선 사용하여 수치·쟁점 교차 검증 정확도를 높입니다"
                >
                  <button
                    type="button"
                    onClick={() => setQaPrecisionMode(false)}
                    style={{
                      padding: '4px 9px',
                      borderRadius: '6px',
                      border: 'none',
                      cursor: 'pointer',
                      fontSize: '11px',
                      fontWeight: 700,
                      background: !qaPrecisionMode ? 'rgba(139, 92, 246, 0.35)' : 'transparent',
                      color: !qaPrecisionMode ? '#f5f3ff' : 'var(--text-muted)',
                      transition: 'all 0.15s'
                    }}
                  >
                    ⚡ 표준
                  </button>
                  <button
                    type="button"
                    onClick={() => setQaPrecisionMode(true)}
                    style={{
                      padding: '4px 9px',
                      borderRadius: '6px',
                      border: 'none',
                      cursor: 'pointer',
                      fontSize: '11px',
                      fontWeight: 700,
                      background: qaPrecisionMode ? 'linear-gradient(135deg, #7c3aed, #2563eb)' : 'transparent',
                      color: qaPrecisionMode ? '#ffffff' : 'var(--text-muted)',
                      transition: 'all 0.15s'
                    }}
                  >
                    🎯 정밀 분석
                  </button>
                </div>
                {qaMessages.length > 0 && (
                  <button
                    onClick={handleClearQa}
                    title="대화 내역 초기화"
                    style={{
                      display: 'flex', alignItems: 'center', gap: '4px',
                      padding: '6px 12px', borderRadius: '6px',
                      background: 'rgba(239, 68, 68, 0.1)', border: '1px solid rgba(239, 68, 68, 0.25)',
                      color: '#f87171', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer'
                    }}
                  >
                    <RotateCcw size={13} /> 초기화
                  </button>
                )}
                <button
                  onClick={() => setShowQaPanel(!showQaPanel)}
                  style={{
                    background: 'none', border: 'none', color: 'var(--text-muted)',
                    cursor: 'pointer', padding: '4px'
                  }}
                >
                  {showQaPanel ? <ChevronUp size={18} /> : <ChevronDown size={18} />}
                </button>
              </div>
            </div>

            {showQaPanel && (
              <div style={{ padding: '20px', display: 'flex', flexDirection: 'column', gap: '16px' }}>
                {/* 💡 추천 질문 프롬프트 칩 */}
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <div style={{ fontSize: '12px', color: 'var(--text-muted)', fontWeight: 600, display: 'flex', alignItems: 'center', gap: '4px' }}>
                    <Sparkles size={13} color="#c084fc" /> 빠른 추천 질문:
                  </div>
                  <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
                    {[
                      '이번 회의의 핵심 쟁점과 결론은 무엇인가요?',
                      '담당자별 액션 아이템과 기한을 표 형태로 정리해줘',
                      '회의 중 제기된 주요 리스크와 대응 방안은?',
                      '차기 회의 전까지 완료해야 할 우선순위 과제는?'
                    ].map((qPrompt, idx) => (
                      <button
                        key={idx}
                        disabled={isQaLoading}
                        onClick={() => handleSendQa(qPrompt)}
                        style={{
                          padding: '6px 12px', borderRadius: '20px',
                          background: 'rgba(139, 92, 246, 0.1)',
                          border: '1px solid rgba(139, 92, 246, 0.3)',
                          color: '#ddd6fe', fontSize: '12px', fontWeight: 500,
                          cursor: isQaLoading ? 'not-allowed' : 'pointer',
                          display: 'flex', alignItems: 'center', gap: '6px',
                          transition: 'all 0.2s',
                          opacity: isQaLoading ? 0.6 : 1
                        }}
                      >
                        💡 {qPrompt}
                      </button>
                    ))}
                  </div>
                </div>

                {/* 대화 메시지 목록 창 */}
                <div style={{
                  minHeight: qaMessages.length > 0 ? '160px' : '90px',
                  maxHeight: '480px',
                  overflowY: 'auto',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: '14px',
                  padding: '14px',
                  background: 'rgba(0, 0, 0, 0.25)',
                  borderRadius: '10px',
                  border: '1px solid rgba(255, 255, 255, 0.05)'
                }}>
                  {qaMessages.length === 0 ? (
                    <div style={{ padding: '30px 20px', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13px' }}>
                      <HelpCircle size={28} color="#8b5cf6" style={{ margin: '0 auto 8px', opacity: 0.6 }} />
                      회의 내용에 대해 질문하시면 AI가 회의록과 발언록을 정밀 분석하여 즉시 답변해 드립니다.
                    </div>
                  ) : (
                    qaMessages.map((msg) => (
                      <div
                        key={msg.id}
                        style={{
                          display: 'flex',
                          flexDirection: 'column',
                          alignItems: msg.role === 'user' ? 'flex-end' : 'flex-start',
                          gap: '4px'
                        }}
                      >
                        <div style={{
                          display: 'flex',
                          alignItems: 'center',
                          gap: '6px',
                          fontSize: '11px',
                          color: 'var(--text-muted)'
                        }}>
                          <span>{msg.role === 'user' ? '👤 나의 질문' : '🤖 회의록 AI 어시스턴트'}</span>
                          {msg.modelUsed && (
                            <span style={{ fontSize: '10px', color: '#a78bfa', background: 'rgba(167,139,250,0.15)', padding: '1px 5px', borderRadius: '4px' }}>
                              {msg.modelUsed}
                            </span>
                          )}
                          {msg.usedRawCrossCheck && (
                            <span style={{ fontSize: '10px', color: '#34d399', background: 'rgba(16,185,129,0.14)', padding: '1px 5px', borderRadius: '4px', fontWeight: 600 }}>
                              원문검증
                            </span>
                          )}
                          <span>{msg.time}</span>
                        </div>

                        <div style={{
                          maxWidth: '92%',
                          padding: '12px 16px',
                          borderRadius: msg.role === 'user' ? '14px 14px 2px 14px' : '14px 14px 14px 2px',
                          background: msg.role === 'user'
                            ? 'linear-gradient(135deg, #6366f1, #4f46e5)'
                            : 'rgba(30, 41, 59, 0.88)',
                          border: msg.role === 'user'
                            ? '1px solid rgba(99, 102, 241, 0.4)'
                            : '1px solid rgba(148, 163, 184, 0.18)',
                          color: '#f8fafc',
                          fontSize: '13px',
                          lineHeight: '1.68',
                          whiteSpace: msg.role === 'user' ? 'pre-wrap' : 'normal',
                          wordBreak: 'break-word',
                          boxShadow: '0 2px 8px rgba(0,0,0,0.2)'
                        }}>
                          {msg.role === 'model' ? renderAnswerContent(msg.text) : msg.text}
                          {msg.role === 'model' && (
                            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px', marginTop: '8px', paddingTop: '6px', borderTop: '1px solid rgba(255,255,255,0.08)' }}>
                              {(msg.relatedQuotes || []).length > 0 ? (
                                <button
                                  onClick={() => toggleQuoteExpand(msg.id)}
                                  style={{
                                    background: 'none', border: 'none', color: '#a78bfa',
                                    fontSize: '11px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '4px', padding: 0
                                  }}
                                >
                                  {expandedQuoteIds.has(msg.id) ? <ChevronUp size={12} /> : <ChevronDown size={12} />}
                                  관련 발언 원문 보기 ({msg.relatedQuotes.length})
                                </button>
                              ) : <span />}
                              <button
                                onClick={() => handleCopyQa(msg.id, msg.text)}
                                style={{
                                  background: 'none', border: 'none',
                                  color: copiedQaId === msg.id ? 'var(--success-color)' : 'var(--text-muted)',
                                  fontSize: '11px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '4px'
                                }}
                              >
                                {copiedQaId === msg.id ? <CheckCircle2 size={12} /> : <Copy size={12} />}
                                {copiedQaId === msg.id ? '복사됨' : '답변 복사'}
                              </button>
                            </div>
                          )}
                          {msg.role === 'model' && expandedQuoteIds.has(msg.id) && (msg.relatedQuotes || []).length > 0 && (
                            <div style={{ marginTop: '8px', paddingTop: '8px', borderTop: '1px solid rgba(255,255,255,0.08)', display: 'flex', flexDirection: 'column', gap: '6px' }}>
                              {msg.relatedQuotes.map((t, i) => {
                                const color = getSpeakerColor(t.speaker);
                                return (
                                  <div key={i} style={{ display: 'flex', gap: '8px', padding: '8px 10px', background: color.bg, borderRadius: '8px', border: `1px solid ${color.border}` }}>
                                    <span style={{ fontWeight: 800, fontSize: '12px', color: color.label, flexShrink: 0 }}>{t.speaker}</span>
                                    <span style={{ fontSize: '12.5px', color: 'var(--text-secondary)', lineHeight: 1.6 }}>{t.text}</span>
                                  </div>
                                );
                              })}
                            </div>
                          )}
                        </div>
                      </div>
                    ))
                  )}

                  {isQaLoading && (
                    <div style={{ display: 'flex', alignItems: 'flex-start', gap: '10px' }}>
                      <div style={{
                        padding: '12px 16px',
                        borderRadius: '14px 14px 14px 2px',
                        background: 'rgba(30, 41, 59, 0.85)',
                        border: '1px solid rgba(148, 163, 184, 0.15)',
                        color: '#c084fc',
                        fontSize: '13px',
                        display: 'flex', alignItems: 'center', gap: '8px'
                      }}>
                        <Loader2 size={16} className="animate-spin" />
                        회의록 및 상세 발언록을 분석하여 답변을 생성하는 중입니다...
                      </div>
                    </div>
                  )}

                  <div ref={qaChatEndRef} />
                </div>

                {/* 에러 메시지 */}
                {qaError && (
                  <div style={{ padding: '10px 14px', background: 'rgba(239,68,68,0.1)', border: '1px solid rgba(239,68,68,0.3)', borderRadius: '8px', color: '#f87171', fontSize: '12.5px', display: 'flex', alignItems: 'center', gap: '6px' }}>
                    <AlertCircle size={15} /> {qaError}
                  </div>
                )}

                {/* 질문 입력창 */}
                <div style={{ display: 'flex', gap: '8px' }}>
                  <input
                    type="text"
                    value={qaInput}
                    onChange={(e) => setQaInput(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && !e.shiftKey) {
                        e.preventDefault();
                        handleSendQa();
                      }
                    }}
                    placeholder="회의 내용에 대해 질문하세요 (예: 다음 주까지 누가 어떤 작업을 해야 하나요?)"
                    disabled={isQaLoading}
                    style={{
                      flex: 1, padding: '12px 16px', borderRadius: '10px',
                      background: 'rgba(0,0,0,0.3)', border: '1px solid rgba(139, 92, 246, 0.3)',
                      color: 'var(--text-primary)', fontSize: '13.5px', outline: 'none'
                    }}
                  />
                  <button
                    onClick={() => handleSendQa()}
                    disabled={isQaLoading || !qaInput.trim()}
                    style={{
                      padding: '0 20px', borderRadius: '10px',
                      background: !qaInput.trim() || isQaLoading
                        ? 'rgba(255,255,255,0.05)'
                        : 'linear-gradient(135deg, #8b5cf6, #6366f1)',
                      border: 'none', color: 'white', fontWeight: 700, fontSize: '13.5px',
                      cursor: !qaInput.trim() || isQaLoading ? 'not-allowed' : 'pointer',
                      display: 'flex', alignItems: 'center', gap: '6px',
                      opacity: !qaInput.trim() || isQaLoading ? 0.5 : 1,
                      boxShadow: qaInput.trim() && !isQaLoading ? '0 4px 12px rgba(139, 92, 246, 0.3)' : 'none'
                    }}
                  >
                    <Send size={15} /> 전송
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
}
