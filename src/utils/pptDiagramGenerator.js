/**
 * PPT 보고서 다이어그램 생성기
 *
 * 흐름: 원문(보고서 내용) → AI 응답(라벨 형식: 슬라이드 유형·섹션 배지·액션 타이틀·핵심 요약·다이어그램 캡션·SVG·주석 및 출처)
 *       → 응답 파싱 → SVG 검증·정제(XML 문법, viewBox, 스크립트·외부 참조 제거) → 고해상도 PNG 변환(기본 2400px)
 *       → 보고서 슬라이드(PPTX) 조립
 * AI 엔진은 앱의 Gemini API 키를 사용하며, 웹 AI(Gemini·Claude 등)에서 받은 응답을 붙여넣어도 같은 형식으로 처리한다.
 */
import pptxgen from 'pptxgenjs';
import { FALLBACK_MODELS } from './geminiModels.js';

// ─────────────────────────────────────────────────────────────────────────────
// 오류 유형
// ─────────────────────────────────────────────────────────────────────────────
/** 파이프라인 실행 중 발생하는 최상위 오류 */
export class DiagramPipelineError extends Error {
    constructor(message) { super(message); this.name = 'DiagramPipelineError'; }
}
/** AI 응답에서 필수 라벨 또는 SVG 코드를 찾지 못함 */
export class ResponseParseError extends DiagramPipelineError {
    constructor(message) { super(message); this.name = 'ResponseParseError'; }
}
/** SVG XML 문법 오류, viewBox 누락 등 검증 실패 */
export class SvgValidationError extends DiagramPipelineError {
    constructor(message) { super(message); this.name = 'SvgValidationError'; }
}

// ─────────────────────────────────────────────────────────────────────────────
// 설정
// ─────────────────────────────────────────────────────────────────────────────
export const DIAGRAM_TYPES = [
    { id: 'auto', label: '자동 (내용에 맞게)', guide: '내용에 가장 알맞은 다이어그램 형태를 스스로 고르세요.' },
    { id: 'process', label: '프로세스 흐름', guide: '왼쪽→오른쪽(또는 위→아래) 단계 흐름도. 단계 박스와 화살표, 단계별 핵심 활동 2~3개.' },
    { id: 'architecture', label: '계층 구조(아키텍처)', guide: '위→아래 계층(채널·서비스·플랫폼·데이터·인프라 등) 구조도. 계층마다 구성요소 박스.' },
    { id: 'asis_tobe', label: 'As-Is / To-Be 비교', guide: '왼쪽 현행(As-Is) 문제점, 오른쪽 목표(To-Be) 개선 모습, 가운데 전환 화살표와 핵심 개선 포인트.' },
    { id: 'cycle', label: '순환(선순환) 구조', guide: '원형으로 배치된 4~6단계 순환도와 가운데 핵심 가치.' },
    { id: 'matrix', label: '2×2 매트릭스', guide: '두 축(예: 중요도·용이성) 기준 4사분면 배치도와 항목 위치.' },
    { id: 'roadmap', label: '단계별 로드맵', guide: '가로 시간축에 단계(1단계·2단계·3단계)별 기간·목표·주요 과제를 배치한 로드맵.' },
    { id: 'hierarchy', label: '목표 체계(비전 트리)', guide: '맨 위 비전 → 목표 → 전략 → 과제로 내려가는 체계도.' }
];

export const DEFAULT_SETTINGS = {
    renderWidthPx: 2400,
    viewBox: { w: 1600, h: 760 },
    palette: { primary: '#0072BA', dark: '#224F77', light: '#E6F0F8', gray: '#595959', line: '#BFBFBF', accent: '#F97316' },
    font: 'KoPub돋움체 Medium',
    fontBold: 'KoPub돋움체 Bold'
};

const LABELS = {
    type: '슬라이드 유형',
    badge: '섹션 배지',
    title: '액션 타이틀',
    summary: '핵심 요약',
    caption: '다이어그램 캡션',
    svg: 'SVG',
    notes: '주석 및 출처'
};

// ─────────────────────────────────────────────────────────────────────────────
// 1) AI 지시문
// ─────────────────────────────────────────────────────────────────────────────
export function buildDiagramPrompt({ content, request = '', diagramType = 'auto', slideCount = 1, badge = '', source = '', settings = DEFAULT_SETTINGS }) {
    const type = DIAGRAM_TYPES.find(t => t.id === diagramType) || DIAGRAM_TYPES[0];
    const { w, h } = settings.viewBox;
    const p = settings.palette;
    const req = String(request || '').trim();
    const body = String(content || '').trim();
    const reqBlock = req ? `
[작성 요청 - 최우선으로 따를 것]
${req}
→ 위 요청이 다루는 대상·범위·관점에 맞춰 [보고서 내용]에서 관련 부분만 골라 다이어그램을 구성하세요.
→ 요청에 다이어그램 형태·구성 요소·강조점이 있으면 아래 [다이어그램 형태]보다 요청을 우선하세요.
` : '';
    return `당신은 공공 정보화전략계획(ISP/ISMP) 보고서를 만드는 전문 컨설턴트이자 인포그래픽 디자이너입니다.
${req ? '아래 [작성 요청]에 따라 ' : ''}[보고서 내용]을 읽고 보고서 슬라이드 ${slideCount}장을 기획하세요. 각 슬라이드는 하나의 핵심 메시지와 그것을 설명하는 다이어그램(SVG)으로 구성됩니다.
${reqBlock}
[다이어그램 형태]
${type.label}: ${type.guide}

[작성 원칙]
1. 액션 타이틀은 결론을 말하는 한 문장(40자 이내, '~함', '~필요' 등 개조식 종결).
2. 핵심 요약은 2~3줄, 각 줄은 '• '로 시작하는 개조식 문장.
3. 다이어그램은 보고서 내용에 실제로 있는 사실·용어만 사용하고 지어내지 마세요.${body ? '' : ' (보고서 내용이 없으면 작성 요청에 적힌 내용만으로 구성하세요.)'}
4. 섹션 배지는 장·절 이름(예: 'Ⅳ. 목표모델 설계'). ${badge ? `사용자가 지정한 배지: '${badge}'를 그대로 사용하세요.` : '내용에 맞게 짧게 쓰세요.'}
5. 주석 및 출처는 '※ ' 로 시작. ${source ? `사용자가 지정한 출처: '${source}'를 포함하세요.` : '내용에 출처가 있으면 적고, 없으면 "※ 출처: 본 보고서 분석 결과"로 쓰세요.'}

[SVG 규칙 - 반드시 지킬 것]
- <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}"> 로 시작. width·height 속성은 쓰지 마세요.
- 사용 가능한 요소: rect, circle, ellipse, line, polyline, polygon, path, text, tspan, g, defs, marker, linearGradient, stop.
- 금지: script, foreignObject, image, 외부 링크(href), 이벤트 속성(onclick 등), CSS @import.
- 글꼴: font-family="${settings.font}, 'Malgun Gothic', sans-serif". 본문 글자 크기 22 이상, 제목급 28~34.
- 색상: 주색 ${p.primary}, 진한 색 ${p.dark}, 연한 바탕 ${p.light}, 회색 글자 ${p.gray}, 선 ${p.line}, 강조 ${p.accent}. 바탕은 흰색.
- 글자는 도형 밖으로 넘치지 않게 박스 폭에 맞춰 줄바꿈(tspan)하세요. 한 줄 최대 16자 정도.
- 화살표는 <marker>로 만든 화살촉을 쓰세요. 요소끼리 겹치지 않게 여백을 충분히 두세요.

[출력 형식 - 이 형식 외 다른 설명 금지]
슬라이드마다 아래 블록을 그대로 반복하고, 슬라이드 사이에는 '=====' 한 줄을 넣으세요.
[${LABELS.type}] (다이어그램 형태 이름)
[${LABELS.badge}] (섹션 배지)
[${LABELS.title}] (액션 타이틀)
[${LABELS.summary}]
• (요약 1)
• (요약 2)
[${LABELS.caption}] (그림 설명 한 줄)
[${LABELS.svg}]
<svg ...>...</svg>
[${LABELS.notes}] ※ (주석 및 출처)

[보고서 내용]
${body || '(없음 — 작성 요청만으로 작성)'}`;
}

// ─────────────────────────────────────────────────────────────────────────────
// 2) 응답 파싱
// ─────────────────────────────────────────────────────────────────────────────
/**
 * AI 응답 → 슬라이드 메타데이터 목록
 * @returns {Array<{slideType,badge,title,summary,caption,svg,notes}>}
 */
export function parseDiagramResponse(text) {
    const raw = String(text || '').replace(/\r\n/g, '\n');
    if (!raw.trim()) throw new ResponseParseError('AI 응답이 비어 있습니다.');
    // 코드 블록 표시 제거
    const cleaned = raw.replace(/```(?:svg|xml|html|markdown|md)?/gi, '');
    // 슬라이드 구분: '=====' 줄, 없으면 [슬라이드 유형] 라벨 기준
    let blocks = cleaned.split(/\n\s*={3,}\s*\n/).filter(b => b.trim());
    if (blocks.length <= 1) {
        const parts = cleaned.split(new RegExp(`(?=\\[\\s*${LABELS.type}\\s*\\])`)).filter(b => b.includes('<svg'));
        if (parts.length > 1) blocks = parts;
    }
    const slides = [];
    const errors = [];
    blocks.forEach((block, i) => {
        try {
            slides.push(parseBlock(block));
        } catch (e) {
            errors.push(`${i + 1}번째 블록: ${e.message}`);
        }
    });
    if (!slides.length) throw new ResponseParseError(errors.length ? errors.join(' / ') : '응답에서 슬라이드를 찾지 못했습니다.');
    return { slides, errors };
}

function labelValue(block, label, { multiline = false } = {}) {
    const re = new RegExp(`\\[\\s*${label}\\s*\\]\\s*([\\s\\S]*?)(?=\\n\\s*\\[\\s*(?:${Object.values(LABELS).join('|')})\\s*\\]|$)`);
    const m = block.match(re);
    if (!m) return null;
    const v = m[1].trim();
    return multiline ? v : v.split('\n').map(s => s.trim()).filter(Boolean).join(' ');
}

function parseBlock(block) {
    const svgMatch = block.match(/<svg[\s\S]*?<\/svg>/i);
    if (!svgMatch) throw new ResponseParseError('SVG 코드(<svg>…</svg>)를 찾지 못했습니다.');
    // SVG 안의 '[' 문자가 라벨 검색을 방해하지 않도록 SVG 를 빼고 라벨을 읽음
    const withoutSvg = block.replace(svgMatch[0], '');
    const title = labelValue(withoutSvg, LABELS.title);
    if (!title) throw new ResponseParseError(`필수 라벨 [${LABELS.title}]이 없습니다.`);
    return {
        slideType: labelValue(withoutSvg, LABELS.type) || '',
        badge: labelValue(withoutSvg, LABELS.badge) || '',
        title,
        summary: (labelValue(withoutSvg, LABELS.summary, { multiline: true }) || '').replace(/\n{2,}/g, '\n'),
        caption: labelValue(withoutSvg, LABELS.caption) || '',
        svg: svgMatch[0],
        notes: labelValue(withoutSvg, LABELS.notes, { multiline: true }) || ''
    };
}

// ─────────────────────────────────────────────────────────────────────────────
// 3) SVG 검증·정제
// ─────────────────────────────────────────────────────────────────────────────
const SVG_NS = 'http://www.w3.org/2000/svg';
const BLOCKED_TAGS = new Set(['script', 'foreignObject', 'iframe', 'object', 'embed', 'audio', 'video', 'image', 'use']);

/**
 * @returns {{svg: string, viewBox: {x,y,w,h}, warnings: string[]}}
 */
export function sanitizeSvg(svgText, settings = DEFAULT_SETTINGS) {
    const warnings = [];
    let src = String(svgText || '').trim();
    if (!/^<svg[\s>]/i.test(src)) {
        const m = src.match(/<svg[\s\S]*<\/svg>/i);
        if (!m) throw new SvgValidationError('<svg> 요소가 없습니다.');
        src = m[0];
    }
    if (!/xmlns\s*=\s*["']http:\/\/www\.w3\.org\/2000\/svg["']/.test(src)) src = src.replace(/^<svg/i, `<svg xmlns="${SVG_NS}"`);
    // XML에서 허용되지 않는 HTML 엔티티 보정
    src = src.replace(/&nbsp;/g, '&#160;').replace(/&(?!#?\w+;)/g, '&amp;');

    const doc = new DOMParser().parseFromString(src, 'image/svg+xml');
    const err = doc.getElementsByTagName('parsererror')[0];
    if (err) {
        const detail = (err.textContent || '').replace(/This page contains the following errors:/i, '').replace(/Below is a rendering[\s\S]*$/i, '').trim().split('\n')[0];
        throw new SvgValidationError(`SVG XML 문법 오류: ${detail.slice(0, 160)}`);
    }
    const root = doc.documentElement;
    if (!root || root.localName !== 'svg') throw new SvgValidationError('최상위 요소가 <svg>가 아닙니다.');

    // viewBox: 없으면 width·height로 만들고, 그것도 없으면 오류
    let vb = (root.getAttribute('viewBox') || '').trim().split(/[\s,]+/).map(Number);
    if (vb.length !== 4 || vb.some(n => !isFinite(n)) || vb[2] <= 0 || vb[3] <= 0) {
        const w = parseFloat(root.getAttribute('width'));
        const h = parseFloat(root.getAttribute('height'));
        if (w > 0 && h > 0) {
            vb = [0, 0, w, h];
            root.setAttribute('viewBox', vb.join(' '));
            warnings.push('viewBox가 없어 width·height로 만들었습니다.');
        } else {
            throw new SvgValidationError('viewBox가 없습니다 (width·height도 없음).');
        }
    }
    root.removeAttribute('width');
    root.removeAttribute('height');

    // 위험·외부 요소 제거
    let removed = 0;
    const all = Array.from(root.getElementsByTagName('*'));
    all.forEach(el => {
        if (BLOCKED_TAGS.has(el.localName)) { el.parentNode && el.parentNode.removeChild(el); removed++; return; }
        Array.from(el.attributes || []).forEach(a => {
            const name = a.name.toLowerCase();
            const val = String(a.value || '');
            if (name.startsWith('on')) { el.removeAttribute(a.name); removed++; }
            else if ((name === 'href' || name === 'xlink:href') && !val.startsWith('#')) { el.removeAttribute(a.name); removed++; }
            else if (/url\(\s*['"]?(?!#)/i.test(val)) { el.removeAttribute(a.name); removed++; }
        });
        if (el.localName === 'style') el.textContent = (el.textContent || '').replace(/@import[^;]*;?/gi, '');
    });
    if (removed) warnings.push(`보안상 허용되지 않는 요소·속성 ${removed}개를 제거했습니다.`);
    if (!root.getElementsByTagName('text').length) warnings.push('다이어그램에 글자(text)가 없습니다.');

    // 글꼴 지정이 없으면 기본 글꼴
    if (!root.getAttribute('font-family')) root.setAttribute('font-family', `${settings.font}, 'Malgun Gothic', sans-serif`);
    const svg = new XMLSerializer().serializeToString(root);
    return { svg, viewBox: { x: vb[0], y: vb[1], w: vb[2], h: vb[3] }, warnings };
}

// ─────────────────────────────────────────────────────────────────────────────
// 4) 고해상도 PNG 변환 (브라우저)
// ─────────────────────────────────────────────────────────────────────────────
/** @returns {Promise<{dataUrl: string, width: number, height: number}>} */
export async function svgToPng(svg, viewBox, widthPx = DEFAULT_SETTINGS.renderWidthPx) {
    const width = Math.round(widthPx);
    const height = Math.round(widthPx * (viewBox.h / viewBox.w));
    const url = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
    const img = await new Promise((resolve, reject) => {
        const im = new Image();
        im.onload = () => resolve(im);
        im.onerror = () => reject(new SvgValidationError('SVG를 이미지로 그리지 못했습니다 (브라우저가 해석할 수 없는 SVG).'));
        im.src = url;
    });
    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, width, height);
    ctx.drawImage(img, 0, 0, width, height);
    return { dataUrl: canvas.toDataURL('image/png'), width, height };
}

// ─────────────────────────────────────────────────────────────────────────────
// 5) AI 호출 (Gemini, 앱의 API 키·모델 대체 순서 사용)
// ─────────────────────────────────────────────────────────────────────────────
export async function requestDiagramFromGemini({ prompt, apiKey, onProgress }) {
    const keys = String(apiKey || '').split(',').map(k => k.trim()).filter(k => /^(AIza|AQ\.)/.test(k));
    if (!keys.length) throw new DiagramPipelineError('Gemini API 키가 없습니다. 우측 상단 설정에서 API 키를 등록하거나, 웹 AI 응답 붙여넣기를 사용하세요.');
    let lastErr = '';
    for (let mi = 0; mi < FALLBACK_MODELS.length; mi++) {
        const modelId = FALLBACK_MODELS[mi];
        for (let ki = 0; ki < keys.length; ki++) {
            onProgress?.(`AI 다이어그램 생성 중… (${modelId.split('/').pop()}${keys.length > 1 ? `, 키 ${ki + 1}/${keys.length}` : ''})`);
            const res = await fetch(`https://generativelanguage.googleapis.com/v1beta/${modelId}:generateContent`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'x-goog-api-key': keys[ki] },
                body: JSON.stringify({
                    contents: [{ role: 'user', parts: [{ text: prompt }] }],
                    generationConfig: { temperature: 0.4, maxOutputTokens: 16384 }
                })
            });
            if (res.ok) {
                const data = await res.json();
                const text = (data.candidates?.[0]?.content?.parts || []).map(p => p.text || '').join('');
                if (text.trim()) {
                    try {
                        const usage = JSON.parse(localStorage.getItem('gemini_model_usage') || '{}');
                        usage[modelId] = (usage[modelId] || 0) + 1;
                        localStorage.setItem('gemini_model_usage', JSON.stringify(usage));
                        window.dispatchEvent(new CustomEvent('gemini_usage_updated'));
                    } catch { /* 사용량 기록 실패는 무시 */ }
                    return text;
                }
                lastErr = '빈 응답';
                continue;
            }
            const errData = await res.json().catch(() => ({}));
            lastErr = errData.error?.message || res.statusText || String(res.status);
        }
    }
    throw new DiagramPipelineError(`AI 응답을 받지 못했습니다: ${lastErr}`);
}

// ─────────────────────────────────────────────────────────────────────────────
// 6) 보고서 슬라이드(PPTX) 조립
// ─────────────────────────────────────────────────────────────────────────────
const SLIDE_W = 10.83;
const SLIDE_H = 7.5;

/**
 * @param {Array<{badge,title,summary,caption,notes,png:{dataUrl,width,height}}>} slides
 * @param {{ fileName?: string, project?: string }} opts
 */
export async function buildDiagramPptx(slides, opts = {}) {
    const { project = '', settings = DEFAULT_SETTINGS } = opts;
    const pptx = new pptxgen();
    pptx.defineLayout({ name: 'ISP_A4', width: SLIDE_W, height: SLIDE_H });
    pptx.layout = 'ISP_A4';
    const p = settings.palette;
    const hex = (c) => c.replace('#', '');
    const F = settings.font;
    const FB = settings.fontBold;
    const M = 0.31;
    const W = SLIDE_W - M * 2;

    slides.forEach((s, i) => {
        const slide = pptx.addSlide();
        slide.background = { color: 'FFFFFF' };
        // 머리: 섹션 배지 · 사업명
        if (s.badge) {
            slide.addText(s.badge, {
                x: M, y: 0.2, w: Math.min(4.5, 0.25 + s.badge.length * 0.13), h: 0.28,
                fontFace: FB, fontSize: 10, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle',
                fill: { color: hex(p.dark) }, rectRadius: 0.06, shape: pptx.ShapeType.roundRect, margin: 0
            });
        }
        if (project) {
            slide.addText(project, { x: SLIDE_W - M - 3.6, y: 0.2, w: 3.6, h: 0.28, fontFace: F, fontSize: 9, color: '808080', align: 'right', valign: 'middle', margin: 0 });
        }
        // 액션 타이틀 + 밑줄
        slide.addText(s.title || '', { x: M, y: 0.55, w: W, h: 0.55, fontFace: FB, fontSize: 18, bold: true, color: '111111', valign: 'middle', margin: 0, fit: 'shrink' });
        slide.addShape(pptx.ShapeType.line, { x: M, y: 1.14, w: W, h: 0, line: { color: hex(p.primary), width: 1.5 } });
        // 핵심 요약 상자
        const summaryLines = String(s.summary || '').split('\n').map(t => t.trim()).filter(Boolean);
        const sumH = summaryLines.length ? Math.min(1.1, 0.18 + summaryLines.length * 0.24) : 0;
        if (summaryLines.length) {
            slide.addShape(pptx.ShapeType.rect, { x: M, y: 1.26, w: W, h: sumH, fill: { color: hex(p.light) }, line: { color: hex(p.light), width: 0 } });
            slide.addShape(pptx.ShapeType.rect, { x: M, y: 1.26, w: 0.06, h: sumH, fill: { color: hex(p.primary) }, line: { color: hex(p.primary), width: 0 } });
            slide.addText(summaryLines.map(t => ({ text: t.replace(/^[•·\-*]\s*/, ''), options: { bullet: { code: '2022' }, breakLine: true } })), {
                x: M + 0.15, y: 1.26, w: W - 0.25, h: sumH, fontFace: F, fontSize: 11, color: '262626', valign: 'middle', margin: 0.04, paraSpaceAfter: 2, fit: 'shrink'
            });
        }
        // 다이어그램 (비율 유지, 가운데)
        const top = 1.26 + (sumH ? sumH + 0.16 : 0.05);
        const capH = s.caption ? 0.3 : 0;
        const notesH = s.notes ? 0.42 : 0;
        const bottom = SLIDE_H - 0.45 - notesH - capH;
        if (s.png?.dataUrl) {
            const boxH = Math.max(1, bottom - top);
            const ratio = s.png.width / s.png.height;
            let w = W;
            let h = w / ratio;
            if (h > boxH) { h = boxH; w = h * ratio; }
            slide.addImage({ data: s.png.dataUrl, x: M + (W - w) / 2, y: top + (boxH - h) / 2, w, h });
        }
        // 캡션 · 주석
        if (s.caption) {
            slide.addText(`[그림] ${s.caption.replace(/^\[?그림\]?\s*[\d.-]*\s*/, '')}`, { x: M, y: bottom + 0.02, w: W, h: capH, fontFace: F, fontSize: 9, color: hex(p.gray), align: 'center', valign: 'middle', margin: 0 });
        }
        if (s.notes) {
            slide.addText(s.notes, { x: M, y: SLIDE_H - 0.45 - notesH, w: W, h: notesH, fontFace: F, fontSize: 8, color: '7F7F7F', valign: 'top', margin: 0, fit: 'shrink' });
        }
        // 바닥: 구분선 · 쪽 번호
        slide.addShape(pptx.ShapeType.line, { x: 0, y: SLIDE_H - 0.4, w: SLIDE_W, h: 0, line: { color: hex(p.line), width: 0.75 } });
        slide.addText(String(i + 1), { x: SLIDE_W / 2 - 0.5, y: SLIDE_H - 0.36, w: 1, h: 0.28, fontFace: F, fontSize: 9, color: '595959', align: 'center', valign: 'middle', margin: 0 });
    });
    return pptx.write({ outputType: 'blob' });
}

// '3-5, 8' → Set{3,4,5,8} (빈칸이면 null = 전체)
export function parseSlideRange(text) {
    const t = String(text || '').trim();
    if (!t) return null;
    const set = new Set();
    for (const part of t.split(/[,\s]+/).filter(Boolean)) {
        const m = part.match(/^(\d+)(?:\s*[-~]\s*(\d+))?$/);
        if (!m) throw new Error(`슬라이드 범위 '${part}'를 이해할 수 없습니다. 예: 3-7, 10`);
        const a = +m[1], b = m[2] ? +m[2] : a;
        for (let i = Math.min(a, b); i <= Math.max(a, b); i++) set.add(i);
    }
    return set;
}

// 추출 결과의 '[슬라이드 N]' 블록 중 범위에 든 것만 남김
export function pickSlides(text, range) {
    const blocks = String(text || '').split(/\n{2,}(?=\[슬라이드 \d+\])/);
    return blocks.filter(b => {
        const m = b.match(/^\[슬라이드 (\d+)\]/);
        return !range || (m && range.has(+m[1]));
    }).join('\n\n').trim();
}
