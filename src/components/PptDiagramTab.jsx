import React, { useState, useRef } from 'react';
import { saveAs } from 'file-saver';
import { Workflow, Sparkles, ClipboardCopy, ClipboardPaste, FileDown, Loader2, AlertTriangle, Trash2, RefreshCw, Image as ImageIcon, Code2, Upload, FileText, X } from 'lucide-react';
import { extractTextFromPPTX } from '../utils/fileExtractor';
import {
    DIAGRAM_TYPES, DEFAULT_SETTINGS, buildDiagramPrompt, parseDiagramResponse, sanitizeSvg, svgToPng,
    requestDiagramFromGemini, buildDiagramPptx, parseSlideRange, pickSlides
} from '../utils/pptDiagramGenerator';

const panel = { background: 'rgba(0,0,0,0.2)', border: '1px solid var(--panel-border)', borderRadius: '12px', padding: '18px', display: 'flex', flexDirection: 'column', gap: '12px' };
const h3 = { margin: 0, fontSize: '15px', fontWeight: 700, color: 'var(--text-primary)' };
const muted = { fontSize: '12.5px', color: 'var(--text-secondary)', lineHeight: 1.6, margin: 0 };
const input = { background: 'rgba(0,0,0,0.3)', border: '1px solid var(--panel-border)', borderRadius: '6px', color: 'var(--text-primary)', padding: '7px 9px', fontSize: '13px', fontFamily: 'inherit', width: '100%', boxSizing: 'border-box' };
const label = { display: 'flex', flexDirection: 'column', gap: '4px', fontSize: '12.5px', color: 'var(--text-secondary)' };
const actionBtn = (enabled, from = '#0ea5e9', to = '#0369a1') => ({
    padding: '10px 16px', fontSize: '13.5px', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '8px', justifyContent: 'center',
    borderRadius: '8px', border: 'none', fontFamily: 'inherit', cursor: enabled ? 'pointer' : 'not-allowed',
    color: enabled ? '#fff' : 'var(--text-secondary)', background: enabled ? `linear-gradient(135deg, ${from}, ${to})` : 'rgba(148,163,184,0.18)', opacity: enabled ? 1 : 0.7
});
const smallBtn = { display: 'inline-flex', alignItems: 'center', gap: '5px', padding: '5px 10px', fontSize: '12px', fontWeight: 600, borderRadius: '6px', border: '1px solid var(--panel-border)', background: 'rgba(255,255,255,0.04)', color: 'var(--text-primary)', cursor: 'pointer', fontFamily: 'inherit' };

// AI 응답의 슬라이드 하나 → 검증·PNG 변환까지 마친 상태
async function renderSlide(meta) {
    try {
        const { svg, viewBox, warnings } = sanitizeSvg(meta.svg);
        const png = await svgToPng(svg, viewBox, DEFAULT_SETTINGS.renderWidthPx);
        return { ...meta, svg, viewBox, png, warnings, error: null };
    } catch (e) {
        return { ...meta, png: null, warnings: [], error: e.message };
    }
}

export default function PptDiagramTab({ apiKey, setErrorMsg, setSuccessMsg }) {
    const [mode, setMode] = useState('ai'); // ai | paste
    const [content, setContent] = useState('');
    const [request, setRequest] = useState('');
    const [diagramType, setDiagramType] = useState('auto');
    const [slideCount, setSlideCount] = useState(1);
    const [badge, setBadge] = useState('');
    const [source, setSource] = useState('');
    const [project, setProject] = useState('공공의료 AI 정보화전략계획(ISP) 수립');
    const [pasted, setPasted] = useState('');
    const [slides, setSlides] = useState([]);
    const [busy, setBusy] = useState('');
    const [notices, setNotices] = useState([]);
    const [codeOpen, setCodeOpen] = useState({});
    const [pptFiles, setPptFiles] = useState([]); // [{ name, pages, used }]
    const [slideRange, setSlideRange] = useState('');
    const [dragOver, setDragOver] = useState(false);
    const [pptBusy, setPptBusy] = useState(false);
    const fileRef = useRef(null);

    const loadPpt = async (fileList) => {
        const files = Array.from(fileList || []).filter(f => /\.pptx$/i.test(f.name));
        if (!files.length) { setErrorMsg?.('PPTX 파일만 넣을 수 있습니다. (.ppt는 PowerPoint에서 .pptx로 저장 후 사용)'); return; }
        let range;
        try { range = parseSlideRange(slideRange); } catch (e) { setErrorMsg?.(e.message); return; }
        setPptBusy(true);
        const added = [], parts = [];
        try {
            for (const f of files) {
                const r = await extractTextFromPPTX(f);
                const picked = pickSlides(r.text, range);
                const used = (picked.match(/^\[슬라이드 \d+\]/gm) || []).length;
                added.push({ name: f.name, pages: r.pages, used });
                if (picked) parts.push(`[파일: ${f.name}]\n${picked}`);
            }
            if (!parts.length) { setErrorMsg?.('지정한 슬라이드 범위에서 텍스트를 찾지 못했습니다.'); return; }
            setContent(prev => [prev.trim(), ...parts].filter(Boolean).join('\n\n'));
            setPptFiles(prev => [...prev, ...added]);
            setSuccessMsg?.(`PPT ${added.length}개에서 슬라이드 ${added.reduce((n, a) => n + a.used, 0)}장의 내용을 불러왔습니다.`);
        } catch (e) {
            setErrorMsg?.(`PPT 읽기 실패: ${e.message}`);
        } finally {
            setPptBusy(false);
            if (fileRef.current) fileRef.current.value = '';
        }
    };

    const resetMsg = () => { setErrorMsg?.(null); setSuccessMsg?.(null); };
    const prompt = () => buildDiagramPrompt({ content, request, diagramType, slideCount, badge: badge.trim(), source: source.trim() });

    const ingest = async (responseText) => {
        const { slides: metas, errors } = parseDiagramResponse(responseText);
        const rendered = [];
        for (const m of metas) rendered.push(await renderSlide({ ...m, badge: badge.trim() || m.badge }));
        setSlides(rendered);
        const bad = rendered.filter(s => s.error).length;
        setNotices([...errors, ...(bad ? [`${bad}개 슬라이드의 SVG를 그리지 못했습니다. 아래에서 SVG 코드를 고치거나 다시 생성해 주세요.`] : [])]);
        setSuccessMsg?.(`다이어그램 슬라이드 ${rendered.length}장을 만들었습니다${bad ? ` (오류 ${bad}장)` : ''}. 확인·수정 후 PPT로 내려받으세요.`);
    };

    const generate = async () => {
        resetMsg();
        setNotices([]);
        setBusy('AI 다이어그램 생성 준비 중…');
        try {
            const text = await requestDiagramFromGemini({ prompt: prompt(), apiKey, onProgress: setBusy });
            setBusy('SVG 검증·이미지 변환 중…');
            await ingest(text);
        } catch (e) {
            console.error(e);
            setErrorMsg?.(`다이어그램 생성 실패: ${e.message}`);
        } finally {
            setBusy('');
        }
    };

    const applyPasted = async () => {
        resetMsg();
        setNotices([]);
        setBusy('붙여넣은 응답 분석 중…');
        try { await ingest(pasted); } catch (e) { setErrorMsg?.(`응답 분석 실패: ${e.message}`); } finally { setBusy(''); }
    };

    const copyPrompt = async () => {
        try {
            await navigator.clipboard.writeText(prompt());
            setSuccessMsg?.('AI 지시문을 복사했습니다. Gemini·Claude 등 웹 AI에 붙여넣고, 받은 응답을 아래에 붙여넣어 주세요.');
        } catch {
            setErrorMsg?.('클립보드 복사에 실패했습니다. 브라우저 권한을 확인해 주세요.');
        }
    };

    const patch = (i, p) => setSlides(prev => prev.map((s, k) => (k === i ? { ...s, ...p } : s)));
    const rerender = async (i) => {
        const r = await renderSlide(slides[i]);
        patch(i, r);
    };

    const download = async () => {
        resetMsg();
        const ok = slides.filter(s => s.png);
        if (!ok.length) { setErrorMsg?.('내려받을 수 있는 슬라이드가 없습니다.'); return; }
        setBusy('PPT 만드는 중…');
        try {
            const blob = await buildDiagramPptx(ok, { project: project.trim() });
            const d = new Date();
            const stamp = `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}`;
            saveAs(blob, `다이어그램_보고서_${stamp}.pptx`);
            setSuccessMsg?.(`다이어그램 보고서 ${ok.length}장을 PPT로 내려받았습니다.${ok.length < slides.length ? ` (오류 슬라이드 ${slides.length - ok.length}장 제외)` : ''}`);
        } catch (e) {
            setErrorMsg?.(`PPT 생성 실패: ${e.message}`);
        } finally {
            setBusy('');
        }
    };

    const canGenerate = (content.trim().length > 10 || request.trim().length > 10) && !busy;
    const hasKey = /(AIza|AQ\.)/.test(String(apiKey || ''));

    return (
        <div className="animate-fade-in" style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
            <div style={{ display: 'flex', alignItems: 'flex-start', gap: '10px' }}>
                <Workflow size={20} color="#0ea5e9" style={{ marginTop: 2 }} />
                <p style={muted}>
                    보고서 내용을 넣으면 AI가 슬라이드마다 <strong>액션 타이틀 · 핵심 요약 · 다이어그램(SVG) · 캡션 · 주석/출처</strong>를 만들고,
                    SVG를 검증·정제해 고해상도 이미지(2400px)로 바꾼 뒤 ISP 보고서 형식의 PPT로 조립합니다.
                </p>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(340px, 1fr))', gap: '16px' }}>
                <section style={{ ...panel, ...(dragOver ? { borderColor: '#f97316', boxShadow: '0 0 0 2px rgba(249,115,22,0.35)' } : {}) }}
                    data-testid="diagram-dropzone"
                    onDragOver={e => { e.preventDefault(); setDragOver(true); }}
                    onDragLeave={e => { if (!e.currentTarget.contains(e.relatedTarget)) setDragOver(false); }}
                    onDrop={e => { e.preventDefault(); setDragOver(false); loadPpt(e.dataTransfer.files); }}>
                    <h3 style={h3}>① 보고서 내용</h3>
                    <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: '8px' }}>
                        <input ref={fileRef} type="file" accept=".pptx" multiple hidden data-testid="diagram-ppt-input" onChange={e => loadPpt(e.target.files)} />
                        <button type="button" data-testid="diagram-ppt-upload" onClick={() => fileRef.current?.click()} disabled={pptBusy}
                            style={{ ...smallBtn, padding: '7px 12px', cursor: pptBusy ? 'wait' : 'pointer' }}>
                            {pptBusy ? <Loader2 size={14} className="animate-spin" /> : <Upload size={14} />} 관련 PPT 불러오기
                        </button>
                        <label style={{ ...label, flexDirection: 'row', alignItems: 'center', gap: '6px' }}>슬라이드
                            <input data-testid="diagram-ppt-range" value={slideRange} onChange={e => setSlideRange(e.target.value)} placeholder="전체 (예: 3-7, 10)"
                                style={{ ...input, width: '150px', padding: '5px 8px' }} />
                        </label>
                    </div>
                    <p style={{ ...muted, fontSize: '12px' }}>PPTX를 이 영역에 끌어다 놓거나 버튼으로 고르면 슬라이드 글자를 아래 칸에 넣습니다. 넣은 뒤 필요 없는 부분은 지우거나 고치세요.</p>
                    {pptFiles.length > 0 && (
                        <div data-testid="diagram-ppt-list" style={{ display: 'flex', flexWrap: 'wrap', gap: '6px' }}>
                            {pptFiles.map((f, i) => (
                                <span key={i} style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', fontSize: '12px', padding: '3px 8px', borderRadius: '999px', background: 'rgba(14,165,233,0.12)', color: 'var(--text-primary)' }}>
                                    <FileText size={12} /> {f.name} · {f.used}/{f.pages}장
                                </span>
                            ))}
                            <button type="button" style={{ ...smallBtn, padding: '2px 8px' }} onClick={() => { setPptFiles([]); setContent(''); }}><X size={12} /> 모두 비우기</button>
                        </div>
                    )}
                    <textarea data-testid="diagram-content" value={content} onChange={e => setContent(e.target.value)} rows={12}
                        placeholder={'다이어그램으로 표현할 보고서 내용(절·항 본문, 과제 설명, 추진 단계 등)을 붙여넣거나, 위에서 관련 PPT를 불러오세요.'}
                        style={{ ...input, resize: 'vertical', lineHeight: 1.6 }} />
                    <span style={{ fontSize: '12px', color: 'var(--text-secondary)' }}>{content.length.toLocaleString()}자</span>
                    <label style={{ ...label, marginTop: '4px' }}>
                        <span style={{ fontWeight: 700, color: 'var(--text-primary)', fontSize: '13px' }}>다이어그램 작성 요청</span>
                        <textarea data-testid="diagram-request" value={request} onChange={e => setRequest(e.target.value)} rows={4}
                            placeholder={'어떤 내용을 어떻게 그릴지 적어 주세요.\n예) 첨부 PPT의 3단계 이행 로드맵을 연도별 타임라인으로 그려줘\n예) 현행 문제점 5개와 개선 방향을 As-Is/To-Be로 대비해줘\n예) 목표 아키텍처를 채널·서비스·데이터·인프라 4계층으로, 공통 데이터 허브를 강조해줘'}
                            style={{ ...input, resize: 'vertical', lineHeight: 1.6, borderColor: request.trim() ? '#0ea5e9' : undefined }} />
                        <span style={{ fontSize: '12px' }}>요청을 적으면 AI가 위 내용 중 관련 부분만 골라 요청대로 그립니다. 다이어그램 형태보다 요청이 우선합니다.</span>
                    </label>
                </section>

                <section style={panel}>
                    <h3 style={h3}>② 다이어그램 설정</h3>
                    <label style={label}>다이어그램 형태
                        <select data-testid="diagram-type" value={diagramType} onChange={e => setDiagramType(e.target.value)} style={{ ...input, height: '36px' }}>
                            {DIAGRAM_TYPES.map(t => <option key={t.id} value={t.id}>{t.label}</option>)}
                        </select>
                    </label>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '10px' }}>
                        <label style={label}>슬라이드 수
                            <select value={slideCount} onChange={e => setSlideCount(Number(e.target.value))} style={{ ...input, height: '36px' }}>
                                {[1, 2, 3, 4, 5].map(n => <option key={n} value={n}>{n}장</option>)}
                            </select>
                        </label>
                        <label style={label}>섹션 배지 (선택)
                            <input value={badge} onChange={e => setBadge(e.target.value)} placeholder="예: Ⅳ. 목표모델 설계" style={input} />
                        </label>
                    </div>
                    <label style={label}>출처 (선택)
                        <input value={source} onChange={e => setSource(e.target.value)} placeholder="예: 보건복지부, 「공공보건의료 기본계획」(2026)" style={input} />
                    </label>
                    <label style={label}>사업명 (슬라이드 오른쪽 위)
                        <input value={project} onChange={e => setProject(e.target.value)} style={input} />
                    </label>
                </section>

                <section style={panel}>
                    <h3 style={h3}>③ 생성</h3>
                    <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                        {[['ai', 'AI 자동 생성'], ['paste', '웹 AI 응답 붙여넣기']].map(([k, t]) => (
                            <button key={k} type="button" data-testid={`diagram-mode-${k}`} onClick={() => setMode(k)}
                                style={{ fontFamily: 'inherit', padding: '7px 12px', borderRadius: '8px', fontSize: '12.5px', fontWeight: 700, cursor: 'pointer', border: `1px solid ${mode === k ? '#0ea5e9' : 'var(--panel-border)'}`, background: mode === k ? 'rgba(14,165,233,0.14)' : 'transparent', color: mode === k ? '#38bdf8' : 'var(--text-secondary)' }}>
                                {t}
                            </button>
                        ))}
                    </div>
                    {mode === 'ai' ? (
                        <>
                            <p style={muted}>앱에 등록된 Gemini API 키로 생성합니다.{!hasKey && <span style={{ color: '#fbbf24' }}> 등록된 키가 없습니다 — 우측 상단 설정에서 등록하거나 '웹 AI 응답 붙여넣기'를 쓰세요.</span>}</p>
                            <button type="button" data-testid="diagram-generate" disabled={!canGenerate} onClick={generate} style={actionBtn(canGenerate)}>
                                {busy ? <><Loader2 size={15} className="animate-spin" /> {busy}</> : <><Sparkles size={16} /> AI 다이어그램 생성</>}
                            </button>
                        </>
                    ) : (
                        <>
                            <p style={muted}>1) 지시문을 복사해 웹 AI(Gemini·Claude 등)에 붙여넣고 2) 받은 응답 전체를 아래에 붙여넣으세요.</p>
                            <button type="button" disabled={!canGenerate} onClick={copyPrompt} style={{ ...smallBtn, justifyContent: 'center', padding: '8px 12px', opacity: canGenerate ? 1 : 0.5, cursor: canGenerate ? 'pointer' : 'not-allowed' }}>
                                <ClipboardCopy size={14} /> AI 지시문 복사
                            </button>
                            <textarea data-testid="diagram-paste" value={pasted} onChange={e => setPasted(e.target.value)} rows={6} placeholder="[액션 타이틀] … [SVG] <svg …>…</svg> … 형식의 AI 응답을 붙여넣으세요." style={{ ...input, resize: 'vertical', fontFamily: 'monospace', fontSize: '12px' }} />
                            <button type="button" data-testid="diagram-apply-paste" disabled={!pasted.trim() || !!busy} onClick={applyPasted} style={actionBtn(!!pasted.trim() && !busy)}>
                                {busy ? <><Loader2 size={15} className="animate-spin" /> {busy}</> : <><ClipboardPaste size={16} /> 응답으로 슬라이드 만들기</>}
                            </button>
                        </>
                    )}
                    <button type="button" data-testid="diagram-download" disabled={!slides.some(s => s.png) || !!busy} onClick={download}
                        style={actionBtn(slides.some(s => s.png) && !busy, '#10b981', '#059669')}>
                        <FileDown size={16} /> 보고서 PPT 내려받기{slides.length ? ` (${slides.filter(s => s.png).length}장)` : ''}
                    </button>
                    {notices.map((n, i) => (
                        <span key={i} style={{ fontSize: '12px', color: '#fbbf24', display: 'flex', gap: '6px' }}><AlertTriangle size={13} style={{ flex: 'none', marginTop: 2 }} />{n}</span>
                    ))}
                </section>
            </div>

            {slides.length > 0 && (
                <section style={{ ...panel }} data-testid="diagram-preview">
                    <h3 style={h3}>미리보기 · 편집 ({slides.length}장)</h3>
                    {slides.map((s, i) => (
                        <div key={i} data-testid="diagram-slide" style={{ border: '1px solid var(--panel-border)', borderRadius: '10px', padding: '14px', display: 'grid', gridTemplateColumns: 'minmax(280px, 1.3fr) minmax(260px, 1fr)', gap: '14px' }}>
                            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                                <div style={{ background: '#fff', borderRadius: '6px', minHeight: '180px', display: 'flex', alignItems: 'center', justifyContent: 'center', overflow: 'hidden' }}>
                                    {s.png ? <img alt={s.caption || s.title} src={s.png.dataUrl} style={{ width: '100%', display: 'block' }} />
                                        : <span style={{ color: '#b91c1c', fontSize: '13px', padding: '16px' }}><AlertTriangle size={14} /> {s.error}</span>}
                                </div>
                                {s.warnings?.map((w, k) => <span key={k} style={{ fontSize: '11.5px', color: '#fbbf24' }}>⚠ {w}</span>)}
                                <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                                    <button type="button" style={smallBtn} onClick={() => setCodeOpen(o => ({ ...o, [i]: !o[i] }))}><Code2 size={13} /> SVG 코드</button>
                                    {s.png && <button type="button" style={smallBtn} onClick={() => saveAs(new Blob([s.svg], { type: 'image/svg+xml' }), `다이어그램_${i + 1}.svg`)}><FileDown size={13} /> SVG</button>}
                                    {s.png && <button type="button" style={smallBtn} onClick={() => fetch(s.png.dataUrl).then(r => r.blob()).then(b => saveAs(b, `다이어그램_${i + 1}.png`))}><ImageIcon size={13} /> PNG</button>}
                                    <button type="button" style={{ ...smallBtn, color: '#f87171' }} onClick={() => setSlides(prev => prev.filter((_, k) => k !== i))}><Trash2 size={13} /> 삭제</button>
                                </div>
                                {codeOpen[i] && (
                                    <>
                                        <textarea value={s.svg} onChange={e => patch(i, { svg: e.target.value })} rows={10} style={{ ...input, fontFamily: 'monospace', fontSize: '11.5px' }} />
                                        <button type="button" style={smallBtn} onClick={() => rerender(i)}><RefreshCw size={13} /> 고친 SVG 다시 검증·변환</button>
                                    </>
                                )}
                            </div>
                            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                                <span style={{ fontSize: '12px', color: '#38bdf8', fontWeight: 700 }}>{i + 1}장 · {s.slideType || '다이어그램'}</span>
                                <label style={label}>섹션 배지<input value={s.badge} onChange={e => patch(i, { badge: e.target.value })} style={input} /></label>
                                <label style={label}>액션 타이틀<input value={s.title} onChange={e => patch(i, { title: e.target.value })} style={{ ...input, fontWeight: 700 }} /></label>
                                <label style={label}>핵심 요약<textarea value={s.summary} onChange={e => patch(i, { summary: e.target.value })} rows={3} style={input} /></label>
                                <label style={label}>다이어그램 캡션<input value={s.caption} onChange={e => patch(i, { caption: e.target.value })} style={input} /></label>
                                <label style={label}>주석 및 출처<textarea value={s.notes} onChange={e => patch(i, { notes: e.target.value })} rows={2} style={input} /></label>
                            </div>
                        </div>
                    ))}
                </section>
            )}
        </div>
    );
}
