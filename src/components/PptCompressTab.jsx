import React, { useState, useRef } from 'react';
import { Minimize2, Upload, Loader2, FileDown, Trash2, ChevronDown, ChevronRight } from 'lucide-react';
import { COMPRESS_PRESETS, compressPptxImages, formatBytes } from '../utils/pptImageCompressor';
import { saveFileWithLocationPicker } from '../utils/pptExporter';

const panel = { background: 'rgba(0,0,0,0.2)', border: '1px solid var(--panel-border)', borderRadius: '12px', padding: '18px', display: 'flex', flexDirection: 'column', gap: '12px' };
const h3 = { margin: 0, fontSize: '15px', fontWeight: 700, color: 'var(--text-primary)' };
const muted = { fontSize: '12.5px', color: 'var(--text-secondary)', lineHeight: 1.6, margin: 0 };
const smallBtn = { display: 'inline-flex', alignItems: 'center', gap: '5px', padding: '6px 11px', fontSize: '12.5px', fontWeight: 600, borderRadius: '6px', border: '1px solid var(--panel-border)', background: 'rgba(255,255,255,0.04)', color: 'var(--text-primary)', cursor: 'pointer', fontFamily: 'inherit' };
const actionBtn = (enabled) => ({
    padding: '11px 18px', fontSize: '14px', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '8px', justifyContent: 'center',
    borderRadius: '8px', border: 'none', fontFamily: 'inherit', cursor: enabled ? 'pointer' : 'not-allowed',
    color: enabled ? '#fff' : 'var(--text-secondary)', background: enabled ? 'linear-gradient(135deg, #10b981, #047857)' : 'rgba(148,163,184,0.18)', opacity: enabled ? 1 : 0.7
});

const outName = (name) => name.replace(/\.pptx$/i, '') + '_용량축소.pptx';

export default function PptCompressTab({ setErrorMsg, setSuccessMsg }) {
    const [files, setFiles] = useState([]);
    const [presetId, setPresetId] = useState('screen');
    const [convertToJpg, setConvertToJpg] = useState(true);
    const [busy, setBusy] = useState(false);
    const [progress, setProgress] = useState('');
    const [results, setResults] = useState([]); // [{ name, beforeBytes, afterBytes, images, blob, error }]
    const [openDetail, setOpenDetail] = useState({});
    const [dragOver, setDragOver] = useState(false);
    const fileRef = useRef(null);

    const addFiles = (list) => {
        const picked = Array.from(list || []).filter(f => /\.pptx$/i.test(f.name));
        if (!picked.length) { setErrorMsg?.('PPTX 파일만 넣을 수 있습니다.'); return; }
        setFiles(prev => [...prev, ...picked.filter(f => !prev.some(p => p.name === f.name && p.size === f.size))]);
        setResults([]);
        if (fileRef.current) fileRef.current.value = '';
    };

    const run = async () => {
        const preset = COMPRESS_PRESETS.find(p => p.id === presetId);
        setBusy(true); setResults([]); setErrorMsg?.(null); setSuccessMsg?.(null);
        const out = [];
        for (let i = 0; i < files.length; i++) {
            const f = files[i];
            try {
                const r = await compressPptxImages(f, {
                    dpi: preset.dpi, quality: preset.quality, convertToJpg,
                    onProgress: (d, t, n) => setProgress(`(${i + 1}/${files.length}) ${f.name} — 그림 ${Math.min(d + 1, t)}/${t}${n ? ` · ${n}` : ''}`)
                });
                out.push({ name: f.name, ...r });
            } catch (e) {
                const msg = e?.name === 'NotReadableError' ? '파일을 넣은 뒤 원본이 바뀌어 읽을 수 없습니다. 목록에서 지우고 다시 넣어 주세요.' : (e.message || String(e));
                out.push({ name: f.name, error: msg, beforeBytes: f.size });
            }
            setResults([...out]);
        }
        setProgress('');
        setBusy(false);
        const ok = out.filter(r => !r.error);
        const saved = ok.reduce((n, r) => n + Math.max(0, r.beforeBytes - r.afterBytes), 0);
        if (ok.length) setSuccessMsg?.(`${ok.length}개 파일 처리 완료 — 모두 ${formatBytes(saved)} 줄였습니다. 아래에서 내려받으세요.`);
    };

    const download = async (r) => {
        await saveFileWithLocationPicker(r.blob, outName(r.name));
    };

    return (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
            <div style={{ display: 'flex', alignItems: 'flex-start', gap: '10px' }}>
                <Minimize2 size={20} color="#10b981" style={{ marginTop: 2 }} />
                <p style={muted}>
                    용량이 큰 산출물의 <strong>그림을 슬라이드에 보이는 크기에 맞춰 줄이고 다시 압축</strong>해 파일 크기를 줄입니다.
                    글자·표·도형·애니메이션은 그대로 두고 그림만 바꾸며, 줄여도 이득이 없는 그림은 손대지 않습니다.
                </p>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(320px, 1fr))', gap: '16px' }}>
                <section
                    data-testid="compress-dropzone"
                    style={{ ...panel, ...(dragOver ? { borderColor: '#10b981', boxShadow: '0 0 0 2px rgba(16,185,129,0.35)' } : {}) }}
                    onDragOver={e => { e.preventDefault(); setDragOver(true); }}
                    onDragLeave={e => { if (!e.currentTarget.contains(e.relatedTarget)) setDragOver(false); }}
                    onDrop={e => { e.preventDefault(); setDragOver(false); addFiles(e.dataTransfer.files); }}
                >
                    <h3 style={h3}>① 산출물 PPT</h3>
                    <input ref={fileRef} type="file" accept=".pptx" multiple hidden data-testid="compress-input" onChange={e => addFiles(e.target.files)} />
                    <button type="button" onClick={() => fileRef.current?.click()} style={{ ...smallBtn, padding: '10px 14px', justifyContent: 'center', borderStyle: 'dashed' }}>
                        <Upload size={15} /> PPTX 선택 또는 이 영역에 끌어다 놓기 (여러 개 가능)
                    </button>
                    {files.length > 0 && (
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                            {files.map((f, i) => (
                                <div key={i} style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '8px', fontSize: '12.5px', padding: '6px 8px', borderRadius: '6px', background: 'rgba(255,255,255,0.03)' }}>
                                    <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={f.name}>{f.name}</span>
                                    <span style={{ display: 'flex', alignItems: 'center', gap: '8px', flexShrink: 0 }}>
                                        <strong>{formatBytes(f.size)}</strong>
                                        <button type="button" disabled={busy} onClick={() => { setFiles(prev => prev.filter((_, j) => j !== i)); setResults([]); }} style={{ ...smallBtn, padding: '3px 6px' }} title="빼기"><Trash2 size={12} /></button>
                                    </span>
                                </div>
                            ))}
                        </div>
                    )}
                </section>

                <section style={panel}>
                    <h3 style={h3}>② 줄이는 정도</h3>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                        {COMPRESS_PRESETS.map(p => (
                            <label key={p.id} style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '13px', cursor: 'pointer', padding: '8px 10px', borderRadius: '8px', border: `1px solid ${presetId === p.id ? '#10b981' : 'var(--panel-border)'}`, background: presetId === p.id ? 'rgba(16,185,129,0.08)' : 'transparent' }}>
                                <input type="radio" name="compress-preset" data-testid={`preset-${p.id}`} checked={presetId === p.id} onChange={() => setPresetId(p.id)} style={{ accentColor: '#10b981' }} />
                                <span style={{ fontWeight: 700, color: 'var(--text-primary)' }}>{p.label}</span>
                                <span style={{ color: 'var(--text-secondary)', fontSize: '12px' }}>{p.desc}</span>
                            </label>
                        ))}
                    </div>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '12.5px', color: 'var(--text-secondary)', cursor: 'pointer' }}>
                        <input type="checkbox" checked={convertToJpg} onChange={e => setConvertToJpg(e.target.checked)} style={{ accentColor: '#10b981' }} />
                        투명하지 않은 PNG·BMP는 JPG가 훨씬 작을 때 JPG로 바꾸기
                    </label>
                </section>

                <section style={panel}>
                    <h3 style={h3}>③ 실행</h3>
                    <button type="button" data-testid="compress-run" disabled={!files.length || busy} onClick={run} style={actionBtn(files.length > 0 && !busy)}>
                        {busy ? <><Loader2 size={16} className="animate-spin" /> 줄이는 중…</> : <><Minimize2 size={16} /> 용량 줄이기</>}
                    </button>
                    {progress && <span style={{ fontSize: '12px', color: 'var(--text-secondary)' }}>{progress}</span>}
                    <p style={{ ...muted, fontSize: '12px' }}>결과는 원본 이름 뒤에 '_용량축소'를 붙여 저장합니다. 원본 파일은 바뀌지 않습니다.</p>
                </section>
            </div>

            {results.length > 0 && (
                <section style={panel} data-testid="compress-results">
                    <h3 style={h3}>결과</h3>
                    {results.map((r, i) => {
                        const pct = r.error ? 0 : Math.max(0, Math.round((1 - r.afterBytes / r.beforeBytes) * 100));
                        const changed = r.images ? r.images.filter(x => x.afterBytes < x.beforeBytes) : [];
                        return (
                            <div key={i} data-testid="compress-result" style={{ border: '1px solid var(--panel-border)', borderRadius: '10px', padding: '12px 14px', display: 'flex', flexDirection: 'column', gap: '8px' }}>
                                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '10px', flexWrap: 'wrap' }}>
                                    <span style={{ fontWeight: 700, fontSize: '13.5px' }}>{r.name}</span>
                                    {r.error ? (
                                        <span style={{ color: '#ef4444', fontSize: '12.5px' }}>{r.error}</span>
                                    ) : (
                                        <span style={{ display: 'flex', alignItems: 'center', gap: '10px', fontSize: '13px' }}>
                                            <span>{formatBytes(r.beforeBytes)} → <strong style={{ color: '#10b981' }}>{formatBytes(r.afterBytes)}</strong></span>
                                            <span style={{ fontWeight: 800, color: pct > 0 ? '#10b981' : 'var(--text-secondary)' }} data-testid="compress-pct">{pct > 0 ? `${pct}% 감소` : '줄일 그림 없음'}</span>
                                            <button type="button" data-testid="compress-download" onClick={() => download(r)} style={{ ...smallBtn, background: 'rgba(16,185,129,0.15)', borderColor: '#10b981' }}><FileDown size={13} /> 내려받기</button>
                                        </span>
                                    )}
                                </div>
                                {!r.error && (
                                    <>
                                        <button type="button" onClick={() => setOpenDetail(o => ({ ...o, [i]: !o[i] }))} style={{ ...smallBtn, alignSelf: 'flex-start', border: 'none', background: 'transparent', padding: 0, color: 'var(--text-secondary)' }}>
                                            {openDetail[i] ? <ChevronDown size={13} /> : <ChevronRight size={13} />} 그림 {r.images.length}개 중 {changed.length}개 줄임 (자세히)
                                        </button>
                                        {openDetail[i] && (
                                            <div style={{ overflowX: 'auto' }}>
                                                <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px', textAlign: 'left' }}>
                                                    <thead>
                                                        <tr style={{ color: 'var(--text-secondary)', borderBottom: '1px solid var(--panel-border)' }}>
                                                            <th style={{ padding: '6px' }}>그림</th><th style={{ padding: '6px' }}>처리</th><th style={{ padding: '6px' }}>크기(px)</th><th style={{ padding: '6px' }}>용량</th><th style={{ padding: '6px' }}>비고</th>
                                                        </tr>
                                                    </thead>
                                                    <tbody>
                                                        {[...r.images].sort((a, b) => (b.beforeBytes - b.afterBytes) - (a.beforeBytes - a.afterBytes)).map((x, k) => (
                                                            <tr key={k} style={{ borderBottom: '1px solid var(--panel-border)' }}>
                                                                <td style={{ padding: '6px' }}>{x.name}{x.newName ? ` → ${x.newName}` : ''}</td>
                                                                <td style={{ padding: '6px', color: x.afterBytes < x.beforeBytes ? '#10b981' : 'var(--text-secondary)', fontWeight: 700 }}>{x.action}</td>
                                                                <td style={{ padding: '6px' }}>{x.fromW ? `${x.fromW}×${x.fromH}${x.toW && (x.toW !== x.fromW) ? ` → ${x.toW}×${x.toH}` : ''}` : '-'}</td>
                                                                <td style={{ padding: '6px' }}>{formatBytes(x.beforeBytes)}{x.afterBytes < x.beforeBytes ? ` → ${formatBytes(x.afterBytes)}` : ''}</td>
                                                                <td style={{ padding: '6px', color: 'var(--text-secondary)' }}>{x.reason}</td>
                                                            </tr>
                                                        ))}
                                                    </tbody>
                                                </table>
                                            </div>
                                        )}
                                    </>
                                )}
                            </div>
                        );
                    })}
                </section>
            )}
        </div>
    );
}
