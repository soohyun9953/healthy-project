// ─────────────────────────────────────────────────────────────────────────────
// PPT 용량 줄이기: 슬라이드에 실제로 보이는 크기에 맞춰 그림(ppt/media)을 줄이고 다시 압축
//  1) 슬라이드·레이아웃·마스터·노트에서 그림이 놓인 크기(자르기·그룹 배율 반영)를 모아 그림별 최대 표시 크기 계산
//  2) 표시 크기 × 목표 해상도(dpi)보다 큰 그림만 줄임
//  3) JPG는 JPG로, 투명한 PNG는 PNG로, 불투명 PNG·BMP는 JPG가 훨씬 작을 때만 JPG로 변환(파일명·연결 정보 갱신)
//  4) 새 그림이 원본보다 작을 때만 교체 → 화질 손실 없이 줄일 수 없는 그림은 그대로 둠
// ─────────────────────────────────────────────────────────────────────────────
import JSZip from 'jszip';

export const COMPRESS_PRESETS = [
    { id: 'email', label: '이메일·웹 (96 dpi)', dpi: 96, quality: 0.72, desc: '가장 작게. 화면으로만 볼 때' },
    { id: 'screen', label: '화면·발표 (150 dpi)', dpi: 150, quality: 0.82, desc: '권장. 화면·빔프로젝터에서 선명' },
    { id: 'print', label: '인쇄 (220 dpi)', dpi: 220, quality: 0.88, desc: '인쇄물 품질 유지, 줄어드는 양은 적음' }
];

const EMU_PER_INCH = 914400;
const IMAGE_EXT = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', bmp: 'image/bmp' };
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const extOf = (p) => (p.split('.').pop() || '').toLowerCase();
const dirOf = (p) => p.slice(0, p.lastIndexOf('/') + 1);
const relsPathOf = (part) => `${dirOf(part)}_rels/${part.slice(part.lastIndexOf('/') + 1)}.rels`;

// 관계 대상 경로를 zip 안 절대 경로로
function resolveTarget(basePart, target) {
    if (!target) return null;
    if (target.startsWith('/')) return target.slice(1);
    const parts = (dirOf(basePart) + target).split('/');
    const out = [];
    for (const seg of parts) {
        if (seg === '..') out.pop();
        else if (seg && seg !== '.') out.push(seg);
    }
    return out.join('/');
}

const intAttr = (el, name) => {
    const v = el ? el.getAttribute(name) : null;
    return v === null || v === undefined ? null : parseInt(v, 10);
};
const firstChild = (el, local) => {
    if (!el) return null;
    for (const c of Array.from(el.children || [])) if (c.localName === local) return c;
    return null;
};

// 그림이 놓인 실제 표시 크기(인치): 자신의 xfrm/ext × 상위 그룹 배율 ÷ 자르기 후 보이는 비율
function displayInchesFor(blip, slideSize) {
    const blipFill = blip.parentNode;
    // 자르기(srcRect): 단위 1/1000 % → 보이는 비율
    const src = firstChild(blipFill, 'srcRect');
    const visX = src ? Math.max(0.05, 1 - ((intAttr(src, 'l') || 0) + (intAttr(src, 'r') || 0)) / 100000) : 1;
    const visY = src ? Math.max(0.05, 1 - ((intAttr(src, 't') || 0) + (intAttr(src, 'b') || 0)) / 100000) : 1;

    // 그림을 담은 도형(pic / sp …)의 spPr > xfrm > ext
    let holder = blipFill.parentNode;
    let ext = null;
    while (holder && holder.nodeType === 1) {
        const spPr = firstChild(holder, 'spPr') || firstChild(holder, 'grpSpPr');
        const xfrm = spPr ? firstChild(spPr, 'xfrm') : null;
        ext = xfrm ? firstChild(xfrm, 'ext') : null;
        if (ext || holder.localName === 'bg' || holder.localName === 'cSld') break;
        holder = holder.parentNode;
    }
    let cx, cy;
    if (ext) {
        cx = intAttr(ext, 'cx'); cy = intAttr(ext, 'cy');
        // 상위 그룹의 배율(ext / chExt) 반영
        let g = holder.parentNode;
        while (g && g.nodeType === 1) {
            if (g.localName === 'grpSp') {
                const gx = firstChild(firstChild(g, 'grpSpPr'), 'xfrm');
                const e = firstChild(gx, 'ext'), ce = firstChild(gx, 'chExt');
                const ecx = intAttr(e, 'cx'), ecy = intAttr(e, 'cy'), ccx = intAttr(ce, 'cx'), ccy = intAttr(ce, 'cy');
                if (ecx && ccx) cx *= ecx / ccx;
                if (ecy && ccy) cy *= ecy / ccy;
            }
            g = g.parentNode;
        }
    } else {
        // 배경 그림 등 크기를 알 수 없으면 슬라이드 크기
        cx = slideSize.cx; cy = slideSize.cy;
    }
    if (!cx || !cy) return null;
    return { w: cx / EMU_PER_INCH / visX, h: cy / EMU_PER_INCH / visY };
}

// 그림 경로 → 최대 표시 크기(인치)
async function collectDisplaySizes(zip, slideSize) {
    const sizes = new Map();
    const unknown = new Set();
    const parser = new DOMParser();
    const parts = Object.keys(zip.files).filter(p => /^ppt\/(slides|slideLayouts|slideMasters|notesSlides|notesMasters|handoutMasters)\/[^/]+\.xml$/.test(p));
    for (const part of parts) {
        const relsFile = zip.file(relsPathOf(part));
        if (!relsFile) continue;
        const relsDoc = parser.parseFromString(await relsFile.async('string'), 'application/xml');
        const relMap = {};
        for (const r of Array.from(relsDoc.getElementsByTagName('Relationship'))) {
            if (r.getAttribute('TargetMode') === 'External') continue;
            relMap[r.getAttribute('Id')] = resolveTarget(part, r.getAttribute('Target'));
        }
        const doc = parser.parseFromString(await zip.file(part).async('string'), 'application/xml');
        for (const blip of Array.from(doc.getElementsByTagNameNS('*', 'blip'))) {
            const target = relMap[blip.getAttributeNS(R_NS, 'embed') || blip.getAttribute('r:embed')];
            if (!target) continue;
            const d = displayInchesFor(blip, slideSize);
            if (!d) { unknown.add(target); continue; }
            const cur = sizes.get(target) || { w: 0, h: 0 };
            sizes.set(target, { w: Math.max(cur.w, d.w), h: Math.max(cur.h, d.h) });
        }
    }
    return { sizes, unknown };
}

// 큰 폭으로 줄일 때 계단식(절반씩)으로 줄여 화질 유지
function drawScaled(bitmap, tw, th) {
    let srcCanvas = null, w = bitmap.width, h = bitmap.height;
    let source = bitmap;
    while (w / 2 >= tw && h / 2 >= th) {
        const c = document.createElement('canvas');
        c.width = Math.max(1, Math.round(w / 2)); c.height = Math.max(1, Math.round(h / 2));
        const ctx = c.getContext('2d');
        ctx.imageSmoothingEnabled = true; ctx.imageSmoothingQuality = 'high';
        ctx.drawImage(source, 0, 0, c.width, c.height);
        source = c; srcCanvas = c; w = c.width; h = c.height;
    }
    const out = document.createElement('canvas');
    out.width = tw; out.height = th;
    const ctx = out.getContext('2d');
    ctx.imageSmoothingEnabled = true; ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(source, 0, 0, tw, th);
    if (srcCanvas) { srcCanvas.width = 0; srcCanvas.height = 0; }
    return out;
}

function hasTransparency(canvas) {
    const ctx = canvas.getContext('2d');
    const { data } = ctx.getImageData(0, 0, canvas.width, canvas.height);
    for (let i = 3; i < data.length; i += 4) if (data[i] < 255) return true;
    return false;
}

const toBlob = (canvas, type, quality) => new Promise(res => canvas.toBlob(b => res(b), type, quality));

function flattenOnWhite(canvas) {
    const c = document.createElement('canvas');
    c.width = canvas.width; c.height = canvas.height;
    const ctx = c.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, c.width, c.height);
    ctx.drawImage(canvas, 0, 0);
    return c;
}

/**
 * @param {File|Blob} file PPTX
 * @param {{ dpi:number, quality:number, convertToJpg?:boolean, maxSidePx?:number, onProgress?:(done:number,total:number,name:string)=>void }} opts
 * @returns {Promise<{ blob: Blob, beforeBytes: number, afterBytes: number, images: Array }>}
 */
export async function compressPptxImages(file, opts) {
    const { dpi = 150, quality = 0.82, convertToJpg = true, maxSidePx = 3840, onProgress } = opts || {};
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const parser = new DOMParser();
    const serializer = new XMLSerializer();

    // 슬라이드 크기
    let slideSize = { cx: 12192000, cy: 6858000 };
    const pres = zip.file('ppt/presentation.xml');
    if (pres) {
        const sz = parser.parseFromString(await pres.async('string'), 'application/xml').getElementsByTagNameNS('*', 'sldSz')[0];
        if (sz) slideSize = { cx: intAttr(sz, 'cx') || slideSize.cx, cy: intAttr(sz, 'cy') || slideSize.cy };
    }
    const { sizes } = await collectDisplaySizes(zip, slideSize);

    const media = Object.keys(zip.files).filter(p => p.startsWith('ppt/media/') && !zip.files[p].dir);
    const images = [];
    const renames = new Map(); // 옛 경로 → 새 경로
    let done = 0;

    for (const path of media) {
        const ext = extOf(path);
        const name = path.slice(path.lastIndexOf('/') + 1);
        const original = await zip.file(path).async('uint8array');
        const item = { name, beforeBytes: original.length, afterBytes: original.length, action: '그대로', reason: '' };
        images.push(item);
        onProgress?.(done, media.length, name);

        try {
            if (!IMAGE_EXT[ext]) { item.reason = `${ext.toUpperCase()} 형식은 줄이지 않음`; continue; }
            const bitmap = await createImageBitmap(new Blob([original], { type: IMAGE_EXT[ext] }));
            item.fromW = bitmap.width; item.fromH = bitmap.height;

            // 목표 픽셀: 표시 크기 × dpi (모르면 슬라이드 크기 기준), 최대 변 길이 제한
            const d = sizes.get(path) || { w: slideSize.cx / EMU_PER_INCH, h: slideSize.cy / EMU_PER_INCH };
            const needW = Math.ceil(d.w * dpi), needH = Math.ceil(d.h * dpi);
            let scale = Math.min(1, Math.max(needW / bitmap.width, needH / bitmap.height));
            scale = Math.min(scale, maxSidePx / Math.max(bitmap.width, bitmap.height), 1);
            const tw = Math.max(1, Math.round(bitmap.width * scale)), th = Math.max(1, Math.round(bitmap.height * scale));
            item.toW = tw; item.toH = th;

            const canvas = drawScaled(bitmap, tw, th);
            bitmap.close?.();

            let outBlob, outExt = ext;
            if (ext === 'jpg' || ext === 'jpeg') {
                outBlob = await toBlob(canvas, 'image/jpeg', quality);
            } else {
                const transparent = hasTransparency(canvas);
                const pngBlob = await toBlob(canvas, 'image/png');
                outBlob = pngBlob; outExt = 'png';
                if (!transparent && convertToJpg) {
                    // 불투명 그림은 JPG가 PNG보다 훨씬(40% 이상) 작을 때만 변환 (도식·글자 그림 선명도 보호)
                    const jpgBlob = await toBlob(flattenOnWhite(canvas), 'image/jpeg', quality);
                    if (jpgBlob && jpgBlob.size <= pngBlob.size * 0.6) { outBlob = jpgBlob; outExt = 'jpeg'; }
                }
            }
            canvas.width = 0; canvas.height = 0;

            if (!outBlob || outBlob.size >= original.length * 0.95) {
                item.reason = scale < 1 ? '줄여도 용량 이득이 없어 그대로 둠' : '이미 적정 크기';
                continue;
            }
            const bytes = new Uint8Array(await outBlob.arrayBuffer());
            let newPath = path;
            if (outExt !== ext && !(outExt === 'jpeg' && ext === 'jpg')) {
                const base = path.slice(0, path.lastIndexOf('.'));
                newPath = `${base}.${outExt}`;
                let n = 1;
                while (zip.files[newPath] || [...renames.values()].includes(newPath)) newPath = `${base}_${n++}.${outExt}`;
                zip.remove(path);
                renames.set(path, newPath);
            }
            zip.file(newPath, bytes, { compression: 'STORE', createFolders: false });
            item.afterBytes = bytes.length;
            item.action = scale < 1 ? (newPath !== path ? '축소 + JPG 변환' : '축소') : (newPath !== path ? 'JPG 변환' : '다시 압축');
            if (newPath !== path) item.newName = newPath.slice(newPath.lastIndexOf('/') + 1);
        } catch (e) {
            item.reason = `처리 실패: ${e.message || e}`;
        } finally {
            done++;
        }
    }
    onProgress?.(media.length, media.length, '');

    // 형식이 바뀐 그림: 모든 연결 정보(.rels)와 [Content_Types].xml 갱신
    if (renames.size) {
        for (const relsPath of Object.keys(zip.files).filter(p => p.endsWith('.rels'))) {
            const part = relsPath.replace(/_rels\/([^/]+)\.rels$/, '$1');
            const doc = parser.parseFromString(await zip.file(relsPath).async('string'), 'application/xml');
            let changed = false;
            for (const r of Array.from(doc.getElementsByTagName('Relationship'))) {
                if (r.getAttribute('TargetMode') === 'External') continue;
                const abs = resolveTarget(part, r.getAttribute('Target'));
                const to = renames.get(abs);
                if (!to) continue;
                const t = r.getAttribute('Target');
                r.setAttribute('Target', t.slice(0, t.lastIndexOf('/') + 1) + to.slice(to.lastIndexOf('/') + 1));
                changed = true;
            }
            if (changed) zip.file(relsPath, serializer.serializeToString(doc), { createFolders: false });
        }
        const ctFile = zip.file('[Content_Types].xml');
        if (ctFile) {
            const ct = parser.parseFromString(await ctFile.async('string'), 'application/xml');
            const root = ct.documentElement;
            const defaults = Array.from(ct.getElementsByTagName('Default')).map(d => (d.getAttribute('Extension') || '').toLowerCase());
            for (const [e, type] of [['jpeg', 'image/jpeg'], ['png', 'image/png']]) {
                if ([...renames.values()].some(p => extOf(p) === e) && !defaults.includes(e)) {
                    const el = ct.createElementNS(root.namespaceURI, 'Default');
                    el.setAttribute('Extension', e);
                    el.setAttribute('ContentType', type);
                    root.insertBefore(el, root.firstChild);
                }
            }
            // 옛 그림 경로에 대한 Override 제거
            for (const o of Array.from(ct.getElementsByTagName('Override'))) {
                if (renames.has((o.getAttribute('PartName') || '').replace(/^\//, ''))) o.parentNode.removeChild(o);
            }
            zip.file('[Content_Types].xml', serializer.serializeToString(ct), { createFolders: false });
        }
    }

    const blob = await zip.generateAsync({
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        compression: 'DEFLATE',
        compressionOptions: { level: 6 }
    });
    return { blob, beforeBytes: file.size, afterBytes: blob.size, images };
}

export function formatBytes(n) {
    if (n >= 1024 * 1024) return `${(n / 1024 / 1024).toFixed(1)}MB`;
    if (n >= 1024) return `${Math.round(n / 1024)}KB`;
    return `${n}B`;
}
