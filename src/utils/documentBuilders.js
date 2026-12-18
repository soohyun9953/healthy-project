import PptxGenJS from 'pptxgenjs';
import * as docx from 'docx';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { SLIDE_DIMENSIONS, resolveBoldFont } from './designTokens.js';
import {
    LAYOUT_TYPES,
    LAYOUT_LABELS,
    MASTER_LAYOUTS,
    MASTER_LAYOUT_LABELS,
    getDefaultMasterLayout
} from '../data/ispTemplateCatalog.js';

export {
    LAYOUT_TYPES,
    LAYOUT_LABELS,
    MASTER_LAYOUTS,
    MASTER_LAYOUT_LABELS,
    getDefaultMasterLayout
};

const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const HANGUL_RE = /[가-힣\u1100-\u11FF\u3130-\u318F]/;
const EXCLUDED_ANCESTORS = new Set(['fld', 'defRPr', 'endParaRPr', 'buClr', 'buFont', 'buSz', 'ph']);

// 공식 표 1행 헤더 고정 높이: 0.9 cm = 0.3543 in
const TABLE_HEADER_H = 0.354;

// ── 0. OpenXML 후처리 (A4 타입 태그 + 옵션 D · I · K) ────────────────
function hasExcludedAncestor(node) {
    let cur = node?.parentNode;
    while (cur && cur.nodeType === 1) {
        const local = cur.localName || (cur.nodeName || '').split(':').pop();
        if (EXCLUDED_ANCESTORS.has(local)) return true;
        cur = cur.parentNode;
    }
    return false;
}

function getDirectChildByLocalName(parent, localName) {
    if (!parent) return null;
    for (let i = 0; i < parent.childNodes.length; i++) {
        const ch = parent.childNodes[i];
        if (ch.nodeType === 1) {
            const loc = ch.localName || (ch.nodeName || '').split(':').pop();
            if (loc === localName) return ch;
        }
    }
    return null;
}

function hasValidLineFill(lnEl) {
    if (!lnEl) return false;
    const solid = getDirectChildByLocalName(lnEl, 'solidFill');
    const grad = getDirectChildByLocalName(lnEl, 'gradFill');
    const patt = getDirectChildByLocalName(lnEl, 'pattFill');
    if (grad || patt) return true;
    if (solid) {
        // 이미 투명(alpha=0) 더미 흰색 윤곽선이 아닌 유효한 선만 보존
        const srgb = getDirectChildByLocalName(solid, 'srgbClr');
        if (srgb && (srgb.getAttribute('val') || '').toUpperCase() === 'FFFFFF') {
            const alpha = getDirectChildByLocalName(srgb, 'alpha');
            if (alpha && alpha.getAttribute('val') === '0') return false;
        }
        return true;
    }
    return false;
}

function createTransparentOutline(xmlDoc) {
    const ln = xmlDoc.createElementNS(NS_A, 'a:ln');
    ln.setAttribute('w', '9525');
    ln.setAttribute('cmpd', 'sng');
    const solidFill = xmlDoc.createElementNS(NS_A, 'a:solidFill');
    const srgbClr = xmlDoc.createElementNS(NS_A, 'a:srgbClr');
    srgbClr.setAttribute('val', 'FFFFFF');
    const alpha = xmlDoc.createElementNS(NS_A, 'a:alpha');
    alpha.setAttribute('val', '0');
    srgbClr.appendChild(alpha);
    solidFill.appendChild(srgbClr);
    const prstDash = xmlDoc.createElementNS(NS_A, 'a:prstDash');
    prstDash.setAttribute('val', 'solid');
    ln.appendChild(solidFill);
    ln.appendChild(prstDash);
    return ln;
}

export async function applyPptxPostProcess(blob, { aspectRatio = 'A4', applyDik = true } = {}) {
    try {
        const buffer = await blob.arrayBuffer();
        const zip = await JSZip.loadAsync(buffer);
        const dim = SLIDE_DIMENSIONS[aspectRatio] || SLIDE_DIMENSIONS['A4'];

        // 1) presentation.xml: A4 등 표준 type 속성 명시
        const presFile = zip.file('ppt/presentation.xml');
        if (presFile && dim.pptxType) {
            let presXml = await presFile.async('string');
            if (/<p:sldSz\b[^>]*\/>/.test(presXml)) {
                presXml = presXml.replace(/<p:sldSz\b([^>]*?)\/>/, (match, attrs) => {
                    if (/\btype=/.test(attrs)) {
                        return `<p:sldSz${attrs.replace(/\btype="[^"]*"/, `type="${dim.pptxType}"`)}/>`;
                    }
                    return `<p:sldSz${attrs} type="${dim.pptxType}"/>`;
                });
                zip.file('ppt/presentation.xml', presXml);
            }
        }

        // 2) 브라우저 DOMParser가 있을 때 실제 슬라이드 XML에 옵션 D · I · K + 한글 a:ea 적용
        if (applyDik && typeof DOMParser !== 'undefined' && typeof XMLSerializer !== 'undefined') {
            const parser = new DOMParser();
            const serializer = new XMLSerializer();
            const slidePaths = Object.keys(zip.files).filter(k => /^ppt\/slides\/slide\d+\.xml$/.test(k));

            for (const sPath of slidePaths) {
                const xmlStr = await zip.file(sPath).async('string');
                const xmlDoc = parser.parseFromString(xmlStr, 'application/xml');
                if (xmlDoc.getElementsByTagName('parsererror').length > 0) continue;

                // [옵션 I] 모든 <a:p>의 <a:pPr>에 eaLnBrk="0", latinLnBrk="0"
                const pList = xmlDoc.getElementsByTagNameNS(NS_A, 'p');
                for (let i = 0; i < pList.length; i++) {
                    const p = pList[i];
                    let pPr = getDirectChildByLocalName(p, 'pPr');
                    if (!pPr) {
                        pPr = xmlDoc.createElementNS(NS_A, 'a:pPr');
                        p.insertBefore(pPr, p.firstChild);
                    }
                    pPr.setAttribute('eaLnBrk', '0');
                    pPr.setAttribute('latinLnBrk', '0');
                }

                // [옵션 K] 모든 <a:rPr>의 err 속성 제거
                const allRPr = xmlDoc.getElementsByTagNameNS(NS_A, 'rPr');
                for (let i = 0; i < allRPr.length; i++) {
                    if (allRPr[i].hasAttribute('err')) {
                        allRPr[i].removeAttribute('err');
                    }
                }

                // [옵션 D & K] 실제 슬라이드 <a:r> 처리
                const rList = xmlDoc.getElementsByTagNameNS(NS_A, 'r');
                for (let i = 0; i < rList.length; i++) {
                    const r = rList[i];
                    if (hasExcludedAncestor(r)) continue;

                    const tEl = getDirectChildByLocalName(r, 't');
                    const text = tEl ? (tEl.textContent || '') : '';
                    let rPr = getDirectChildByLocalName(r, 'rPr');
                    if (!rPr) {
                        rPr = xmlDoc.createElementNS(NS_A, 'a:rPr');
                        r.insertBefore(rPr, r.firstChild);
                    }

                    // [옵션 K] 한글 포함 시 lang="ko-KR"
                    if (HANGUL_RE.test(text)) {
                        rPr.setAttribute('lang', 'ko-KR');
                    }

                    // 한글 폰트 렌더링 보장: latin이 KoPub/맑은 고딕/Pretendard인데 ea가 없으면 추가
                    const latinEl = getDirectChildByLocalName(rPr, 'latin');
                    const eaEl = getDirectChildByLocalName(rPr, 'ea');
                    if (latinEl && !eaEl) {
                        const tf = latinEl.getAttribute('typeface');
                        if (tf && /KoPub|맑은 고딕|Pretendard/i.test(tf)) {
                            const newEa = xmlDoc.createElementNS(NS_A, 'a:ea');
                            newEa.setAttribute('typeface', tf);
                            if (latinEl.nextSibling) {
                                rPr.insertBefore(newEa, latinEl.nextSibling);
                            } else {
                                rPr.appendChild(newEa);
                            }
                        }
                    }

                    // [옵션 D] 투명 윤곽선 0.75pt (rPr 첫 번째 자식)
                    const existingLn = getDirectChildByLocalName(rPr, 'ln');
                    if (!hasValidLineFill(existingLn)) {
                        if (existingLn) rPr.removeChild(existingLn);
                        rPr.insertBefore(createTransparentOutline(xmlDoc), rPr.firstChild);
                    }
                }

                zip.file(sPath, serializer.serializeToString(xmlDoc));
            }
        }

        return await zip.generateAsync({
            type: 'blob',
            mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
            compression: 'DEFLATE',
            compressionOptions: { level: 6 }
        });
    } catch (err) {
        console.warn('PPTX OpenXML 후처리 중 경고 (원본 반환):', err);
        return blob;
    }
}

// ── 1. PPTX 프레젠테이션 빌더 (PptxGenJS) ──────────────────────────
export async function buildPptxDeck(slidesData, tokens, options = {}) {
    const pptx = new PptxGenJS();
    const { colors, typography, pageLayout } = tokens;
    const aspectRatio = pageLayout.aspectRatio || 'A4';
    const dim = SLIDE_DIMENSIONS[aspectRatio] || SLIDE_DIMENSIONS['A4'];

    // 슬라이드 규격 설정 (A4 가로 10.833×7.5 / 16:9 13.333×7.5 / 4:3 10×7.5)
    if (aspectRatio === '4:3') {
        pptx.layout = 'LAYOUT_4x3';
    } else {
        pptx.defineLayout({ name: dim.name, width: dim.width, height: dim.height });
        pptx.layout = dim.name;
    }

    const slideW = dim.width;
    const slideH = dim.height;
    const marginX = 0.31; // 공식 좌우 여백 (0.31 in)
    const contentW = slideW - marginX * 2;
    const bodyFont = typography.fontFamily || 'KoPub돋움체 Medium';
    const boldFont = resolveBoldFont(bodyFont, typography.boldFontFamily);
    const bodyPt = Math.max(10.5, Number(typography.bodySize) || 10.5);
    const tblHeaderPt = Math.max(11, Number(typography.tableHeaderSize) || 11);
    const tblBodyPt = Math.max(10.5, Number(typography.tableTextSize) || 10.5);

    const ctx = {
        pptx, colors, typography, pageLayout,
        slideW, slideH, marginX, contentW,
        bodyFont, boldFont, bodyPt, tblHeaderPt, tblBodyPt,
        slidesData
    };

    slidesData.forEach((slideItem, index) => {
        const slide = pptx.addSlide();
        const pageNum = index + 1;
        const layoutType = slideItem.layoutType || LAYOUT_TYPES.TYPE_A_TABLE;
        const masterLayout = slideItem.masterLayout || getDefaultMasterLayout(layoutType);

        if (layoutType === LAYOUT_TYPES.TYPE_F_COVER || masterLayout === MASTER_LAYOUTS.COVER) {
            renderPptxCover(slide, slideItem, ctx);
            return;
        }
        if (layoutType === LAYOUT_TYPES.TYPE_G_TOC || masterLayout === MASTER_LAYOUTS.TOC) {
            renderPptxToc(slide, slideItem, ctx, pageNum);
            return;
        }

        // 본문 공통 마스터 렌더링 (거버닝 O/X, 타이틀 O/X)
        const contentY = renderPptxMasterChrome(slide, slideItem, masterLayout, ctx, pageNum);
        const contentH = slideH - contentY - 0.52;

        renderPptxLayoutContent(slide, layoutType, slideItem, ctx, contentY, contentH);
    });

    let blob = await pptx.write({ outputType: 'blob' });

    // 선택적 사용자 마스터 PPTX 주입
    if (options.masterFile) {
        const { injectSlidesIntoMaster } = await import('./pptExporter.js');
        blob = await injectSlidesIntoMaster(options.masterFile, blob);
    }

    // OpenXML 후처리 (A4 타입 + 옵션 D·I·K)
    if (options.skipPostProcess !== true) {
        blob = await applyPptxPostProcess(blob, {
            aspectRatio,
            applyDik: pageLayout.applyDikPostProcess !== false
        });
    }

    return blob;
}

// ── 표지 슬라이드 ──────────────────────────────────────────────────
function renderPptxCover(slide, item, ctx) {
    const { pptx, colors, pageLayout, slideW, slideH, boldFont, bodyFont } = ctx;
    slide.background = { color: 'FFFFFF' };

    // 좌측 포인트 세로 바
    slide.addShape(pptx.ShapeType.rect, {
        x: 0, y: 0, w: 0.45, h: slideH,
        fill: { color: colors.secondary || '224F77' },
        line: { type: 'none' }
    });
    slide.addShape(pptx.ShapeType.rect, {
        x: 0.45, y: 0, w: 0.14, h: slideH,
        fill: { color: colors.primary || '0072BA' },
        line: { type: 'none' }
    });

    // 상단 사업명 라벨
    slide.addText(pageLayout.projectName || '공공보건의료 AI 지능형 플랫폼 구축 ISP', {
        x: 1.05, y: 1.45, w: slideW - 1.6, h: 0.45,
        fontFace: boldFont, fontSize: 13, color: colors.primary, bold: true, valign: 'middle'
    });

    // 중앙 산출물 대제목
    const cleanTitle = (item.title || item.section || '표준 산출물').replace(/\s*표지\s*$/, '');
    slide.addText(cleanTitle, {
        x: 1.05, y: 2.35, w: slideW - 1.6, h: 1.4,
        fontFace: boldFont, fontSize: 28, color: colors.secondary || '0F172A', bold: true, valign: 'middle'
    });

    // 구분선
    slide.addShape(pptx.ShapeType.rect, {
        x: 1.05, y: 3.95, w: 2.6, h: 0.08,
        fill: { color: colors.primary },
        line: { type: 'none' }
    });

    // 부제 / 장 구분
    slide.addText(item.subtitle || `${item.chapter || ''} · 표준 산출물 초안`, {
        x: 1.05, y: 4.25, w: slideW - 1.6, h: 0.5,
        fontFace: bodyFont, fontSize: 14, color: colors.textSecondary, valign: 'middle'
    });

    // 하단 메타 박스
    const metaText = `작성 담당: ${item.owner || 'PM'}   |   버전: v0.1   |   ${new Date().toISOString().slice(0, 10)}`;
    slide.addText(metaText, {
        x: 1.05, y: slideH - 1.0, w: slideW - 1.6, h: 0.4,
        fontFace: bodyFont, fontSize: 11, color: colors.textSecondary, valign: 'middle'
    });
}

// ── 목차(TOC) 슬라이드 ─────────────────────────────────────────────
function renderPptxToc(slide, item, ctx, pageNum) {
    const { pptx, colors, pageLayout, slideW, marginX, contentW, boldFont, bodyFont, slidesData } = ctx;
    slide.background = { color: 'FFFFFF' };

    // 상단 타이틀 바
    slide.addShape(pptx.ShapeType.rect, {
        x: 0, y: 0, w: slideW, h: 0.95,
        fill: { color: colors.secondary || '224F77' },
        line: { type: 'none' }
    });
    slide.addText('목  차  (CONTENTS)', {
        x: marginX + 0.1, y: 0.2, w: 5.0, h: 0.55,
        fontFace: boldFont, fontSize: 20, color: 'FFFFFF', bold: true, valign: 'middle'
    });
    slide.addText(pageLayout.projectName || '', {
        x: slideW - 5.2, y: 0.28, w: 4.85, h: 0.4,
        fontFace: bodyFont, fontSize: 10.5, color: 'E2E8F0', align: 'right', valign: 'middle'
    });

    // 본문 슬라이드들에서 고유 중절(section) 추출
    const entries = [];
    const seen = new Set();
    slidesData.forEach((s, idx) => {
        if (s.layoutType === LAYOUT_TYPES.TYPE_F_COVER || s.layoutType === LAYOUT_TYPES.TYPE_G_TOC) return;
        const key = `${s.chapter || ''}__${s.section || s.title}`;
        if (!seen.has(key)) {
            seen.add(key);
            entries.push({
                chapter: s.chapter || '',
                section: s.section || s.title,
                title: s.title,
                page: idx + 1
            });
        }
    });

    const maxShow = Math.min(entries.length, 10);
    const startY = 1.35;
    const rowGap = maxShow > 7 ? 0.50 : 0.62;

    entries.slice(0, maxShow).forEach((ent, i) => {
        const y = startY + i * rowGap;
        slide.addShape(pptx.ShapeType.roundRect, {
            x: marginX + 0.2, y, w: 0.42, h: 0.36,
            rectRadius: 0.06,
            fill: { color: colors.primary },
            line: { type: 'none' }
        });
        slide.addText(String(i + 1).padStart(2, '0'), {
            x: marginX + 0.2, y, w: 0.42, h: 0.36,
            fontFace: boldFont, fontSize: 11, color: 'FFFFFF', bold: true, align: 'center', valign: 'middle'
        });
        slide.addText(ent.section, {
            x: marginX + 0.78, y, w: contentW - 1.9, h: 0.36,
            fontFace: boldFont, fontSize: 12.5, color: colors.textPrimary, bold: true, valign: 'middle'
        });
        slide.addText(`p.${ent.page}`, {
            x: slideW - marginX - 1.0, y, w: 0.85, h: 0.36,
            fontFace: boldFont, fontSize: 11, color: colors.primary, bold: true, align: 'right', valign: 'middle'
        });
        slide.addShape(pptx.ShapeType.line, {
            x: marginX + 0.78, y: y + 0.40, w: contentW - 0.95, h: 0,
            line: { color: colors.borderLight || 'D9D9D9', width: 0.5 }
        });
    });

    renderPptxFooter(slide, ctx, pageNum);
}

// ── 본문 공통 마스터 크롬 (공식 A4 좌표 반영) ──────────────────────
function renderPptxMasterChrome(slide, item, masterLayout, ctx, pageNum) {
    const { pptx, colors, typography, pageLayout, slideW, marginX, contentW, boldFont } = ctx;
    slide.background = { color: 'FFFFFF' };

    // 1) 상단 좌측 대절 경로 (10.5pt+) & 우측 장 구분
    const leftPath = [item.section, item.subsection].filter(Boolean).join(' > ') || item.chapter || '';
    if (pageLayout.showBreadcrumb !== false) {
        slide.addText(leftPath, {
            x: marginX, y: 0.14, w: contentW * 0.62, h: 0.24,
            fontFace: boldFont, fontSize: 10.5, color: colors.textPrimary, bold: true, valign: 'middle', margin: 0
        });
    }

    const reqBadge = (pageLayout.showReqBadge !== false && item.reqId) ? `  [${item.reqId}]` : '';
    const rightHeader = `${item.chapter || pageLayout.projectName || ''}${reqBadge}`;
    slide.addText(rightHeader, {
        x: marginX + contentW * 0.62, y: 0.14, w: contentW * 0.38, h: 0.24,
        fontFace: boldFont, fontSize: 10.5, color: colors.secondary || colors.primary, bold: true, align: 'right', valign: 'middle', margin: 0
    });

    // 2) 슬라이드 대제목 (16pt Bold, 좌상단)
    slide.addText(item.title || '표준 장표 제목', {
        x: marginX, y: 0.39, w: contentW, h: 0.34,
        fontFace: boldFont, fontSize: typography.titleSize || 16, color: colors.textPrimary, bold: true, valign: 'middle', margin: 0
    });

    // 상단 마스터 구분선 (#224F77)
    slide.addShape(pptx.ShapeType.line, {
        x: marginX, y: 0.76, w: contentW, h: 0,
        line: { color: colors.secondary || colors.primary, width: 1.5 }
    });

    renderPptxFooter(slide, ctx, pageNum);

    // 거버닝 X, 타이틀 X -> 최대 본문 영역
    if (masterLayout === MASTER_LAYOUTS.GOV_X_TITLE_X || pageLayout.showHeadMessage === false) {
        return 0.88;
    }

    // 3) 거버닝 메시지 박스 (y: 0.84 ~ 1.38)
    const govText = item.headMessage || '본 장표는 표준화된 ISP 체계에 따라 수립된 핵심 이행방안을 제시합니다.';
    slide.addShape(pptx.ShapeType.rect, {
        x: marginX, y: 0.84, w: contentW, h: 0.56,
        fill: { color: colors.keyPointBg || 'F2F6FA' },
        line: { color: colors.cardBorder || '7F8FA9', width: 0.5 }
    });
    slide.addShape(pptx.ShapeType.rect, {
        x: marginX, y: 0.84, w: 0.08, h: 0.56,
        fill: { color: colors.primary },
        line: { type: 'none' }
    });
    slide.addText(govText, {
        x: marginX + 0.16, y: 0.86, w: contentW - 0.24, h: 0.52,
        fontFace: boldFont, fontSize: typography.headMessageSize || 11.5, color: colors.textPrimary, bold: true, valign: 'middle', margin: 0
    });

    if (masterLayout === MASTER_LAYOUTS.GOV_O_TITLE_X) {
        return 1.50;
    }

    // 4) 거버닝 O, 타이틀 O -> 중앙 소타이틀 탭 배너 (#224F77, 12pt Bold 흰색)
    const bannerW = Math.min(contentW * 0.55, 5.2);
    const bannerX = (slideW - bannerW) / 2;
    const bannerTitle = item.bannerTitle || item.subsection || item.section || '세부 분석 내용';
    slide.addShape(pptx.ShapeType.round2SameRect || pptx.ShapeType.roundRect, {
        x: bannerX, y: 1.48, w: bannerW, h: 0.32,
        rectRadius: 0.2,
        fill: { color: colors.secondary || '224F77' },
        line: { type: 'none' }
    });
    slide.addText(bannerTitle, {
        x: bannerX + 0.1, y: 1.48, w: bannerW - 0.2, h: 0.32,
        fontFace: boldFont, fontSize: 12, color: 'FFFFFF', bold: true, align: 'center', valign: 'middle', margin: 0
    });

    return 1.88;
}

function renderPptxFooter(slide, ctx, pageNum) {
    const { pptx, colors, pageLayout, slideW, slideH, marginX, contentW, bodyFont, boldFont } = ctx;
    slide.addShape(pptx.ShapeType.line, {
        x: marginX, y: slideH - 0.42, w: contentW, h: 0,
        line: { color: colors.borderLight || 'D9D9D9', width: 0.5 }
    });
    if (pageLayout.showFooterLogo !== false) {
        slide.addText(pageLayout.projectName || '', {
            x: marginX, y: slideH - 0.38, w: contentW - 1.4, h: 0.28,
            fontFace: bodyFont, fontSize: 10.5, color: colors.textSecondary, valign: 'middle', margin: 0
        });
    }
    const pageStr = (pageLayout.pageNumberFormat || '{page}').replace('{page}', String(pageNum));
    slide.addText(pageStr, {
        x: slideW - marginX - 1.3, y: slideH - 0.38, w: 1.3, h: 0.28,
        fontFace: boldFont, fontSize: 10.5, color: colors.textPrimary, bold: true, align: 'right', valign: 'middle', margin: 0
    });
}

// ── 표준 표 빌더 헬퍼 (헤더 0.9cm 고정, 1행/1열 11pt Bold, 본문 10.5pt) ─
function buildStyledPptxTableRows(tableData, ctx, { styleFirstCol = true } = {}) {
    const { colors, bodyFont, boldFont, tblHeaderPt, tblBodyPt } = ctx;
    const headers = tableData.headers || [];
    const rows = tableData.rows || [];

    return [
        headers.map(h => ({
            text: String(h ?? ''),
            options: {
                fill: { color: colors.tableHeaderBg || '0072BA' },
                color: colors.tableHeaderText || 'FFFFFF',
                bold: true,
                align: 'center',
                valign: 'middle',
                fontFace: boldFont,
                fontSize: tblHeaderPt,
                margin: [3, 5, 3, 5]
            }
        })),
        ...rows.map((row, rIdx) =>
            row.map((cell, cIdx) => {
                const isFirstCol = styleFirstCol && cIdx === 0;
                return {
                    text: String(cell ?? ''),
                    options: {
                        fill: { color: isFirstCol ? (colors.tableFirstColBg || 'F2F2F2') : (rIdx % 2 === 1 ? 'FAFAFA' : 'FFFFFF') },
                        color: colors.textPrimary || '000000',
                        bold: isFirstCol,
                        align: isFirstCol ? 'center' : 'left',
                        valign: 'middle',
                        fontFace: isFirstCol ? boldFont : bodyFont,
                        fontSize: isFirstCol ? tblHeaderPt : tblBodyPt,
                        margin: [3, 5, 3, 5]
                    }
                };
            })
        )
    ];
}

// ── 11종 레이아웃 본문 렌더러 ──────────────────────────────────────
function renderPptxLayoutContent(slide, layoutType, item, ctx, contentY, contentH) {
    const { pptx, colors, marginX, contentW, bodyFont, boldFont, bodyPt } = ctx;

    switch (layoutType) {
        // A형: 표준 정형표 (상단 요약 + 표)
        case LAYOUT_TYPES.TYPE_A_TABLE: {
            const keyPoints = item.keyPoints || [];
            let tblY = contentY;
            let tblH = contentH;

            if (keyPoints.length > 0) {
                const boxH = Math.min(0.95, 0.28 + keyPoints.length * 0.23);
                slide.addShape(pptx.ShapeType.roundRect, {
                    x: marginX, y: contentY, w: contentW, h: boxH,
                    rectRadius: 0.04,
                    fill: { color: colors.bgLight || 'F8FAFC' },
                    line: { color: colors.cardBorder || '7F8FA9', width: 0.5 }
                });
                slide.addText(
                    keyPoints.map(kp => ({
                        text: `• ${kp}`,
                        options: { breakLine: true, fontFace: bodyFont, fontSize: bodyPt, color: colors.textPrimary }
                    })),
                    { x: marginX + 0.14, y: contentY + 0.06, w: contentW - 0.28, h: boxH - 0.12, valign: 'middle', margin: 0 }
                );
                tblY = contentY + boxH + 0.12;
                tblH = contentH - boxH - 0.12;
            }

            const tableData = item.tableData || {
                headers: ['구분', '현행(As-Is) 수준', '목표(To-Be) 모델', '추진 방안', '비고'],
                rows: [
                    ['데이터 표준', '기관별 독자 코드체계', '보건의료표준용어·FHIR', '표준 매핑 테이블 구축', '필수'],
                    ['연계 방식', '수기 추출·배치 전송', '실시간 API 게이트웨이', 'RESTful API 표준화', '무중단'],
                    ['보안 체계', '자체 기준 개별 적용', '국정원·개보법 준수', '가명처리·전송구간 암호화', '규제대응']
                ]
            };
            const bodyRowCount = Math.max(1, tableData.rows.length);
            const bodyRowH = Math.max(0.32, Math.min(0.68, (tblH - TABLE_HEADER_H) / bodyRowCount));
            const rowH = [TABLE_HEADER_H, ...Array(bodyRowCount).fill(bodyRowH)];

            slide.addTable(buildStyledPptxTableRows(tableData, ctx), {
                x: marginX, y: tblY, w: contentW, rowH,
                border: { pt: 0.5, color: colors.borderColor || '7F7F7F' },
                autoPage: false
            });
            break;
        }

        // H형: 대형 목록표 (10행+, 본문 전체 활용)
        case LAYOUT_TYPES.TYPE_H_LARGE_TABLE: {
            const tableData = item.tableData || {
                headers: ['No.', '분류', '항목명 / 시스템명', '주요 기능 및 사양', '구축연도', '담당', '비고'],
                rows: Array.from({ length: 10 }, (_, i) => [String(i + 1), '-', `항목 ${i + 1}`, '-', '-', '-', ''])
            };
            const bodyRowCount = Math.max(1, tableData.rows.length);
            const bodyRowH = Math.max(0.28, (contentH - TABLE_HEADER_H - 0.05) / bodyRowCount);
            const rowH = [TABLE_HEADER_H, ...Array(bodyRowCount).fill(bodyRowH)];

            slide.addTable(buildStyledPptxTableRows(tableData, ctx), {
                x: marginX, y: contentY, w: contentW, rowH,
                border: { pt: 0.5, color: colors.borderColor || '7F7F7F' },
                autoPage: false
            });
            break;
        }

        // I형: 2열 정의서·명세표 (요구사항/이행과제/시스템)
        case LAYOUT_TYPES.TYPE_I_KV_SPEC: {
            const kvRows = item.kvRows || [
                ['항목 ID / 명칭', `${item.reqId || 'ID-001'} · ${item.title || ''}`],
                ['정의 및 목적', '핵심 정의 및 추진 목적을 기술합니다.'],
                ['세부 내용', '• 세부 요구사항/과업 1\n• 세부 요구사항/과업 2'],
                ['추진 기간 / 예산', '-'],
                ['기대 효과 / KPI', '-'],
                ['담당자 / 비고', item.owner || '-']
            ];
            const bodyRowH = Math.max(0.45, Math.min(0.95, (contentH - TABLE_HEADER_H) / Math.max(1, kvRows.length)));
            const tableData = { headers: ['구분 (항목)', '세부 정의 및 내용'], rows: kvRows };
            slide.addTable(buildStyledPptxTableRows(tableData, ctx), {
                x: marginX, y: contentY, w: contentW,
                colW: [contentW * 0.24, contentW * 0.76],
                rowH: [TABLE_HEADER_H, ...Array(kvRows.length).fill(bodyRowH)],
                border: { pt: 0.5, color: colors.borderColor || '7F7F7F' },
                autoPage: false
            });
            break;
        }

        // J형: 다중표 (상단 요약/예산표 + 하단 상세표)
        case LAYOUT_TYPES.TYPE_J_MULTI_TABLE: {
            const topTable = item.tableData || {
                headers: ['구분', '1차년도', '2차년도', '3차년도', '합계', '비고'],
                rows: [['항목 1', '-', '-', '-', '-', ''], ['항목 2', '-', '-', '-', '-', ''], ['합계', '-', '-', '-', '-', '']]
            };
            const botTable = item.secondaryTableData || {
                headers: ['세부 ID', '세부 항목명', '주요 내용', '관련 요구사항'],
                rows: [['D-01', '-', '-', item.reqId || 'REQ-001'], ['D-02', '-', '-', item.reqId || 'REQ-002']]
            };
            const halfH = (contentH - 0.52) / 2;

            // 상단 표 라벨
            slide.addText('■ 총괄 요약 내역', {
                x: marginX, y: contentY, w: contentW, h: 0.24,
                fontFace: boldFont, fontSize: 11, color: colors.secondary || colors.primary, bold: true, margin: 0
            });
            const topRowH = Math.max(0.28, (halfH - TABLE_HEADER_H) / Math.max(1, topTable.rows.length));
            slide.addTable(buildStyledPptxTableRows(topTable, ctx), {
                x: marginX, y: contentY + 0.26, w: contentW,
                rowH: [TABLE_HEADER_H, ...Array(topTable.rows.length).fill(topRowH)],
                border: { pt: 0.5, color: colors.borderColor || '7F7F7F' },
                autoPage: false
            });

            // 하단 표 라벨
            const botY = contentY + 0.26 + halfH + 0.16;
            slide.addText('■ 세부 구성 및 산출 내역', {
                x: marginX, y: botY, w: contentW, h: 0.24,
                fontFace: boldFont, fontSize: 11, color: colors.secondary || colors.primary, bold: true, margin: 0
            });
            const botRowH = Math.max(0.28, (halfH - TABLE_HEADER_H) / Math.max(1, botTable.rows.length));
            slide.addTable(buildStyledPptxTableRows(botTable, ctx), {
                x: marginX, y: botY + 0.26, w: contentW,
                rowH: [TABLE_HEADER_H, ...Array(botTable.rows.length).fill(botRowH)],
                border: { pt: 0.5, color: colors.borderColor || '7F7F7F' },
                autoPage: false
            });
            break;
        }

        // C형: 프로세스 흐름도 + 하단 설명표 (실데이터 99% 흐름도 패턴)
        case LAYOUT_TYPES.TYPE_C_PROCESS: {
            const steps = item.steps || [
                { num: 'Step 1', title: '기반 분석', period: '1~2개월', desc: '• 현황 진단\n• 요건 도출' },
                { num: 'Step 2', title: '목표 설계', period: '3~4개월', desc: '• 아키텍처 설계\n• 표준 정의' },
                { num: 'Step 3', title: '구축·실증', period: '5~6개월', desc: '• 플랫폼 구축\n• 시범 적용' },
                { num: 'Step 4', title: '확산·안정화', period: '7~8개월', desc: '• 전국 확산\n• 감리·완료' }
            ];
            const hasTable = Boolean(item.tableData && item.tableData.rows?.length);
            const flowH = hasTable ? contentH * 0.44 : contentH;
            const gap = 0.24;
            const stepW = (contentW - gap * (steps.length - 1)) / steps.length;
            const stepColors = [colors.primary, colors.secondary, colors.accent || '4A66AC', '059669', '0F766E'];

            steps.forEach((s, idx) => {
                const sx = marginX + idx * (stepW + gap);
                slide.addShape(pptx.ShapeType.roundRect, {
                    x: sx, y: contentY, w: stepW, h: 0.56,
                    rectRadius: 0.05,
                    fill: { color: stepColors[idx % stepColors.length] },
                    line: { type: 'none' }
                });
                slide.addText(`${s.num} : ${s.title}`, {
                    x: sx + 0.06, y: contentY + 0.04, w: stepW - 0.12, h: 0.28,
                    fontFace: boldFont, fontSize: 11, color: 'FFFFFF', bold: true, align: 'center', valign: 'middle', margin: 0
                });
                if (s.period) {
                    slide.addText(s.period, {
                        x: sx + 0.06, y: contentY + 0.30, w: stepW - 0.12, h: 0.22,
                        fontFace: bodyFont, fontSize: 10.5, color: 'E2E8F0', align: 'center', valign: 'middle', margin: 0
                    });
                }

                slide.addShape(pptx.ShapeType.roundRect, {
                    x: sx, y: contentY + 0.62, w: stepW, h: flowH - 0.66,
                    rectRadius: 0.04,
                    fill: { color: colors.bgLight || 'F8FAFC' },
                    line: { color: colors.cardBorder || '7F8FA9', width: 0.5 }
                });
                slide.addText(s.desc || '', {
                    x: sx + 0.1, y: contentY + 0.70, w: stepW - 0.2, h: flowH - 0.80,
                    fontFace: bodyFont, fontSize: bodyPt, color: colors.textPrimary, valign: 'top', lineSpacingMultiple: 1.15, margin: 0
                });

                if (idx < steps.length - 1) {
                    slide.addText('▶', {
                        x: sx + stepW, y: contentY + 0.14, w: gap, h: 0.3,
                        fontFace: boldFont, fontSize: 11, color: colors.accent || colors.secondary, align: 'center', valign: 'middle', margin: 0
                    });
                }
            });

            if (hasTable) {
                const tblY = contentY + flowH + 0.14;
                const tblH = contentH - flowH - 0.14;
                const bodyRowH = Math.max(0.28, (tblH - TABLE_HEADER_H) / item.tableData.rows.length);
                slide.addTable(buildStyledPptxTableRows(item.tableData, ctx), {
                    x: marginX, y: tblY, w: contentW,
                    rowH: [TABLE_HEADER_H, ...Array(item.tableData.rows.length).fill(bodyRowH)],
                    border: { pt: 0.5, color: colors.borderColor || '7F7F7F' },
                    autoPage: false
                });
            }
            break;
        }

        // K형: 아키텍처·계층·연계 구성도
        case LAYOUT_TYPES.TYPE_K_ARCH_DIAGRAM: {
            const layers = item.archLayers || [
                { name: '채널 계층', color: colors.secondary, nodes: ['사용자 포털', '관리자 콘솔', '모바일'] },
                { name: '응용·AI 계층', color: colors.primary, nodes: ['핵심 업무', 'AI 서비스', '관제/대시보드'] },
                { name: '데이터·연계 계층', color: colors.accent || '4A66AC', nodes: ['API/FHIR', 'DW·CDW', '외부 연계'] },
                { name: '인프라·보안 계층', color: '475569', nodes: ['공공 클라우드', 'GPU 노드', '보안·DR'] }
            ];
            const hasTable = Boolean(item.tableData && item.tableData.rows?.length);
            const diagH = hasTable ? contentH * 0.58 : contentH;
            const layerGap = 0.10;
            const layerH = (diagH - layerGap * (layers.length - 1)) / layers.length;
            const labelW = 1.95;
            const nodesAreaW = contentW - labelW - 0.12;

            layers.forEach((layer, lIdx) => {
                const ly = contentY + lIdx * (layerH + layerGap);
                // 좌측 계층 라벨
                slide.addShape(pptx.ShapeType.roundRect, {
                    x: marginX, y: ly, w: labelW, h: layerH,
                    rectRadius: 0.05,
                    fill: { color: layer.color || colors.primary },
                    line: { type: 'none' }
                });
                slide.addText(layer.name, {
                    x: marginX + 0.06, y: ly, w: labelW - 0.12, h: layerH,
                    fontFace: boldFont, fontSize: 11, color: 'FFFFFF', bold: true, align: 'center', valign: 'middle', margin: 0
                });

                // 우측 컨테이너 + 노드들
                const nxStart = marginX + labelW + 0.12;
                slide.addShape(pptx.ShapeType.roundRect, {
                    x: nxStart, y: ly, w: nodesAreaW, h: layerH,
                    rectRadius: 0.04,
                    fill: { color: colors.bgLight || 'F8FAFC' },
                    line: { color: colors.cardBorder || '7F8FA9', width: 0.5 }
                });
                const nodes = layer.nodes || [];
                if (nodes.length > 0) {
                    const nGap = 0.10;
                    const nW = (nodesAreaW - 0.16 - nGap * (nodes.length - 1)) / nodes.length;
                    nodes.forEach((nd, nIdx) => {
                        slide.addShape(pptx.ShapeType.roundRect, {
                            x: nxStart + 0.08 + nIdx * (nW + nGap),
                            y: ly + 0.08,
                            w: nW,
                            h: layerH - 0.16,
                            rectRadius: 0.04,
                            fill: { color: 'FFFFFF' },
                            line: { color: layer.color || colors.primary, width: 0.75 }
                        });
                        slide.addText(nd, {
                            x: nxStart + 0.10 + nIdx * (nW + nGap),
                            y: ly + 0.08,
                            w: nW - 0.04,
                            h: layerH - 0.16,
                            fontFace: boldFont, fontSize: 10.5, color: colors.textPrimary, bold: true, align: 'center', valign: 'middle', margin: 0
                        });
                    });
                }
            });

            if (hasTable) {
                const tblY = contentY + diagH + 0.12;
                const tblH = contentH - diagH - 0.12;
                const bodyRowH = Math.max(0.28, (tblH - TABLE_HEADER_H) / item.tableData.rows.length);
                slide.addTable(buildStyledPptxTableRows(item.tableData, ctx), {
                    x: marginX, y: tblY, w: contentW,
                    rowH: [TABLE_HEADER_H, ...Array(item.tableData.rows.length).fill(bodyRowH)],
                    border: { pt: 0.5, color: colors.borderColor || '7F7F7F' },
                    autoPage: false
                });
            }
            break;
        }

        // B형: 이슈→개선과제 / As-Is vs To-Be 대칭 비교
        case LAYOUT_TYPES.TYPE_B_BEFORE_AFTER: {
            const arrowW = 0.5;
            const cardW = (contentW - arrowW) / 2;
            const deltaH = 0.56;
            const cardH = contentH - deltaH - 0.14;

            // 좌측 카드
            slide.addShape(pptx.ShapeType.roundRect, {
                x: marginX, y: contentY, w: cardW, h: 0.36,
                rectRadius: 0.04,
                fill: { color: colors.danger || 'DC2626' },
                line: { type: 'none' }
            });
            slide.addText('현행 문제점 / 이슈 (As-Is)', {
                x: marginX + 0.1, y: contentY, w: cardW - 0.2, h: 0.36,
                fontFace: boldFont, fontSize: 11, color: 'FFFFFF', bold: true, align: 'center', valign: 'middle', margin: 0
            });
            slide.addShape(pptx.ShapeType.rect, {
                x: marginX, y: contentY + 0.36, w: cardW, h: cardH - 0.36,
                fill: { color: 'FFF5F5' },
                line: { color: colors.danger || 'DC2626', width: 0.75 }
            });
            const asIs = item.asIsBullets || ['현행 문제점 1 입력', '현행 문제점 2 입력', '현행 문제점 3 입력'];
            slide.addText(
                asIs.map(b => ({ text: `• ${b}`, options: { breakLine: true, fontFace: bodyFont, fontSize: bodyPt, color: colors.textPrimary } })),
                { x: marginX + 0.15, y: contentY + 0.48, w: cardW - 0.3, h: cardH - 0.6, valign: 'top', lineSpacingMultiple: 1.25, margin: 0 }
            );

            // 중앙 화살표
            slide.addText('➔', {
                x: marginX + cardW, y: contentY + cardH / 2 - 0.25, w: arrowW, h: 0.5,
                fontFace: boldFont, fontSize: 22, color: colors.primary, align: 'center', valign: 'middle', margin: 0
            });

            // 우측 카드
            const rx = marginX + cardW + arrowW;
            slide.addShape(pptx.ShapeType.roundRect, {
                x: rx, y: contentY, w: cardW, h: 0.36,
                rectRadius: 0.04,
                fill: { color: colors.primary || '0072BA' },
                line: { type: 'none' }
            });
            slide.addText('목표 개선방향 / 과제 (To-Be)', {
                x: rx + 0.1, y: contentY, w: cardW - 0.2, h: 0.36,
                fontFace: boldFont, fontSize: 11, color: 'FFFFFF', bold: true, align: 'center', valign: 'middle', margin: 0
            });
            slide.addShape(pptx.ShapeType.rect, {
                x: rx, y: contentY + 0.36, w: cardW, h: cardH - 0.36,
                fill: { color: 'FFFFFF' },
                line: { color: colors.primary || '0072BA', width: 0.75 }
            });
            const toBe = item.toBeBullets || ['목표 개선방향 1 입력', '목표 개선방향 2 입력', '목표 개선방향 3 입력'];
            slide.addText(
                toBe.map(b => ({ text: `• ${b}`, options: { breakLine: true, fontFace: bodyFont, fontSize: bodyPt, color: colors.textPrimary } })),
                { x: rx + 0.15, y: contentY + 0.48, w: cardW - 0.3, h: cardH - 0.6, valign: 'top', lineSpacingMultiple: 1.25, margin: 0 }
            );

            // 하단 기대성과 바
            slide.addShape(pptx.ShapeType.rect, {
                x: marginX, y: contentY + cardH + 0.14, w: contentW, h: deltaH,
                fill: { color: colors.keyPointBg || 'F2F6FA' },
                line: { color: colors.primary, width: 0.75 }
            });
            slide.addText(item.deltaText || '■ [기대성과] 핵심 정량·정성 개선 효과를 기술합니다.', {
                x: marginX + 0.16, y: contentY + cardH + 0.14, w: contentW - 0.32, h: deltaH,
                fontFace: boldFont, fontSize: 11, color: colors.secondary || colors.primary, bold: true, valign: 'middle', margin: 0
            });
            break;
        }

        // D형: 좌우 2단 분석 카드
        case LAYOUT_TYPES.TYPE_D_2COL_CARDS: {
            const gap = 0.3;
            const cardW = (contentW - gap) / 2;
            const leftCard = item.leftCard || {
                title: '영역 1 : 핵심 추진 전략',
                items: ['세부 추진 내용 1', '세부 추진 내용 2', '세부 추진 내용 3']
            };
            const rightCard = item.rightCard || {
                title: '영역 2 : 세부 이행 요건',
                items: ['세부 이행 요건 1', '세부 이행 요건 2', '세부 이행 요건 3']
            };

            [leftCard, rightCard].forEach((card, idx) => {
                const cx = marginX + idx * (cardW + gap);
                const hdrColor = idx === 0 ? colors.primary : colors.secondary;
                slide.addShape(pptx.ShapeType.roundRect, {
                    x: cx, y: contentY, w: cardW, h: 0.38,
                    rectRadius: 0.04,
                    fill: { color: hdrColor },
                    line: { type: 'none' }
                });
                slide.addText(card.title, {
                    x: cx + 0.12, y: contentY, w: cardW - 0.24, h: 0.38,
                    fontFace: boldFont, fontSize: 11, color: 'FFFFFF', bold: true, align: 'center', valign: 'middle', margin: 0
                });
                slide.addShape(pptx.ShapeType.rect, {
                    x: cx, y: contentY + 0.38, w: cardW, h: contentH - 0.38,
                    fill: { color: 'FFFFFF' },
                    line: { color: colors.cardBorder || '7F8FA9', width: 0.5 }
                });
                slide.addText(
                    (card.items || []).map(it => ({
                        text: `• ${it}`,
                        options: { breakLine: true, fontFace: bodyFont, fontSize: bodyPt, color: colors.textPrimary }
                    })),
                    { x: cx + 0.16, y: contentY + 0.52, w: cardW - 0.32, h: contentH - 0.66, valign: 'top', lineSpacingMultiple: 1.25, margin: 0 }
                );
            });
            break;
        }

        // E형: 2×2 SWOT / 매트릭스
        case LAYOUT_TYPES.TYPE_E_MATRIX: {
            const gap = 0.2;
            const qW = (contentW - gap) / 2;
            const qH = (contentH - gap) / 2;
            const matrixData = item.matrixData || [
                { title: '강점 (Strength)', color: colors.primary, items: ['핵심 강점 1', '핵심 강점 2'] },
                { title: '약점 (Weakness)', color: colors.danger || 'DC2626', items: ['핵심 약점 1', '핵심 약점 2'] },
                { title: '기회 (Opportunity)', color: colors.success || '16A34A', items: ['외부 기회 1', '외부 기회 2'] },
                { title: '위협 (Threat)', color: colors.warning || 'D97706', items: ['외부 위협 1', '외부 위협 2'] }
            ];

            matrixData.slice(0, 4).forEach((m, idx) => {
                const col = idx % 2;
                const row = Math.floor(idx / 2);
                const qx = marginX + col * (qW + gap);
                const qy = contentY + row * (qH + gap);

                slide.addShape(pptx.ShapeType.rect, {
                    x: qx, y: qy, w: qW, h: 0.36,
                    fill: { color: m.color || colors.primary },
                    line: { type: 'none' }
                });
                slide.addText(m.title, {
                    x: qx + 0.12, y: qy, w: qW - 0.24, h: 0.36,
                    fontFace: boldFont, fontSize: 11, color: 'FFFFFF', bold: true, align: 'center', valign: 'middle', margin: 0
                });
                slide.addShape(pptx.ShapeType.rect, {
                    x: qx, y: qy + 0.36, w: qW, h: qH - 0.36,
                    fill: { color: 'FFFFFF' },
                    line: { color: m.color || colors.cardBorder, width: 0.75 }
                });
                slide.addText(
                    (m.items || []).map(it => ({
                        text: `• ${it}`,
                        options: { breakLine: true, fontFace: bodyFont, fontSize: bodyPt, color: colors.textPrimary }
                    })),
                    { x: qx + 0.14, y: qy + 0.46, w: qW - 0.28, h: qH - 0.56, valign: 'top', lineSpacingMultiple: 1.2, margin: 0 }
                );
            });
            break;
        }

        default:
            break;
    }
}

// ── 2. Word (DOCX) 보고서 빌더 ────────────────────────────────────
function buildDocxTable(headers, rows, colors) {
    return new docx.Table({
        width: { size: 100, type: docx.WidthType.PERCENTAGE },
        rows: [
            new docx.TableRow({
                children: headers.map(h => new docx.TableCell({
                    children: [new docx.Paragraph({
                        alignment: docx.AlignmentType.CENTER,
                        children: [new docx.TextRun({ text: String(h ?? ''), bold: true, color: colors.tableHeaderText || 'FFFFFF' })]
                    })],
                    shading: { fill: colors.tableHeaderBg || colors.primary || '0072BA' },
                    margins: { top: 90, bottom: 90, left: 100, right: 100 }
                }))
            }),
            ...rows.map((row, rIdx) => new docx.TableRow({
                children: row.map((cell, cIdx) => new docx.TableCell({
                    children: [new docx.Paragraph({
                        alignment: cIdx === 0 ? docx.AlignmentType.CENTER : docx.AlignmentType.LEFT,
                        children: [new docx.TextRun({ text: String(cell ?? ''), bold: cIdx === 0 })]
                    })],
                    shading: { fill: cIdx === 0 ? (colors.tableFirstColBg || 'F2F2F2') : (rIdx % 2 === 1 ? 'FAFAFA' : 'FFFFFF') },
                    margins: { top: 75, bottom: 75, left: 100, right: 100 }
                }))
            }))
        ]
    });
}

function renderDocxLayoutChildren(item, tokens) {
    const { colors } = tokens;
    const layoutType = item.layoutType || LAYOUT_TYPES.TYPE_A_TABLE;
    const children = [];

    if (layoutType === LAYOUT_TYPES.TYPE_F_COVER) {
        children.push(new docx.Paragraph({
            text: item.subtitle || `${item.chapter || ''} · 표준 산출물 초안`,
            spacing: { before: 400, after: 200 }
        }));
        return children;
    }

    if (layoutType === LAYOUT_TYPES.TYPE_G_TOC) {
        children.push(new docx.Paragraph({ text: '(별첨 목차 명세 엑셀 및 본문 장·절 참조)', spacing: { after: 160 } }));
        return children;
    }

    if (layoutType === LAYOUT_TYPES.TYPE_I_KV_SPEC) {
        const kv = item.kvRows || [['항목', '내용']];
        children.push(buildDocxTable(['구분', '세부 정의 및 내용'], kv, colors));
        return children;
    }

    if (layoutType === LAYOUT_TYPES.TYPE_B_BEFORE_AFTER) {
        const asIs = item.asIsBullets || ['현행 문제점'];
        const toBe = item.toBeBullets || ['목표 개선방향'];
        const maxLen = Math.max(asIs.length, toBe.length);
        const rows = Array.from({ length: maxLen }, (_, i) => [asIs[i] || '', toBe[i] || '']);
        children.push(buildDocxTable(['현행 문제점 (As-Is)', '목표 개선방향 (To-Be)'], rows, colors));
        if (item.deltaText) {
            children.push(new docx.Paragraph({ text: item.deltaText, spacing: { before: 140 } }));
        }
        return children;
    }

    if (layoutType === LAYOUT_TYPES.TYPE_C_PROCESS && item.steps?.length) {
        const rows = item.steps.map(s => [s.num, s.title, s.period || '-', (s.desc || '').replace(/\n/g, ' / ')]);
        children.push(buildDocxTable(['단계', '단계명', '기간/주체', '주요 활동'], rows, colors));
        if (item.tableData?.rows?.length) {
            children.push(new docx.Paragraph({ text: '', spacing: { after: 120 } }));
            children.push(buildDocxTable(item.tableData.headers, item.tableData.rows, colors));
        }
        return children;
    }

    if (layoutType === LAYOUT_TYPES.TYPE_K_ARCH_DIAGRAM && item.archLayers?.length) {
        const rows = item.archLayers.map(l => [l.name, (l.nodes || []).join(', ')]);
        children.push(buildDocxTable(['아키텍처 계층', '주요 구성 요소'], rows, colors));
        if (item.tableData?.rows?.length) {
            children.push(new docx.Paragraph({ text: '', spacing: { after: 120 } }));
            children.push(buildDocxTable(item.tableData.headers, item.tableData.rows, colors));
        }
        return children;
    }

    if (layoutType === LAYOUT_TYPES.TYPE_D_2COL_CARDS) {
        const lc = item.leftCard || { title: '영역 1', items: [] };
        const rc = item.rightCard || { title: '영역 2', items: [] };
        const rows = [[lc.title, (lc.items || []).join('\n')], [rc.title, (rc.items || []).join('\n')]];
        children.push(buildDocxTable(['구분', '주요 내용'], rows, colors));
        return children;
    }

    if (layoutType === LAYOUT_TYPES.TYPE_E_MATRIX && item.matrixData?.length) {
        const rows = item.matrixData.map(m => [m.title, (m.items || []).join(' / ')]);
        children.push(buildDocxTable(['구분', '핵심 요인'], rows, colors));
        return children;
    }

    if (item.keyPoints?.length) {
        item.keyPoints.forEach(kp => {
            children.push(new docx.Paragraph({ text: kp, bullet: { level: 0 }, spacing: { after: 80 } }));
        });
    }

    if (item.tableData?.rows?.length) {
        children.push(buildDocxTable(item.tableData.headers, item.tableData.rows, colors));
    }
    if (layoutType === LAYOUT_TYPES.TYPE_J_MULTI_TABLE && item.secondaryTableData?.rows?.length) {
        children.push(new docx.Paragraph({ text: '', spacing: { after: 140 } }));
        children.push(buildDocxTable(item.secondaryTableData.headers, item.secondaryTableData.rows, colors));
    }

    return children;
}

export async function buildDocxDocument(slidesData, tokens) {
    const { colors, pageLayout } = tokens;
    const sections = [];

    slidesData.forEach((slideItem, index) => {
        const breadcrumbText = [slideItem.chapter, slideItem.section, slideItem.subsection]
            .filter(Boolean)
            .join(' > ') || 'Ⅰ. 사업 개요';

        const children = [
            new docx.Paragraph({
                children: [
                    new docx.TextRun({ text: breadcrumbText, bold: true, size: 19, color: colors.textSecondary }),
                    new docx.TextRun({
                        text: `\t${pageLayout.projectName}${slideItem.reqId ? ` [${slideItem.reqId}]` : ''}`,
                        bold: true, size: 19, color: colors.primary
                    })
                ],
                tabStops: [{ type: docx.TabStopType.RIGHT, position: docx.TabStopPosition.MAX }],
                spacing: { after: 100 }
            }),
            new docx.Paragraph({
                text: slideItem.title || '표준 장표 제목',
                heading: docx.HeadingLevel.HEADING_1,
                spacing: { after: 160 }
            })
        ];

        if (slideItem.headMessage) {
            children.push(new docx.Table({
                width: { size: 100, type: docx.WidthType.PERCENTAGE },
                rows: [new docx.TableRow({
                    children: [new docx.TableCell({
                        children: [new docx.Paragraph({
                            children: [
                                new docx.TextRun({ text: '[핵심 방향] ', bold: true, color: colors.primary }),
                                new docx.TextRun({ text: slideItem.headMessage, bold: true, color: colors.textPrimary })
                            ]
                        })],
                        shading: { fill: colors.keyPointBg || 'F2F6FA' },
                        borders: {
                            left: { style: docx.BorderStyle.SINGLE, size: 24, color: colors.primary },
                            top: { style: docx.BorderStyle.SINGLE, size: 4, color: colors.borderColor },
                            right: { style: docx.BorderStyle.SINGLE, size: 4, color: colors.borderColor },
                            bottom: { style: docx.BorderStyle.SINGLE, size: 4, color: colors.borderColor }
                        },
                        margins: { top: 120, bottom: 120, left: 160, right: 160 }
                    })]
                })]
            }));
            children.push(new docx.Paragraph({ text: '', spacing: { after: 160 } }));
        }

        children.push(...renderDocxLayoutChildren(slideItem, tokens));
        if (index < slidesData.length - 1) {
            children.push(new docx.Paragraph({ children: [new docx.PageBreak()] }));
        }
        sections.push(...children);
    });

    const doc = new docx.Document({
        sections: [{
            properties: { page: { margin: { top: 1100, bottom: 1100, left: 1100, right: 1100 } } },
            children: sections
        }]
    });
    return await docx.Packer.toBlob(doc);
}

// ── 3. Excel (XLSX) 워크북 빌더 (ExcelJS) ─────────────────────────
export async function buildXlsxWorkbook(slidesData, tokens) {
    const workbook = new ExcelJS.Workbook();
    workbook.creator = '건강한 프로젝트 (Uniform Document Generator)';
    workbook.created = new Date();
    const { colors } = tokens;

    const sheet = workbook.addWorksheet('장표_스캐폴딩_목차명세');
    sheet.views = [{ showGridLines: true }];

    sheet.columns = [
        { header: 'No.', width: 7 },
        { header: '대장', width: 20 },
        { header: '중절', width: 22 },
        { header: '소항', width: 20 },
        { header: '장표 제목', width: 34 },
        { header: '요구사항 ID', width: 14 },
        { header: '마스터 레이아웃', width: 24 },
        { header: '레이아웃 타입', width: 26 },
        { header: '섹션 배너', width: 24 },
        { header: '핵심 헤드메시지', width: 42 },
        { header: '추천 근거', width: 28 },
        { header: '담당자', width: 12 }
    ];

    const headRow = sheet.getRow(1);
    headRow.height = 28;
    headRow.eachCell(cell => {
        cell.font = { name: 'KoPub돋움체 Bold', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${colors.primary}` } };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
    });

    slidesData.forEach((s, idx) => {
        const master = s.masterLayout || getDefaultMasterLayout(s.layoutType);
        const r = sheet.addRow([
            idx + 1,
            s.chapter || '-',
            s.section || '-',
            s.subsection || '-',
            s.title || '-',
            s.reqId || '-',
            MASTER_LAYOUT_LABELS[master] || master,
            LAYOUT_LABELS[s.layoutType] || s.layoutType || '-',
            s.bannerTitle || '-',
            s.headMessage || '-',
            s.recommendReason || '-',
            s.owner || '-'
        ]);
        r.height = 24;
        r.alignment = { vertical: 'middle', wrapText: true };
        r.getCell(1).alignment = { vertical: 'middle', horizontal: 'center' };
        r.getCell(6).alignment = { vertical: 'middle', horizontal: 'center' };
    });

    const buffer = await workbook.xlsx.writeBuffer();
    return new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

// ── 4. 3종 표준 산출물 통합 ZIP 패키징 ────────────────────────────
export async function buildAllFormatsZip(slidesData, tokens, fileNameBase, options = {}) {
    const zip = new JSZip();
    const pptxBlob = await buildPptxDeck(slidesData, tokens, options);
    const docxBlob = await buildDocxDocument(slidesData, tokens);
    const xlsxBlob = await buildXlsxWorkbook(slidesData, tokens);

    zip.file(`${fileNameBase}.pptx`, await pptxBlob.arrayBuffer());
    zip.file(`${fileNameBase}.docx`, await docxBlob.arrayBuffer());
    zip.file(`${fileNameBase}.xlsx`, await xlsxBlob.arrayBuffer());

    return await zip.generateAsync({
        type: 'blob',
        mimeType: 'application/zip',
        compression: 'DEFLATE',
        compressionOptions: { level: 6 }
    });
}
