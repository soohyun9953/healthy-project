/**
 * tocExcelImporter.js
 * 다양한 형식의 ISP 목차 엑셀(.xlsx/.xls)을 표준 장표 배열로 안전하게 파싱합니다.
 *
 * 지원 형식:
 *  1) PPT 목차 생성기 내보내기 형식 (구분[장/절/항] · 번호 · 장 · 절 · 항 · 제목 · 출처 파일)
 *  2) 표준 산출물 일괄 생성기 엑셀 (대장 · 중절 · 소항 · 장표제목 / 장표 제목 · 요구사항ID · 레이아웃타입 등)
 *  3) 일반 프로젝트 WBS/목차 엑셀 (대분류/중분류/소분류/슬라이드명/과제명, 상단 제목행 포함, 병합 셀 이어받기)
 *  4) 헤더명 미매칭 시에도 텍스트 열 휴리스틱으로 추출 (동일 더미 '가져온 장표 #N' 남발 방지)
 */
import * as XLSX from 'xlsx';
import {
    LAYOUT_TYPES,
    LAYOUT_LABELS,
    MASTER_LAYOUTS,
    MASTER_LAYOUT_LABELS,
    getDefaultMasterLayout,
    applyTemplateRecommendation
} from '../data/ispTemplateCatalog.js';

function normHeader(val) {
    return String(val ?? '')
        .replace(/[\r\n\t\s]+/g, '')
        .replace(/[()[\]·•:：/\\_-]/g, '')
        .toLowerCase();
}

function cleanCell(val) {
    if (val === null || val === undefined) return '';
    return String(val).replace(/\r\n/g, '\n').trim();
}

// 헤더 별칭 사전 (normHeader 기준)
const HEADER_ALIASES = {
    kind: ['구분', '레벨구분', '목차구분', '유형구분', '단계구분', 'leveltype', 'kind'],
    code: ['번호', '목차번호', '절번호', '코드', 'no', 'num', 'code'],
    chapter: ['대장', '대분류', '장', '장구분', '장제목', '1단계', '1레벨', 'lv1', 'level1', 'chapter', '영역', '분야', '산출물명', '산출물'],
    section: ['중절', '중분류', '절', '절구분', '절제목', '2단계', '2레벨', 'lv2', 'level2', 'section', '세부영역'],
    subsection: ['소항', '소분류', '항', '세절', '항제목', '3단계', '3레벨', 'lv3', 'level3', 'subsection'],
    title: [
        '장표제목', '슬라이드제목', '슬라이드명', '장표명', '제목', '목차명', '목차제목',
        '세부항목', '세부과제명', '과제명', '이행과제명', '요구사항명', '요구사항명칭',
        '항목명', '장표내용', 'title', 'slidetitle', 'name'
    ],
    reqId: ['요구사항id', '요구사항번호', '요구사항코드', 'reqid', '과제id', '과제번호', 'id'],
    owner: ['담당자', '작성자', '담당', '수행자', '책임자', 'owner', 'author'],
    layoutType: ['레이아웃타입', '레이아웃', '템플릿타입', '템플릿유형', '템플릿', '장표유형', 'layouttype', 'layout'],
    masterLayout: ['마스터레이아웃', '마스터', '슬라이드마스터', 'masterlayout', 'master'],
    bannerTitle: ['섹션배너', '배너', '소타이틀', '소제목', 'banner', 'bannertitle'],
    keywords: ['핵심키워드', '키워드', '태그', 'keywords', 'keyword'],
    headMessage: ['헤드메시지거버닝', '핵심헤드메시지', '헤드메시지', '거버닝메시지', '거버닝', '핵심방향', '요약', 'headmessage', 'governing'],
    sourceFile: ['출처파일', '출처파일명', '파일명', '원본파일', 'sourcefile', 'file']
};

// 한글 라벨 → 코드 역매핑 테이블
const LAYOUT_REVERSE_MAP = (() => {
    const map = {};
    Object.values(LAYOUT_TYPES).forEach(code => {
        map[normHeader(code)] = code;
    });
    Object.entries(LAYOUT_LABELS).forEach(([code, label]) => {
        map[normHeader(label)] = code;
        // 'A형: 표준 정형표' -> '표준정형표', 'a형'
        const parts = label.split(':');
        if (parts.length > 1) {
            map[normHeader(parts[0])] = code;
            map[normHeader(parts[1])] = code;
        }
    });
    return map;
})();

const MASTER_REVERSE_MAP = (() => {
    const map = {};
    Object.values(MASTER_LAYOUTS).forEach(code => {
        map[normHeader(code)] = code;
    });
    Object.entries(MASTER_LAYOUT_LABELS).forEach(([code, label]) => {
        map[normHeader(label)] = code;
        const short = label.replace(/\([^)]*\)/g, '');
        map[normHeader(short)] = code;
    });
    return map;
})();

function resolveLayoutCode(raw) {
    if (!raw) return '';
    const key = normHeader(raw);
    if (LAYOUT_REVERSE_MAP[key]) return LAYOUT_REVERSE_MAP[key];
    // 부분 일치 보조
    for (const [k, code] of Object.entries(LAYOUT_REVERSE_MAP)) {
        if (k.length >= 3 && (key.includes(k) || k.includes(key))) return code;
    }
    return '';
}

function resolveMasterCode(raw) {
    if (!raw) return '';
    const key = normHeader(raw);
    if (MASTER_REVERSE_MAP[key]) return MASTER_REVERSE_MAP[key];
    if (key.includes('거버닝x')) return MASTER_LAYOUTS.GOV_X_TITLE_X;
    if (key.includes('거버닝o') && key.includes('타이틀x')) return MASTER_LAYOUTS.GOV_O_TITLE_X;
    if (key.includes('거버닝o') && key.includes('타이틀o')) return MASTER_LAYOUTS.GOV_O_TITLE_O;
    if (key.includes('표지')) return MASTER_LAYOUTS.COVER;
    if (key.includes('목차')) return MASTER_LAYOUTS.TOC;
    return '';
}

/**
 * 병합 셀(!merges)의 좌상단 값을 영역 내 나머지 셀에도 채워 2D 배열로 반환
 */
function sheetToFilledMatrix(ws) {
    const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false });
    const merges = ws['!merges'] || [];
    for (const m of merges) {
        const topVal = matrix[m.s.r]?.[m.s.c];
        if (topVal === undefined || topVal === '') continue;
        for (let r = m.s.r; r <= m.e.r; r++) {
            if (!matrix[r]) continue;
            for (let c = m.s.c; c <= m.e.c; c++) {
                if (matrix[r][c] === undefined || matrix[r][c] === '') {
                    matrix[r][c] = topVal;
                }
            }
        }
    }
    return matrix;
}

/**
 * 상위 최대 12행 중 헤더 별칭 일치 수가 가장 높은 행을 헤더 행으로 자동 탐지
 */
function detectHeaderRow(matrix) {
    const scanLimit = Math.min(matrix.length, 12);
    let bestRowIdx = -1;
    let bestScore = 0;
    let bestColMap = {};

    for (let r = 0; r < scanLimit; r++) {
        const row = matrix[r] || [];
        const colMap = {};
        let score = 0;
        const usedCols = new Set();

        for (let c = 0; c < row.length; c++) {
            const h = normHeader(row[c]);
            if (!h) continue;

            for (const [field, aliases] of Object.entries(HEADER_ALIASES)) {
                if (colMap[field] !== undefined) continue;
                if (aliases.includes(h)) {
                    colMap[field] = c;
                    usedCols.add(c);
                    // title / chapter / section / kind 매칭 가중치
                    score += (field === 'title' || field === 'chapter' || field === 'section' || field === 'kind') ? 3 : 2;
                    break;
                }
            }
        }

        // 2차 부분 포함 매칭 (예: '산출물장표제목', '세부목차(제목)' 등)
        for (let c = 0; c < row.length; c++) {
            if (usedCols.has(c)) continue;
            const h = normHeader(row[c]);
            if (!h || h.length < 2) continue;
            for (const [field, aliases] of Object.entries(HEADER_ALIASES)) {
                if (colMap[field] !== undefined) continue;
                if (aliases.some(a => a.length >= 2 && h.includes(a))) {
                    colMap[field] = c;
                    usedCols.add(c);
                    score += 1;
                    break;
                }
            }
        }

        if (score > bestScore) {
            bestScore = score;
            bestRowIdx = r;
            bestColMap = colMap;
        }
    }

    return { headerRowIdx: bestRowIdx, colMap: bestColMap, score: bestScore };
}

function isSummaryLabel(text) {
    const t = cleanCell(text);
    if (!t) return false;
    return /^(합\s*계|소\s*계|총\s*계|계|total|subtotal)$/i.test(t);
}

function isSummaryOrNoiseRow(text) {
    const t = cleanCell(text);
    if (!t) return true;
    return isSummaryLabel(t);
}

/**
 * 워크북 내 가장 목차 데이터에 적합한 시트 선택
 */
function pickBestSheet(wb) {
    const preferredNames = ['목차', '장표목차스캐폴딩', '장표_스캐폴딩_목차명세', '산출물목차', 'toc'];
    for (const name of wb.SheetNames) {
        if (preferredNames.includes(normHeader(name)) || /목차|스캐폴딩|toc/i.test(name)) {
            const ws = wb.Sheets[name];
            const matrix = sheetToFilledMatrix(ws);
            if (matrix.length >= 2) {
                return { sheetName: name, matrix, detected: detectHeaderRow(matrix) };
            }
        }
    }

    let best = null;
    for (const name of wb.SheetNames) {
        const ws = wb.Sheets[name];
        const matrix = sheetToFilledMatrix(ws);
        if (matrix.length < 2) continue;
        const detected = detectHeaderRow(matrix);
        if (!best || detected.score > best.detected.score) {
            best = { sheetName: name, matrix, detected };
        }
    }
    if (best) return best;

    const firstName = wb.SheetNames[0];
    const firstMatrix = sheetToFilledMatrix(wb.Sheets[firstName]);
    return { sheetName: firstName, matrix: firstMatrix, detected: detectHeaderRow(firstMatrix) };
}

/**
 * 형식 1: PPT 목차 생성기 계층형 (구분 = 장 / 절 / 항 + 제목) 파싱
 */
function parseHierarchicalToc(dataRows, colMap, baseTs) {
    const get = (row, field) => (colMap[field] !== undefined ? cleanCell(row[colMap[field]]) : '');

    // 먼저 구조화된 엔트리 목록 구성
    const rawEntries = [];
    for (const row of dataRows) {
        const kind = get(row, 'kind');
        const title = get(row, 'title');
        const code = get(row, 'code');
        const sourceFile = get(row, 'sourceFile');
        if (!title || isSummaryOrNoiseRow(title) || isSummaryOrNoiseRow(kind)) continue;
        rawEntries.push({ kind, code, title, sourceFile });
    }

    // 장 -> 절 -> 항 트리 조립
    const slides = [];
    let curChapter = '';
    let curSection = '';
    let autoCount = 0;

    rawEntries.forEach((entry, idx) => {
        const nextEntry = rawEntries[idx + 1];
        const k = entry.kind;

        if (/^장$|chapter/i.test(k)) {
            curChapter = entry.code ? `${entry.code}. ${entry.title}` : entry.title;
            curSection = '';
            // 장 표지 슬라이드 1장 생성
            autoCount += 1;
            const cover = applyTemplateRecommendation({
                id: `slide-imp-${baseTs}-${slides.length}`,
                chapter: curChapter,
                section: curChapter,
                subsection: '',
                title: `${curChapter} 표지`,
                subtitle: entry.sourceFile ? `${entry.sourceFile.replace(/\.pptx$/i, '')}` : `${curChapter} 산출물`,
                reqId: '',
                owner: '담당자',
                keywords: '표지',
                headMessage: ''
            }, { overwriteContent: true });
            slides.push(cover);
            return;
        }

        if (/^절$|section/i.test(k)) {
            curSection = entry.code ? `${entry.code} ${entry.title}` : entry.title;
            // 바로 다음에 하위 '항'이 있으면 절은 부모 경로로만 사용하고, 하위가 없으면 절 자체를 장표로 생성
            const hasSubChild = nextEntry && /^항$|세절|subsection/i.test(nextEntry.kind);
            if (hasSubChild) return;

            autoCount += 1;
            slides.push(applyTemplateRecommendation({
                id: `slide-imp-${baseTs}-${slides.length}`,
                chapter: curChapter || (entry.sourceFile ? entry.sourceFile.replace(/\.pptx$/i, '') : 'Ⅰ. 사업 개요'),
                section: curSection,
                subsection: '',
                title: entry.title,
                reqId: '',
                owner: '담당자',
                keywords: entry.title,
                headMessage: ''
            }, { overwriteContent: true }));
            return;
        }

        // '항' 또는 기타 리프 항목
        const subLabel = entry.code ? `${entry.code} ${entry.title}` : entry.title;
        autoCount += 1;
        slides.push(applyTemplateRecommendation({
            id: `slide-imp-${baseTs}-${slides.length}`,
            chapter: curChapter || (entry.sourceFile ? entry.sourceFile.replace(/\.pptx$/i, '') : 'Ⅰ. 사업 개요'),
            section: curSection || entry.title,
            subsection: subLabel,
            title: entry.title,
            reqId: '',
            owner: '담당자',
            keywords: entry.title,
            headMessage: ''
        }, { overwriteContent: true }));
    });

    return { slides, autoCount };
}

/**
 * 형식 2: 표준 테이블형 목차 엑셀 파싱 (병합 셀 이어받기 + 한글 라벨 역매핑)
 */
function parseTabularToc(dataRows, colMap, baseTs) {
    const get = (row, field) => (colMap[field] !== undefined ? cleanCell(row[colMap[field]]) : '');
    const slides = [];
    let autoCount = 0;
    let lastChapter = '';
    let lastSection = '';

    for (let i = 0; i < dataRows.length; i++) {
        const row = dataRows[i];
        if (!row || row.every(v => !cleanCell(v))) continue;

        let chapter = get(row, 'chapter');
        let section = get(row, 'section');
        const subsection = get(row, 'subsection');
        let title = get(row, 'title');
        const reqId = get(row, 'reqId');
        const owner = get(row, 'owner');
        const bannerTitle = get(row, 'bannerTitle');
        const keywords = get(row, 'keywords');
        const headMessage = get(row, 'headMessage');
        const rawLayout = get(row, 'layoutType');
        const rawMaster = get(row, 'masterLayout');

        // 요약/합계 행 제외 (대장·중절·제목 중 어느 하나라도 '합계/소계/총계'면 스킵)
        if (isSummaryLabel(chapter) || isSummaryLabel(section) || isSummaryLabel(title)) {
            continue;
        }

        // 제목이 비어 있으면 소항 → 중절 → 대장 순으로 승격
        if (!title) {
            title = subsection || section || chapter;
        }
        if (!title || isSummaryOrNoiseRow(title)) continue;

        // 병합/생략된 대장·중절 이전 행 이어받기
        if (chapter) {
            lastChapter = chapter;
        } else {
            chapter = lastChapter;
        }
        if (section) {
            lastSection = section;
        } else if (subsection || title !== chapter) {
            section = lastSection;
        }

        const base = {
            id: `slide-imp-${baseTs}-${slides.length}`,
            chapter: chapter || 'Ⅰ. 사업 개요',
            section: section || title,
            subsection,
            title,
            reqId,
            owner: owner || '담당자',
            bannerTitle,
            keywords,
            headMessage
        };

        const resolvedLayout = resolveLayoutCode(rawLayout);
        const resolvedMaster = resolveMasterCode(rawMaster);

        if (resolvedLayout) {
            slides.push({
                ...base,
                layoutType: resolvedLayout,
                masterLayout: resolvedMaster || getDefaultMasterLayout(resolvedLayout)
            });
        } else {
            autoCount += 1;
            slides.push(applyTemplateRecommendation(base, { overwriteContent: true }));
        }
    }

    return { slides, autoCount };
}

/**
 * 형식 3: 헤더명이 전혀 매칭되지 않는 자유 형식 엑셀 폴백 (텍스트 열 자동 추론)
 */
function parsePositionalFallback(matrix, baseTs) {
    // 데이터가 있는 행들만 필터링
    const nonEmpty = matrix.filter(r => r && r.some(v => cleanCell(v)));
    if (nonEmpty.length === 0) return { slides: [], autoCount: 0 };

    // 첫 행이 헤더처럼 보이면(짧은 문자열 위주) 스킵
    const startIdx = nonEmpty.length > 1 ? 1 : 0;
    const dataRows = nonEmpty.slice(startIdx);
    const colCount = Math.max(...dataRows.map(r => r.length));

    // 열별 평균 문자 길이와 비숫자 비율 계산 -> 가장 서술적인 열을 제목 열로 선택
    const colStats = Array.from({ length: colCount }, (_, c) => {
        let textRows = 0;
        let totalLen = 0;
        for (const r of dataRows) {
            const v = cleanCell(r[c]);
            if (v && !/^\d+([.-]\d+)*$/.test(v)) {
                textRows += 1;
                totalLen += v.length;
            }
        }
        return { c, textRows, avgLen: textRows ? totalLen / textRows : 0 };
    }).filter(s => s.textRows >= Math.max(1, dataRows.length * 0.25));

    if (colStats.length === 0) return { slides: [], autoCount: 0 };

    // 평균 길이가 가장 긴 텍스트 열 = title, 그 왼쪽 텍스트 열들 = chapter / section
    const sortedByLen = [...colStats].sort((a, b) => b.avgLen - a.avgLen);
    const titleCol = sortedByLen[0].c;
    const leftTextCols = colStats.filter(s => s.c < titleCol).map(s => s.c);

    const colMap = { title: titleCol };
    if (leftTextCols.length >= 2) {
        colMap.chapter = leftTextCols[0];
        colMap.section = leftTextCols[1];
    } else if (leftTextCols.length === 1) {
        colMap.chapter = leftTextCols[0];
    }

    return parseTabularToc(dataRows, colMap, baseTs);
}

/**
 * 엑셀 ArrayBuffer / Uint8Array를 파싱해 장표 목록과 진단 요약을 반환
 */
export function parseTocExcelWorkbook(arrayBufferOrUint8) {
    const data = arrayBufferOrUint8 instanceof Uint8Array
        ? arrayBufferOrUint8
        : new Uint8Array(arrayBufferOrUint8);
    const wb = XLSX.read(data, { type: 'array' });
    if (!wb.SheetNames.length) {
        throw new Error('엑셀 파일에 시트가 없습니다.');
    }

    const { sheetName, matrix, detected } = pickBestSheet(wb);
    const baseTs = Date.now();
    const { headerRowIdx, colMap, score } = detected;

    const detectedHeaders = headerRowIdx >= 0
        ? (matrix[headerRowIdx] || []).map(cleanCell).filter(Boolean)
        : (matrix[0] || []).map(cleanCell).filter(Boolean);

    // 1) 계층형 TOC 판별: kind('구분') 열이 있고 실제 값에 '장'/'절'/'항'이 포함된 경우
    if (score >= 3 && colMap.kind !== undefined && colMap.title !== undefined) {
        const dataRows = matrix.slice(headerRowIdx + 1);
        const hasHierKinds = dataRows.slice(0, 30).some(r => /^(장|절|항)$/i.test(cleanCell(r[colMap.kind])));
        if (hasHierKinds) {
            const { slides, autoCount } = parseHierarchicalToc(dataRows, colMap, baseTs);
            return {
                slides,
                autoCount,
                formatLabel: '계층형 목차 (장·절·항 자동 조립)',
                sheetName,
                detectedHeaders,
                colMap
            };
        }
    }

    // 2) 표준 테이블형 목차 (title/chapter/section 중 하나 이상 매칭)
    if (score >= 2 && (colMap.title !== undefined || colMap.section !== undefined || colMap.chapter !== undefined)) {
        const dataRows = matrix.slice(headerRowIdx + 1);
        const { slides, autoCount } = parseTabularToc(dataRows, colMap, baseTs);
        return {
            slides,
            autoCount,
            formatLabel: '표준 목차 테이블형',
            sheetName,
            detectedHeaders,
            colMap
        };
    }

    // 3) 자유 형식 폴백
    const { slides, autoCount } = parsePositionalFallback(matrix, baseTs);
    return {
        slides,
        autoCount,
        formatLabel: '자유 형식(텍스트 열 자동 추론)',
        sheetName,
        detectedHeaders,
        colMap
    };
}
