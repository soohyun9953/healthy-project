// ─────────────────────────────────────────────────────────────────────────────
// 표준 상단 목차 넘버링 규칙 (표준산출물 검증 ↔ PPT 일괄편집 옵션 G 공용 엔진)
//
//  1단계 : x.            예) 3. 법제도 분석
//  2단계 : x.x           예) 3.5. 의료법
//  3단계 : x.x.x         예) 3.5.1 의료법상 진료기록 관리의 의무
//  4단계 : x.x.x > 세부   예) 3.5.1 의료법상 진료기록 관리의 의무 > 열람·제공
//
//  배치: 좌측하단 = 현재 목차(가장 깊은 단계), 좌측상단 = 바로 위 단계, 우측 = 1단계
//   - 1단계 슬라이드 : 좌측하단 x.
//   - 2단계 슬라이드 : 좌측상단 x.     / 좌측하단 x.x
//   - 3·4단계 슬라이드: 좌측상단 x.x   / 좌측하단 x.x.x [> 세부]
//
//  다음 슬라이드의 번호는 1·2·3단계를 차례로 비교해 '이어짐(같은 목차)' 또는 '변경(다음 목차)'으로 판정
//   - 같은 목차명이면 번호 유지 (4단계 세부 목차만 바뀌어도 유지)
//   - 목차명이 바뀌면 그 단계 번호 +1, 그 아래 단계는 1부터 다시 시작
//   - 처음 나오는 하위 단계는 1부터 시작
//   - 파일의 첫 번호 슬라이드는 기준으로 삼음(분할 파일 대응)
//   - 같은 제목이 연속되면 끝에 (순번/총장수), 한 장이면 표기 없음
// ─────────────────────────────────────────────────────────────────────────────

export const RIGHT_AREA_X = 5500000;   // 이보다 오른쪽 = 우측 1단계 영역
export const HEADER_MAX_Y = 1300000;   // 상단 헤더 영역 (제목 개체 틀은 위치와 무관하게 포함)

const PAGE_SUFFIX_RE = /\s*[(（]\s*(\d+)\s*[/／]\s*(\d+)\s*[)）]\s*$/; // (1/2), ( 1 / 2 ), 전각 （1／2）
const ROMAN_HEAD_RE = /^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]|(?:I|II|III|IV|V|VI|VII|VIII|IX|X)(?=[.\s]|$))/;
const compact = (s) => String(s || '').replace(/\s+/g, '');

// 헤더 후보 텍스트 여부 (본문 배너·연도·긴 문장 제외)
export function isHeaderCandidateText(text) {
    const t = String(text || '').trim();
    if (!t || t.startsWith('<') || t.length > 60 || t.includes('|')) return false;
    if (/^\s*(19|20)\d{2}\b/.test(t)) return false;
    return true;
}

// '3.5.1 제목 > 세부 (1/2)' → 번호·제목 분해 (번호 뒤에 점 또는 공백이 와야 함)
export function parseNumberedTitle(text) {
    const raw = String(text || '');
    const m = raw.match(/^(\s*)(\d{1,2}(?:\.\d{1,2})*)(\.?)([ \t\u00a0]*)([\s\S]*)$/);
    if (!m) return null;
    const [, lead, numStr, dot, space, restRaw] = m;
    if (!dot && !space) return null;
    const rest = restRaw.trim();
    if (!rest || /^[/%)~\-:]/.test(rest)) return null;
    const nums = numStr.split('.').map(n => parseInt(n, 10));
    const pm = rest.match(PAGE_SUFFIX_RE);
    const pageless = rest.replace(PAGE_SUFFIX_RE, '').trim();
    const [mainRaw, ...subParts] = pageless.split(/\s*[>›»]\s*/);
    return {
        raw, lead, numStr, nums, trailingDot: !!dot, space, rest, pageless,
        main: mainRaw.trim(), sub: subParts.join(' > ').trim(),
        mainKey: compact(mainRaw),
        page: pm ? { k: parseInt(pm[1], 10), n: parseInt(pm[2], 10) } : null
    };
}

// 슬라이드 상단 후보 도형들 → { right, top, bottom } (각각 parse 결과 + 원본 후보 ref)
// cands: [{ text, x, y, isTitle, ref }]
export function classifyHeaderBoxes(cands) {
    const parsed = [];
    let hasRoman = false;
    for (const c of cands || []) {
        if (!isHeaderCandidateText(c.text)) continue;
        if (ROMAN_HEAD_RE.test(c.text)) { hasRoman = true; continue; }
        const p = parseNumberedTitle(c.text);
        if (p) parsed.push({ ...p, cand: c });
    }
    const isRight = (p) => p.cand.x !== null && p.cand.x !== undefined && p.cand.x >= RIGHT_AREA_X;
    const right = parsed.find(p => isRight(p) && p.nums.length === 1) || null;
    const left = parsed.filter(p => p !== right && !isRight(p))
        .sort((a, b) => (a.cand.y ?? 0) - (b.cand.y ?? 0));
    if (!left.length) return { right, top: null, bottom: null, hasRoman };
    // 좌측하단(현재 목차): 가장 깊은 단계(x.x / x.x.x) 번호 상자. 같은 단계끼리는 제목 개체 틀 우선, 그다음 가장 아래 상자
    //  (좌측상단 상위 목차 상자가 제목 개체 틀이어도 현재 목차로 오인하지 않도록 단계 깊이를 먼저 비교)
    const maxDepth = Math.max(...left.map(p => p.nums.length));
    const deepest = left.filter(p => p.nums.length === maxDepth);
    const titleBoxes = deepest.filter(p => p.cand.isTitle);
    const bottom = titleBoxes.length ? titleBoxes[titleBoxes.length - 1] : deepest[deepest.length - 1];
    // 좌측상단(상위 목차): 현재 목차 위쪽에서 한 단계 얕은 번호 상자
    const above = left.filter(p => p !== bottom && (p.cand.y ?? 0) <= (bottom.cand.y ?? 0) && p.nums.length < bottom.nums.length);
    const top = above.find(p => p.nums.length === bottom.nums.length - 1) || above[above.length - 1] || null;
    return { right, top, bottom, hasRoman };
}

const sameNums = (a, b) => a.length === b.length && a.every((v, i) => v === b[i]);

// 슬라이드 목록 분석 → 슬라이드마다 기대 번호와 위반 내역
// slides: [{ slideNum, right, top, bottom, hasRoman }] (classifyHeaderBoxes 결과)
export function analyzeTocNumbering(slides) {
    let stack = [];      // 단계별 { exp, act, key }
    let hasState = false;
    const results = [];

    for (const s of slides) {
        const res = { slideNum: s.slideNum, issues: [], expected: null, fixes: [] };
        results.push(res);
        const { right, top, bottom } = s;
        if (!bottom) {
            // 번호 없는 장 표지(로마숫자 장 번호)에서는 기준을 새로 잡음
            if (s.hasRoman) { stack = []; hasState = false; }
            continue;
        }
        const depth = Math.min(bottom.nums.length, 3);
        const actual = bottom.nums.slice(0, depth);

        // 단계별 실제 번호·목차명 (목차명은 그 단계를 직접 표시한 상자에서만 얻음)
        const nodes = [];
        for (let j = 0; j < depth; j++) {
            let key = null;
            if (j === depth - 1) key = bottom.mainKey;
            else if (top && top.nums.length === j + 1) key = top.mainKey;
            else if (j === 0 && right) key = right.mainKey;
            nodes.push({ act: actual[j], key });
        }

        const exp = [];
        const decision = [];
        if (!hasState) {
            nodes.forEach(n => { exp.push(n.act); decision.push('base'); });
        } else {
            let changed = false;
            for (let j = 0; j < depth; j++) {
                const prev = stack[j];
                const n = nodes[j];
                if (changed || !prev) { exp.push(1); decision.push(changed ? 'restart' : 'first'); continue; }
                const sameByKey = n.key && prev.key ? n.key === prev.key : null;
                const same = sameByKey !== null ? sameByKey : n.act === prev.act;
                if (same) { exp.push(prev.exp); decision.push(sameByKey ? 'sameTitle' : 'sameNum'); }
                else { exp.push(prev.exp + 1); decision.push(sameByKey === false ? 'nextTitle' : 'next'); changed = true; }
            }
        }
        res.expected = exp;

        // 기준 갱신: 바뀐 단계가 있으면 그 아래는 비우고, 없으면 더 깊은 단계 기록 유지
        const prevStack = stack;
        const anyChange = decision.some(d => d === 'next' || d === 'nextTitle' || d === 'restart' || d === 'first');
        const newEntries = nodes.map((n, j) => ({ exp: exp[j], act: n.act, key: n.key ?? (decision[j].startsWith('same') ? stack[j]?.key ?? null : null) }));
        stack = anyChange ? newEntries : [...newEntries, ...stack.slice(depth)];
        hasState = true;

        // 좌측하단 번호 점검
        if (!sameNums(actual, exp)) {
            const j0 = actual.findIndex((v, i) => v !== exp[i]);
            const d = decision[j0];
            const prevExp = findPrevExpected(results);
            const prevNum = prevExp ? prevExp.join('.') : '';
            let error, guide;
            const expStr = exp.join('.'), actStr = actual.join('.');
            if (d === 'sameTitle') {
                error = `동일 목차명 번호 변경 (${actStr} ➜ ${expStr})`;
                guide = `${j0 + 1}단계 목차명이 이전 슬라이드와 같으므로(세부 목차만 변경) 번호는 "${expStr}"로 유지해야 합니다.`;
            } else if (d === 'nextTitle' && actual[j0] === prevStack[j0]?.act) {
                error = `목차명 변경 후 번호 미증가 (${actStr})`;
                guide = `${j0 + 1}단계 목차명이 바뀌었으므로 번호는 "${expStr}"여야 합니다.`;
            } else if (d === 'restart' || d === 'first') {
                error = `${j0 + 1}단계 시작 번호 오류 (${actStr})`;
                guide = `상위 목차가 바뀌었거나 처음 나오는 ${j0 + 1}단계이므로 1부터 시작해 "${expStr}"여야 합니다.`;
            } else {
                error = `${j0 + 1}단계 순차성 단절 (${actStr})`;
                guide = `${prevNum ? `이전 목차(${prevNum}) 다음이므로 ` : ''}번호는 "${expStr}"여야 합니다.`;
            }
            res.issues.push({ box: 'bottom', area: '좌측하단 (현재 목차)', text: bottom.raw.trim(), error, guide, expected: expStr });
            res.fixes.push({ box: 'bottom', part: bottom, nums: exp });
        }
        // 좌측상단(상위 목차) 번호 점검
        if (top) {
            const want = exp.slice(0, top.nums.length);
            if (want.length === top.nums.length && !sameNums(top.nums, want)) {
                res.issues.push({
                    box: 'top', area: '좌측상단 (상위 목차)', text: top.raw.trim(),
                    error: `상위 목차 번호 불일치 (${top.nums.join('.')} ➜ ${want.join('.')})`,
                    guide: `좌측하단 목차("${exp.join('.')}")의 상위 목차이므로 "${want.join('.')}"여야 합니다.`,
                    expected: want.join('.')
                });
                res.fixes.push({ box: 'top', part: top, nums: want });
            }
        }
        // 우측(1단계) 번호 점검
        if (right && right.nums[0] !== exp[0]) {
            res.issues.push({
                box: 'right', area: '우측 (1단계)', text: right.raw.trim(),
                error: `1단계 번호 불일치 (${right.nums[0]} ➜ ${exp[0]})`,
                guide: `현재 목차("${exp.join('.')}")의 1단계 번호는 "${exp[0]}"입니다.`,
                expected: String(exp[0])
            });
            res.fixes.push({ box: 'right', part: right, nums: [exp[0]] });
        }
    }

    // 연속 페이지 (순번/총장수): 번호 교정 후 같은 제목이 이어지는 구간 기준 (번호 없는 슬라이드는 건너뜀)
    const items = slides.map((s, idx) => results[idx].expected ? {
        full: `${results[idx].expected.join('.')}|${compact(s.bottom.pageless)}`,
        main: `${results[idx].expected.join('.')}|${s.bottom.mainKey}`,
        page: s.bottom.page
    } : null);
    const wants = planRunPages(items);
    items.forEach((it, k) => {
        if (!it) return;
        const page = it.page, want = wants[k];
        const ok = want ? (page && page.k === want.k && page.n === want.n) : !page;
        if (ok) return;
        results[k].issues.push({
            box: 'page', area: '좌측하단 (연속 페이지)', text: slides[k].bottom.raw.trim(),
            error: want ? (page ? `연속 페이지 표기 오류 (${page.k}/${page.n} ➜ ${want.k}/${want.n})` : `연속 페이지 표기 누락 (${want.k}/${want.n})`) : `단독 슬라이드 연속 페이지 표기 (${page.k}/${page.n})`,
            guide: want ? `같은 제목이 ${want.n}장 연속되므로 제목 끝에 "(${want.k}/${want.n})"를 표기해야 합니다.` : '같은 제목이 이어지지 않는 단독 슬라이드이므로 (순번/총장수) 표기를 지워야 합니다.',
            expected: want ? `(${want.k}/${want.n})` : ''
        });
        results[k].fixes.push({ box: 'page', part: slides[k].bottom, page: want });
    });
    return results;
}

// 제목 → 연속 페이지 비교용 키 (띄어쓰기·번호 끝 점 차이 무시)
//  full: 번호 + 제목 전체(세부 목차 포함), main: 번호 + 목차명(세부 목차 제외)
export function titlePageKeys(text) {
    const p = parseNumberedTitle(text);
    if (p) return { full: `${p.nums.join('.')}|${compact(p.pageless)}`, main: `${p.nums.join('.')}|${p.mainKey}`, page: p.page };
    const t = String(text || '');
    const pm = t.match(PAGE_SUFFIX_RE);
    const base = compact(t.replace(PAGE_SUFFIX_RE, ''));
    if (!base) return null;
    return { full: base, main: base, page: pm ? { k: parseInt(pm[1], 10), n: parseInt(pm[2], 10) } : null };
}

// 슬라이드별 기대 (순번/총장수) 계획. items: [{ full, main, page } | null(제목 없음 → 건너뜀)]
// 1) 같은 번호·목차명이 이어지는 구간에 이미 (1/N)…(N/N)이 순서대로 붙어 있으면 그대로 인정 (세부 목차가 달라도)
// 2) 그 밖에는 제목 전체가 같은 구간마다 2장 이상 (k/N), 1장 표기 없음
// 3) 파일 처음·끝에 걸친 구간은 분할 파일의 기존 표기 인정
export function planRunPages(items) {
    const wants = items.map(() => null);
    const idxs = items.map((it, i) => (it ? i : -1)).filter(i => i >= 0);
    if (!idxs.length) return wants;
    const first = idxs[0], last = idxs[idxs.length - 1];
    const same = (g) => g.map(i => items[i].page);
    const groupBy = (list, key) => {
        const out = [];
        list.forEach(i => {
            const g = out[out.length - 1];
            if (g && items[g[0]][key] === items[i][key]) g.push(i); else out.push([i]);
        });
        return out;
    };
    groupBy(idxs, 'main').forEach(G => {
        const pages = same(G);
        const asIs = expectedRunPages(pages, G[0] === first, G[G.length - 1] === last);
        const valid = pages.every(Boolean) && asIs.every((w, i) => w && w.k === pages[i].k && w.n === pages[i].n);
        if (valid) { G.forEach((i, k) => { wants[i] = asIs[k]; }); return; }
        groupBy(G, 'full').forEach(F => {
            const w = expectedRunPages(same(F), F[0] === first, F[F.length - 1] === last);
            F.forEach((i, k) => { wants[i] = w[k]; });
        });
    });
    return wants;
}

// 같은 제목이 이어지는 구간의 기대 (순번/총장수) 목록
// - 2장 이상: (1/N)…(N/N), 1장: 표기 없음
// - 단, 파일 처음·끝에 걸친 구간은 분할 파일일 수 있으므로 기존 표기가 순서대로 맞으면 그대로 인정 (예: 파일 첫 장이 (2/6))
export function expectedRunPages(pages, atStart, atEnd) {
    const L = pages.length;
    if ((atStart || atEnd) && pages.every(Boolean)) {
        const N = pages[0].n, k0 = pages[0].k;
        const seq = pages.every((p, i) => p.n === N && p.k === k0 + i);
        const kLast = k0 + L - 1;
        if (seq && k0 >= 1 && kLast <= N && N >= 2 && (atStart || k0 === 1) && (atEnd || kLast === N) && (k0 !== 1 || kLast !== N || N === L)) {
            return pages.map(p => ({ k: p.k, n: p.n }));
        }
    }
    return pages.map((_, i) => (L >= 2 ? { k: i + 1, n: L } : null));
}

function findPrevExpected(results) {
    for (let i = results.length - 2; i >= 0; i--) if (results[i].expected) return results[i].expected;
    return null;
}

// 교정 후 텍스트 (번호 교체 / 연속 페이지 표기 교체)
export function buildFixedText(part, { nums, page } = {}) {
    let text = part.raw;
    if (nums) {
        const m = text.match(/^(\s*)(\d{1,2}(?:\.\d{1,2})*)/);
        if (m) text = m[1] + nums.join('.') + text.slice(m[0].length);
    }
    if (page !== undefined) {
        const base = text.replace(PAGE_SUFFIX_RE, '').replace(/\s+$/, '');
        text = page ? `${base} (${page.k}/${page.n})` : base;
    }
    return text;
}

// 상단 헤더 위치 판정 (검증·수정 공통)
// 제목 개체 틀, 상단 개체 틀(y < 1,300,000), 최상단 일반 텍스트 상자(y < 750,000; 본문 상단 메타 바 오인 방지)
export function isHeaderPosition({ y, isTitle, hasPh }) {
    if (isTitle) return true;
    if (y === null || y === undefined) return false;
    return hasPh ? y < HEADER_MAX_Y : y < 750000;
}
