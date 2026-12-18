import { describe, it } from 'node:test';
import assert from 'node:assert/strict';

import {
    isHeaderCandidateText,
    parseNumberedTitle,
    classifyHeaderBoxes,
    expectedRunPages,
    buildFixedText,
    isHeaderPosition,
    analyzeTocNumbering,
} from '../src/utils/tocNumberingRules.js';
import {
    DEFAULT_GEMINI_MODEL,
    FALLBACK_MODELS,
    normalizeGeminiModelId,
    buildModelFallbackChain,
} from '../src/utils/geminiModels.js';
import { localDateStr, zipLocalDate } from '../src/utils/localTime.js';

describe('tocNumberingRules', () => {
    it('헤더 후보 텍스트를 올바르게 판별한다', () => {
        assert.equal(isHeaderCandidateText('3.5.1 의료법 검토'), true);
        assert.equal(isHeaderCandidateText(''), false);
        assert.equal(isHeaderCandidateText('<표 1> 요약'), false);
        assert.equal(isHeaderCandidateText('2026년 추진계획'), false);
        assert.equal(isHeaderCandidateText('항목 A | 항목 B'), false);
    });

    it('번호·제목·세부·연속 페이지 표기를 정확히 분해한다', () => {
        const parsed = parseNumberedTitle('3.5.1 의료법상 진료기록 > 열람·제공 (2/4)');
        assert.deepEqual(parsed.nums, [3, 5, 1]);
        assert.equal(parsed.trailingDot, false);
        assert.equal(parsed.main, '의료법상 진료기록');
        assert.equal(parsed.sub, '열람·제공');
        assert.deepEqual(parsed.page, { k: 2, n: 4 });
    });

    it('좌측상단·좌측하단·우측 1단계 영역을 단계 깊이로 분류한다', () => {
        const box = classifyHeaderBoxes([
            { text: '3. 법제도 분석', x: 7000000, y: 300000, isTitle: false },
            { text: '3.5. 의료법', x: 400000, y: 200000, isTitle: true },
            { text: '3.5.1 진료기록 관리', x: 400000, y: 550000, isTitle: false },
        ]);
        assert.deepEqual(box.right.nums, [3]);
        assert.deepEqual(box.top.nums, [3, 5]);
        assert.deepEqual(box.bottom.nums, [3, 5, 1]);
    });

    it('연속 페이지 기대값 및 분할 파일 연속성을 판정한다', () => {
        assert.deepEqual(expectedRunPages([null], false, false), [null]);
        assert.deepEqual(expectedRunPages([null, null], false, false), [
            { k: 1, n: 2 },
            { k: 2, n: 2 },
        ]);
        // 파일 시작에 걸친 분할 뒤쪽 구간 (5/6, 6/6) 및 파일 끝에 걸친 앞쪽 구간 (1/6, 2/6) 유지
        assert.deepEqual(
            expectedRunPages([{ k: 5, n: 6 }, { k: 6, n: 6 }], true, false),
            [{ k: 5, n: 6 }, { k: 6, n: 6 }]
        );
        assert.deepEqual(
            expectedRunPages([{ k: 1, n: 6 }, { k: 2, n: 6 }], false, true),
            [{ k: 1, n: 6 }, { k: 2, n: 6 }]
        );
    });

    it('번호·페이지 교정 텍스트를 생성한다', () => {
        const part = parseNumberedTitle('3.5.3 의료법 (1/3)');
        assert.equal(buildFixedText(part, { nums: [3, 5, 2], page: { k: 1, n: 2 } }), '3.5.2 의료법 (1/2)');
        assert.equal(buildFixedText(part, { page: null }), '3.5.3 의료법');
    });

    it('상단 헤더 위치를 올바르게 판정한다', () => {
        assert.equal(isHeaderPosition({ y: 5000000, isTitle: true, hasPh: false }), true);
        assert.equal(isHeaderPosition({ y: 1000000, isTitle: false, hasPh: true }), true);
        assert.equal(isHeaderPosition({ y: 1000000, isTitle: false, hasPh: false }), false);
        assert.equal(isHeaderPosition({ y: 500000, isTitle: false, hasPh: false }), true);
    });

    it('analyzeTocNumbering이 건너뛴 번호를 탐지한다', () => {
        const slides = [
            { slideNum: 1, ...classifyHeaderBoxes([{ text: '1.1 개요', x: 300000, y: 400000, isTitle: true }]) },
            { slideNum: 2, ...classifyHeaderBoxes([{ text: '1.3 현황', x: 300000, y: 400000, isTitle: true }]) },
        ];
        const results = analyzeTocNumbering(slides);
        assert.equal(results[0].issues.length, 0);
        assert.ok(results[1].issues.length > 0);
        assert.deepEqual(results[1].expected, [1, 2]);
    });
});

describe('geminiModels', () => {
    it('모델 ID를 정규화하고 auto/빈 값을 기본 모델로 매핑한다', () => {
        assert.equal(normalizeGeminiModelId('auto'), FALLBACK_MODELS[0]);
        assert.equal(normalizeGeminiModelId(''), FALLBACK_MODELS[0]);
        assert.equal(normalizeGeminiModelId('gemini-4-neon'), 'models/gemini-4-neon');
        assert.equal(normalizeGeminiModelId('models/gemini-4-neon'), 'models/gemini-4-neon');
    });

    it('폴백 체인에서 선호 모델을 최우선으로 두고 중복을 제거한다', () => {
        const chain = buildModelFallbackChain(DEFAULT_GEMINI_MODEL);
        assert.equal(chain[0], `models/${DEFAULT_GEMINI_MODEL}`);
        assert.equal(new Set(chain).size, chain.length);

        const customChain = buildModelFallbackChain('gemini-4-neon');
        assert.equal(customChain[0], 'models/gemini-4-neon');
        assert.equal(customChain.length, FALLBACK_MODELS.length + 1);
    });
});

describe('localTime', () => {
    it('현지 날짜 문자열과 ZIP 보정 시각을 반환한다', () => {
        const d = new Date(2026, 11, 5, 8, 30, 0); // 2026-12-05 08:30 (local)
        assert.equal(localDateStr(d), '2026-12-05');
        assert.equal(localDateStr(d, ''), '20261205');
        const zd = zipLocalDate(d);
        assert.equal(zd.getUTCFullYear(), 2026);
        assert.equal(zd.getUTCMonth(), 11);
        assert.equal(zd.getUTCDate(), 5);
        assert.equal(zd.getUTCHours(), 8);
    });
});

