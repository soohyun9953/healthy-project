import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import {
    ISP_DELIVERABLE_PRESETS,
    LAYOUT_TYPES,
    MASTER_LAYOUTS,
    recommendSlideTemplate
} from '../src/data/ispTemplateCatalog.js';
import { DEFAULT_DESIGN_TOKENS } from '../src/utils/designTokens.js';
import { buildPptxDeck, buildXlsxWorkbook, buildAllFormatsZip } from '../src/utils/documentBuilders.js';
import { buildTocWorkbook } from '../src/utils/tocExcelExporter.js';
import { parseTocExcelWorkbook } from '../src/utils/tocExcelImporter.js';

test('35 ISP deliverable presets are registered and build valid slide decks', () => {
    assert.equal(ISP_DELIVERABLE_PRESETS.length, 35);
    const validLayouts = new Set(Object.values(LAYOUT_TYPES));
    const validMasters = new Set(Object.values(MASTER_LAYOUTS));

    for (const preset of ISP_DELIVERABLE_PRESETS) {
        const slides = preset.build();
        assert.ok(slides.length >= 3, `${preset.id} should have cover, toc, and >=1 body slide`);
        assert.equal(slides[0].layoutType, LAYOUT_TYPES.TYPE_F_COVER);
        assert.equal(slides[1].layoutType, LAYOUT_TYPES.TYPE_G_TOC);
        for (const s of slides) {
            assert.ok(validLayouts.has(s.layoutType), `invalid layoutType ${s.layoutType} in ${preset.id}`);
            assert.ok(validMasters.has(s.masterLayout), `invalid masterLayout ${s.masterLayout} in ${preset.id}`);
        }
    }
});

test('recommendSlideTemplate maps real ISP TOC keywords to expected templates', () => {
    const cases = [
        [{ title: '핵심 진료 업무 프로세스 흐름도' }, LAYOUT_TYPES.TYPE_C_PROCESS, MASTER_LAYOUTS.GOV_O_TITLE_X],
        [{ title: '비목별·연차별 소요예산 총괄' }, LAYOUT_TYPES.TYPE_J_MULTI_TABLE, MASTER_LAYOUTS.GOV_O_TITLE_O],
        [{ title: '기능 요구사항(SFR-001) 상세 정의' }, LAYOUT_TYPES.TYPE_I_KV_SPEC, MASTER_LAYOUTS.GOV_O_TITLE_X],
        [{ title: '이행과제 T-01 정의서' }, LAYOUT_TYPES.TYPE_I_KV_SPEC, MASTER_LAYOUTS.GOV_O_TITLE_X],
        [{ title: '목표 응용시스템 아키텍처 구성도' }, LAYOUT_TYPES.TYPE_K_ARCH_DIAGRAM, MASTER_LAYOUTS.GOV_O_TITLE_X],
        [{ title: '업무 분야 이슈 및 개선과제 도출' }, LAYOUT_TYPES.TYPE_B_BEFORE_AFTER, MASTER_LAYOUTS.GOV_O_TITLE_X],
        [{ title: '내외부 환경 SWOT 분석' }, LAYOUT_TYPES.TYPE_E_MATRIX, MASTER_LAYOUTS.GOV_O_TITLE_O],
        [{ title: '현행 HW/SW 보유 현황 전체 목록' }, LAYOUT_TYPES.TYPE_H_LARGE_TABLE, MASTER_LAYOUTS.GOV_X_TITLE_X],
        [{ title: '의료법 및 개인정보보호법 규제 검토' }, LAYOUT_TYPES.TYPE_A_TABLE, MASTER_LAYOUTS.GOV_O_TITLE_O],
        [{ title: '정량적 기대효과 및 편익 산출' }, LAYOUT_TYPES.TYPE_A_TABLE, MASTER_LAYOUTS.GOV_O_TITLE_O]
    ];
    for (const [input, expectedLayout, expectedMaster] of cases) {
        const rec = recommendSlideTemplate(input);
        assert.equal(rec.layoutType, expectedLayout, `layout mismatch for "${input.title}"`);
        assert.equal(rec.masterLayout, expectedMaster, `master mismatch for "${input.title}"`);
    }
});

test('buildPptxDeck generates A4 (10.833x7.5 in, type="A4") and 16:9 wide PPTX', async () => {
    const slides = ISP_DELIVERABLE_PRESETS[0].build();

    // A4
    const a4Tokens = structuredClone(DEFAULT_DESIGN_TOKENS);
    a4Tokens.pageLayout.aspectRatio = 'A4';
    const a4Blob = await buildPptxDeck(slides, a4Tokens);
    const a4Zip = await JSZip.loadAsync(await a4Blob.arrayBuffer());
    const a4Pres = await a4Zip.file('ppt/presentation.xml').async('string');
    assert.match(a4Pres, /type="A4"/);
    assert.match(a4Pres, /cx="9905695"|cx="9906000"/); // 10.833 in in EMU (within rounding)
    assert.match(a4Pres, /cy="6858000"/); // 7.5 in in EMU

    // 16:9 Wide (13.333 x 7.5 in, NOT 10 x 5.625)
    const wideTokens = structuredClone(DEFAULT_DESIGN_TOKENS);
    wideTokens.pageLayout.aspectRatio = '16:9';
    const wideBlob = await buildPptxDeck(slides, wideTokens);
    const wideZip = await JSZip.loadAsync(await wideBlob.arrayBuffer());
    const widePres = await wideZip.file('ppt/presentation.xml').async('string');
    assert.match(widePres, /cx="12191695"|cx="12192000"/);
    assert.match(widePres, /cy="6858000"/);
});

test('buildAllFormatsZip packages pptx, docx, and xlsx together', async () => {
    const slides = ISP_DELIVERABLE_PRESETS[0].build().slice(0, 3);
    const zipBlob = await buildAllFormatsZip(slides, DEFAULT_DESIGN_TOKENS, '테스트_산출물');
    const zip = await JSZip.loadAsync(await zipBlob.arrayBuffer());
    const names = Object.keys(zip.files);
    assert.ok(names.includes('테스트_산출물.pptx'));
    assert.ok(names.includes('테스트_산출물.docx'));
    assert.ok(names.includes('테스트_산출물.xlsx'));
});

test('parseTocExcelWorkbook imports hierarchical PPT TOC Excel (buildTocWorkbook)', async () => {
    const chapters = [
        {
            include: true, roman: 'Ⅲ', num: 3, title: '현황분석', startLabel: 'Ⅲ-1', fileName: 'Ⅲ.현황분석.pptx',
            sections: [
                {
                    include: true, num: 2, title: '업무 현황분석', startLabel: 'Ⅲ-5',
                    subsections: [
                        { include: true, num: 1, title: '핵심 진료 업무 프로세스 흐름도', startLabel: 'Ⅲ-6' },
                        { include: true, num: 2, title: '현행 HW/SW 보유 현황 목록', startLabel: 'Ⅲ-10' }
                    ]
                },
                {
                    include: true, num: 6, title: '요구사항 상세 정의서', startLabel: 'Ⅲ-20',
                    subsections: []
                }
            ]
        }
    ];
    const { blob } = await buildTocWorkbook(chapters);
    const res = parseTocExcelWorkbook(await blob.arrayBuffer());

    assert.equal(res.slides.length, 4); // 장 표지 1 + 항 2 + 리프 절 1
    assert.equal(res.slides[0].layoutType, LAYOUT_TYPES.TYPE_F_COVER);
    assert.equal(res.slides[1].title, '핵심 진료 업무 프로세스 흐름도');
    assert.equal(res.slides[1].layoutType, LAYOUT_TYPES.TYPE_C_PROCESS);
    assert.equal(res.slides[2].title, '현행 HW/SW 보유 현황 목록');
    assert.equal(res.slides[2].layoutType, LAYOUT_TYPES.TYPE_H_LARGE_TABLE);
    assert.equal(res.slides[3].title, '요구사항 상세 정의서');
    assert.equal(res.slides[3].layoutType, LAYOUT_TYPES.TYPE_I_KV_SPEC);
});

test('parseTocExcelWorkbook round-trips buildXlsxWorkbook with spaced headers and Korean labels', async () => {
    const srcSlides = ISP_DELIVERABLE_PRESETS[0].build();
    const xlsxBlob = await buildXlsxWorkbook(srcSlides, DEFAULT_DESIGN_TOKENS);
    const res = parseTocExcelWorkbook(await xlsxBlob.arrayBuffer());

    assert.equal(res.slides.length, srcSlides.length);
    for (let i = 0; i < srcSlides.length; i++) {
        assert.equal(res.slides[i].title, srcSlides[i].title);
        assert.equal(res.slides[i].layoutType, srcSlides[i].layoutType);
        assert.equal(res.slides[i].masterLayout, srcSlides[i].masterLayout);
    }
});

test('parseTocExcelWorkbook detects offset header row and carries forward merged hierarchy cells', () => {
    const rows = [
        ['공공의료 AI ISP 전체 목차표'],
        [],
        ['대분류', '중분류', '슬라이드명', '요구사항 번호', '담당'],
        ['Ⅳ. 목표모델', '1. 아키텍처', '목표 응용시스템 아키텍처 구성도', 'SFR-001', '홍길동'],
        ['', '', '비목별·연차별 소요예산 총괄', 'CNR-001', '김PM'],
        ['합계', '', '2건', '', '']
    ];
    const ws = XLSX.utils.aoa_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '전체목차');
    const u8 = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });

    const res = parseTocExcelWorkbook(u8);
    assert.equal(res.slides.length, 2);
    assert.equal(res.slides[0].chapter, 'Ⅳ. 목표모델');
    assert.equal(res.slides[0].layoutType, LAYOUT_TYPES.TYPE_K_ARCH_DIAGRAM);
    assert.equal(res.slides[1].chapter, 'Ⅳ. 목표모델'); // 이어받기 확인
    assert.equal(res.slides[1].section, '1. 아키텍처'); // 이어받기 확인
    assert.equal(res.slides[1].title, '비목별·연차별 소요예산 총괄');
    assert.equal(res.slides[1].layoutType, LAYOUT_TYPES.TYPE_J_MULTI_TABLE);
});
