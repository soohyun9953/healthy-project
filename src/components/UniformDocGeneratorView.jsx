import React, { useState, useEffect, useMemo, useRef } from 'react';
import { callGeminiWithFallback } from '../utils/geminiModels.js';
import {
    Layers,
    FileSpreadsheet,
    FileText,
    Presentation,
    Upload,
    Download,
    Plus,
    Trash2,
    Sparkles,
    Palette,
    CheckCircle2,
    ChevronDown,
    ChevronUp,
    Sliders,
    Wand2,
    X,
    FileArchive
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { saveAs } from 'file-saver';
import {
    SLIDE_DIMENSIONS,
    THEME_PRESETS,
    loadDesignTokens,
    saveDesignTokens,
    resolveBoldFont
} from '../utils/designTokens';
import {
    LAYOUT_TYPES,
    LAYOUT_LABELS,
    LAYOUT_DESCRIPTIONS,
    MASTER_LAYOUTS,
    MASTER_LAYOUT_LABELS,
    ISP_DELIVERABLE_PRESETS,
    getDeliverablePresetById,
    getDefaultMasterLayout,
    applyTemplateRecommendation
} from '../data/ispTemplateCatalog';
import {
    buildPptxDeck,
    buildDocxDocument,
    buildXlsxWorkbook,
    buildAllFormatsZip
} from '../utils/documentBuilders';
import { localDateStr } from '../utils/localTime';

// ── 공공의료/ISP 표준 8대 핵심 목차 기본 프리셋 ────────────────────
const DEFAULT_TOC_SLIDES = [
    applyTemplateRecommendation({
        id: 'slide-1',
        chapter: 'Ⅰ. 사업 개요',
        section: '1. 추진 배경 및 필요성',
        subsection: '1.1 대내외 환경 변화',
        title: '공공보건의료 데이터 통합의 정책적 시급성 및 당위성',
        reqId: 'PMR-001',
        owner: '김수현 PM',
        layoutType: LAYOUT_TYPES.TYPE_B_BEFORE_AFTER,
        keywords: '데이터통합, 정책시급성, 디지털헬스케어, 전원환자',
        headMessage: '지방의료원 간 데이터 고립으로 환자 전원 시 진료 차질 및 중복 검사가 빈번하게 발생하고 있습니다.\n국가 보건의료 표준(FHIR) 기반의 실시간 데이터 연계 체계를 구축하여 필수의료 안전망을 완결해야 합니다.',
        asIsBullets: [
            '의료원별 이기종 EMR 운영으로 환자 전원 시 의무기록 수기 복사 전달',
            '원내 통계 수기 집계로 공공의료 정책 수립을 위한 데이터 수집 3주 지연',
            '권역 책임의료기관과 지역의료원 간 실시간 병상 자원 정보 공유 불가'
        ],
        toBeBullets: [
            '국가 표준 진료정보교류(FHIR) 연계로 전국 공공의료원 데이터 실시간 동기화',
            '중앙 데이터 레이크 구축으로 전국 공공의료 임상·경영 지표 실시간 시각화',
            '실시간 응급의료 관제 대시보드 구축으로 골든타임 환자 즉시 이송 지원'
        ],
        deltaText: '[기대성과] 환자 재검사율 28% 감소 | 응급환자 골든타임 확보율 35% 향상 | 연간 행정비용 45억원 절감'
    }),
    applyTemplateRecommendation({
        id: 'slide-2',
        chapter: 'Ⅰ. 사업 개요',
        section: '2. 목표 및 추진 전략',
        subsection: '2.1 단계별 추진 로드맵',
        title: '지능형 공공보건의료 플랫폼 4단계 연차별 이행 로드맵',
        reqId: 'PMR-001',
        owner: '이진우 수석',
        keywords: '추진전략, 단계별로드맵, 클라우드, EMR연계',
        headMessage: '단위 시스템 중심의 점진적 전환을 통해 대규모 구축에 따른 현장 혼선을 최소화합니다.\n1단계 기반 인프라 구축부터 4단계 전국 확산까지 8개월에 걸쳐 체계적으로 추진합니다.',
        steps: [
            { num: 'Step 1', title: '기반 분석·진단', period: '1~2개월', desc: '• 레거시 EMR 연계성 평가\n• 개인정보 요건 분석\n• 표준화 항목 도출' },
            { num: 'Step 2', title: '목표 아키텍처', period: '3~4개월', desc: '• 클라우드 인프라 설계\n• FHIR 모델 정의\n• 보안 거버넌스 수립' },
            { num: 'Step 3', title: '구축 및 실증', period: '5~6개월', desc: '• AI CDSS 탑재\n• 응급관제 구축\n• 5개 선도병원 실증' },
            { num: 'Step 4', title: '확산 및 안정화', period: '7~8개월', desc: '• 전국 35개 의료원 연계\n• 운영 자동화·감리\n• 최종 산출물 완성' }
        ]
    }),
    applyTemplateRecommendation({
        id: 'slide-3',
        chapter: 'Ⅱ. 현황 및 문제점 분석',
        section: '1. 업무 및 기술 현황',
        subsection: '1.1 EMR 연계 현황 분석',
        title: '전국 지방의료원 EMR 시스템 연계 현황 및 표준화 수준 진단',
        reqId: 'CNR-001',
        owner: '박서연 책임',
        keywords: 'EMR, 표준화, 상호운용성, 인터페이스',
        headMessage: '전국 35개 지방의료원 중 28개소가 독자적인 코드 및 벤더 솔루션을 사용하고 있어 연계성이 취약합니다.\n국가 표준 인터페이스 가이드라인을 수립하고 공통 매핑 테이블을 일괄 배포해야 합니다.',
        keyPoints: [
            '의료원별 EMR 버전 상이로 진료 서식 및 임상 용어의 일관성 결여',
            'RESTful API 기반 표준 게이트웨이 부재로 직접 DB 링크에 따른 보안 리스크 노출'
        ],
        tableData: {
            headers: ['구분', '현행(As-Is) 수준', '목표(To-Be) 모델', '표준 적용 방안', '비고'],
            rows: [
                ['데이터 표준', '의료원별 독자 코드체계', '보건의료표준용어 및 FHIR', '국가 표준 코드 매핑 구축', '필수준수'],
                ['연계 방식', '수기 추출 및 배치 전송', '실시간 API 게이트웨이', 'RESTful API·EAI 표준화', '무중단'],
                ['보안 거버넌스', '원내 자체 보안 기준', '국정원·개보법 엄수', '가명처리·전송구간 암호화', '규제대응'],
                ['유지관리', '개별 유지보수 계약', '중앙 통합 관제·표준 SLA', '통합 헬프데스크 지원', '비용절감']
            ]
        }
    }),
    applyTemplateRecommendation({
        id: 'slide-4',
        chapter: 'Ⅱ. 현황 및 문제점 분석',
        section: '2. 환경 분석 및 시사점',
        subsection: '2.1 SWOT 분석',
        title: '공공의료 AI 플랫폼 도입을 위한 내·외부 환경(SWOT) 전략 분석',
        reqId: 'CNR-001',
        owner: '김수현 PM',
        keywords: 'SWOT, 환경분석, 강점약점, 기회위협',
        headMessage: '공공의료원 네트워크라는 내부 자산을 바탕으로 정부 디지털 헬스케어 정책 기회를 극대화합니다.\n취약한 전산 인력과 보안 리스크는 중앙 클라우드 통합 거버넌스로 극복해야 합니다.',
        matrixData: [
            { title: '강점 (Strength)', color: '0072BA', items: ['전국 35개 공공의료원 단일 네트워크', '축적된 임상 코호트 데이터', '공공보건의료 지원단 협력 체계'] },
            { title: '약점 (Weakness)', color: 'DC2626', items: ['의료원별 IT 예산·전담 인력 부족', '레거시 시스템 노후화로 확장 한계', '신규 디지털 도구 수용 저항'] },
            { title: '기회 (Opportunity)', color: '16A34A', items: ['정부 AI 일상화·디지털 헬스케어 육성', '공공 클라우드 전환 지원 확대', '지역 필수의료 강화 공감대'] },
            { title: '위협 (Threat)', color: 'D97706', items: ['의료법·민감 개인정보 유출 리스크', '민간 대형병원과의 기술 격차 심화', '유지관리 예산 지속성 불확실'] }
        ]
    }),
    applyTemplateRecommendation({
        id: 'slide-5',
        chapter: 'Ⅲ. 목표 모델 수립',
        section: '1. 목표 아키텍처',
        subsection: '1.1 전체 구성도',
        title: '하이브리드 클라우드 기반 목표 플랫폼 아키텍처 구성도',
        reqId: 'TER-001',
        owner: '최민호 이사',
        keywords: '클라우드, 아키텍처, 구성도, 보안',
        headMessage: '민감 진료 데이터는 원내 가명화 존에서 보호하고, AI 연산 및 빅데이터 분석은 공공 클라우드에서 수행합니다.\n보안성과 확장성을 동시에 충족하는 계층형 하이브리드 아키텍처를 구성합니다.'
    }),
    applyTemplateRecommendation({
        id: 'slide-6',
        chapter: 'Ⅲ. 목표 모델 수립',
        section: '2. 요구사항 정의',
        subsection: '2.1 기능 요구사항',
        title: 'AI 기반 임상의사결정지원(CDSS) 요구사항 정의서',
        reqId: 'SFR-001',
        owner: '박서연 책임',
        keywords: '요구사항, AI, CDSS, 진료지원',
        headMessage: '지방의료원의 전문의 부족을 보완하기 위해 3대 필수의료 영역에 AI 알고리즘을 우선 배포합니다.\n의료진의 진단 정확도를 향상시키고 위중증 전원 골든타임을 확보합니다.'
    }),
    applyTemplateRecommendation({
        id: 'slide-7',
        chapter: 'Ⅳ. 세부 이행계획',
        section: '1. 소요 예산 산정',
        subsection: '1.1 총구축비 내역',
        title: '총구축비 세부 비목별 및 3개년 연차별 소요예산안',
        reqId: 'CNR-001',
        owner: '김수현 PM',
        keywords: '소요예산, 총구축비, SW개발비, 연차별투자',
        headMessage: 'ISP 공통가이드 및 SW사업 대가산정 가이드라인을 준수하여 총 50억원을 산출했습니다.\n1차년도 구축 25억원, 2차년도 확산 18억원, 3차년도 고도화 7억원으로 분할 투입합니다.'
    }),
    applyTemplateRecommendation({
        id: 'slide-8',
        chapter: 'Ⅳ. 세부 이행계획',
        section: '2. 기대 효과 분석',
        subsection: '2.1 정량·정성적 성과',
        title: '지능형 공공보건의료 플랫폼 도입에 따른 기대효과 및 편익 분석',
        reqId: 'SFR-002',
        owner: '이진우 수석',
        keywords: '기대효과, 편익, 정량적성과',
        headMessage: '지역 간 필수의료 격차를 해소하고 응급환자의 재이송을 근본적으로 차단합니다.\n국민 의료비 부담 완화 및 공공의료 신뢰도 회복의 계기를 마련합니다.'
    })
];

// 35종 산출물을 대장별로 그룹핑
const DELIVERABLES_BY_CHAPTER = ISP_DELIVERABLE_PRESETS.reduce((acc, item) => {
    if (!acc[item.chapter]) acc[item.chapter] = [];
    acc[item.chapter].push(item);
    return acc;
}, {});

export default function UniformDocGeneratorView({ apiKey }) {
    const [tokens, setTokens] = useState(() => loadDesignTokens());
    const [isTokenPanelOpen, setIsTokenPanelOpen] = useState(false);
    const [selectedPresetKey, setSelectedPresetKey] = useState('CORE_8');
    const [customMasterFile, setCustomMasterFile] = useState(null);

    const [slides, setSlides] = useState(() => {
        try {
            const raw = localStorage.getItem('healthy_project_toc_slides_v1');
            if (raw) {
                const parsed = JSON.parse(raw);
                if (Array.isArray(parsed) && parsed.length > 0) return parsed;
            }
        } catch { /* ignore */ }
        return DEFAULT_TOC_SLIDES;
    });

    const [selectedSlideId, setSelectedSlideId] = useState(slides[0]?.id || 'slide-1');
    const [isAiLoading, setIsAiLoading] = useState(false);
    const [isExporting, setIsExporting] = useState(false);

    const excelImportRef = useRef(null);
    const masterUploadRef = useRef(null);

    useEffect(() => {
        saveDesignTokens(tokens);
    }, [tokens]);

    useEffect(() => {
        try {
            localStorage.setItem('healthy_project_toc_slides_v1', JSON.stringify(slides));
        } catch { /* ignore */ }
    }, [slides]);

    const activeSlide = useMemo(
        () => slides.find(s => s.id === selectedSlideId) || slides[0] || {},
        [slides, selectedSlideId]
    );

    const currentDim = SLIDE_DIMENSIONS[tokens.pageLayout.aspectRatio] || SLIDE_DIMENSIONS['A4'];

    // ── 디자인 토큰 핸들러 ────────────────────────────────────────
    const handleSelectPreset = (presetId) => {
        const preset = THEME_PRESETS[presetId];
        if (!preset) return;
        setTokens(prev => ({
            ...prev,
            selectedPresetId: presetId,
            colors: { ...preset.colors },
            typography: {
                ...prev.typography,
                ...(preset.typography || {})
            }
        }));
    };

    const handleColorChange = (key, val) => {
        setTokens(prev => ({
            ...prev,
            colors: { ...prev.colors, [key]: val.replace('#', '').toUpperCase() }
        }));
    };

    const handleLayoutSettingChange = (field, val) => {
        setTokens(prev => ({
            ...prev,
            pageLayout: { ...prev.pageLayout, [field]: val }
        }));
    };

    const handleFontChange = (fontFamily) => {
        setTokens(prev => ({
            ...prev,
            typography: {
                ...prev.typography,
                fontFamily,
                boldFontFamily: resolveBoldFont(fontFamily)
            }
        }));
    };

    // ── 산출물 프리셋 로드 ────────────────────────────────────────
    const handleLoadDeliverablePreset = (key) => {
        if (!key) return;
        setSelectedPresetKey(key);
        if (key === 'CORE_8') {
            if (window.confirm('공공의료/ISP 표준 8대 핵심 목차 프리셋으로 교체하시겠습니까?')) {
                setSlides(DEFAULT_TOC_SLIDES);
                setSelectedSlideId(DEFAULT_TOC_SLIDES[0].id);
            }
            return;
        }
        const preset = getDeliverablePresetById(key);
        if (!preset) return;
        if (window.confirm(`[${preset.code} ${preset.name}] 산출물 표준 목차 뼈대로 교체하시겠습니까?`)) {
            const built = preset.build();
            setSlides(built);
            setSelectedSlideId(built[0].id);
        }
    };

    // ── 목차 특성 기반 자동 추천 ──────────────────────────────────
    const handleAutoRecommendAll = () => {
        const overwrite = window.confirm(
            '모든 장표의 목차(대장·중절·제목·키워드)를 분석해 11종 템플릿과 마스터(거버닝/타이틀)를 자동 추천합니다.\n\n• [확인]: 비어 있는 표/도식 뼈대도 함께 채움 (기존 입력 데이터 보존)\n• [취소]: 작업 취소'
        );
        if (!overwrite) return;
        setSlides(prev => prev.map(s => applyTemplateRecommendation(s, { overwriteContent: false })));
        alert(`총 ${slides.length}개 장표에 목차 특성 기반 템플릿·마스터 추천이 적용되었습니다.`);
    };

    const handleAutoRecommendSingle = (id) => {
        setSlides(prev => prev.map(s => (s.id === id ? applyTemplateRecommendation(s, { overwriteContent: true }) : s)));
    };

    // ── 목차 슬라이드 CRUD ────────────────────────────────────────
    const handleAddSlide = () => {
        const newSlide = applyTemplateRecommendation({
            id: `slide-${Date.now()}`,
            chapter: activeSlide.chapter || 'Ⅲ. 세부 추진계획',
            section: activeSlide.section || '1. 세부 과제 정의',
            subsection: '1.1 신규 과제',
            title: `신규 추진 과제 ${slides.length + 1}`,
            reqId: 'SFR-001',
            owner: '담당자',
            keywords: '신규과제, 표준화',
            headMessage: '본 장표는 신규 정보화 세부 과제의 핵심 추진 내용과 표준화 사양을 정의합니다.'
        });
        setSlides(prev => [...prev, newSlide]);
        setSelectedSlideId(newSlide.id);
    };

    const handleDeleteSlide = (idToDelete) => {
        if (slides.length <= 1) {
            alert('최소 1개 이상의 장표 목차가 유지되어야 합니다.');
            return;
        }
        setSlides(prev => {
            const next = prev.filter(s => s.id !== idToDelete);
            if (selectedSlideId === idToDelete && next.length > 0) {
                setSelectedSlideId(next[0].id);
            }
            return next;
        });
    };

    const handleUpdateSlideField = (id, field, value) => {
        setSlides(prev => prev.map(s => {
            if (s.id !== id) return s;
            const updated = { ...s, [field]: value };
            if (field === 'layoutType') {
                updated.masterLayout = getDefaultMasterLayout(value);
            }
            return updated;
        }));
    };

    // ── 목차 엑셀 내보내기 / 가져오기 ─────────────────────────────
    const handleExportTocExcel = () => {
        const rows = slides.map((s, idx) => ({
            '순번': idx + 1,
            '대장': s.chapter || '',
            '중절': s.section || '',
            '소항': s.subsection || '',
            '장표제목': s.title || '',
            '요구사항ID': s.reqId || '',
            '담당자': s.owner || '',
            '마스터레이아웃': s.masterLayout || getDefaultMasterLayout(s.layoutType),
            '레이아웃타입': s.layoutType || LAYOUT_TYPES.TYPE_A_TABLE,
            '섹션배너': s.bannerTitle || '',
            '핵심키워드': s.keywords || '',
            '헤드메시지(거버닝)': s.headMessage || ''
        }));
        const ws = XLSX.utils.json_to_sheet(rows);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '장표목차스캐폴딩');
        XLSX.writeFile(wb, `장표_스캐폴딩_목차엑셀_${localDateStr()}.xlsx`);
    };

    const handleImportTocExcel = (e) => {
        const file = e.target.files?.[0];
        if (!file) return;

        const reader = new FileReader();
        reader.onload = (evt) => {
            try {
                const data = new Uint8Array(evt.target.result);
                const wb = XLSX.read(data, { type: 'array' });
                const ws = wb.Sheets[wb.SheetNames[0]];
                const json = XLSX.utils.sheet_to_json(ws);

                let autoCount = 0;
                const imported = json.map((r, i) => {
                    const explicitLayout = (r['레이아웃타입'] || '').trim();
                    const explicitMaster = (r['마스터레이아웃'] || '').trim();
                    const base = {
                        id: `slide-imp-${Date.now()}-${i}`,
                        chapter: r['대장'] || 'Ⅰ. 사업 개요',
                        section: r['중절'] || '1. 추진 배경',
                        subsection: r['소항'] || '',
                        title: r['장표제목'] || `가져온 장표 #${i + 1}`,
                        reqId: r['요구사항ID'] || '',
                        owner: r['담당자'] || '담당자',
                        bannerTitle: r['섹션배너'] || '',
                        keywords: r['핵심키워드'] || '',
                        headMessage: r['헤드메시지(거버닝)'] || r['헤드메시지'] || ''
                    };
                    if (explicitLayout && LAYOUT_TYPES[explicitLayout]) {
                        return {
                            ...base,
                            layoutType: explicitLayout,
                            masterLayout: (explicitMaster && MASTER_LAYOUTS[explicitMaster])
                                ? explicitMaster
                                : getDefaultMasterLayout(explicitLayout)
                        };
                    }
                    autoCount += 1;
                    return applyTemplateRecommendation(base, { overwriteContent: true });
                });

                if (imported.length > 0) {
                    setSlides(imported);
                    setSelectedSlideId(imported[0].id);
                    alert(`총 ${imported.length}건의 목차를 불러왔습니다.${autoCount > 0 ? `\n(레이아웃이 비어 있는 ${autoCount}건은 목차 특성 기반으로 자동 추천 적용)` : ''}`);
                }
            } catch (err) {
                console.error(err);
                alert('목차 엑셀 파싱 중 오류가 발생했습니다.');
            }
        };
        reader.readAsArrayBuffer(file);
        e.target.value = '';
    };

    // ── AI 초안 자동 채우기 (11종 전체 유형 지원) ──────────────────
    const handleRunAiAutoFill = async () => {
        if (!apiKey) {
            alert('AI 초안 생성을 위해 상단에 Gemini API Key를 먼저 입력해 주세요.');
            return;
        }
        setIsAiLoading(true);
        try {
            const prompt = `당신은 공공기관 ISP/ISMP 전문 컨설팅 수석 감리위원입니다.
아래 장표 정보와 레이아웃 타입에 맞춰 고품질 컨설팅 장표 초안을 작성해 주십시오.

[장표 정보]
- 프로젝트명: ${tokens.pageLayout.projectName}
- 목차 경로: ${activeSlide.chapter} > ${activeSlide.section} ${activeSlide.subsection ? `> ${activeSlide.subsection}` : ''}
- 장표 제목: ${activeSlide.title}
- 요구사항 ID: ${activeSlide.reqId || '없음'}
- 레이아웃 타입: ${activeSlide.layoutType} (${LAYOUT_LABELS[activeSlide.layoutType] || ''})
- 핵심 키워드: ${activeSlide.keywords || '없음'}

[출력 요구사항]
마크다운 백틱 없이 아래 JSON 스키마에 맞는 단일 JSON 객체만 출력하십시오. (해당 레이아웃에 필요한 필드를 충실히 채우세요.)
{
  "headMessage": "핵심 결론을 담은 2줄 거버닝 메시지",
  "bannerTitle": "중앙 섹션 배너 소제목 (15자 내외)",
  "keyPoints": ["핵심 시사점 1", "핵심 시사점 2"],
  "asIsBullets": ["현행 문제점 1", "현행 문제점 2", "현행 문제점 3"],
  "toBeBullets": ["목표 개선방향 1", "목표 개선방향 2", "목표 개선방향 3"],
  "deltaText": "[기대성과] 정량·정성 개선 효과",
  "tableData": {
    "headers": ["구분", "항목1", "항목2", "항목3", "비고"],
    "rows": [["행1", "내용", "내용", "내용", "비고"], ["행2", "내용", "내용", "내용", "비고"], ["행3", "내용", "내용", "내용", "비고"]]
  },
  "secondaryTableData": {
    "headers": ["세부ID", "세부항목", "주요내용", "비고"],
    "rows": [["D-01", "항목", "내용", "비고"], ["D-02", "항목", "내용", "비고"]]
  },
  "kvRows": [["항목명", "내용"], ["정의", "내용"], ["세부내용", "내용"], ["기대효과", "내용"]],
  "steps": [
    {"num": "Step 1", "title": "단계1", "period": "기간/주체", "desc": "• 활동1\\n• 활동2"},
    {"num": "Step 2", "title": "단계2", "period": "기간/주체", "desc": "• 활동1\\n• 활동2"},
    {"num": "Step 3", "title": "단계3", "period": "기간/주체", "desc": "• 활동1\\n• 활동2"},
    {"num": "Step 4", "title": "단계4", "period": "기간/주체", "desc": "• 활동1\\n• 활동2"}
  ],
  "leftCard": {"title": "좌측 카드 제목", "items": ["항목1", "항목2", "항목3"]},
  "rightCard": {"title": "우측 카드 제목", "items": ["항목1", "항목2", "항목3"]},
  "matrixData": [
    {"title": "강점 (Strength)", "color": "0072BA", "items": ["항목1", "항목2"]},
    {"title": "약점 (Weakness)", "color": "DC2626", "items": ["항목1", "항목2"]},
    {"title": "기회 (Opportunity)", "color": "16A34A", "items": ["항목1", "항목2"]},
    {"title": "위협 (Threat)", "color": "D97706", "items": ["항목1", "항목2"]}
  ],
  "archLayers": [
    {"name": "채널 계층", "color": "224F77", "nodes": ["노드1", "노드2", "노드3"]},
    {"name": "응용/AI 계층", "color": "0072BA", "nodes": ["노드1", "노드2", "노드3"]},
    {"name": "데이터/연계 계층", "color": "4A66AC", "nodes": ["노드1", "노드2", "노드3"]},
    {"name": "인프라/보안 계층", "color": "475569", "nodes": ["노드1", "노드2", "노드3"]}
  ]
}`;

            const { data: resData } = await callGeminiWithFallback({
                apiKey,
                modelId: 'auto',
                contents: [{ role: 'user', parts: [{ text: prompt }] }],
                generationConfig: { temperature: 0.2, responseMimeType: 'application/json' }
            });

            const jsonText = resData?.candidates?.[0]?.content?.parts?.[0]?.text || '';
            if (!jsonText) throw new Error('Gemini AI로부터 응답을 받지 못했습니다.');

            const cleaned = jsonText.replace(/```json/gi, '').replace(/```/g, '').trim();
            const parsed = JSON.parse(cleaned);

            const fields = [
                'headMessage', 'bannerTitle', 'keyPoints', 'asIsBullets', 'toBeBullets', 'deltaText',
                'tableData', 'secondaryTableData', 'kvRows', 'steps', 'leftCard', 'rightCard', 'matrixData', 'archLayers'
            ];
            setSlides(prev => prev.map(s => {
                if (s.id !== activeSlide.id) return s;
                const next = { ...s };
                fields.forEach(f => {
                    if (parsed[f] !== undefined && parsed[f] !== null) next[f] = parsed[f];
                });
                return next;
            }));

            alert(`'${activeSlide.title}' 장표의 AI 초안이 반영되었습니다.`);
        } catch (err) {
            console.error('AI 생성 오류:', err);
            alert(`AI 초안 생성 중 오류가 발생했습니다: ${err.message}`);
        } finally {
            setIsAiLoading(false);
        }
    };

    // ── 내보내기 핸들러 ───────────────────────────────────────────
    const getFileNameBase = () => {
        const safeProj = (tokens.pageLayout.projectName || '표준산출물').replace(/[\\/:*?"<>|]/g, '_');
        return `표준산출물_${safeProj}_${localDateStr()}`;
    };

    const handleExportSingleFormat = async (format) => {
        setIsExporting(true);
        const base = getFileNameBase();
        const opts = { masterFile: customMasterFile };
        try {
            if (format === 'pptx') {
                saveAs(await buildPptxDeck(slides, tokens, opts), `${base}.pptx`);
            } else if (format === 'docx') {
                saveAs(await buildDocxDocument(slides, tokens), `${base}.docx`);
            } else if (format === 'xlsx') {
                saveAs(await buildXlsxWorkbook(slides, tokens), `${base}.xlsx`);
            }
        } catch (err) {
            console.error(`${format} 내보내기 실패:`, err);
            alert(`${format.toUpperCase()} 파일 생성 중 오류가 발생했습니다: ${err.message}`);
        } finally {
            setIsExporting(false);
        }
    };

    const handleExportAllZip = async () => {
        setIsExporting(true);
        const base = getFileNameBase();
        try {
            const zipBlob = await buildAllFormatsZip(slides, tokens, base, { masterFile: customMasterFile });
            saveAs(zipBlob, `${base}_3종통합.zip`);
            alert('PPTX, DOCX, XLSX 3종 표준 산출물이 ZIP 패키지로 일괄 생성되어 다운로드되었습니다!');
        } catch (err) {
            console.error('일괄 내보내기 오류:', err);
            alert(`일괄 내보내기 중 오류가 발생했습니다: ${err.message}`);
        } finally {
            setIsExporting(false);
        }
    };

    const activeMaster = activeSlide.masterLayout || getDefaultMasterLayout(activeSlide.layoutType);
    const activeIndex = Math.max(0, slides.findIndex(s => s.id === activeSlide.id));

    return (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '18px' }}>
            {/* 상단 헤더 & 퀵 액션 */}
            <div className="glass-panel" style={{ padding: '18px 22px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '14px' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
                    <div style={{
                        width: '44px', height: '44px', borderRadius: '12px',
                        background: `linear-gradient(135deg, #${tokens.colors.primary}33, #${tokens.colors.secondary}33)`,
                        border: `1px solid #${tokens.colors.primary}88`,
                        display: 'flex', alignItems: 'center', justifyContent: 'center',
                        color: `#${tokens.colors.primary}`
                    }}>
                        <Layers size={24} />
                    </div>
                    <div>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                            <h2 style={{ fontSize: '17.5px', fontWeight: 700, margin: 0, color: 'var(--text-primary)' }}>
                                목차 특성 기반 표준 산출물 일괄 생성기
                            </h2>
                            <span style={{
                                padding: '2px 8px', borderRadius: '12px', fontSize: '11px', fontWeight: 700,
                                background: 'rgba(0, 114, 186, 0.16)', color: '#38bdf8', border: '1px solid rgba(56, 189, 248, 0.35)'
                            }}>
                                {currentDim.id} · 35종 ISP 프리셋 · 11종 템플릿
                            </span>
                        </div>
                        <p style={{ margin: '4px 0 0', fontSize: '12.5px', color: 'var(--text-secondary)' }}>
                            공공의료 AI ISP 실제 35종(1,848장) 기준 · 목차별 레이아웃/마스터 자동 추천 및 옵션 D·I·K 후처리 자동 적용
                        </p>
                    </div>
                </div>

                <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                    {/* 35종 산출물 프리셋 선택 */}
                    <select
                        value={selectedPresetKey}
                        onChange={(e) => handleLoadDeliverablePreset(e.target.value)}
                        style={{
                            padding: '8px 10px', borderRadius: '8px', fontSize: '12.5px', fontWeight: 600,
                            background: 'rgba(0,0,0,0.3)', border: '1px solid var(--panel-border)', color: 'var(--text-primary)',
                            maxWidth: '250px'
                        }}
                        title="공공의료 AI ISP 표준 산출물 프리셋 불러오기"
                    >
                        <option value="CORE_8">★ 기본 8대 핵심 목차</option>
                        {Object.entries(DELIVERABLES_BY_CHAPTER).map(([chapter, items]) => (
                            <optgroup key={chapter} label={chapter}>
                                {items.map(it => (
                                    <option key={it.id} value={it.id}>
                                        {it.code} {it.name} (실제 {it.avgPages}p)
                                    </option>
                                ))}
                            </optgroup>
                        ))}
                    </select>

                    <button
                        onClick={handleAutoRecommendAll}
                        className="btn-outline"
                        style={{ padding: '8px 12px', fontSize: '12.5px', display: 'flex', alignItems: 'center', gap: '6px' }}
                        title="전체 목차의 키워드·특성을 분석해 레이아웃과 마스터(거버닝/타이틀) 자동 추천"
                    >
                        <Wand2 size={14} style={{ color: '#a855f7' }} /> 목차별 자동 추천
                    </button>

                    <button
                        onClick={() => setIsTokenPanelOpen(!isTokenPanelOpen)}
                        className="btn-primary"
                        style={{
                            padding: '8px 14px', fontSize: '12.5px', display: 'flex', alignItems: 'center', gap: '6px',
                            background: isTokenPanelOpen ? 'var(--accent-purple)' : undefined
                        }}
                    >
                        <Palette size={15} />
                        {isTokenPanelOpen ? '디자인 토큰 닫기' : '디자인 토큰 테마 설정'}
                        {isTokenPanelOpen ? <ChevronUp size={15} /> : <ChevronDown size={15} />}
                    </button>
                </div>
            </div>

            {/* 통합 디자인 토큰 설정 패널 */}
            {isTokenPanelOpen && (
                <div className="glass-panel" style={{ padding: '18px 20px', display: 'flex', flexDirection: 'column', gap: '16px', border: `1px solid #${tokens.colors.primary}66` }}>
                    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '12px' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                            <Sliders size={17} style={{ color: 'var(--accent-blue)' }} />
                            <h3 style={{ margin: 0, fontSize: '14.5px', fontWeight: 700, color: 'var(--text-primary)' }}>
                                표준 테마 프리셋 4종 & 슬라이드 규격
                            </h3>
                        </div>
                        {/* 슬라이드 비율: A4 / 16:9 / 4:3 */}
                        <div style={{ display: 'flex', alignItems: 'center', gap: '12px', flexWrap: 'wrap', background: 'rgba(0,0,0,0.2)', padding: '5px 12px', borderRadius: '8px', border: '1px solid var(--panel-border)' }}>
                            <span style={{ fontSize: '12px', fontWeight: 600, color: 'var(--text-muted)' }}>슬라이드 비율:</span>
                            {Object.values(SLIDE_DIMENSIONS).map(dim => (
                                <label key={dim.id} style={{ display: 'flex', alignItems: 'center', gap: '4px', fontSize: '12px', cursor: 'pointer', color: 'var(--text-primary)' }}>
                                    <input
                                        type="radio"
                                        name="aspectRatio"
                                        value={dim.id}
                                        checked={tokens.pageLayout.aspectRatio === dim.id}
                                        onChange={() => handleLayoutSettingChange('aspectRatio', dim.id)}
                                    />
                                    {dim.label}
                                </label>
                            ))}
                        </div>
                    </div>

                    {/* 테마 프리셋 카드 4종 */}
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(230px, 1fr))', gap: '12px' }}>
                        {Object.values(THEME_PRESETS).map(preset => {
                            const isSelected = tokens.selectedPresetId === preset.id;
                            return (
                                <div
                                    key={preset.id}
                                    onClick={() => handleSelectPreset(preset.id)}
                                    style={{
                                        padding: '13px 14px', borderRadius: '10px', cursor: 'pointer',
                                        border: `2px solid ${isSelected ? `#${preset.colors.primary}` : 'var(--panel-border)'}`,
                                        background: isSelected ? 'rgba(59, 130, 246, 0.09)' : 'rgba(255,255,255,0.02)',
                                        display: 'flex', flexDirection: 'column', gap: '7px'
                                    }}
                                >
                                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
                                        <span style={{ fontSize: '12.5px', fontWeight: 700, color: 'var(--text-primary)' }}>{preset.name}</span>
                                        {isSelected && <CheckCircle2 size={14} style={{ color: '#10b981', flexShrink: 0 }} />}
                                    </div>
                                    <p style={{ margin: 0, fontSize: '11.5px', color: 'var(--text-secondary)', lineHeight: '1.35' }}>{preset.description}</p>
                                    <div style={{ display: 'flex', gap: '5px', marginTop: '2px' }}>
                                        {[preset.colors.primary, preset.colors.secondary, preset.colors.accent, preset.colors.tableFirstColBg, preset.colors.keyPointBg].map((c, idx) => (
                                            <div key={idx} style={{ width: '20px', height: '20px', borderRadius: '4px', background: `#${c}`, border: '1px solid rgba(148,163,184,0.4)' }} />
                                        ))}
                                    </div>
                                </div>
                            );
                        })}
                    </div>

                    {/* 세부 커스텀 입력 */}
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '12px', paddingTop: '10px', borderTop: '1px solid var(--panel-border)' }}>
                        <div>
                            <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--text-muted)', marginBottom: '4px' }}>상단 고정 프로젝트명</label>
                            <input
                                type="text"
                                value={tokens.pageLayout.projectName}
                                onChange={(e) => handleLayoutSettingChange('projectName', e.target.value)}
                                style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--panel-border)', background: 'rgba(0,0,0,0.2)', color: 'var(--text-primary)', fontSize: '12.5px' }}
                            />
                        </div>
                        <div>
                            <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--text-muted)', marginBottom: '4px' }}>공통 본문 서체 (Font)</label>
                            <select
                                value={tokens.typography.fontFamily}
                                onChange={(e) => handleFontChange(e.target.value)}
                                style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--panel-border)', background: 'rgba(0,0,0,0.3)', color: 'var(--text-primary)', fontSize: '12.5px' }}
                            >
                                <option value="KoPub돋움체 Medium">KoPub돋움체 Medium/Bold (공식 표준)</option>
                                <option value="맑은 고딕">맑은 고딕 (윈도우 범용)</option>
                                <option value="Pretendard">Pretendard (산세리프)</option>
                            </select>
                        </div>
                        <div>
                            <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--text-muted)', marginBottom: '4px' }}>Primary 색상 (표 헤더)</label>
                            <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                                <input type="color" value={`#${tokens.colors.primary}`} onChange={(e) => handleColorChange('primary', e.target.value)} style={{ width: '30px', height: '30px', border: 'none', background: 'none', cursor: 'pointer' }} />
                                <input type="text" value={tokens.colors.primary} onChange={(e) => handleColorChange('primary', e.target.value)} style={{ flex: 1, padding: '7px 9px', borderRadius: '6px', border: '1px solid var(--panel-border)', background: 'rgba(0,0,0,0.2)', color: 'var(--text-primary)', fontSize: '12px' }} />
                            </div>
                        </div>
                        <div>
                            <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--text-muted)', marginBottom: '4px' }}>Secondary 색상 (배너·선)</label>
                            <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                                <input type="color" value={`#${tokens.colors.secondary}`} onChange={(e) => handleColorChange('secondary', e.target.value)} style={{ width: '30px', height: '30px', border: 'none', background: 'none', cursor: 'pointer' }} />
                                <input type="text" value={tokens.colors.secondary} onChange={(e) => handleColorChange('secondary', e.target.value)} style={{ flex: 1, padding: '7px 9px', borderRadius: '6px', border: '1px solid var(--panel-border)', background: 'rgba(0,0,0,0.2)', color: 'var(--text-primary)', fontSize: '12px' }} />
                            </div>
                        </div>
                    </div>

                    {/* 사용자 마스터 PPTX 업로드 & D·I·K 후처리 토글 */}
                    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '12px', paddingTop: '8px', borderTop: '1px dashed var(--panel-border)' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                            <input
                                type="file"
                                accept=".pptx"
                                ref={masterUploadRef}
                                style={{ display: 'none' }}
                                onChange={(e) => {
                                    const f = e.target.files?.[0];
                                    if (f) setCustomMasterFile(f);
                                    e.target.value = '';
                                }}
                            />
                            <button
                                onClick={() => masterUploadRef.current?.click()}
                                className="btn-outline"
                                style={{ padding: '6px 11px', fontSize: '12px', display: 'flex', alignItems: 'center', gap: '5px' }}
                            >
                                <Upload size={13} /> 사용자 마스터 .pptx 병합 (선택)
                            </button>
                            {customMasterFile ? (
                                <span style={{ fontSize: '12px', color: '#10b981', display: 'flex', alignItems: 'center', gap: '4px', background: 'rgba(16,185,129,0.12)', padding: '3px 8px', borderRadius: '6px' }}>
                                    {customMasterFile.name}
                                    <button onClick={() => setCustomMasterFile(null)} style={{ background: 'none', border: 'none', color: '#10b981', cursor: 'pointer', padding: 0, display: 'flex' }} title="해제">
                                        <X size={13} />
                                    </button>
                                </span>
                            ) : (
                                <span style={{ fontSize: '11.5px', color: 'var(--text-muted)' }}>미선택 시 공식 A4/16:9/4:3 표준 마스터가 코드로 자동 생성됩니다.</span>
                            )}
                        </div>
                        <label style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '12px', color: 'var(--text-primary)', cursor: 'pointer' }}>
                            <input
                                type="checkbox"
                                checked={tokens.pageLayout.applyDikPostProcess !== false}
                                onChange={(e) => handleLayoutSettingChange('applyDikPostProcess', e.target.checked)}
                            />
                            PPTX 필수 서식 후처리 자동 적용 (옵션 D·I·K)
                        </label>
                    </div>
                </div>
            )}

            {/* 메인 2단 작업 영역 */}
            <div style={{ display: 'grid', gridTemplateColumns: 'minmax(400px, 1.05fr) minmax(480px, 1.25fr)', gap: '18px', alignItems: 'start' }}>
                {/* 좌측: 목차 스캐폴딩 리스트 */}
                <div className="glass-panel" style={{ padding: '18px', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '7px' }}>
                            <FileSpreadsheet size={17} style={{ color: 'var(--accent-blue)' }} />
                            <h3 style={{ margin: 0, fontSize: '14.5px', fontWeight: 700, color: 'var(--text-primary)' }}>
                                산출물 장표 목차 ({slides.length}장)
                            </h3>
                        </div>
                        <div style={{ display: 'flex', gap: '6px' }}>
                            <input type="file" accept=".xlsx,.xls" ref={excelImportRef} style={{ display: 'none' }} onChange={handleImportTocExcel} />
                            <button onClick={() => excelImportRef.current?.click()} className="btn-outline" style={{ padding: '5px 9px', fontSize: '11.5px', display: 'flex', alignItems: 'center', gap: '4px' }} title="목차 엑셀 업로드 (레이아웃 빈칸은 자동 추천)">
                                <Upload size={12} /> 엑셀 로드
                            </button>
                            <button onClick={handleExportTocExcel} className="btn-outline" style={{ padding: '5px 9px', fontSize: '11.5px', display: 'flex', alignItems: 'center', gap: '4px' }}>
                                <Download size={12} /> 엑셀 저장
                            </button>
                            <button onClick={handleAddSlide} className="btn-primary" style={{ padding: '5px 10px', fontSize: '11.5px', display: 'flex', alignItems: 'center', gap: '4px' }}>
                                <Plus size={12} /> 추가
                            </button>
                        </div>
                    </div>

                    <div style={{ maxHeight: '690px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '8px', paddingRight: '4px' }}>
                        {slides.map((slide, idx) => {
                            const isSelected = slide.id === selectedSlideId;
                            const masterVal = slide.masterLayout || getDefaultMasterLayout(slide.layoutType);
                            return (
                                <div
                                    key={slide.id}
                                    onClick={() => setSelectedSlideId(slide.id)}
                                    style={{
                                        padding: '10px 12px', borderRadius: '8px', cursor: 'pointer',
                                        background: isSelected ? 'rgba(59, 130, 246, 0.12)' : 'rgba(255,255,255,0.02)',
                                        border: `1.5px solid ${isSelected ? 'var(--accent-blue)' : 'var(--panel-border)'}`,
                                        display: 'flex', flexDirection: 'column', gap: '6px'
                                    }}
                                >
                                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
                                        <div style={{ display: 'flex', alignItems: 'center', gap: '5px', minWidth: 0 }}>
                                            <span style={{
                                                padding: '1px 6px', borderRadius: '4px', fontSize: '10px', fontWeight: 800,
                                                background: isSelected ? 'var(--accent-blue)' : 'rgba(255,255,255,0.1)', color: '#fff', flexShrink: 0
                                            }}>
                                                #{idx + 1}
                                            </span>
                                            <span style={{ fontSize: '10.5px', color: 'var(--text-muted)', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                                                {slide.chapter} {slide.section ? `> ${slide.section}` : ''}
                                            </span>
                                        </div>
                                        <div style={{ display: 'flex', alignItems: 'center', gap: '4px', flexShrink: 0 }}>
                                            {slide.reqId && (
                                                <span style={{ padding: '1px 5px', borderRadius: '4px', fontSize: '10px', fontWeight: 700, background: 'rgba(16,185,129,0.15)', color: '#10b981' }}>
                                                    {slide.reqId}
                                                </span>
                                            )}
                                            <button onClick={(e) => { e.stopPropagation(); handleDeleteSlide(slide.id); }} style={{ background: 'none', border: 'none', color: 'var(--text-muted)', cursor: 'pointer', padding: '2px' }} title="장표 삭제">
                                                <Trash2 size={12} />
                                            </button>
                                        </div>
                                    </div>

                                    <input
                                        type="text"
                                        value={slide.title || ''}
                                        onClick={(e) => e.stopPropagation()}
                                        onChange={(e) => handleUpdateSlideField(slide.id, 'title', e.target.value)}
                                        placeholder="장표 제목 입력"
                                        style={{ width: '100%', padding: '4px 8px', borderRadius: '4px', border: '1px solid var(--panel-border)', background: 'rgba(0,0,0,0.2)', color: 'var(--text-primary)', fontSize: '12.5px', fontWeight: 600 }}
                                    />

                                    <div style={{ display: 'grid', gridTemplateColumns: '1.15fr 1fr 72px', gap: '5px' }}>
                                        <select
                                            value={slide.layoutType || LAYOUT_TYPES.TYPE_A_TABLE}
                                            onClick={(e) => e.stopPropagation()}
                                            onChange={(e) => handleUpdateSlideField(slide.id, 'layoutType', e.target.value)}
                                            title={LAYOUT_DESCRIPTIONS[slide.layoutType] || ''}
                                            style={{ padding: '3px 5px', borderRadius: '4px', background: 'rgba(0,0,0,0.3)', border: '1px solid var(--panel-border)', color: '#c084fc', fontSize: '11px', fontWeight: 600 }}
                                        >
                                            {Object.entries(LAYOUT_LABELS).map(([k, label]) => (
                                                <option key={k} value={k}>{label}</option>
                                            ))}
                                        </select>
                                        <select
                                            value={masterVal}
                                            onClick={(e) => e.stopPropagation()}
                                            onChange={(e) => handleUpdateSlideField(slide.id, 'masterLayout', e.target.value)}
                                            style={{ padding: '3px 5px', borderRadius: '4px', background: 'rgba(0,0,0,0.3)', border: '1px solid var(--panel-border)', color: '#38bdf8', fontSize: '10.5px', fontWeight: 600 }}
                                        >
                                            {Object.entries(MASTER_LAYOUT_LABELS).map(([k, label]) => (
                                                <option key={k} value={k}>{label}</option>
                                            ))}
                                        </select>
                                        <input
                                            type="text"
                                            value={slide.owner || ''}
                                            onClick={(e) => e.stopPropagation()}
                                            onChange={(e) => handleUpdateSlideField(slide.id, 'owner', e.target.value)}
                                            placeholder="담당자"
                                            style={{ padding: '3px 5px', borderRadius: '4px', border: '1px solid var(--panel-border)', background: 'rgba(0,0,0,0.2)', color: 'var(--text-secondary)', fontSize: '10.5px' }}
                                        />
                                    </div>
                                    {slide.recommendReason && (
                                        <div style={{ fontSize: '10px', color: 'var(--text-muted)' }}>
                                            ✦ 추천: {slide.recommendReason}
                                        </div>
                                    )}
                                </div>
                            );
                        })}
                    </div>
                </div>

                {/* 우측: 실시간 프리뷰 + 속성 빠른 편집 + 내보내기 */}
                <div className="glass-panel" style={{ padding: '18px', display: 'flex', flexDirection: 'column', gap: '14px' }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '7px' }}>
                            <Presentation size={17} style={{ color: `#${tokens.colors.primary}` }} />
                            <h3 style={{ margin: 0, fontSize: '14.5px', fontWeight: 700, color: 'var(--text-primary)' }}>
                                실시간 미리보기 ({currentDim.id})
                            </h3>
                        </div>
                        <div style={{ display: 'flex', gap: '6px' }}>
                            <button
                                onClick={() => handleAutoRecommendSingle(activeSlide.id)}
                                className="btn-outline"
                                style={{ padding: '5px 10px', fontSize: '11.5px', display: 'flex', alignItems: 'center', gap: '4px' }}
                                title="현재 장표의 제목·키워드 기준으로 템플릿·기본 표 재추천"
                            >
                                <Wand2 size={12} /> 이 장표 추천
                            </button>
                            <button
                                onClick={handleRunAiAutoFill}
                                disabled={isAiLoading}
                                className="btn-primary"
                                style={{
                                    padding: '5px 12px', fontSize: '11.5px', fontWeight: 700, display: 'flex', alignItems: 'center', gap: '5px',
                                    background: 'linear-gradient(135deg, #a855f7, #6366f1)'
                                }}
                            >
                                <Sparkles size={12} className={isAiLoading ? 'animate-spin' : ''} />
                                {isAiLoading ? 'AI 생성 중...' : 'AI 초안 채우기'}
                            </button>
                        </div>
                    </div>

                    {/* 슬라이드 미리보기 캔버스 (실제 activeSlide 데이터 반영) */}
                    <SlidePreviewCanvas
                        slide={activeSlide}
                        allSlides={slides}
                        pageNum={activeIndex + 1}
                        masterLayout={activeMaster}
                        tokens={tokens}
                        cssRatio={currentDim.cssRatio}
                    />

                    {/* 선택 장표 빠른 속성 편집 */}
                    <div style={{ background: 'rgba(0,0,0,0.18)', border: '1px solid var(--panel-border)', borderRadius: '8px', padding: '12px', display: 'flex', flexDirection: 'column', gap: '8px' }}>
                        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: '8px' }}>
                            <input
                                type="text"
                                value={activeSlide.chapter || ''}
                                onChange={(e) => handleUpdateSlideField(activeSlide.id, 'chapter', e.target.value)}
                                placeholder="대장 (예: Ⅲ. 현황분석)"
                                style={{ padding: '5px 8px', borderRadius: '4px', border: '1px solid var(--panel-border)', background: 'rgba(0,0,0,0.2)', color: 'var(--text-primary)', fontSize: '11.5px' }}
                            />
                            <input
                                type="text"
                                value={activeSlide.section || ''}
                                onChange={(e) => handleUpdateSlideField(activeSlide.id, 'section', e.target.value)}
                                placeholder="중절 (예: 1. 업무 현황)"
                                style={{ padding: '5px 8px', borderRadius: '4px', border: '1px solid var(--panel-border)', background: 'rgba(0,0,0,0.2)', color: 'var(--text-primary)', fontSize: '11.5px' }}
                            />
                            <input
                                type="text"
                                value={activeSlide.reqId || ''}
                                onChange={(e) => handleUpdateSlideField(activeSlide.id, 'reqId', e.target.value)}
                                placeholder="요구사항 ID (예: SFR-001)"
                                style={{ padding: '5px 8px', borderRadius: '4px', border: '1px solid var(--panel-border)', background: 'rgba(0,0,0,0.2)', color: 'var(--text-primary)', fontSize: '11.5px' }}
                            />
                        </div>
                        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '8px' }}>
                            <input
                                type="text"
                                value={activeSlide.bannerTitle || ''}
                                onChange={(e) => handleUpdateSlideField(activeSlide.id, 'bannerTitle', e.target.value)}
                                placeholder="중앙 섹션 배너 (거버닝 O·타이틀 O 전용)"
                                style={{ padding: '5px 8px', borderRadius: '4px', border: '1px solid var(--panel-border)', background: 'rgba(0,0,0,0.2)', color: 'var(--text-primary)', fontSize: '11.5px' }}
                            />
                            <input
                                type="text"
                                value={activeSlide.keywords || ''}
                                onChange={(e) => handleUpdateSlideField(activeSlide.id, 'keywords', e.target.value)}
                                placeholder="핵심 키워드 (쉼표 구분 · 자동추천/AI용)"
                                style={{ padding: '5px 8px', borderRadius: '4px', border: '1px solid var(--panel-border)', background: 'rgba(0,0,0,0.2)', color: 'var(--text-primary)', fontSize: '11.5px' }}
                            />
                        </div>
                        <textarea
                            rows={2}
                            value={activeSlide.headMessage || ''}
                            onChange={(e) => handleUpdateSlideField(activeSlide.id, 'headMessage', e.target.value)}
                            placeholder="거버닝 헤드메시지 (1~2줄 핵심 결론)"
                            style={{ width: '100%', padding: '6px 8px', borderRadius: '4px', border: '1px solid var(--panel-border)', background: 'rgba(0,0,0,0.2)', color: 'var(--text-primary)', fontSize: '11.5px', resize: 'vertical' }}
                        />
                    </div>

                    {/* 내보내기 영역 */}
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: '8px' }}>
                            <button onClick={() => handleExportSingleFormat('pptx')} disabled={isExporting} className="btn-outline" style={{ padding: '8px', fontSize: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '5px' }}>
                                <Presentation size={14} style={{ color: '#f97316' }} /> .pptx
                            </button>
                            <button onClick={() => handleExportSingleFormat('docx')} disabled={isExporting} className="btn-outline" style={{ padding: '8px', fontSize: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '5px' }}>
                                <FileText size={14} style={{ color: '#3b82f6' }} /> .docx
                            </button>
                            <button onClick={() => handleExportSingleFormat('xlsx')} disabled={isExporting} className="btn-outline" style={{ padding: '8px', fontSize: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '5px' }}>
                                <FileSpreadsheet size={14} style={{ color: '#10b981' }} /> .xlsx
                            </button>
                        </div>
                        <button
                            onClick={handleExportAllZip}
                            disabled={isExporting}
                            className="btn-primary"
                            style={{
                                padding: '11px 16px', fontSize: '13px', fontWeight: 700,
                                display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '7px',
                                background: `linear-gradient(135deg, #${tokens.colors.primary}, #${tokens.colors.secondary})`
                            }}
                        >
                            <FileArchive size={16} />
                            {isExporting ? '표준 산출물 일괄 렌더링 중...' : '3종 표준 산출물 일괄 생성 (ZIP: PPTX + DOCX + XLSX)'}
                        </button>
                    </div>
                </div>
            </div>
        </div>
    );
}

// ── 실시간 미리보기 캔버스 컴포넌트 ──────────────────────────────────
function SlidePreviewCanvas({ slide, allSlides, pageNum, masterLayout, tokens, cssRatio }) {
    const { colors, typography, pageLayout } = tokens;
    const layout = slide.layoutType || LAYOUT_TYPES.TYPE_A_TABLE;

    if (layout === LAYOUT_TYPES.TYPE_F_COVER || masterLayout === MASTER_LAYOUTS.COVER) {
        return (
            <div style={{
                width: '100%', aspectRatio: cssRatio, background: '#FFFFFF', borderRadius: '8px',
                border: `1.5px solid #${colors.borderColor}`, display: 'flex', overflow: 'hidden',
                fontFamily: typography.fontFamily, color: '#000'
            }}>
                <div style={{ width: '4.5%', background: `#${colors.secondary}` }} />
                <div style={{ width: '1.4%', background: `#${colors.primary}` }} />
                <div style={{ flex: 1, padding: '24px 28px', display: 'flex', flexDirection: 'column', justifyContent: 'center', gap: '10px' }}>
                    <div style={{ fontSize: '10px', fontWeight: 700, color: `#${colors.primary}` }}>{pageLayout.projectName}</div>
                    <div style={{ fontSize: '20px', fontWeight: 800, color: `#${colors.secondary}`, lineHeight: 1.25 }}>
                        {(slide.title || '').replace(/\s*표지\s*$/, '')}
                    </div>
                    <div style={{ width: '70px', height: '4px', background: `#${colors.primary}` }} />
                    <div style={{ fontSize: '11px', color: `#${colors.textSecondary}` }}>{slide.subtitle || `${slide.chapter || ''} · 표준 산출물 초안`}</div>
                </div>
            </div>
        );
    }

    if (layout === LAYOUT_TYPES.TYPE_G_TOC || masterLayout === MASTER_LAYOUTS.TOC) {
        const seen = new Set();
        const entries = [];
        allSlides.forEach((s, idx) => {
            if (s.layoutType === LAYOUT_TYPES.TYPE_F_COVER || s.layoutType === LAYOUT_TYPES.TYPE_G_TOC) return;
            const k = `${s.chapter}__${s.section || s.title}`;
            if (!seen.has(k)) {
                seen.add(k);
                entries.push({ label: s.section || s.title, page: idx + 1 });
            }
        });
        return (
            <div style={{
                width: '100%', aspectRatio: cssRatio, background: '#FFFFFF', borderRadius: '8px',
                border: `1.5px solid #${colors.borderColor}`, display: 'flex', flexDirection: 'column', overflow: 'hidden',
                fontFamily: typography.fontFamily, color: '#000'
            }}>
                <div style={{ background: `#${colors.secondary}`, color: '#fff', padding: '10px 18px', fontSize: '14px', fontWeight: 800 }}>
                    목  차  (CONTENTS)
                </div>
                <div style={{ flex: 1, padding: '14px 22px', display: 'flex', flexDirection: 'column', gap: '7px', overflow: 'hidden' }}>
                    {entries.slice(0, 8).map((e, i) => (
                        <div key={i} style={{ display: 'flex', alignItems: 'center', gap: '8px', borderBottom: '1px solid #e2e8f0', paddingBottom: '4px', fontSize: '10px' }}>
                            <span style={{ background: `#${colors.primary}`, color: '#fff', fontWeight: 700, padding: '1px 5px', borderRadius: '3px', fontSize: '9px' }}>
                                {String(i + 1).padStart(2, '0')}
                            </span>
                            <span style={{ flex: 1, fontWeight: 700 }}>{e.label}</span>
                            <span style={{ color: `#${colors.primary}`, fontWeight: 700 }}>p.{e.page}</span>
                        </div>
                    ))}
                </div>
            </div>
        );
    }

    const showGov = masterLayout !== MASTER_LAYOUTS.GOV_X_TITLE_X;
    const showBanner = masterLayout === MASTER_LAYOUTS.GOV_O_TITLE_O;

    const renderMiniTable = (td, maxRows = 6) => {
        if (!td || !td.headers) return null;
        return (
            <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '7.5px', tableLayout: 'fixed' }}>
                <thead>
                    <tr style={{ background: `#${colors.tableHeaderBg || colors.primary}`, color: `#${colors.tableHeaderText || 'FFFFFF'}` }}>
                        {td.headers.map((h, i) => (
                            <th key={i} style={{ border: `0.5px solid #${colors.borderColor}`, padding: '2px 3px', textAlign: 'center', fontWeight: 700, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{h}</th>
                        ))}
                    </tr>
                </thead>
                <tbody>
                    {(td.rows || []).slice(0, maxRows).map((row, rIdx) => (
                        <tr key={rIdx}>
                            {row.map((cell, cIdx) => (
                                <td key={cIdx} style={{
                                    border: `0.5px solid #${colors.borderColor}`, padding: '2px 3px',
                                    background: cIdx === 0 ? `#${colors.tableFirstColBg || 'F2F2F2'}` : (rIdx % 2 === 1 ? '#FAFAFA' : '#FFFFFF'),
                                    fontWeight: cIdx === 0 ? 700 : 400,
                                    textAlign: cIdx === 0 ? 'center' : 'left',
                                    overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap'
                                }}>
                                    {cell}
                                </td>
                            ))}
                        </tr>
                    ))}
                </tbody>
            </table>
        );
    };

    return (
        <div style={{
            width: '100%', aspectRatio: cssRatio, background: '#FFFFFF', borderRadius: '8px',
            border: `1.5px solid #${colors.borderColor}`, padding: '10px 14px',
            display: 'flex', flexDirection: 'column', justifyContent: 'space-between',
            color: `#${colors.textPrimary}`, fontFamily: typography.fontFamily, overflow: 'hidden'
        }}>
            {/* 상단 마스터 */}
            <div>
                <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '7.5px', fontWeight: 700, color: `#${colors.textSecondary}` }}>
                    <span>{[slide.section, slide.subsection].filter(Boolean).join(' > ') || slide.chapter}</span>
                    <span style={{ color: `#${colors.secondary}` }}>{slide.chapter}{slide.reqId ? ` [${slide.reqId}]` : ''}</span>
                </div>
                <div style={{ fontSize: '12px', fontWeight: 800, color: '#000', margin: '2px 0 3px', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                    {slide.title || '표준 장표 제목'}
                </div>
                <div style={{ height: '1.5px', background: `#${colors.secondary}`, marginBottom: showGov ? '5px' : '4px' }} />

                {showGov && (
                    <div style={{
                        background: `#${colors.keyPointBg}`, border: `0.5px solid #${colors.cardBorder || '7F8FA9'}`,
                        borderLeft: `3px solid #${colors.primary}`, padding: '4px 7px', fontSize: '8px', fontWeight: 700,
                        lineHeight: 1.3, whiteSpace: 'pre-line', maxHeight: '30px', overflow: 'hidden'
                    }}>
                        {slide.headMessage || '거버닝 헤드메시지를 입력하세요.'}
                    </div>
                )}

                {showBanner && (
                    <div style={{ display: 'flex', justifyContent: 'center', marginTop: '5px' }}>
                        <div style={{
                            background: `#${colors.secondary}`, color: '#fff', fontSize: '8.5px', fontWeight: 700,
                            padding: '2px 16px', borderRadius: '6px 6px 0 0'
                        }}>
                            {slide.bannerTitle || slide.subsection || slide.section || '세부 분석 내용'}
                        </div>
                    </div>
                )}
            </div>

            {/* 본문 */}
            <div style={{ flex: 1, marginTop: '5px', marginBottom: '4px', overflow: 'hidden', display: 'flex', flexDirection: 'column', gap: '4px' }}>
                {layout === LAYOUT_TYPES.TYPE_A_TABLE && (
                    <>
                        {slide.keyPoints?.length > 0 && (
                            <div style={{ background: `#${colors.bgLight}`, border: `0.5px solid #${colors.cardBorder}`, borderRadius: '3px', padding: '3px 6px', fontSize: '7.5px' }}>
                                {slide.keyPoints.map((kp, i) => <div key={i}>• {kp}</div>)}
                            </div>
                        )}
                        {renderMiniTable(slide.tableData || { headers: ['구분', '현행(As-Is)', '목표(To-Be)', '추진방안'], rows: [['항목 1', '-', '-', '-'], ['항목 2', '-', '-', '-']] }, 6)}
                    </>
                )}

                {layout === LAYOUT_TYPES.TYPE_H_LARGE_TABLE && (
                    renderMiniTable(slide.tableData || { headers: ['No.', '분류', '항목명', '주요 내용', '비고'], rows: Array.from({ length: 8 }, (_, i) => [i + 1, '-', `항목 ${i + 1}`, '-', '']) }, 10)
                )}

                {layout === LAYOUT_TYPES.TYPE_I_KV_SPEC && (
                    renderMiniTable({ headers: ['구분 (항목)', '세부 정의 및 내용'], rows: slide.kvRows || [['항목 ID', slide.reqId || 'ID-001'], ['정의', '세부 정의 입력'], ['기대효과', '-']] }, 7)
                )}

                {layout === LAYOUT_TYPES.TYPE_J_MULTI_TABLE && (
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '5px' }}>
                        {renderMiniTable(slide.tableData || { headers: ['비목', '1차', '2차', '3차', '합계'], rows: [['항목', '-', '-', '-', '-']] }, 4)}
                        {renderMiniTable(slide.secondaryTableData || { headers: ['ID', '세부항목', '내용'], rows: [['D-01', '-', '-']] }, 3)}
                    </div>
                )}

                {layout === LAYOUT_TYPES.TYPE_C_PROCESS && (
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '5px', height: '100%' }}>
                        <div style={{ display: 'grid', gridTemplateColumns: `repeat(${(slide.steps || [1, 2, 3, 4]).length}, 1fr)`, gap: '4px', flex: slide.tableData ? '0 0 42%' : 1 }}>
                            {(slide.steps || [{ num: 'Step 1', title: '1단계', desc: '• 활동' }, { num: 'Step 2', title: '2단계', desc: '• 활동' }, { num: 'Step 3', title: '3단계', desc: '• 활동' }, { num: 'Step 4', title: '4단계', desc: '• 활동' }]).map((s, i) => (
                                <div key={i} style={{ border: `0.5px solid #${colors.cardBorder}`, borderRadius: '3px', overflow: 'hidden', display: 'flex', flexDirection: 'column' }}>
                                    <div style={{ background: i % 2 === 0 ? `#${colors.primary}` : `#${colors.secondary}`, color: '#fff', fontSize: '7px', fontWeight: 700, padding: '2px', textAlign: 'center' }}>
                                        {s.num}: {s.title}
                                    </div>
                                    <div style={{ flex: 1, padding: '3px', fontSize: '6.8px', background: `#${colors.bgLight}`, whiteSpace: 'pre-line', overflow: 'hidden' }}>
                                        {s.desc}
                                    </div>
                                </div>
                            ))}
                        </div>
                        {slide.tableData && renderMiniTable(slide.tableData, 4)}
                    </div>
                )}

                {layout === LAYOUT_TYPES.TYPE_K_ARCH_DIAGRAM && (
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '3px', height: '100%' }}>
                        {(slide.archLayers || [
                            { name: '채널 계층', color: colors.secondary, nodes: ['포털', '관리자', '모바일'] },
                            { name: '응용·AI 계층', color: colors.primary, nodes: ['핵심업무', 'AI 서비스', '관제'] },
                            { name: '데이터·연계', color: colors.accent, nodes: ['API/FHIR', 'DW·CDW', '외부연계'] }
                        ]).map((l, i) => (
                            <div key={i} style={{ display: 'flex', gap: '4px', alignItems: 'stretch', flex: 1 }}>
                                <div style={{ width: '20%', background: `#${l.color || colors.primary}`, color: '#fff', fontSize: '7px', fontWeight: 700, display: 'flex', alignItems: 'center', justifyContent: 'center', borderRadius: '3px', textAlign: 'center', padding: '1px 2px' }}>
                                    {l.name}
                                </div>
                                <div style={{ flex: 1, background: `#${colors.bgLight}`, border: `0.5px solid #${colors.cardBorder}`, borderRadius: '3px', display: 'flex', gap: '3px', padding: '2px' }}>
                                    {(l.nodes || []).map((nd, nIdx) => (
                                        <div key={nIdx} style={{ flex: 1, background: '#fff', border: `0.5px solid #${l.color || colors.primary}`, borderRadius: '2px', fontSize: '6.8px', fontWeight: 700, display: 'flex', alignItems: 'center', justifyContent: 'center', textAlign: 'center' }}>
                                            {nd}
                                        </div>
                                    ))}
                                </div>
                            </div>
                        ))}
                    </div>
                )}

                {layout === LAYOUT_TYPES.TYPE_B_BEFORE_AFTER && (
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '4px', height: '100%' }}>
                        <div style={{ display: 'grid', gridTemplateColumns: '1fr auto 1fr', gap: '6px', flex: 1, alignItems: 'stretch' }}>
                            <div style={{ border: `0.5px solid #${colors.danger}`, borderRadius: '3px', overflow: 'hidden', background: '#FFF5F5' }}>
                                <div style={{ background: `#${colors.danger}`, color: '#fff', fontSize: '7.5px', fontWeight: 700, padding: '2px', textAlign: 'center' }}>현행 문제점 (As-Is)</div>
                                <div style={{ padding: '4px', fontSize: '7px' }}>{(slide.asIsBullets || ['문제점 1', '문제점 2']).map((b, i) => <div key={i}>• {b}</div>)}</div>
                            </div>
                            <div style={{ display: 'flex', alignItems: 'center', color: `#${colors.primary}`, fontWeight: 900, fontSize: '12px' }}>➔</div>
                            <div style={{ border: `0.5px solid #${colors.primary}`, borderRadius: '3px', overflow: 'hidden', background: '#fff' }}>
                                <div style={{ background: `#${colors.primary}`, color: '#fff', fontSize: '7.5px', fontWeight: 700, padding: '2px', textAlign: 'center' }}>목표 개선방향 (To-Be)</div>
                                <div style={{ padding: '4px', fontSize: '7px' }}>{(slide.toBeBullets || ['개선방향 1', '개선방향 2']).map((b, i) => <div key={i}>• {b}</div>)}</div>
                            </div>
                        </div>
                        <div style={{ background: `#${colors.keyPointBg}`, border: `0.5px solid #${colors.primary}`, padding: '3px 6px', fontSize: '7.2px', fontWeight: 700, color: `#${colors.secondary}` }}>
                            {slide.deltaText || '[기대성과] 핵심 정량·정성 개선 효과'}
                        </div>
                    </div>
                )}

                {layout === LAYOUT_TYPES.TYPE_D_2COL_CARDS && (
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '6px', height: '100%' }}>
                        {[slide.leftCard || { title: '영역 1', items: ['내용 1'] }, slide.rightCard || { title: '영역 2', items: ['내용 1'] }].map((c, i) => (
                            <div key={i} style={{ border: `0.5px solid #${colors.cardBorder}`, borderRadius: '3px', overflow: 'hidden' }}>
                                <div style={{ background: i === 0 ? `#${colors.primary}` : `#${colors.secondary}`, color: '#fff', fontSize: '7.5px', fontWeight: 700, padding: '2px 5px', textAlign: 'center' }}>{c.title}</div>
                                <div style={{ padding: '4px 6px', fontSize: '7px' }}>{(c.items || []).map((it, idx) => <div key={idx}>• {it}</div>)}</div>
                            </div>
                        ))}
                    </div>
                )}

                {layout === LAYOUT_TYPES.TYPE_E_MATRIX && (
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gridTemplateRows: '1fr 1fr', gap: '4px', height: '100%' }}>
                        {(slide.matrixData || [
                            { title: '강점 (S)', color: colors.primary, items: ['항목 1'] },
                            { title: '약점 (W)', color: colors.danger, items: ['항목 1'] },
                            { title: '기회 (O)', color: colors.success, items: ['항목 1'] },
                            { title: '위협 (T)', color: colors.warning, items: ['항목 1'] }
                        ]).slice(0, 4).map((m, i) => (
                            <div key={i} style={{ border: `0.5px solid #${m.color || colors.cardBorder}`, borderRadius: '3px', overflow: 'hidden' }}>
                                <div style={{ background: `#${m.color || colors.primary}`, color: '#fff', fontSize: '7px', fontWeight: 700, padding: '1.5px 4px', textAlign: 'center' }}>{m.title}</div>
                                <div style={{ padding: '3px 4px', fontSize: '6.8px' }}>{(m.items || []).map((it, idx) => <div key={idx}>• {it}</div>)}</div>
                            </div>
                        ))}
                    </div>
                )}
            </div>

            {/* 하단 푸터 */}
            <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '7px', color: `#${colors.textSecondary}`, borderTop: `0.5px solid #${colors.borderLight || 'D9D9D9'}`, paddingTop: '2px' }}>
                <span>{pageLayout.projectName}</span>
                <span style={{ fontWeight: 700, color: '#000' }}>{pageNum}</span>
            </div>
        </div>
    );
}
