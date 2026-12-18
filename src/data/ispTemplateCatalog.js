/**
 * ispTemplateCatalog.js
 * 실제 공공의료 AI ISP 35종 산출물(1,848장) 전수 분석 기반:
 *  - 11종 표준 장표 레이아웃 (기존 5종 ID 100% 하위 호환)
 *  - 5종 공식 슬라이드 마스터 (거버닝 O/X, 타이틀 O/X, 표지, 목차)
 *  - 목차(대장·중절·제목·키워드) 특성 기반 자동 추천 엔진
 *  - 35종 표준 ISP 산출물 + 8대 핵심 목차 프리셋
 */

// ── 1. 11종 표준 장표 레이아웃 타입 ──────────────────────────────────
export const LAYOUT_TYPES = {
    TYPE_A_TABLE: 'TYPE_A_TABLE',               // 표준 정형표 (요약 + 표) [기존 호환]
    TYPE_B_BEFORE_AFTER: 'TYPE_B_BEFORE_AFTER', // 이슈→개선과제 / As-Is→To-Be 비교 [기존 호환]
    TYPE_C_PROCESS: 'TYPE_C_PROCESS',           // 프로세스 흐름도 + 설명표 [기존 호환]
    TYPE_D_2COL_CARDS: 'TYPE_D_2COL_CARDS',     // 좌우 2단 카드 / 비교 프레임워크 [기존 호환]
    TYPE_E_MATRIX: 'TYPE_E_MATRIX',             // 2×2 SWOT / 매트릭스 / 포트폴리오 [기존 호환]
    TYPE_F_COVER: 'TYPE_F_COVER',               // 표지 / 간지
    TYPE_G_TOC: 'TYPE_G_TOC',                   // 목차 (TOC 자동 인덱스)
    TYPE_H_LARGE_TABLE: 'TYPE_H_LARGE_TABLE',   // 대형 목록표 (10행+, 본문 최대화)
    TYPE_I_KV_SPEC: 'TYPE_I_KV_SPEC',           // 2열 정의서·명세표 (요구사항/과제/시스템)
    TYPE_J_MULTI_TABLE: 'TYPE_J_MULTI_TABLE',   // 다중표 (상단 요약표 + 하단 상세/예산표)
    TYPE_K_ARCH_DIAGRAM: 'TYPE_K_ARCH_DIAGRAM'  // 아키텍처·계층·연계 구성도
};

export const LAYOUT_LABELS = {
    TYPE_F_COVER: '표지 / 간지',
    TYPE_G_TOC: '목차 (TOC)',
    TYPE_A_TABLE: 'A형: 표준 정형표',
    TYPE_H_LARGE_TABLE: 'H형: 대형 목록표 (10행+)',
    TYPE_I_KV_SPEC: 'I형: 2열 정의서·명세표',
    TYPE_J_MULTI_TABLE: 'J형: 다중표 (예산·기능)',
    TYPE_C_PROCESS: 'C형: 프로세스 흐름도 + 표',
    TYPE_K_ARCH_DIAGRAM: 'K형: 아키텍처·연계 구성도',
    TYPE_B_BEFORE_AFTER: 'B형: 이슈→개선과제 / As-Is→To-Be',
    TYPE_D_2COL_CARDS: 'D형: 좌우 2단 분석 카드',
    TYPE_E_MATRIX: 'E형: 2×2 SWOT / 매트릭스'
};

export const LAYOUT_DESCRIPTIONS = {
    TYPE_F_COVER: '산출물·장 첫 페이지 표지 (사업명, 산출물명, 버전/작성일)',
    TYPE_G_TOC: '현재 목차의 대장·중절을 자동 정리하는 인덱스 슬라이드',
    TYPE_A_TABLE: '실제 산출물 32.8% 최다 유형 · 핵심 요약 박스 + 표준 데이터 표',
    TYPE_H_LARGE_TABLE: '시스템·인프라·과제 목록 등 10행 이상 대형 표 전용 (거버닝 X 권장)',
    TYPE_I_KV_SPEC: '요구사항 정의서(Ⅲ.6), 이행과제 정의서(Ⅴ.3), 시스템 명세서용 2열 속성표',
    TYPE_J_MULTI_TABLE: '소요예산(Ⅴ.6), 기능정의서(Ⅳ.5), 비교·매트릭스용 상·하단 2개 표',
    TYPE_C_PROCESS: '업무 흐름도(Ⅲ.2, Ⅳ.4) 99% 일치 · 상단 단계 화살표 + 하단 주체/활동 표',
    TYPE_K_ARCH_DIAGRAM: 'AA/DA/TA/AI 계층형 아키텍처 및 외부 연계 구성도 뼈대',
    TYPE_B_BEFORE_AFTER: '이슈→개선과제(Ⅲ.8), 이행과제 도출(Ⅴ.2), As-Is/To-Be 비교 + 기대효과 바',
    TYPE_D_2COL_CARDS: '전략 방향 2축, 벤치마킹 비교, 인프라/보안 요건 등 2단 카드',
    TYPE_E_MATRIX: 'SWOT 분석, 우선순위 2×2 매트릭스, 4대 영역 프레임워크'
};

// ── 2. 공식 슬라이드 마스터 레이아웃 (거버닝 O/X, 타이틀 O/X) ────────
export const MASTER_LAYOUTS = {
    GOV_O_TITLE_O: 'GOV_O_TITLE_O', // 60.7% (1,122/1,848) - 거버닝 O, 타이틀 배너 O (본문 Top 1.88in)
    GOV_O_TITLE_X: 'GOV_O_TITLE_X', // 24.1% (446/1,848)   - 거버닝 O, 타이틀 배너 X (본문 Top 1.50in)
    GOV_X_TITLE_X: 'GOV_X_TITLE_X', //  7.0% (129/1,848)   - 거버닝 X, 타이틀 배너 X (본문 Top 0.88in)
    COVER: 'COVER',
    TOC: 'TOC'
};

export const MASTER_LAYOUT_LABELS = {
    GOV_O_TITLE_O: '거버닝 O · 타이틀 O (표/상세분석)',
    GOV_O_TITLE_X: '거버닝 O · 타이틀 X (도식/카드/정의서)',
    GOV_X_TITLE_X: '거버닝 X · 타이틀 X (대형표/풀페이지)',
    COVER: '표지 마스터',
    TOC: '목차 마스터'
};

// 레이아웃별 기본 마스터 매핑
export function getDefaultMasterLayout(layoutType) {
    switch (layoutType) {
        case LAYOUT_TYPES.TYPE_F_COVER:
            return MASTER_LAYOUTS.COVER;
        case LAYOUT_TYPES.TYPE_G_TOC:
            return MASTER_LAYOUTS.TOC;
        case LAYOUT_TYPES.TYPE_H_LARGE_TABLE:
            return MASTER_LAYOUTS.GOV_X_TITLE_X;
        case LAYOUT_TYPES.TYPE_I_KV_SPEC:
        case LAYOUT_TYPES.TYPE_K_ARCH_DIAGRAM:
        case LAYOUT_TYPES.TYPE_B_BEFORE_AFTER:
        case LAYOUT_TYPES.TYPE_C_PROCESS:
            return MASTER_LAYOUTS.GOV_O_TITLE_X;
        default:
            return MASTER_LAYOUTS.GOV_O_TITLE_O;
    }
}

// ── 3. 목차 특성별 기본 스캐폴딩 표/데이터 빌더 ─────────────────────
const STARTER_TABLES = {
    budget: {
        tableData: {
            headers: ['비목 구분', '1차년도', '2차년도', '3차년도', '합계(백만원)', '산출 근거'],
            rows: [
                ['SW 개발비', '-', '-', '-', '-', '기능점수(FP) 기준'],
                ['클라우드/인프라', '-', '-', '-', '-', 'CSAP 이용료 기준'],
                ['데이터/AI 구축', '-', '-', '-', '-', '표준화·학습·검증'],
                ['감리 및 PMO', '-', '-', '-', '-', '행안부 감리 대가'],
                ['총 합계', '-', '-', '-', '-', 'VAT 포함']
            ]
        },
        secondaryTableData: {
            headers: ['세부 과제명', '주관 부서', '재원 구분', '예산(백만원)', '비고'],
            rows: [
                ['과제 1', '-', '국비', '-', ''],
                ['과제 2', '-', '국비', '-', '']
            ]
        }
    },
    requirement: {
        kvRows: [
            ['요구사항 고유번호', 'REQ-001'],
            ['요구사항 분류 / 명칭', '기능/비기능 · (요구사항명 입력)'],
            ['요구사항 정의', 'RFP 원문 기반 핵심 요구사항 요약'],
            ['세부 내용', '• 필수 구현 기능 및 성능·보안 기준 명시\n• 연관 시스템/표준 규격 준수 사항'],
            ['수용 방안 / 설계 반영', '목표 아키텍처 및 세부 이행과제 반영 내역'],
            ['관련 산출물 / 담당자', '해당 산출물명 · 담당자명']
        ]
    },
    taskSpec: {
        kvRows: [
            ['이행과제 ID / 명칭', 'T-01 · (이행과제명 입력)'],
            ['추진 배경 및 목적', '현황 이슈 해결 및 목표 모델 달성 목적'],
            ['주요 추진 내용', '• 세부 과업 1 (구축 범위 및 대상)\n• 세부 과업 2 (연계·표준화)\n• 세부 과업 3 (운영·확산)'],
            ['선행 과제 / 연관 요구사항', '선행 과제명 · 관련 REQ ID'],
            ['추진 기간 / 소요 예산', '1~2차년도 (00개월) · 000 백만원'],
            ['기대 효과 / 성과지표(KPI)', '정량 지표 및 목표치 (예: 처리시간 30% 단축)'],
            ['주관 부서 / 리스크 대응', '소관 부서 · 주요 위험요인 및 완화 방안']
        ]
    },
    process: {
        steps: [
            { num: 'Step 1', title: '요청·접수', period: '주체: 현장', desc: '• 입력 자료 확인\n• 기준 검증\n• 시스템 등록' },
            { num: 'Step 2', title: '검토·분석', period: '주체: 담당자', desc: '• 업무 규칙 적용\n• 유관 데이터 연계\n• 예외 처리' },
            { num: 'Step 3', title: '처리·승인', period: '주체: 관리자', desc: '• 처리 결과 확정\n• 결재 및 이력 저장\n• 연계 통보' },
            { num: 'Step 4', title: '환류·모니터링', period: '주체: 운영팀', desc: '• 실적·통계 집계\n• 품질 지표 점검\n• 개선 사항 반영' }
        ],
        tableData: {
            headers: ['단계', '수행 주체', '주요 활동', '입력(Input)', '산출물(Output)', '관련 시스템'],
            rows: [
                ['Step 1', '-', '-', '-', '-', '-'],
                ['Step 2', '-', '-', '-', '-', '-'],
                ['Step 3', '-', '-', '-', '-', '-'],
                ['Step 4', '-', '-', '-', '-', '-']
            ]
        }
    },
    architecture: {
        archLayers: [
            { name: '채널 / 사용자 계층', color: '224F77', nodes: ['의료진 포털', '관리자 콘솔', '대국민/환자 채널', '모바일/현장 단말'] },
            { name: '응용 / AI 서비스 계층', color: '0072BA', nodes: ['핵심 업무 서비스', 'AI 진료지원(CDSS)', '관제·대시보드', '공통·인증 서비스'] },
            { name: '데이터 / 연계 계층', color: '4A66AC', nodes: ['API 게이트웨이(FHIR)', '통합 DB / DW·CDW', 'AI 학습 데이터 레이크', '외부기관 연계(EAI)'] },
            { name: '인프라 / 보안 계층', color: '475569', nodes: ['공공 클라우드(CSAP)', 'GPU/AI 연산 노드', '가명처리·암호화', '통합 보안관제·DR'] }
        ],
        tableData: {
            headers: ['계층', '핵심 구성요소', '주요 역할 및 적용 기술', '연계 대상'],
            rows: [
                ['채널 계층', '-', '-', '-'],
                ['응용/AI 계층', '-', '-', '-'],
                ['데이터/연계 계층', '-', '-', '-'],
                ['인프라/보안 계층', '-', '-', '-']
            ]
        }
    },
    largeList: {
        tableData: {
            headers: ['No.', '분류', '항목명 / 시스템명', '주요 기능 및 사양', '도입/구축연도', '운영 주체', '비고'],
            rows: Array.from({ length: 10 }, (_, i) => [String(i + 1), '-', `항목 ${i + 1}`, '-', '-', '-', ''])
        }
    },
    law: {
        tableData: {
            headers: ['법령 / 지침명', '관련 조항', '주요 규제·의무 내용', '본 사업 시사점 및 대응 방안'],
            rows: [
                ['의료법', '제00조', '-', '-'],
                ['개인정보 보호법', '제28조의2', '-', '-'],
                ['공공보건의료에 관한 법률', '제00조', '-', '-'],
                ['인공지능 발전과 신뢰 기반 조성 등에 관한 기본법', '제00조', '-', '-']
            ]
        }
    },
    benefit: {
        tableData: {
            headers: ['편익 유형', '세부 편익 항목', '산출 산식 / 근거', '연간 편익(백만원)', '비고'],
            rows: [
                ['직접 편익', '업무 처리시간 절감', '-', '-', '정량'],
                ['직접 편익', '중복 검사·비용 절감', '-', '-', '정량'],
                ['간접 편익', '진료 질·안전성 향상', '-', '-', '정량/정성'],
                ['합계', '-', '-', '-', '']
            ]
        }
    },
    multiFunc: {
        tableData: {
            headers: ['구분', '현행(As-Is)', '목표(To-Be)', '변경/고도화 핵심'],
            rows: [
                ['기능 범위', '-', '-', '-'],
                ['연계 방식', '-', '-', '-'],
                ['데이터 구조', '-', '-', '-']
            ]
        },
        secondaryTableData: {
            headers: ['기능 ID', '세부 기능명', '주요 처리 내용', '연관 요구사항'],
            rows: [
                ['FN-001', '-', '-', 'REQ-001'],
                ['FN-002', '-', '-', 'REQ-002'],
                ['FN-003', '-', '-', 'REQ-003']
            ]
        }
    }
};

// ── 4. 목차 특성 기반 자동 추천 엔진 (1,848장 실데이터 규칙) ──────────
export function recommendSlideTemplate(slide = {}) {
    const chapter = String(slide.chapter || '');
    const section = String(slide.section || '');
    const subsection = String(slide.subsection || '');
    const title = String(slide.title || '');
    const keywords = String(slide.keywords || '');
    const combined = `${chapter} ${section} ${subsection} ${title} ${keywords}`.trim();
    const titleFocus = `${title} ${subsection} ${section}`;

    // 1) 표지 / 간지 (목표지표 오탐 방지)
    if (/(표지\s*$|간지|\bcover\b)/i.test(title) || (/표지/.test(title) && !/목표지표/.test(title))) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_F_COVER,
            masterLayout: MASTER_LAYOUTS.COVER,
            reason: '표지/간지 키워드 감지'
        };
    }

    // 2) 목차
    if (/^\s*(목차|contents|toc)\s*$/i.test(title) || (/목차/.test(title) && title.length <= 12)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_G_TOC,
            masterLayout: MASTER_LAYOUTS.TOC,
            reason: '목차 인덱스 슬라이드 감지'
        };
    }

    // 3) 흐름도 / 업무 프로세스 (실데이터 99% FLOW_TABLE)
    if (/흐름도|프로세스|절차도|업무\s*흐름|워크플로우|workflow/i.test(titleFocus)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_C_PROCESS,
            masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_X,
            reason: '흐름도·프로세스 (실데이터 99% 흐름도+표)',
            bannerTitle: '업무 프로세스 흐름 및 단계별 수행 내역',
            ...structuredCloneSafe(STARTER_TABLES.process)
        };
    }

    // 4) 소요예산 / 투자비 (실데이터 Ⅴ.6 다중표 중심)
    if (/소요예산|예산|총구축비|사업비|연차별\s*투자|비용\s*산정|투자\s*계획/.test(titleFocus)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_J_MULTI_TABLE,
            masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_O,
            reason: '소요예산·사업비 (비목별/과제별 다중표)',
            bannerTitle: '비목별·연차별 소요예산 산출 내역',
            ...structuredCloneSafe(STARTER_TABLES.budget)
        };
    }

    // 5) 요구사항 정의서 (실데이터 Ⅲ.6 2열 명세표/다중표)
    if (/요구사항/.test(titleFocus) && !/목록|총괄|현황/.test(titleFocus)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_I_KV_SPEC,
            masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_X,
            reason: '요구사항 정의서 (2열 속성 명세표)',
            bannerTitle: '요구사항 상세 정의서',
            ...structuredCloneSafe(STARTER_TABLES.requirement)
        };
    }

    // 6) 이행과제 정의서 / 과제 정의 (Ⅴ.3)
    if (/(이행과제|세부과제|과제).{0,16}(정의|명세)/.test(titleFocus) || (/Ⅴ\.3/.test(chapter) && !/목록/.test(titleFocus))) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_I_KV_SPEC,
            masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_X,
            reason: '이행과제 정의서 (표준 2열 명세표)',
            bannerTitle: '이행과제 정의서',
            ...structuredCloneSafe(STARTER_TABLES.taskSpec)
        };
    }

    // 7) 아키텍처 / 구성도 / 연계도 / 망구성 (Ⅲ.3, Ⅳ.5~11)
    if (/구성도|아키텍처|연계도|망\s*구성|토폴로지|플랫폼\s*구조|개념도|배치도/.test(titleFocus)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_K_ARCH_DIAGRAM,
            masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_X,
            reason: '아키텍처·구성도 (계층형 도식 + 설명표)',
            bannerTitle: '목표 아키텍처 및 계층별 구성 방안',
            ...structuredCloneSafe(STARTER_TABLES.architecture)
        };
    }

    // 8) 이슈 → 개선과제 / As-Is vs To-Be / 차이 분석 / 이행과제 도출
    if (/이슈|문제점|as-?is|to-?be|개선방향|개선과제\s*도출|이행과제\s*도출|차이\s*분석|gap|시사점|배경\s*및\s*필요성/i.test(titleFocus)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_B_BEFORE_AFTER,
            masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_X,
            reason: '이슈·비교·개선도출 (대칭 비교 + 기대성과)',
            bannerTitle: '현황 이슈 및 목표 개선방향 비교'
        };
    }

    // 9) SWOT / 우선순위 / 매트릭스 / 포트폴리오
    if (/swot|매트릭스|우선순위|포트폴리오|사분면|평가\s*기준/i.test(titleFocus)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_E_MATRIX,
            masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_O,
            reason: 'SWOT·우선순위 (2×2 매트릭스)',
            bannerTitle: '2×2 전략·우선순위 분석 매트릭스'
        };
    }

    // 10) 대형 목록표 (목록, 총괄표, 자산, 장비, HW/SW, WBS, 10행+)
    if (/목록|총괄표|리스트|보유\s*현황|장비\s*현황|하드웨어|hw\/sw|wbs|엔터티|테이블\s*정의/i.test(titleFocus)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_H_LARGE_TABLE,
            masterLayout: MASTER_LAYOUTS.GOV_X_TITLE_X,
            reason: '목록·총괄표 (대형표 10행+, 거버닝 X)',
            bannerTitle: '전체 항목 목록 및 현황',
            ...structuredCloneSafe(STARTER_TABLES.largeList)
        };
    }

    // 11) 로드맵 / 단계별 / 추진일정
    if (/로드맵|단계별|추진\s*일정|이행\s*일정|연차별\s*추진/.test(titleFocus)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_C_PROCESS,
            masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_X,
            reason: '로드맵·단계별 추진 (4단계 로드맵 + 표)',
            bannerTitle: '단계별 추진 로드맵 및 주요 과업'
        };
    }

    // 12) 기능정의서 / 상세 정의서 / 명세서
    if (/정의서|명세서|상세\s*기능/.test(titleFocus)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_J_MULTI_TABLE,
            masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_O,
            reason: '정의서·명세서 (요약표 + 상세표)',
            bannerTitle: '상세 기능 정의 및 사양',
            ...structuredCloneSafe(STARTER_TABLES.multiFunc)
        };
    }

    // 13) 벤치마킹 / 선진사례 / 비전·전략 / 개선과제 상세화 / 2단 비교
    if (/벤치마킹|선진사례|비전|추진\s*전략|거버넌스|조직\s*및\s*역할|개선과제\s*상세/.test(titleFocus)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_D_2COL_CARDS,
            masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_O,
            reason: '전략·사례·거버넌스 (좌우 2단 카드)',
            bannerTitle: '핵심 전략 및 주요 추진 내용'
        };
    }

    // 14) 법제도 분석
    if (/법제도|법령|규제|지침|조항/.test(combined)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_A_TABLE,
            masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_O,
            reason: '법제도 분석 (법령·조항·대응 표준표)',
            bannerTitle: '관련 법령·지침 검토 및 대응 방안',
            ...structuredCloneSafe(STARTER_TABLES.law)
        };
    }

    // 15) 기대효과 / 편익 / 투자효과 (B/C)
    if (/기대효과|편익|투자효과|경제적\s*타당성|b\/c|roi|성과지표/i.test(titleFocus)) {
        return {
            layoutType: LAYOUT_TYPES.TYPE_A_TABLE,
            masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_O,
            reason: '기대효과·편익 (정량 편익 표준표)',
            bannerTitle: '기대효과 및 정량 편익 산출 내역',
            ...structuredCloneSafe(STARTER_TABLES.benefit)
        };
    }

    // 기본값: 실제 산출물 최다 유형 (표준 정형표 32.8%)
    return {
        layoutType: LAYOUT_TYPES.TYPE_A_TABLE,
        masterLayout: MASTER_LAYOUTS.GOV_O_TITLE_O,
        reason: '일반 분석 장표 (최다 표준 정형표)'
    };
}

function structuredCloneSafe(obj) {
    return JSON.parse(JSON.stringify(obj));
}

export function applyTemplateRecommendation(slide, { overwriteContent = false } = {}) {
    const rec = recommendSlideTemplate(slide);
    const next = {
        ...slide,
        layoutType: rec.layoutType,
        masterLayout: rec.masterLayout,
        recommendReason: rec.reason
    };
    if (rec.bannerTitle && (overwriteContent || !slide.bannerTitle)) {
        next.bannerTitle = rec.bannerTitle;
    }
    const optionalFields = ['tableData', 'secondaryTableData', 'kvRows', 'steps', 'archLayers', 'leftCard', 'rightCard', 'matrixData'];
    optionalFields.forEach(field => {
        if (rec[field] && (overwriteContent || !slide[field])) {
            next[field] = rec[field];
        }
    });
    return next;
}

// ── 5. 35종 공공의료 AI ISP 전체 산출물 프리셋 ──────────────────────
function makeSlide(code, idx, chapter, section, subsection, title, reqId = 'CNR-001', owner = '담당자', keywords = '') {
    return applyTemplateRecommendation({
        id: `isp-${code}-${idx}`,
        chapter,
        section,
        subsection,
        title,
        reqId,
        owner,
        keywords,
        headMessage: `${title}의 핵심 현황과 표준 이행방안을 요약 제시합니다.\n(착수 초안 — 실제 조사·분석 결과를 반영해 거버닝 메시지를 확정하세요.)`
    }, { overwriteContent: true });
}

function buildDeliverableDeck(code, chapter, name, bodySpecs) {
    const fullName = `${code} ${name}`;
    const slides = [
        makeSlide(code, 0, chapter, fullName, '', `${fullName} 표지`, '', 'PM', '표지'),
        makeSlide(code, 1, chapter, fullName, '', '목차', '', 'PM', '목차')
    ];
    slides[0].subtitle = `${chapter} 산출물 (v0.1 초안)`;
    slides[0].headMessage = '';
    slides[1].headMessage = '';

    bodySpecs.forEach(([sec, sub, title, reqId, kw], i) => {
        slides.push(makeSlide(code, i + 2, chapter, sec, sub, title, reqId, '담당자', kw || ''));
    });
    return slides;
}

export const ISP_DELIVERABLE_PRESETS = [
    // Ⅰ장
    {
        id: 'ISP_1', code: 'Ⅰ', chapter: 'Ⅰ. 사업 개요', name: '사업 개요', avgPages: 10,
        build: () => buildDeliverableDeck('1', 'Ⅰ. 사업 개요', '사업 개요', [
            ['1. 추진 배경 및 목적', '1.1 추진 배경', '사업 추진 배경 및 필요성', 'PMR-001', '배경, 필요성, 시급성'],
            ['2. 사업 범위', '2.1 과업 범위', '주요 사업 범위 및 대상 시스템 현황', 'PMR-001', '범위, 대상, 현황'],
            ['3. 추진 체계 및 일정', '3.1 추진 일정', '단계별 추진 일정 및 산출물 로드맵', 'PMR-002', '로드맵, 단계별, 일정'],
            ['3. 추진 체계 및 일정', '3.2 추진 체계', '사업 추진 조직 및 역할(R&R) 거버넌스', 'PMR-002', '조직, 거버넌스, 역할']
        ])
    },
    // Ⅱ장
    {
        id: 'ISP_2_1', code: 'Ⅱ.1', chapter: 'Ⅱ. 환경분석', name: '환경분석 개요', avgPages: 6,
        build: () => buildDeliverableDeck('2-1', 'Ⅱ. 환경분석', '환경분석 개요', [
            ['1. 분석 목적 및 범위', '1.1 프레임워크', '환경분석 추진 프레임워크 및 구성도', 'CNR-001', '프레임워크, 구성도'],
            ['2. 분석 절차', '2.1 수행 절차', '환경분석 단계별 수행 프로세스', 'CNR-001', '프로세스, 절차']
        ])
    },
    {
        id: 'ISP_2_2', code: 'Ⅱ.2', chapter: 'Ⅱ. 환경분석', name: '내외부 환경분석', avgPages: 48,
        build: () => buildDeliverableDeck('2-2', 'Ⅱ. 환경분석', '내외부 환경분석', [
            ['1. 외부 환경분석', '1.1 정책·사회 동향', '국내외 보건의료 정책 및 디지털 전환 동향', 'CNR-001', '동향, 정책'],
            ['2. 내부 환경분석', '2.1 조직·역량', '기관 내부 정보화 역량 및 현황 분석', 'CNR-001', '현황, 역량'],
            ['3. 종합 시사점', '3.1 SWOT 분석', '내·외부 환경 SWOT 분석 매트릭스', 'CNR-001', 'SWOT, 매트릭스'],
            ['3. 종합 시사점', '3.2 시사점', '환경분석 기반 핵심 시사점 도출', 'CNR-001', '시사점, 문제점']
        ])
    },
    {
        id: 'ISP_2_3', code: 'Ⅱ.3', chapter: 'Ⅱ. 환경분석', name: '법제도 분석', avgPages: 36,
        build: () => buildDeliverableDeck('2-3', 'Ⅱ. 환경분석', '법제도 분석', [
            ['1. 관련 법령 현황', '1.1 법령 목록', '검토 대상 법령·지침 전체 목록', 'CNR-002', '법제도, 목록'],
            ['2. 주요 법제도 분석', '2.1 의료·개인정보', '의료법 및 개인정보보호법 주요 규제 분석', 'CNR-002', '법제도, 규제, 조항'],
            ['3. 시사점 및 대응', '3.1 개선방향', '법제도 제약사항 이슈 및 대응방향', 'CNR-002', '이슈, 개선방향']
        ])
    },
    {
        id: 'ISP_2_4', code: 'Ⅱ.4', chapter: 'Ⅱ. 환경분석', name: '정보기술 환경분석', avgPages: 70,
        build: () => buildDeliverableDeck('2-4', 'Ⅱ. 환경분석', '정보기술 환경분석', [
            ['1. 핵심 기술 동향', '1.1 클라우드·표준', '공공 클라우드 및 FHIR 표준 기술 동향', 'TER-001', '동향, 클라우드, 표준'],
            ['2. 적용성 검토', '2.1 기술 비교', '후보 정보기술 비교 및 도입 전략', 'TER-001', '비교, 전략'],
            ['3. 시사점', '3.1 적용 시사점', '정보기술 환경분석 종합 시사점', 'TER-001', '시사점']
        ])
    },
    {
        id: 'ISP_2_5', code: 'Ⅱ.5', chapter: 'Ⅱ. 환경분석', name: '보건의료 AI 활용 동향 및 적용 가능성 분석', avgPages: 33,
        build: () => buildDeliverableDeck('2-5', 'Ⅱ. 환경분석', '보건의료 AI 활용 동향', [
            ['1. AI 활용 동향', '1.1 국내외 사례', '국내외 보건의료 AI 서비스 도입 선진사례', 'SFR-001', '선진사례, 동향'],
            ['2. 적용 가능성', '2.1 우선순위', 'AI 서비스 적용 가능성 2×2 매트릭스 평가', 'SFR-001', '우선순위, 매트릭스'],
            ['2. 적용 가능성', '2.2 종합표', '분야별 AI 활용 모델 및 도입 효과 요약', 'SFR-001', '표준표, 요약']
        ])
    },
    {
        id: 'ISP_2_6', code: 'Ⅱ.6', chapter: 'Ⅱ. 환경분석', name: '정보화방향성 수립', avgPages: 15,
        build: () => buildDeliverableDeck('2-6', 'Ⅱ. 환경분석', '정보화방향성 수립', [
            ['1. 시사점 종합', '1.1 종합 시사점', '환경분석 4대 영역 이슈 및 시사점 종합', 'CNR-001', '이슈, 시사점'],
            ['2. 방향성 도출', '2.1 수립 프로세스', '정보화 방향성 도출 프로세스 및 근거', 'CNR-001', '프로세스, 절차'],
            ['2. 방향성 도출', '2.2 핵심 전략', '차세대 정보화 추진 방향 및 핵심 전략', 'CNR-001', '비전, 추진 전략']
        ])
    },
    // Ⅲ장
    {
        id: 'ISP_3_1', code: 'Ⅲ.1', chapter: 'Ⅲ. 현황분석', name: '현황분석 개요', avgPages: 5,
        build: () => buildDeliverableDeck('3-1', 'Ⅲ. 현황분석', '현황분석 개요', [
            ['1. 분석 범위', '1.1 프레임워크', '현황분석(EA 4대 영역) 추진 프레임워크 구성도', 'CNR-001', '구성도, 프레임워크'],
            ['2. 조사 방법', '2.1 수행 절차', '현황 조사·인터뷰 단계별 수행 절차', 'CNR-001', '프로세스, 절차']
        ])
    },
    {
        id: 'ISP_3_2', code: 'Ⅲ.2', chapter: 'Ⅲ. 현황분석', name: '업무 현황분석', avgPages: 181,
        build: () => buildDeliverableDeck('3-2', 'Ⅲ. 현황분석', '업무 현황분석', [
            ['1. 업무 기능 분류', '1.1 기능 목록', '현행(As-Is) 업무 기능 분류 전체 목록', 'CNR-001', '목록, 현황'],
            ['2. 업무 프로세스', '2.1 핵심 흐름도', '핵심 진료·행정 업무 프로세스 흐름도 (As-Is)', 'CNR-001', '흐름도, 프로세스'],
            ['2. 업무 프로세스', '2.2 기능 정의서', '단위 업무 프로세스 상세 정의서', 'CNR-001', '정의서, 상세 기능'],
            ['3. 업무 문제점', '3.1 이슈 도출', '현행 업무 수행 상의 문제점 및 개선방향', 'CNR-001', '문제점, 이슈']
        ])
    },
    {
        id: 'ISP_3_3', code: 'Ⅲ.3', chapter: 'Ⅲ. 현황분석', name: '응용시스템 현황분석', avgPages: 71,
        build: () => buildDeliverableDeck('3-3', 'Ⅲ. 현황분석', '응용시스템 현황분석', [
            ['1. 시스템 현황', '1.1 전체 목록', '현행 응용시스템 보유 현황 전체 목록', 'CNR-001', '목록, 보유 현황'],
            ['1. 시스템 현황', '1.2 구성도', '현행(As-Is) 응용시스템 및 연계 구성도', 'CNR-001', '구성도, 연계도'],
            ['2. 시스템 명세', '2.1 기능 정의서', '단위 시스템별 기능 현황 및 상세 정의서', 'CNR-001', '정의서, 기능'],
            ['3. 문제점 분석', '3.1 이슈 도출', '응용시스템 노후화·연계 이슈 및 개선방향', 'CNR-001', '이슈, 개선방향']
        ])
    },
    {
        id: 'ISP_3_4', code: 'Ⅲ.4', chapter: 'Ⅲ. 현황분석', name: '인프라 및 정보보호 현황분석', avgPages: 79,
        build: () => buildDeliverableDeck('3-4', 'Ⅲ. 현황분석', '인프라·정보보호 현황분석', [
            ['1. 인프라 구성', '1.1 망 구성도', '현행(As-Is) 서버·네트워크·보안 망 구성도', 'TER-001', '망 구성, 구성도'],
            ['2. 자원 목록', '2.1 HW/SW 목록', '현행 HW/SW 및 보안 장비 보유 현황 목록', 'TER-001', '목록, HW/SW'],
            ['3. 문제점 분석', '3.1 취약점', '인프라·정보보호 현황 문제점 및 개선방향', 'SER-001', '문제점, 이슈']
        ])
    },
    {
        id: 'ISP_3_5', code: 'Ⅲ.5', chapter: 'Ⅲ. 현황분석', name: '데이터 현황분석', avgPages: 66,
        build: () => buildDeliverableDeck('3-5', 'Ⅲ. 현황분석', '데이터 현황분석', [
            ['1. DB 현황', '1.1 데이터 목록', '현행 주요 DB 및 테이블 보유 현황 목록', 'DAR-001', '목록, 데이터'],
            ['2. 표준화·품질', '2.1 품질 진단', '데이터 표준화 및 품질 진단 결과 요약', 'DAR-001', '현황, 진단'],
            ['3. 연계 현황', '3.1 연계 구성도', '현행 내·외부 데이터 연계 구조 및 흐름', 'DAR-001', '연계도, 구성도']
        ])
    },
    {
        id: 'ISP_3_6', code: 'Ⅲ.6', chapter: 'Ⅲ. 현황분석', name: '요구사항 분석', avgPages: 57,
        build: () => buildDeliverableDeck('3-6', 'Ⅲ. 현황분석', '요구사항 분석', [
            ['1. 요구사항 총괄', '1.1 전체 목록', 'RFP 및 이해관계자 요구사항 전체 목록', 'CNR-001', '요구사항, 목록'],
            ['2. 요구사항 정의서', '2.1 기능 요구사항', '기능 요구사항(SFR-001) 상세 정의', 'SFR-001', '요구사항, 정의서'],
            ['2. 요구사항 정의서', '2.2 데이터 요구사항', '데이터 요구사항(DAR-001) 상세 정의', 'DAR-001', '요구사항, 정의서'],
            ['2. 요구사항 정의서', '2.3 보안 요구사항', '보안 요구사항(SER-001) 상세 정의', 'SER-001', '요구사항, 정의서']
        ])
    },
    {
        id: 'ISP_3_7', code: 'Ⅲ.7', chapter: 'Ⅲ. 현황분석', name: '선진사례 벤치마킹 및 차이 분석', avgPages: 89,
        build: () => buildDeliverableDeck('3-7', 'Ⅲ. 현황분석', '선진사례 벤치마킹', [
            ['1. 국내 선진사례', '1.1 사례 분석', '국내 상급종합병원 스마트병원 선진사례 벤치마킹', 'CNR-001', '벤치마킹, 선진사례'],
            ['2. 해외 선진사례', '2.1 사례 분석', '해외 공공의료 AI·데이터 플랫폼 선진사례', 'CNR-001', '벤치마킹, 선진사례'],
            ['3. 차이(GAP) 분석', '3.1 GAP 분석', '선진사례 대비 현행 수준 차이 분석 및 시사점', 'CNR-001', '차이 분석, GAP']
        ])
    },
    {
        id: 'ISP_3_8', code: 'Ⅲ.8', chapter: 'Ⅲ. 현황분석', name: '분야별 이슈 및 개선과제 도출', avgPages: 28,
        build: () => buildDeliverableDeck('3-8', 'Ⅲ. 현황분석', '이슈 및 개선과제 도출', [
            ['1. 이슈 종합', '1.1 이슈 목록', '전 영역(업무/응용/데이터/인프라) 도출 이슈 목록', 'CNR-001', '이슈, 목록'],
            ['2. 개선과제 매핑', '2.1 업무·응용', '업무·응용 분야 이슈 및 개선과제 도출', 'CNR-001', '이슈, 개선과제 도출'],
            ['2. 개선과제 매핑', '2.2 데이터·AI·인프라', '데이터·AI·인프라 분야 이슈 및 개선과제 도출', 'CNR-001', '이슈, 개선과제 도출']
        ])
    },
    // Ⅳ장
    {
        id: 'ISP_4_1', code: 'Ⅳ.1', chapter: 'Ⅳ. 목표모델 수립', name: '목표모델 개요', avgPages: 6,
        build: () => buildDeliverableDeck('4-1', 'Ⅳ. 목표모델 수립', '목표모델 개요', [
            ['1. 설계 원칙', '1.1 구성도', '목표모델(To-Be EA) 전체 프레임워크 구성도', 'CNR-001', '구성도, 프레임워크'],
            ['2. 설계 절차', '2.1 방향성', '영역별 목표 아키텍처 설계 원칙 및 기준', 'CNR-001', '원칙, 기준']
        ])
    },
    {
        id: 'ISP_4_2', code: 'Ⅳ.2', chapter: 'Ⅳ. 목표모델 수립', name: '정보화 비전 및 전략수립', avgPages: 15,
        build: () => buildDeliverableDeck('4-2', 'Ⅳ. 목표모델 수립', '비전 및 전략수립', [
            ['1. 비전 체계', '1.1 비전·전략', '목표 정보화 비전 및 핵심 추진 전략 체계', 'CNR-001', '비전, 추진 전략'],
            ['2. 전략과제', '2.1 전략 매트릭스', '4대 전략방향별 핵심 과제 포트폴리오', 'CNR-001', '매트릭스, 포트폴리오']
        ])
    },
    {
        id: 'ISP_4_3', code: 'Ⅳ.3', chapter: 'Ⅳ. 목표모델 수립', name: '개선과제 상세화', avgPages: 103,
        build: () => buildDeliverableDeck('4-3', 'Ⅳ. 목표모델 수립', '개선과제 상세화', [
            ['1. 과제 목록', '1.1 전체 목록', '도출 개선과제 전체 목록 (영역별)', 'CNR-001', '목록, 개선과제'],
            ['2. 과제 상세', '2.1 As-Is/To-Be', '개선과제 01 — 현황 대비 목표 개선방향', 'SFR-001', 'As-Is, To-Be, 개선방향'],
            ['2. 과제 상세', '2.2 상세 설계', '개선과제 01 — 핵심 기능 및 개선과제 상세', 'SFR-001', '개선과제 상세, 카드']
        ])
    },
    {
        id: 'ISP_4_4', code: 'Ⅳ.4', chapter: 'Ⅳ. 목표모델 수립', name: '목표 업무 아키텍처', avgPages: 145,
        build: () => buildDeliverableDeck('4-4', 'Ⅳ. 목표모델 수립', '목표 업무 아키텍처', [
            ['1. 목표 업무 체계', '1.1 기능 목록', '목표(To-Be) 업무 기능 분류 전체 목록', 'CNR-001', '목록, 업무'],
            ['2. 목표 프로세스', '2.1 핵심 흐름도', '목표(To-Be) 핵심 업무 프로세스 흐름도', 'CNR-001', '흐름도, 프로세스'],
            ['3. 변화 분석', '3.1 As-Is vs To-Be', '업무 프로세스 As-Is 대비 To-Be 변화 비교', 'CNR-001', 'As-Is, To-Be']
        ])
    },
    {
        id: 'ISP_4_5', code: 'Ⅳ.5', chapter: 'Ⅳ. 목표모델 수립', name: '목표 응용시스템 아키텍처', avgPages: 304,
        build: () => buildDeliverableDeck('4-5', 'Ⅳ. 목표모델 수립', '목표 응용시스템 아키텍처', [
            ['1. 목표 구성도', '1.1 전체 AA', '목표(To-Be) 응용시스템 아키텍처 구성도', 'SFR-001', '아키텍처, 구성도'],
            ['2. 기능 목록', '2.1 전체 목록', '목표 응용시스템 단위 기능 전체 목록', 'SFR-001', '목록, 기능'],
            ['3. 기능 정의서', '3.1 상세 기능', '단위 시스템 상세 기능 정의서', 'SFR-001', '정의서, 상세 기능'],
            ['4. 연계 설계', '4.1 인터페이스', '내·외부 시스템 인터페이스 연계 정의', 'SFR-002', '연계, 표준표']
        ])
    },
    {
        id: 'ISP_4_6', code: 'Ⅳ.6', chapter: 'Ⅳ. 목표모델 수립', name: '목표 데이터 아키텍처 설계', avgPages: 77,
        build: () => buildDeliverableDeck('4-6', 'Ⅳ. 목표모델 수립', '목표 데이터 아키텍처', [
            ['1. 목표 DA 구성', '1.1 DA 구성도', '목표(To-Be) 데이터 아키텍처 구성도', 'DAR-001', '아키텍처, 구성도'],
            ['2. 데이터 표준화', '2.1 표준 체계', '보건의료 표준용어 및 FHIR 매핑 기준', 'DAR-001', '표준, 매핑'],
            ['3. 주제영역/엔터티', '3.1 엔터티 목록', '핵심 주제영역 및 엔터티 정의 목록', 'DAR-001', '엔터티, 목록']
        ])
    },
    {
        id: 'ISP_4_7', code: 'Ⅳ.7', chapter: 'Ⅳ. 목표모델 수립', name: '목표 인프라 및 정보보호 아키텍처 설계', avgPages: 139,
        build: () => buildDeliverableDeck('4-7', 'Ⅳ. 목표모델 수립', '목표 인프라·정보보호 아키텍처', [
            ['1. 목표 TA 구성', '1.1 망 구성도', '목표(To-Be) 클라우드 인프라 및 망 구성도', 'TER-001', '아키텍처, 망 구성'],
            ['2. 용량 산정', '2.1 HW/SW 목록', '목표 인프라 자원 용량 산정 및 HW/SW 목록', 'TER-001', 'HW/SW, 목록'],
            ['3. 정보보호 체계', '3.1 보안 설계', '가명처리·암호화·관제 정보보호 적용 방안', 'SER-001', '보안, 표준표']
        ])
    },
    {
        id: 'ISP_4_8', code: 'Ⅳ.8', chapter: 'Ⅳ. 목표모델 수립', name: 'AI 아키텍처 설계', avgPages: 81,
        build: () => buildDeliverableDeck('4-8', 'Ⅳ. 목표모델 수립', 'AI 아키텍처 설계', [
            ['1. AI 플랫폼 구성', '1.1 AI 구성도', '목표 AI/MLOps 플랫폼 아키텍처 구성도', 'SFR-001', '아키텍처, 구성도'],
            ['2. AI 모델 사양', '2.1 모델 정의서', '핵심 AI 알고리즘 사양 및 성능 지표 정의', 'SFR-001', '정의서, 사양'],
            ['3. MLOps 절차', '3.1 운영 흐름도', 'AI 모델 학습·배포·모니터링 흐름도', 'SFR-001', '흐름도, 프로세스']
        ])
    },
    {
        id: 'ISP_4_9', code: 'Ⅳ.9', chapter: 'Ⅳ. 목표모델 수립', name: 'AI 서비스 확산 및 스마트병원 활성화 전략', avgPages: 23,
        build: () => buildDeliverableDeck('4-9', 'Ⅳ. 목표모델 수립', 'AI 확산·스마트병원 전략', [
            ['1. 확산 전략', '1.1 2대 전략', 'AI 서비스 현장 확산 및 활성화 핵심 전략', 'SFR-001', '추진 전략, 비전'],
            ['2. 단계별 확산', '2.1 로드맵', '선도병원 실증 → 전국 확산 단계별 로드맵', 'SFR-001', '로드맵, 단계별']
        ])
    },
    {
        id: 'ISP_4_10', code: 'Ⅳ.10', chapter: 'Ⅳ. 목표모델 수립', name: 'SaaS형 EMR 기반 DW·CDW 구축 설계', avgPages: 24,
        build: () => buildDeliverableDeck('4-10', 'Ⅳ. 목표모델 수립', 'DW·CDW 구축 설계', [
            ['1. 아키텍처', '1.1 구성도', 'SaaS EMR 기반 통합 DW·CDW 아키텍처 구성도', 'DAR-001', '아키텍처, 구성도'],
            ['2. ETL·연계', '2.1 흐름도', 'EMR → DW/CDW 데이터 수집·정제·가명화 흐름도', 'DAR-001', '흐름도, 프로세스'],
            ['3. 활용 방안', '3.1 마트 설계', '임상연구·경영지표 데이터 마트 정의', 'DAR-001', '정의서, 마트']
        ])
    },
    {
        id: 'ISP_4_11', code: 'Ⅳ.11', chapter: 'Ⅳ. 목표모델 수립', name: '공통기반 시스템 연계·활용 방안', avgPages: 11,
        build: () => buildDeliverableDeck('4-11', 'Ⅳ. 목표모델 수립', '공통기반 시스템 연계', [
            ['1. 연계 대상', '1.1 전체 목록', '연계 대상 공통기반·외부 시스템 목록', 'CNR-001', '목록, 연계'],
            ['2. 연계 구조', '2.1 연계 구성도', '공통기반 시스템 API/FHIR 연계 구성도', 'CNR-001', '연계도, 구성도']
        ])
    },
    {
        id: 'ISP_4_12', code: 'Ⅳ.12', chapter: 'Ⅳ. 목표모델 수립', name: '공공의료 정보화 통합 거버넌스', avgPages: 14,
        build: () => buildDeliverableDeck('4-12', 'Ⅳ. 목표모델 수립', '통합 거버넌스', [
            ['1. 조직 체계', '1.1 추진 조직', '공공의료 정보화 통합 거버넌스 조직 및 역할', 'PMR-001', '거버넌스, 조직 및 역할'],
            ['2. 운영 규정', '2.1 관리 기준', '데이터·AI·보안 거버넌스 운영 프로세스', 'PMR-001', '프로세스, 운영']
        ])
    },
    // Ⅴ장
    {
        id: 'ISP_5_1', code: 'Ⅴ.1', chapter: 'Ⅴ. 이행계획 수립', name: '이행계획 수립 개요', avgPages: 5,
        build: () => buildDeliverableDeck('5-1', 'Ⅴ. 이행계획 수립', '이행계획 수립 개요', [
            ['1. 수립 절차', '1.1 프로세스', '이행계획 수립 단계별 수행 프로세스 흐름도', 'PMR-001', '흐름도, 프로세스']
        ])
    },
    {
        id: 'ISP_5_2', code: 'Ⅴ.2', chapter: 'Ⅴ. 이행계획 수립', name: '이행과제 도출', avgPages: 5,
        build: () => buildDeliverableDeck('5-2', 'Ⅴ. 이행계획 수립', '이행과제 도출', [
            ['1. 과제 매핑', '1.1 도출 결과', '개선과제 기반 이행과제 도출 및 매핑', 'PMR-001', '이행과제 도출, 매핑'],
            ['2. 과제 목록', '2.1 전체 목록', '최종 도출 이행과제 전체 목록', 'PMR-001', '목록']
        ])
    },
    {
        id: 'ISP_5_3', code: 'Ⅴ.3', chapter: 'Ⅴ. 이행계획 수립', name: '이행과제 정의', avgPages: 14,
        build: () => buildDeliverableDeck('5-3', 'Ⅴ. 이행계획 수립', '이행과제 정의', [
            ['1. 이행과제 정의서', '1.1 과제 T-01', '이행과제 T-01 정의서', 'PMR-001', '이행과제 정의'],
            ['1. 이행과제 정의서', '1.2 과제 T-02', '이행과제 T-02 정의서', 'PMR-001', '이행과제 정의'],
            ['1. 이행과제 정의서', '1.3 과제 T-03', '이행과제 T-03 정의서', 'PMR-001', '이행과제 정의']
        ])
    },
    {
        id: 'ISP_5_4', code: 'Ⅴ.4', chapter: 'Ⅴ. 이행계획 수립', name: '우선순위 선정', avgPages: 8,
        build: () => buildDeliverableDeck('5-4', 'Ⅴ. 이행계획 수립', '우선순위 선정', [
            ['1. 평가 기준', '1.1 매트릭스', '시급성·효과성 기반 우선순위 2×2 매트릭스', 'PMR-001', '우선순위, 매트릭스'],
            ['2. 선정 결과', '2.1 전체 목록', '이행과제별 평가 점수 및 우선순위 목록', 'PMR-001', '우선순위, 목록']
        ])
    },
    {
        id: 'ISP_5_5', code: 'Ⅴ.5', chapter: 'Ⅴ. 이행계획 수립', name: '이행과제 로드맵', avgPages: 21,
        build: () => buildDeliverableDeck('5-5', 'Ⅴ. 이행계획 수립', '이행과제 로드맵', [
            ['1. 전체 로드맵', '1.1 연차별 로드맵', '3개년 단계별 이행과제 추진 로드맵', 'PMR-001', '로드맵, 단계별'],
            ['2. 세부 일정', '2.1 WBS 목록', '과제별 세부 추진 일정(WBS) 목록', 'PMR-001', 'WBS, 목록']
        ])
    },
    {
        id: 'ISP_5_6', code: 'Ⅴ.6', chapter: 'Ⅴ. 이행계획 수립', name: '소요예산 정의', avgPages: 17,
        build: () => buildDeliverableDeck('5-6', 'Ⅴ. 이행계획 수립', '소요예산 정의', [
            ['1. 총괄 예산', '1.1 비목별·연차별', '총구축비 비목별 및 연차별 소요예산 총괄', 'CNR-001', '소요예산, 총구축비'],
            ['2. 세부 산출', '2.1 과제별 예산', '이행과제별 세부 소요예산 산출 내역', 'CNR-001', '소요예산, 산출']
        ])
    },
    {
        id: 'ISP_5_7', code: 'Ⅴ.7', chapter: 'Ⅴ. 이행계획 수립', name: '기대효과분석', avgPages: 32,
        build: () => buildDeliverableDeck('5-7', 'Ⅴ. 이행계획 수립', '기대효과분석', [
            ['1. 정량적 편익', '1.1 편익 산출', '항목별 정량적 기대효과 및 편익 산출', 'SFR-002', '기대효과, 편익'],
            ['2. 정성적 효과', '2.1 As-Is/To-Be', '도입 전후 정성적 기대효과 비교', 'SFR-002', 'As-Is, To-Be, 기대효과']
        ])
    },
    {
        id: 'ISP_5_8', code: 'Ⅴ.8', chapter: 'Ⅴ. 이행계획 수립', name: '투자효과분석', avgPages: 10,
        build: () => buildDeliverableDeck('5-8', 'Ⅴ. 이행계획 수립', '투자효과분석', [
            ['1. 경제성 분석', '1.1 B/C·NPV', '비용-편익(B/C) 및 투자효과(ROI) 분석 결과', 'SFR-002', '투자효과, B/C, ROI'],
            ['2. 민감도 분석', '2.1 시나리오', '할인율·편익 변동별 민감도 분석 결과', 'SFR-002', '투자효과, 표준표']
        ])
    }
];

export function getDeliverablePresetById(presetId) {
    return ISP_DELIVERABLE_PRESETS.find(p => p.id === presetId) || null;
}
