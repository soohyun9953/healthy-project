// LocalStorage 영속화 키
export const DESIGN_TOKENS_STORAGE_KEY = 'healthy_project_design_tokens';

// ── 슬라이드 규격 상수 (인치) ─────────────────────────────────────
export const SLIDE_DIMENSIONS = {
    'A4': {
        id: 'A4',
        name: 'LAYOUT_ISP_A4',
        label: 'A4 가로 (공공 ISP 표준 · 27.5×19.1cm)',
        width: 10.833,
        height: 7.5,
        cssRatio: '10.833 / 7.5',
        pptxType: 'A4'
    },
    '16:9': {
        id: '16:9',
        name: 'LAYOUT_WIDE',
        label: '16:9 와이드 (발표용 · 33.9×19.1cm)',
        width: 13.333,
        height: 7.5,
        cssRatio: '16 / 9',
        pptxType: 'screen16x9'
    },
    '4:3': {
        id: '4:3',
        name: 'LAYOUT_4x3',
        label: '4:3 (표준 인쇄·보고서형 · 25.4×19.1cm)',
        width: 10.0,
        height: 7.5,
        cssRatio: '4 / 3',
        pptxType: 'screen4x3'
    }
};

// ── 테마 프리셋 4종 정의 ───────────────────────────────────────────
export const THEME_PRESETS = {
    ISP_OFFICIAL_BLUE: {
        id: 'ISP_OFFICIAL_BLUE',
        name: '① 공공의료 AI ISP 공식 블루 (A4 표준)',
        description: '실제 35종 산출물 기준 · #0072BA 헤더 / #224F77 배너 / KoPub돋움체',
        colors: {
            primary: '0072BA',        // 공식 표 헤더·카드 타이틀 블루
            secondary: '224F77',      // 공식 섹션 배너·구분선 네이비
            accent: '4A66AC',         // 다이어그램 연결선 블루
            tableHeaderBg: '0072BA',  // 표 1행 헤더 배경
            tableHeaderText: 'FFFFFF',// 표 1행 헤더 흰색 텍스트
            tableFirstColBg: 'F2F2F2',// 표 1열 행머리글 연회색
            borderColor: '7F7F7F',    // 표 외곽선/셀 테두리 (0.5pt)
            borderLight: 'D9D9D9',    // 표 내부 연한 테두리
            cardBorder: '7F8FA9',     // 카드 외곽선
            keyPointBg: 'F2F6FA',     // 거버닝/강조 연한 블루 배경
            bgLight: 'F8FAFC',        // 카드/서브 블록 연한 배경
            textPrimary: '000000',    // 본문 검정 (공식)
            textSecondary: '334155',  // 보조 텍스트
            white: 'FFFFFF',
            danger: 'DC2626',
            success: '16A34A',
            warning: 'D97706'
        },
        typography: {
            fontFamily: 'KoPub돋움체 Medium',
            boldFontFamily: 'KoPub돋움체 Bold'
        }
    },
    PUBLIC_NAVY: {
        id: 'PUBLIC_NAVY',
        name: '② 공공기관 표준 네이비 (Standard Navy)',
        description: '공공기관 ISP, 정부 감리 및 공공 보고서 범용 표준',
        colors: {
            primary: '1E3A8A',        // 딥 네이비 (Blue 900)
            secondary: '2563EB',      // 로얄 블루 (Blue 600)
            accent: '7C3AED',         // 퍼플 포인트
            tableHeaderBg: '1E3A8A',  // 헤더 배경
            tableHeaderText: 'FFFFFF',// 헤더 텍스트
            tableFirstColBg: 'F1F5F9',// 행머리글 연회색
            borderColor: '94A3B8',    // 테두리 회색
            borderLight: 'CBD5E1',
            cardBorder: 'CBD5E1',
            keyPointBg: 'EFF6FF',     // 강조 배경 (Blue 50)
            bgLight: 'F8FAFC',        // 카드 연한 배경
            textPrimary: '0F172A',    // 본문 검정
            textSecondary: '475569',  // 보조 텍스트
            white: 'FFFFFF',
            danger: 'DC2626',
            success: '16A34A',
            warning: 'D97706'
        },
        typography: {
            fontFamily: '맑은 고딕',
            boldFontFamily: '맑은 고딕'
        }
    },
    KITC_BLUE_PURPLE: {
        id: 'KITC_BLUE_PURPLE',
        name: '③ KITC 컨설팅 블루/퍼플 (Consulting Brand)',
        description: 'IT 컨설팅 제안서, 전략 보고서 및 브리핑용',
        colors: {
            primary: '1D4ED8',        // 인텐스 블루 (Blue 700)
            secondary: '6366F1',      // 인디고 (Indigo 500)
            accent: '8B5CF6',         // 바이올렛 (Violet 500)
            tableHeaderBg: '1D4ED8',
            tableHeaderText: 'FFFFFF',
            tableFirstColBg: 'EEF2FF',
            borderColor: 'A5B4FC',
            borderLight: 'C7D2FE',
            cardBorder: 'C7D2FE',
            keyPointBg: 'F5F3FF',
            bgLight: 'FAFAFA',
            textPrimary: '111827',
            textSecondary: '4B5563',
            white: 'FFFFFF',
            danger: 'E11D48',
            success: '059669',
            warning: 'D97706'
        },
        typography: {
            fontFamily: 'Pretendard',
            boldFontFamily: 'Pretendard'
        }
    },
    MODERN_DARK_GRAY: {
        id: 'MODERN_DARK_GRAY',
        name: '④ 모던 슬레이트/그레이 (Modern Slate)',
        description: '차분하고 정돈된 테크니컬 아키텍처 및 데이터 명세용',
        colors: {
            primary: '334155',        // 슬레이트 700
            secondary: '475569',      // 슬레이트 600
            accent: '0EA5E9',         // 스카이블루 (Sky 500)
            tableHeaderBg: '334155',
            tableHeaderText: 'FFFFFF',
            tableFirstColBg: 'F1F5F9',
            borderColor: 'CBD5E1',
            borderLight: 'E2E8F0',
            cardBorder: 'CBD5E1',
            keyPointBg: 'F0FDF4',
            bgLight: 'F8FAFC',
            textPrimary: '0F172A',
            textSecondary: '64748B',
            white: 'FFFFFF',
            danger: 'EF4444',
            success: '10B981',
            warning: 'F59E0B'
        },
        typography: {
            fontFamily: '맑은 고딕',
            boldFontFamily: '맑은 고딕'
        }
    }
};

// ── 기본 통합 디자인 토큰 사양 (공공의료 AI ISP 공식 기준) ──────────
export const DEFAULT_DESIGN_TOKENS = {
    selectedPresetId: 'ISP_OFFICIAL_BLUE',
    colors: { ...THEME_PRESETS.ISP_OFFICIAL_BLUE.colors },
    typography: {
        fontFamily: 'KoPub돋움체 Medium', // 본문 서체
        boldFontFamily: 'KoPub돋움체 Bold', // 제목·헤더 서체
        titleSize: 16,                    // pt (좌상단 슬라이드 대제목)
        subTitleSize: 12,                 // pt (중앙 섹션 배너 / 소제목)
        headMessageSize: 11.5,            // pt (거버닝 헤드메시지, 11~12pt)
        breadcrumbSize: 10.5,             // pt (상단 경로, 10.5pt 이상)
        bodySize: 10.5,                   // pt (일반 본문, 10pt 이하 금지)
        tableHeaderSize: 11,              // pt (표 1행 헤더·1열 행머리글)
        tableTextSize: 10.5,              // pt (표 데이터 셀, 10pt 이하 금지)
        badgeSize: 10.5                   // pt (우상단 장 구분)
    },
    pageLayout: {
        projectName: '공공보건의료 AI 지능형 플랫폼 구축 ISP',
        aspectRatio: 'A4',                // 'A4' | '16:9' | '4:3'
        pageNumberFormat: '{page}',       // '{page}' | 'Ⅰ - {page}' | 'Page {page}'
        showBreadcrumb: true,
        showHeadMessage: true,
        showReqBadge: true,
        showFooterLogo: true,
        applyDikPostProcess: true         // PPTX 저장 시 옵션 D·I·K 자동 적용
    }
};

export function resolveBoldFont(fontFamily, explicitBold) {
    if (explicitBold && fontFamily === 'KoPub돋움체 Medium') return explicitBold;
    if (fontFamily === 'KoPub돋움체 Medium') return 'KoPub돋움체 Bold';
    return fontFamily || '맑은 고딕';
}

// ── LocalStorage 로드 / 저장 (구버전 토큰 하위 호환) ────────────────
export function loadDesignTokens() {
    try {
        const raw = localStorage.getItem(DESIGN_TOKENS_STORAGE_KEY);
        if (raw) {
            const parsed = JSON.parse(raw);
            const presetId = THEME_PRESETS[parsed.selectedPresetId]
                ? parsed.selectedPresetId
                : 'ISP_OFFICIAL_BLUE';
            const baseColors = THEME_PRESETS[presetId].colors;
            const mergedTypo = { ...DEFAULT_DESIGN_TOKENS.typography, ...(parsed.typography || {}) };
            // 구버전 9~10pt 저장값은 공식 최소 규격(10.5pt) 이상으로 보정하지 않고 명시적 로드하되 누락값만 채움
            if (!mergedTypo.boldFontFamily) {
                mergedTypo.boldFontFamily = resolveBoldFont(mergedTypo.fontFamily);
            }
            const mergedLayout = { ...DEFAULT_DESIGN_TOKENS.pageLayout, ...(parsed.pageLayout || {}) };
            if (!SLIDE_DIMENSIONS[mergedLayout.aspectRatio]) {
                mergedLayout.aspectRatio = 'A4';
            }
            return {
                selectedPresetId: presetId,
                colors: { ...baseColors, ...(parsed.colors || {}) },
                typography: mergedTypo,
                pageLayout: mergedLayout
            };
        }
    } catch (e) {
        console.warn('DesignTokens 로드 실패, 기본값 사용:', e);
    }
    return JSON.parse(JSON.stringify(DEFAULT_DESIGN_TOKENS));
}

export function saveDesignTokens(tokens) {
    try {
        localStorage.setItem(DESIGN_TOKENS_STORAGE_KEY, JSON.stringify(tokens));
        return true;
    } catch (e) {
        console.error('DesignTokens 저장 실패:', e);
        return false;
    }
}
