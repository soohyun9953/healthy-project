import React, { useState, useEffect } from 'react';
import { Presentation, Upload, X, Settings, CheckCircle2, Loader2, Sparkles, Info, FilePlus2, ArrowUpDown, ChevronLeft, ChevronRight, Trash2, ToggleLeft, ToggleRight, AlertTriangle, Download } from 'lucide-react';
import { processPptBatch, mergeMultiplePptx, buildNextVersionFileName } from '../utils/pptExporter';
import { COMPRESS_PRESETS, compressPptxImages, formatBytes } from '../utils/pptImageCompressor';
import JSZip from 'jszip';

// 자연어(숫자 포함) 파일명 정렬 헬퍼 함수 (예: IV.4.1 -> IV.4.2 -> IV.4.10)
const sortFilesNaturally = (files, ascending = true) => {
    return [...files].sort((a, b) => {
        const res = a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' });
        return ascending ? res : -res;
    });
};

// PPT 일괄 편집(단어 수정 + 디자인 변경) 탭. PptGenerator.jsx의 batch_edit 서브탭에서 분리됨.
export default function PptBatchEditTab({ setErrorMsg, setSuccessMsg }) {
    const [batchPptFiles, setBatchPptFiles] = useState([]);
    const [replaceRules, setReplaceRules] = useState(() => {
        try {
            return localStorage.getItem('ppt_replace_rules') || '';
        } catch {
            return '';
        }
    });
    const [fontRules, setFontRules] = useState('');
    const [fontSize, setFontSize] = useState('');
    const [roundFontSizes, setRoundFontSizes] = useState(false); // 옵션 C 추가 옵션: 소수점 폰트 크기 반올림/올림
    const [roundFontSizeMode, setRoundFontSizeMode] = useState('ceil'); // 'ceil' (7.2 -> 8) or 'round' (7.2 -> 7, 7.5 -> 8)
    const [optimizeTableFont, setOptimizeTableFont] = useState(false); // 옵션 C 추가: 표 내부 작은 폰트 가독성 자동 보정
    const [optimizeTableFontThreshold, setOptimizeTableFontThreshold] = useState('8.5'); // 옵션 C 추가: 보정 기준 폰트 크기 (기본: 8.5pt 이하)
    const [optimizeTableFontTargetSize, setOptimizeTableFontTargetSize] = useState('10'); // 옵션 C 추가: 변경할 목표 폰트 크기 (기본: 10pt)
    const [optimizeSmallFontScope, setOptimizeSmallFontScope] = useState('all'); // 'all' (전체: 표 + 텍스트 상자) or 'table' (표만)
    const [applyDesignChecked, setApplyDesignChecked] = useState(true);
    const [applyTableDesignChecked, setApplyTableDesignChecked] = useState(false);
    const [applyFirstRowHeaderStyle, setApplyFirstRowHeaderStyle] = useState(true); // 옵션 E 하위 옵션: 첫 행 특별 포맷팅 적용 여부 (기본 true)
    const [tableHeaderFontSize, setTableHeaderFontSize] = useState('11'); // 옵션 E 하위: 1행(헤더) 폰트 크기 (기본 11pt)
    const [excludeSingleRowHeaderStyle, setExcludeSingleRowHeaderStyle] = useState(true); // 옵션 E 하위: 1개 행 표는 첫 행 특별 포맷팅 제외
    const [applyFirstColHeaderStyle, setApplyFirstColHeaderStyle] = useState(true); // 옵션 E 하위 옵션: 첫 열(2행부터) 특별 포맷팅 적용 여부 (기본 true)
    const [tableFirstColFontSize, setTableFirstColFontSize] = useState('10'); // 옵션 E 하위: 1열(구분열) 폰트 크기 (기본 10pt)
    const [applyTableBodyStyle, setApplyTableBodyStyle] = useState(true); // 옵션 E 하위: 표 본문 가독성 폰트 적용
    const [tableBodyFontSize, setTableBodyFontSize] = useState('10'); // 옵션 E 하위: 표 본문 폰트 크기 (기본 10pt)
    const [designTargetText, setDesignTargetText] = useState('');
    const [applySpecialCharClean, setApplySpecialCharClean] = useState(false); // 옵션 F 활성화 여부
    const [replaceNbs, setReplaceNbs] = useState(true); // 하위 옵션 1: NBS 일반 공백 변환
    const [unifyBullets, setUnifyBullets] = useState(true); // 하위 옵션 2: 중간점 통일
    const [clean_vertical_tab, set_clean_vertical_tab] = useState(true); // 하위 옵션 3: 세로 탭 품질검토 오류 수정
    const [applyBulletSpacing, setApplyBulletSpacing] = useState(false); // 옵션 O: 글머리표 첫 줄 내어쓰기 간격 일괄 통일
    const [bulletIndentCm, setBulletIndentCm] = useState('0.24'); // 첫 줄 내어쓰기 간격 (기본 0.24CM)
    const [removeEmptyParasInBullets, setRemoveEmptyParasInBullets] = useState(true); // 빈 줄 제거
    const [unifyBulletLineSpacing, setUnifyBulletLineSpacing] = useState(true); // 줄간격 통일
    const [bulletLineSpacingVal, setBulletLineSpacingVal] = useState('1.2'); // 줄간격 배율 (기본 1.0, 1.2, 1.5)
    const [add_title_page_numbers, set_add_title_page_numbers] = useState(false); // 옵션 G: 동일 제목 일련번호 자동 추가
    const [add_space_before_parenthesis, set_add_space_before_parenthesis] = useState(true); // 옵션 G 하위 옵션: 제목 뒤 괄호 앞 공백 추가
    const [fix_title_numbering, set_fix_title_numbering] = useState(true); // 옵션 G 하위 옵션 2: 상단 넘버링 분석 및 오류 자동 수정
    const [textColorRules, setTextColorRules] = useState(() => {
        try {
            return localStorage.getItem('ppt_textcolor_rules') || '';
        } catch {
            return '';
        }
    }); // 옵션 H: 글자 색상 매핑 변경
    const [preventWordWrap, setPreventWordWrap] = useState(() => {
        try {
            return localStorage.getItem('ppt_prevent_word_wrap') === 'true';
        } catch {
            return false;
        }
    }); // 옵션 I: 단락 한글 단어 잘림 방지
    const [clearAltText, setClearAltText] = useState(false); // 옵션 J: 대체 텍스트 일괄 제거 여부
    const [fixLangErrFlags, setFixLangErrFlags] = useState(false); // 옵션 K: 언어 태그/맞춤법 오류 표시 보정
    const [clearSpeakerNotes, setClearSpeakerNotes] = useState(false); // 옵션 L: 슬라이드 노트 일괄 삭제
    const [applySequentialSlideNum, setApplySequentialSlideNum] = useState(false); // 옵션 M: 슬라이드 시작 번호 순차 지정
    const [initialFirstSlideNum, setInitialFirstSlideNum] = useState(1); // 첫 파일 시작 번호 (기본 1)
    const [applyFormatReset, setApplyFormatReset] = useState(false); // 옵션 N: 슬라이드 서식 자동 다시 설정 (상단 목차 텍스트 맞춤: 중간)
    const [topHeaderMiddleAlign, setTopHeaderMiddleAlign] = useState(true); // 옵션 N 하위 옵션: 상단 목차 세로 중간 맞춤
    const [mergeToOneFile, setMergeToOneFile] = useState(false); // 옵션 P: 다중 PPT를 하나의 PPT 파일로 병합 (최하단)
    const [applyDocMetadata, setApplyDocMetadata] = useState(false); // 옵션 Q: PPT 파일 정보(제목 · 만든이) 일괄 변경
    const [applyImageCompress, setApplyImageCompress] = useState(false); // 옵션 R: 그림 용량 줄이기 (보이는 크기에 맞춰 축소·재압축)
    const [imageCompressPreset, setImageCompressPreset] = useState('screen');
    const [docMetaTitle, setDocMetaTitle] = useState(() => {
        try { return localStorage.getItem('ppt_doc_meta_title') || ''; } catch { return ''; }
    });
    const [docMetaCreator, setDocMetaCreator] = useState(() => {
        try { return localStorage.getItem('ppt_doc_meta_creator') || ''; } catch { return ''; }
    });
    const [isProcessingBatch, setIsProcessingBatch] = useState(false);
    const [processingStep, setProcessingStep] = useState(''); // 실시간 진행 단계 안내
    const [isDraggingBatch, setIsDraggingBatch] = useState(false);
    const [batchReport, setBatchReport] = useState([]); // 📊 일괄 편집 결과 상세 피드백 리포트 리스트
    const [allOptionsEnabled, setAllOptionsEnabled] = useState(false); // 전체 옵션 선택 여부
    const [localErrorMsg, setLocalErrorMsg] = useState(null); // 실행 버튼 위치 인라인 오류 배너
    const [localSuccessMsg, setLocalSuccessMsg] = useState(null); // 실행 버튼 위치 인라인 성공 배너
    const [pendingDownload, setPendingDownload] = useState(null); // 저장 취소/차단 시 수동 다운로드용 { blob, fileName }

    const reportError = (msg) => {
        setLocalErrorMsg(msg);
        setLocalSuccessMsg(null);
        if (setErrorMsg) setErrorMsg(msg);
        if (setSuccessMsg) setSuccessMsg(null);
    };

    const reportSuccess = (msg) => {
        setLocalSuccessMsg(msg);
        setLocalErrorMsg(null);
        if (setSuccessMsg) setSuccessMsg(msg);
        if (setErrorMsg) setErrorMsg(null);
    };

    const clearMessages = () => {
        setLocalErrorMsg(null);
        setLocalSuccessMsg(null);
        if (setErrorMsg) setErrorMsg(null);
        if (setSuccessMsg) setSuccessMsg(null);
    };

    // 실행 버튼 활성화/검증 공통 조건 (UI disabled와 handleBatchProcess 검증 일치)
    const hasAnyOptionSelected = Boolean(
        replaceRules.trim() ||
        fontRules.trim() ||
        fontSize.trim() ||
        roundFontSizes ||
        optimizeTableFont ||
        applyDesignChecked ||
        applyTableDesignChecked ||
        applySpecialCharClean ||
        add_title_page_numbers ||
        add_space_before_parenthesis ||
        textColorRules.trim() ||
        preventWordWrap ||
        clearAltText ||
        fixLangErrFlags ||
        clearSpeakerNotes ||
        applySequentialSlideNum ||
        applyFormatReset ||
        applyBulletSpacing ||
        mergeToOneFile ||
        applyImageCompress ||
        (applyDocMetadata && (docMetaTitle.trim() || docMetaCreator.trim()))
    );
    // 그림 용량 줄이기(옵션 R)만 선택한 경우에는 편집 단계(processPptBatch)를 건너뜀
    const onlyImageCompress = applyImageCompress && !mergeToOneFile && !(
        replaceRules.trim() || fontRules.trim() || fontSize.trim() || roundFontSizes || optimizeTableFont ||
        applyDesignChecked || applyTableDesignChecked || applySpecialCharClean || add_title_page_numbers ||
        add_space_before_parenthesis || textColorRules.trim() || preventWordWrap || clearAltText || fixLangErrFlags ||
        clearSpeakerNotes || applySequentialSlideNum || applyFormatReset || applyBulletSpacing ||
        (applyDocMetadata && (docMetaTitle.trim() || docMetaCreator.trim()))
    );

    // 편집(선택 옵션) → 그림 용량 줄이기(옵션 R) 순서로 한 파일 처리
    const editAndCompress = async (file, options, onStep) => {
        let blob = null;
        if (!onlyImageCompress) blob = await processPptBatch(file, options);
        if (!applyImageCompress) return blob;
        const preset = COMPRESS_PRESETS.find(p => p.id === imageCompressPreset) || COMPRESS_PRESETS[1];
        const source = blob ? new File([blob], file.name) : file;
        const r = await compressPptxImages(source, {
            dpi: preset.dpi, quality: preset.quality,
            onProgress: (d, t) => onStep?.(`그림 용량 줄이는 중 ${Math.min(d + 1, t)}/${t}`)
        });
        const out = r.blob;
        // 편집 단계의 보고용 정보(교정 건수·슬라이드 수 등)를 그대로 이어 붙임
        if (blob) Object.keys(blob).forEach(k => { out[k] = blob[k]; });
        const changed = r.images.filter(x => x.afterBytes < x.beforeBytes).length;
        out.imageCompressReport = { before: file.size, after: out.size, changed, total: r.images.length };
        return out;
    };
    const imageCompressNote = (b) => {
        const c = b && b.imageCompressReport;
        if (!c) return '';
        const pct = Math.max(0, Math.round((1 - c.after / c.before) * 100));
        return ` · 그림 용량 줄이기: ${formatBytes(c.before)} → ${formatBytes(c.after)} (${pct}% 감소, 그림 ${c.total}개 중 ${c.changed}개)`;
    };

    // 전체 옵션 일괄 선택/해제 핸들러
    const handleToggleAllOptions = () => {
        const next = !allOptionsEnabled;
        setAllOptionsEnabled(next);
        // 체크박스 기반 옵션들만 일괄 토글 (텍스트 입력 옵션 A, B, C, H는 제외)
        setApplyDesignChecked(next);
        setApplyTableDesignChecked(next);
        setApplySpecialCharClean(next);
        set_add_title_page_numbers(next);
        setApplyBulletSpacing(next);
        setPreventWordWrap(next);
        setClearAltText(next);
        setFixLangErrFlags(next);
        setClearSpeakerNotes(next);
        setApplySequentialSlideNum(next);
        setApplyFormatReset(next);
    };

    useEffect(() => {
        try {
            localStorage.setItem('ppt_replace_rules', replaceRules);
        } catch (e) {
            console.error('Error saving replaceRules to localStorage:', e);
        }
    }, [replaceRules]);

    useEffect(() => {
        try {
            localStorage.setItem('ppt_textcolor_rules', textColorRules);
        } catch (e) {
            console.error('Error saving textColorRules to localStorage:', e);
        }
    }, [textColorRules]);

    useEffect(() => {
        try {
            localStorage.setItem('ppt_prevent_word_wrap', preventWordWrap);
        } catch (e) {
            console.error('Error saving preventWordWrap to localStorage:', e);
        }
    }, [preventWordWrap]);

    const handleBatchPptDragEvents = {
        onDragOver: (e) => { e.preventDefault(); e.stopPropagation(); },
        onDragEnter: (e) => { e.preventDefault(); e.stopPropagation(); setIsDraggingBatch(true); },
        onDragLeave: (e) => { e.preventDefault(); e.stopPropagation(); setIsDraggingBatch(false); },
        onDrop: (e) => {
            e.preventDefault(); e.stopPropagation(); setIsDraggingBatch(false);
            const files = Array.from(e.dataTransfer.files);
            const validFiles = files.filter(f => f.name.toLowerCase().endsWith('.pptx'));
            if (validFiles.length > 0) {
                clearMessages();
                // 💡 탐색기에서 드래그 시 마우스로 집은 파일이 1번으로 오는 OS 동작을 방지하고 번호순 자동 정렬
                setBatchPptFiles(prev => sortFilesNaturally([...prev, ...validFiles], true));
            } else {
                reportError('PPT 파일(.pptx) 형식만 지원합니다. 구형 .ppt 파일이나 다른 파일 형식은 사용할 수 없습니다.');
            }
        }
    };

    const handleBatchFileChange = (e) => {
        const files = Array.from(e.target.files);
        if (files.length === 0) return;
        const validFiles = files.filter(f => f.name.toLowerCase().endsWith('.pptx'));
        if (validFiles.length > 0) {
            clearMessages();
            setBatchPptFiles(prev => sortFilesNaturally([...prev, ...validFiles], true));
            if (validFiles.length < files.length) {
                reportError(`일부 파일이 .pptx 형식이 아니어서 제외되었습니다 (${files.length - validFiles.length}개 제외).`);
            }
        } else {
            reportError('PPT 파일(.pptx) 형식만 지원합니다. 구형 .ppt 파일은 파워포인트에서 .pptx로 변환 후 등록해주세요.');
        }
        e.target.value = '';
    };

    // 브라우저 저장 다이얼로그(showSaveFilePicker) 및 안전 폴백(file-saver) 헬퍼
    const saveBlobWithPickerOrFallback = async (blob, suggestedName, isZip = false) => {
        if ('showSaveFilePicker' in window) {
            try {
                const handle = await window.showSaveFilePicker({
                    suggestedName,
                    startIn: 'downloads',
                    types: [isZip ? {
                        description: 'ZIP 압축 파일',
                        accept: { 'application/zip': ['.zip'] },
                    } : {
                        description: 'PowerPoint Presentation',
                        accept: { 'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx'] },
                    }],
                });
                const writable = await handle.createWritable();
                await writable.write(blob);
                await writable.close();
                return { saved: true, aborted: false, usedFallback: false, error: null };
            } catch (pickerErr) {
                if (pickerErr.name === 'AbortError') {
                    // 저장 위치 선택 취소 시 → file-saver로 즉시 다운로드 폴백 (오류 없이 브라우저 기본 다운로드)
                    console.info('showSaveFilePicker 취소됨, file-saver 직접 다운로드로 폴백합니다.');
                    try {
                        const { saveAs } = await import('file-saver');
                        saveAs(blob, suggestedName);
                        return { saved: true, aborted: false, usedFallback: true, error: null };
                    } catch (fallbackErr2) {
                        console.error('file-saver 폴백 실패:', fallbackErr2);
                        return { saved: false, aborted: false, usedFallback: true, error: fallbackErr2 };
                    }
                }
                // SecurityError(대용량 파일 처리 지연으로 User Activation 만료 등)나 권한 오류 시 file-saver 폴백 시도
                console.warn('showSaveFilePicker 실패, 기본 다운로드로 폴백합니다:', pickerErr);
            }
        }

        try {
            const { saveAs } = await import('file-saver');
            saveAs(blob, suggestedName);
            return { saved: true, aborted: false, usedFallback: true, error: null };
        } catch (fallbackErr) {
            console.error('file-saver 다운로드 실패:', fallbackErr);
            return { saved: false, aborted: false, usedFallback: true, error: fallbackErr };
        }
    };

    const handleManualDownload = async () => {
        if (!pendingDownload) return;
        const isZip = pendingDownload.fileName.toLowerCase().endsWith('.zip');
        const res = await saveBlobWithPickerOrFallback(pendingDownload.blob, pendingDownload.fileName, isZip);
        if (res.saved) {
            reportSuccess(`결과 파일(${pendingDownload.fileName}) 저장을 완료했습니다.`);
            setPendingDownload(null);
        } else {
            reportError(`파일 저장에 실패했습니다: ${res.error?.message || '브라우저 저장 권한 오류'}`);
        }
    };

    const removeBatchFile = (indexToRemove) => {
        setBatchPptFiles(prev => prev.filter((_, idx) => idx !== indexToRemove));
    };

    const moveFileOrder = (index, direction) => {
        setBatchPptFiles(prev => {
            const targetIndex = index + direction;
            if (targetIndex < 0 || targetIndex >= prev.length) return prev;
            const newArr = [...prev];
            const temp = newArr[index];
            newArr[index] = newArr[targetIndex];
            newArr[targetIndex] = temp;
            return newArr;
        });
    };

    const handleSortNaturally = () => {
        setBatchPptFiles(prev => sortFilesNaturally(prev, true));
    };

    const handleSortReverse = () => {
        setBatchPptFiles(prev => sortFilesNaturally(prev, false));
    };

    const handleClearAllFiles = () => {
        setBatchPptFiles([]);
    };

    const buildBatchReportDetail = (modifiedBlob, options) => {
        const {
            applyTableDesignChecked,
            applyFirstRowHeaderStyle,
            parsedRules,
            parsedFontRules,
            parsedFontSizeRules,
            roundFontSizes,
            roundFontSizeMode,
            applyDesignChecked,
            applySpecialCharClean,
            add_space_before_parenthesis,
            fix_title_numbering,
            textColorRules,
            preventWordWrap,
            clearAltText,
            fixLangErrFlags
        } = options;

        const changes = [];

        // 1. 단어 수정
        if (parsedRules.length > 0) {
            const count = modifiedBlob.totalReplacedWords || 0;
            changes.push(`단어 수정 ${count}개`);
        }
        // 2. 폰트 변경
        if (parsedFontRules.length > 0) {
            const count = modifiedBlob.totalReplacedFonts || 0;
            changes.push(`폰트 변경 ${count}개`);
        }
        // 3. 폰트 크기 변경 및 소수점 반올림/올림
        if (parsedFontSizeRules.length > 0 || roundFontSizes) {
            const count = modifiedBlob.totalReplacedFontSizes || 0;
            if (roundFontSizes && parsedFontSizeRules.length === 0) {
                changes.push(`소수점 폰트 크기 정수화(${roundFontSizeMode === 'round' ? '반올림' : '올림'}) ${count}개`);
            } else if (roundFontSizes) {
                changes.push(`폰트 크기 변경 및 소수점 정수화 ${count}개`);
            } else {
                changes.push(`폰트 크기 변경 ${count}개`);
            }
        }
        // 4. 특수문자 일괄 정제
        if (applySpecialCharClean) {
            const count = modifiedBlob.totalSpecialCharsCleaned || 0;
            changes.push(`특수문자 정제 ${count}개`);
        }
        // 5. 외곽선/텍스트 디자인 변경
        if (applyDesignChecked) {
            const count = modifiedBlob.totalReplacedTextDesigns || 0;
            changes.push(`텍스트 디자인 변경 ${count}개`);
        }
        // 6. 표 표준화
        if (applyTableDesignChecked) {
            if (modifiedBlob.totalTablesCount > 0) {
                changes.push(`표 표준화 및 스타일 적용 ${modifiedBlob.totalTablesCount}개`);
            } else {
                changes.push(`표 없음(표 스타일 적용 제외됨)`);
            }
        }
        // 6-1. 첫 행 헤더 특별 포맷팅 수치 표출
        if (applyFirstRowHeaderStyle !== false) {
            const count = modifiedBlob.totalHeaderRowsApplied || 0;
            if (count > 0) {
                changes.push(`🎯 첫 행 헤더(${options.tableHeaderFontSize || '11'}pt) 특별 포맷팅 적용 ${count}개 표`);
            } else {
                changes.push(`첫 행 헤더 스타일 적용 0개(대상 표 없음)`);
            }
        }
        // 7. 제목 괄호 공백 추가 및 넘버링 오류 수정 / 일련번호 추가
        if (add_space_before_parenthesis) {
            const count = modifiedBlob.totalTitleSpacesAdded || 0;
            changes.push(`제목 괄호 공백 추가 ${count}개`);
        }
        if (add_title_page_numbers && fix_title_numbering) {
            const numFixed = modifiedBlob.totalNumberingFixed || 0;
            changes.push(`상단 넘버링 오류 자동 교정 ${numFixed}건`);
        }
        if (add_title_page_numbers) {
            const pgUpdated = modifiedBlob.totalTitlePageNumsUpdated || 0;
            changes.push(`동일 제목 일련번호 반영 ${pgUpdated}장`);
        }
        // 8. 글자 색상 변경
        if (textColorRules && textColorRules.trim()) {
            const count = modifiedBlob.totalTextColorReplaced || 0;
            changes.push(`글자 색상 변경 ${count}개`);
        }
        // 9. 단락 단어 잘림 방지
        if (preventWordWrap) {
            const count = modifiedBlob.totalWordWrapPrevented || 0;
            changes.push(`단어 잘림 방지 적용 ${count}개 단락`);
        }
        // 10. 대체 텍스트 일괄 제거
        if (clearAltText) {
            changes.push(`대체 텍스트 일괄 제거 완료`);
        }
        // 11. 언어 태그/맞춤법 오류 표시 보정
        if (fixLangErrFlags) {
            const langCount = modifiedBlob.totalLangFixed || 0;
            const errCount = modifiedBlob.totalErrFlagsCleared || 0;
            changes.push(`언어 태그 보정 ${langCount}개, 맞춤법 오류 표시 제거 ${errCount}개`);
        }

        // 12. 슬라이드 노트 일괄 삭제
        if (clearSpeakerNotes) {
            const count = modifiedBlob.totalNotesDeleted || 0;
            changes.push(`슬라이드 노트 삭제 ${count}개`);
        }

        // 13. 글머리표 첫 줄 내어쓰기 간격 일괄 통일
        if (applyBulletSpacing) {
            const normCount = modifiedBlob.totalBulletSpacingNormalized || 0;
            const emptyCount = modifiedBlob.totalEmptyParasRemoved || 0;
            const msgParts = [];
            if (normCount > 0) msgParts.push(`내어쓰기(${bulletIndentCm}CM) ${normCount}개 단락`);
            if (emptyCount > 0) msgParts.push(`빈 줄 정리 ${emptyCount}개`);
            if (unifyBulletLineSpacing) msgParts.push(`줄간격 ${bulletLineSpacingVal}줄`);
            if (msgParts.length > 0) {
                changes.push(`글머리표 첫 줄 내어쓰기 통일 (${msgParts.join(', ')})`);
            } else {
                changes.push(`글머리표 첫 줄 내어쓰기(${bulletIndentCm}CM, 줄간격 ${bulletLineSpacingVal}줄) 통일 완료`);
            }
        }

        // 14. 슬라이드 시작 번호 순차 지정
        if (applySequentialSlideNum && modifiedBlob.appliedFirstSlideNum !== null && modifiedBlob.appliedFirstSlideNum !== undefined) {
            const sNum = modifiedBlob.appliedFirstSlideNum;
            const count = modifiedBlob.totalSlideCount || 0;
            const eNum = count > 0 ? (sNum + count - 1) : sNum;
            changes.push(`슬라이드 시작번호: ${sNum}p ~ ${eNum}p (총 ${count}장)`);
        }

        // 14. 슬라이드 서식 다시 설정 & 상단 목차 텍스트 맞춤 중간
        if (applyFormatReset) {
            const count = modifiedBlob.totalFormatResetCount || 0;
            changes.push(`상단 목차 텍스트 맞춤(중간) 서식 재설정 ${count}개`);
        }

        // 15. PPT 파일 정보(제목 · 만든이) 일괄 변경
        if (applyDocMetadata && modifiedBlob.docMetadataUpdated) {
            const parts = [];
            if (modifiedBlob.appliedDocMetaTitle) parts.push(`제목: "${modifiedBlob.appliedDocMetaTitle}"`);
            if (modifiedBlob.appliedDocMetaCreator) parts.push(`만든이: "${modifiedBlob.appliedDocMetaCreator}"`);
            if (parts.length > 0) changes.push(`파일 정보 변경(${parts.join(', ')})`);
        }

        if (changes.length > 0) {
            // 실질적인 변경이 하나라도 존재하는지 확인 (표 없음 제외)
            const hasRealChanges = (modifiedBlob.totalReplacedWords || 0) > 0 ||
                                  (modifiedBlob.totalReplacedFonts || 0) > 0 ||
                                  (modifiedBlob.totalReplacedFontSizes || 0) > 0 ||
                                  (modifiedBlob.totalSpecialCharsCleaned || 0) > 0 ||
                                  (modifiedBlob.totalReplacedTextDesigns || 0) > 0 ||
                                  (modifiedBlob.totalHeaderRowsApplied || 0) > 0 ||
                                  (add_space_before_parenthesis && (modifiedBlob.totalTitleSpacesAdded || 0) > 0) ||
                                  (add_title_page_numbers && ((modifiedBlob.totalNumberingFixed || 0) > 0 || (modifiedBlob.totalTitlePageNumsUpdated || 0) > 0)) ||
                                  ((textColorRules && textColorRules.trim()) && (modifiedBlob.totalTextColorReplaced || 0) > 0) ||
                                  (preventWordWrap && (modifiedBlob.totalWordWrapPrevented || 0) > 0) ||
                                  clearAltText ||
                                  (fixLangErrFlags && ((modifiedBlob.totalLangFixed || 0) > 0 || (modifiedBlob.totalErrFlagsCleared || 0) > 0)) ||
                                  (clearSpeakerNotes && (modifiedBlob.totalNotesDeleted || 0) > 0) ||
                                  (applyFormatReset && (modifiedBlob.totalFormatResetCount || 0) > 0) ||
                                  (applySequentialSlideNum && modifiedBlob.appliedFirstSlideNum !== null && modifiedBlob.appliedFirstSlideNum !== undefined) ||
                                  (applyDocMetadata && modifiedBlob.docMetadataUpdated) ||
                                  (applyTableDesignChecked && (modifiedBlob.totalTablesCount || 0) > 0);

            if (hasRealChanges) {
                return `${changes.join(', ')} 완료`;
            } else {
                if (applyTableDesignChecked && (modifiedBlob.totalTablesCount || 0) === 0) {
                    return `⚠️ 표가 존재하지 않으며, 감지된 다른 일치 변경 대상(단어, 폰트, 크기, 특수문자, 제목 공백, 글자 색상, 단어 잘림 방지)이 없어 원본 그대로 저장했습니다.`;
                }
                return `ℹ️ 일치하는 단어, 폰트명, 폰트 크기 변경, 정제할 특수문자, 수정할 제목 괄호, 글자 색상, 또는 잘림 방지 대상 단락이 감지되지 않아 원본 그대로 저장했습니다.`;
            }
        }

        return '변경 사항 없음 (원본 그대로 저장 완료)';
    };

    // 일괄 편집 핸들러 (단어 수정 + 디자인 적용 + 다중 파일 + 폴더 지정)
    const handleBatchProcess = async () => {
        clearMessages();
        setBatchReport([]);
        setPendingDownload(null);

        if (batchPptFiles.length === 0) {
            reportError('PPT 파일을 1개 이상 등록해주세요.');
            return;
        }

        let parsedRules = [];
        if (replaceRules.trim()) {
            const parts = replaceRules.split(',');
            for (const part of parts) {
                const trimmed = part.trim();
                if (!trimmed) continue;
                const match = trimmed.match(/^(.+?)\((.+?)\)$/);
                if (match) {
                    parsedRules.push({ oldWord: match[1].trim(), newWord: match[2].trim() });
                } else {
                    reportError(`옵션 A 단어 규칙 형식이 올바르지 않습니다: "${trimmed}" (예: 기존단어(새단어))`);
                    return;
                }
            }
        }

        let parsedFontRules = [];
        if (fontRules.trim()) {
            const parts = fontRules.split(',');
            for (const part of parts) {
                const trimmed = part.trim();
                if (!trimmed) continue;
                const match = trimmed.match(/^(.+?)\((.+?)\)$/);
                if (match) {
                    parsedFontRules.push({ oldWord: match[1].trim(), newWord: match[2].trim() });
                } else {
                    reportError(`옵션 B 폰트 규칙 형식이 올바르지 않습니다: "${trimmed}" (예: Arial(나눔고딕))`);
                    return;
                }
            }
        }

        let parsedFontSizeRules = [];
        if (fontSize.trim()) {
            const parts = fontSize.split(',');
            for (const part of parts) {
                const trimmed = part.trim();
                if (!trimmed) continue;
                const match = trimmed.match(/^(.+?)\((.+?)\)$/);
                if (match) {
                    const oldSize = parseFloat(match[1].trim());
                    const newSize = parseFloat(match[2].trim());
                    if (isNaN(oldSize) || isNaN(newSize)) {
                        reportError(`옵션 C 폰트 크기 규칙의 숫자가 올바르지 않습니다: "${trimmed}"`);
                        return;
                    }
                    parsedFontSizeRules.push({ oldSize, newSize });
                } else {
                    const size = parseFloat(trimmed);
                    if (isNaN(size)) {
                        reportError(`옵션 C 폰트 크기 형식이 올바르지 않습니다: "${trimmed}" (예: 7.9(10.0))`);
                        return;
                    }
                    parsedFontSizeRules.push({ oldSize: null, newSize: size });
                }
            }
        }

        if (!hasAnyOptionSelected) {
            reportError('적용할 편집 옵션을 1개 이상 입력하거나 선택해주세요.');
            return;
        }

        setIsProcessingBatch(true);
        setProcessingStep('파일 읽고 편집 준비 중...');

        const createBatchOptions = (firstSlideNumVal) => ({
            replaceRules: parsedRules,
            fontRules: parsedFontRules,
            fontSizeRules: parsedFontSizeRules,
            roundFontSizes: roundFontSizes,
            roundFontSizeMode: roundFontSizeMode,
            applyDesign: applyDesignChecked,
            applyTableDesign: applyTableDesignChecked,
            applyFirstRowHeaderStyle: applyTableDesignChecked && applyFirstRowHeaderStyle,
            tableHeaderFontSize: parseFloat(tableHeaderFontSize) || 11,
            excludeSingleRowHeaderStyle: applyTableDesignChecked && applyFirstRowHeaderStyle && excludeSingleRowHeaderStyle,
            applyFirstColHeaderStyle: applyTableDesignChecked && applyFirstColHeaderStyle,
            tableFirstColFontSize: parseFloat(tableFirstColFontSize) || 10,
            applyTableBodyStyle: applyTableDesignChecked && applyTableBodyStyle,
            tableBodyFontSize: parseFloat(tableBodyFontSize) || 10,
            optimizeTableFont: optimizeTableFont,
            optimizeTableFontThreshold: parseFloat(optimizeTableFontThreshold) || 8.5,
            optimizeTableFontTargetSize: parseFloat(optimizeTableFontTargetSize) || 10,
            optimizeSmallFontScope: optimizeSmallFontScope,
            targetText: designTargetText,
            applySpecialCharClean: applySpecialCharClean,
            replaceNbs: replaceNbs,
            unifyBullets: unifyBullets,
            clean_vertical_tab: clean_vertical_tab,
            add_title_page_numbers: add_title_page_numbers,
            add_space_before_parenthesis: add_space_before_parenthesis,
            fix_title_numbering: add_title_page_numbers && fix_title_numbering,
            textColorRulesStr: textColorRules,
            preventWordWrap: preventWordWrap,
            clearAltText: clearAltText,
            fixLangErrFlags: fixLangErrFlags,
            clearSpeakerNotes: clearSpeakerNotes,
            customFirstSlideNum: firstSlideNumVal,
            applyFormatReset: applyFormatReset,
            topHeaderMiddleAlign: topHeaderMiddleAlign,
            applyBulletSpacing: applyBulletSpacing,
            bulletIndentCm: parseFloat(bulletIndentCm) || 0.24,
            removeEmptyParasInBullets: removeEmptyParasInBullets,
            unifyBulletLineSpacing: unifyBulletLineSpacing,
            bulletLineSpacingVal: bulletLineSpacingVal,
            applyDocMetadata: applyDocMetadata,
            docMetaTitle: docMetaTitle,
            docMetaCreator: docMetaCreator
        });

        const buildDetailOptions = () => ({
            applyTableDesignChecked,
            tableHeaderFontSize,
            tableFirstColFontSize,
            applyFirstRowHeaderStyle,
            parsedRules,
            parsedFontRules,
            parsedFontSizeRules,
            applyBulletSpacing,
            roundFontSizes,
            roundFontSizeMode,
            applyDesignChecked,
            applySpecialCharClean,
            add_space_before_parenthesis,
            fix_title_numbering,
            textColorRules,
            preventWordWrap,
            clearAltText,
            fixLangErrFlags,
            clearSpeakerNotes,
            applySequentialSlideNum
        });

        try {
            let successCount = 0;
            const reports = [];
            let finalOutputBlob = null;
            let finalOutputName = '';
            let finalSaveResult = null;

            if (batchPptFiles.length === 1) {
                const file = batchPptFiles[0];
                try {
                    setProcessingStep(`"${file.name}" 읽고 편집 처리 중...`);
                    const options = createBatchOptions(applySequentialSlideNum ? (parseInt(initialFirstSlideNum, 10) || 1) : null);
                    const modifiedBlob = await editAndCompress(file, options, (m) => setProcessingStep(`"${file.name}" ${m}`));
                    const fileName = buildNextVersionFileName(file.name);

                    setProcessingStep(`"${fileName}" 저장 위치 선택 및 쓰기 중...`);
                    const saveRes = await saveBlobWithPickerOrFallback(modifiedBlob, fileName, false);
                    finalOutputBlob = modifiedBlob;
                    finalOutputName = fileName;
                    finalSaveResult = saveRes;

                    let detailMsg = (onlyImageCompress ? '그림 용량 줄이기 적용' : buildBatchReportDetail(modifiedBlob, buildDetailOptions())) + imageCompressNote(modifiedBlob);
                    if (modifiedBlob.parseErrorFiles && modifiedBlob.parseErrorFiles.length > 0) {
                        detailMsg += ` (⚠️ 일부 슬라이드 XML 파싱 경고: ${modifiedBlob.parseErrorFiles.join(', ')})`;
                    }

                    if (saveRes.saved) {
                        if (saveRes.usedFallback) {
                            detailMsg += ' [기본 다운로드 폴더로 자동 저장됨]';
                        }
                        reports.push({ fileName: file.name, status: 'success', detail: detailMsg });
                        successCount++;
                    } else {
                        reports.push({
                            fileName: file.name,
                            status: 'error',
                            detail: `❌ 파일 저장 실패: ${saveRes.error?.message || '브라우저 저장 오류'}`
                        });
                    }
                } catch (fileErr) {
                    console.error(`Error processing ${file.name}:`, fileErr);
                    reports.push({ fileName: file.name, status: 'error', detail: `❌ 처리 실패: ${fileErr.message || 'PPT 내부 구조 파싱 에러'}` });
                }
            } else {
                const zip = new JSZip();
                const modifiedBlobs = [];
                const modifiedNames = [];
                let runningStartSlideNum = Math.max(0, parseInt(initialFirstSlideNum, 10) || 1);

                for (let idx = 0; idx < batchPptFiles.length; idx++) {
                    const file = batchPptFiles[idx];
                    try {
                        setProcessingStep(`[${idx + 1}/${batchPptFiles.length}] "${file.name}" 편집 중...`);
                        const options = createBatchOptions(applySequentialSlideNum ? runningStartSlideNum : null);
                        const modifiedBlob = await editAndCompress(file, options, (m) => setProcessingStep(`[${idx + 1}/${batchPptFiles.length}] "${file.name}" ${m}`));
                        modifiedBlobs.push(modifiedBlob);
                        modifiedNames.push(file.name);

                        if (applySequentialSlideNum) {
                            const thisCount = modifiedBlob.totalSlideCount || 0;
                            runningStartSlideNum += thisCount;
                        }

                        if (!mergeToOneFile) {
                            zip.file(buildNextVersionFileName(file.name), modifiedBlob);
                        }

                        let detailMsg = (onlyImageCompress ? '그림 용량 줄이기 적용' : buildBatchReportDetail(modifiedBlob, buildDetailOptions())) + imageCompressNote(modifiedBlob);
                        if (modifiedBlob.parseErrorFiles && modifiedBlob.parseErrorFiles.length > 0) {
                            detailMsg += ` (⚠️ XML 파싱 경고: ${modifiedBlob.parseErrorFiles.join(', ')})`;
                        }
                        reports.push({ fileName: file.name, status: 'success', detail: detailMsg });
                        successCount++;
                    } catch (fileErr) {
                        console.error(`Error processing ${file.name}:`, fileErr);
                        reports.push({ fileName: file.name, status: 'error', detail: `❌ 처리 실패: ${fileErr.message || 'PPT 내부 구조 파싱 에러'}` });
                    }
                }

                if (successCount > 0) {
                    if (mergeToOneFile) {
                        setProcessingStep(`${successCount}개 PPT 파일 병합 중...`);
                        const mergedBlob = await mergeMultiplePptx(modifiedBlobs, modifiedNames);
                        const mergedFileName = '통합_PPT_산출물_v0.1.pptx';
                        setProcessingStep('통합 PPT 저장 중...');
                        const saveRes = await saveBlobWithPickerOrFallback(mergedBlob, mergedFileName, false);
                        finalOutputBlob = mergedBlob;
                        finalOutputName = mergedFileName;
                        finalSaveResult = saveRes;
                    } else {
                        setProcessingStep('ZIP 압축 파일 생성 중...');
                        const zipBlob = await zip.generateAsync({ type: 'blob' });
                        const zipFileName = 'PPT_산출물_일괄다운로드_v0.1.zip';
                        setProcessingStep('ZIP 파일 저장 중...');
                        const saveRes = await saveBlobWithPickerOrFallback(zipBlob, zipFileName, true);
                        finalOutputBlob = zipBlob;
                        finalOutputName = zipFileName;
                        finalSaveResult = saveRes;
                    }
                }
            }

            setBatchReport(reports);

            if (finalOutputBlob && finalOutputName) {
                setPendingDownload({ blob: finalOutputBlob, fileName: finalOutputName });
            }

            if (successCount > 0 && (!finalSaveResult || finalSaveResult.saved)) {
                const fallbackNote = finalSaveResult?.usedFallback
                    ? ' (저장 창 호출 시간 초과 또는 미지원 환경으로 브라우저 기본 다운로드 폴더로 자동 저장되었습니다.)'
                    : '';
                if (batchPptFiles.length > 1) {
                    if (mergeToOneFile) {
                        reportSuccess(`성공적으로 ${successCount}개의 파일을 일괄 편집하고 1개의 통합 PPT 파일(통합_PPT_산출물_v0.1.pptx)로 병합하여 저장했습니다.${fallbackNote}`);
                    } else {
                        reportSuccess(`성공적으로 ${successCount}개의 파일을 처리하여 ZIP 압축 파일로 다운로드했습니다.${fallbackNote}`);
                    }
                } else {
                    reportSuccess(`성공적으로 파일이 편집·저장되었습니다.${fallbackNote} 아래 처리 결과 리포트를 확인해 주세요.`);
                }
                setBatchPptFiles([]);
                setFontRules('');
                setFontSize('');
                setRoundFontSizes(false);
                setRoundFontSizeMode('ceil');
                setApplyDesignChecked(false);
                setApplyTableDesignChecked(false);
                setApplyFirstRowHeaderStyle(true);
                setTableHeaderFontSize('11');
                setTableFirstColFontSize('10');
                setDesignTargetText('');
                setApplySpecialCharClean(false);
                setReplaceNbs(true);
                setUnifyBullets(true);
                set_clean_vertical_tab(true);
                set_add_title_page_numbers(false);
                set_add_space_before_parenthesis(true);
                setFixLangErrFlags(false);
            } else if (finalSaveResult?.error) {
                reportError(`편집은 완료되었으나 파일 저장 중 오류가 발생했습니다: ${finalSaveResult.error.message || '브라우저 저장 권한 오류'}. 아래 [결과 파일 직접 다운로드] 버튼으로 다시 시도해주세요.`);
            } else {
                const errDetails = reports.filter(r => r.status === 'error').map(r => r.detail).join(' / ');
                reportError(errDetails || '처리된 파일이 없습니다. 파일 상태와 선택된 옵션을 확인해주세요.');
            }
        } catch (err) {
            console.error('일괄 편집 치명적 오류:', err);
            const errMsg = `작업 중 오류가 발생했습니다: ${err.message || '알 수 없는 오류'}`;
            setBatchReport([{ fileName: batchPptFiles.map(f => f.name).join(', ') || '파일', status: 'error', detail: `❌ ${errMsg}` }]);
            reportError(errMsg);
        } finally {
            setIsProcessingBatch(false);
            setProcessingStep('');
        }
    };

    return (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '24px' }}>
            {/* 일괄 편집 (다중 파일) UI */}
            <div
                {...handleBatchPptDragEvents}
                style={{
                    border: `2px dashed ${isDraggingBatch ? '#ec4899' : 'rgba(236, 72, 153, 0.3)'}`,
                    borderRadius: '12px', padding: '24px',
                    background: isDraggingBatch ? 'rgba(236, 72, 153, 0.1)' : 'rgba(236, 72, 153, 0.05)',
                    display: 'flex', flexDirection: 'column', gap: '16px',
                    transition: 'all 0.2s ease', cursor: isDraggingBatch ? 'copy' : 'default'
                }}
            >
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                    <Presentation size={20} color="#f472b6" />
                    <h3 style={{ margin: 0, fontSize: '16px', color: 'var(--text-primary)' }}>1. 원본 PPT 파일(.pptx) 다중 등록</h3>
                </div>
                <input
                    type="file"
                    accept=".pptx"
                    multiple
                    onChange={handleBatchFileChange}
                    style={{ display: 'none' }}
                    id="batch-ppt-upload"
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <div>
                        <button
                            onClick={() => document.getElementById('batch-ppt-upload').click()}
                            className="interactive"
                            style={{
                                display: 'flex', alignItems: 'center', gap: '8px',
                                padding: '10px 16px', borderRadius: '8px', cursor: 'pointer',
                                background: 'var(--bg-secondary)', border: '1px solid var(--panel-border)',
                                color: 'var(--text-primary)', fontWeight: 600, fontSize: '13px'
                            }}
                        >
                            <Upload size={16} /> PPT 파일(들) 찾기
                        </button>
                    </div>

                    {batchPptFiles.length > 0 && (
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '10px', marginTop: '10px' }}>
                            {/* 정렬 제어 툴바 */}
                            <div style={{
                                display: 'flex', alignItems: 'center', justifyContent: 'space-between',
                                flexWrap: 'wrap', gap: '8px', padding: '8px 12px',
                                background: 'rgba(0,0,0,0.25)', borderRadius: '8px', border: '1px solid var(--panel-border)'
                            }}>
                                <div style={{ fontSize: '13px', color: 'var(--text-secondary)', display: 'flex', alignItems: 'center', gap: '6px' }}>
                                    <span style={{ color: '#c084fc', fontWeight: 700 }}>총 {batchPptFiles.length}개</span> 파일 등록됨 (💡 순서대로 병합됩니다)
                                </div>
                                <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                                    <button
                                        type="button"
                                        onClick={handleSortNaturally}
                                        title="파일명의 번호/이름 순서대로 자동 정렬 (1, 2, ..., 10)"
                                        style={{
                                            display: 'flex', alignItems: 'center', gap: '4px',
                                            padding: '5px 10px', borderRadius: '6px', fontSize: '12px',
                                            background: 'rgba(168, 85, 247, 0.15)', border: '1px solid #a855f7',
                                            color: '#d8b4fe', cursor: 'pointer', fontWeight: 600
                                        }}
                                    >
                                        <ArrowUpDown size={13} /> 이름/번호순 정렬
                                    </button>
                                    <button
                                        type="button"
                                        onClick={handleSortReverse}
                                        title="역순으로 정렬"
                                        style={{
                                            display: 'flex', alignItems: 'center', gap: '4px',
                                            padding: '5px 9px', borderRadius: '6px', fontSize: '12px',
                                            background: 'rgba(255,255,255,0.05)', border: '1px solid var(--panel-border)',
                                            color: 'var(--text-secondary)', cursor: 'pointer'
                                        }}
                                    >
                                        역순
                                    </button>
                                    <button
                                        type="button"
                                        onClick={handleClearAllFiles}
                                        title="등록된 파일 모두 지우기"
                                        style={{
                                            display: 'flex', alignItems: 'center', gap: '4px',
                                            padding: '5px 9px', borderRadius: '6px', fontSize: '12px',
                                            background: 'rgba(239, 68, 68, 0.1)', border: '1px solid rgba(239, 68, 68, 0.3)',
                                            color: '#f87171', cursor: 'pointer'
                                        }}
                                    >
                                        <Trash2 size={13} /> 전체 삭제
                                    </button>
                                </div>
                            </div>

                            {/* 파일 태그 목록 */}
                            <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                                {batchPptFiles.map((file, idx) => (
                                    <div key={idx} style={{
                                        display: 'flex', alignItems: 'center', gap: '6px',
                                        background: 'rgba(0,0,0,0.3)', padding: '5px 8px',
                                        borderRadius: '8px', fontSize: '12.5px', border: '1px solid #a855f7',
                                        transition: 'all 0.15s ease'
                                    }}>
                                        <span style={{
                                            background: '#a855f7', color: 'white',
                                            borderRadius: '4px', padding: '1px 5px',
                                            fontSize: '11px', fontWeight: 700
                                        }}>
                                            {idx + 1}
                                        </span>
                                        <span
                                            title={file.name}
                                            style={{ maxWidth: '200px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', fontWeight: 500 }}
                                        >
                                            {file.name}
                                        </span>
                                        <div style={{ display: 'flex', alignItems: 'center', gap: '2px', marginLeft: '2px', borderLeft: '1px solid rgba(255,255,255,0.1)', paddingLeft: '4px' }}>
                                            <button
                                                type="button"
                                                onClick={() => moveFileOrder(idx, -1)}
                                                disabled={idx === 0}
                                                title="앞으로 이동"
                                                style={{
                                                    background: 'none', border: 'none',
                                                    color: idx === 0 ? 'rgba(255,255,255,0.2)' : 'var(--text-secondary)',
                                                    cursor: idx === 0 ? 'default' : 'pointer',
                                                    padding: '2px', display: 'flex', alignItems: 'center'
                                                }}
                                            >
                                                <ChevronLeft size={13} />
                                            </button>
                                            <button
                                                type="button"
                                                onClick={() => moveFileOrder(idx, 1)}
                                                disabled={idx === batchPptFiles.length - 1}
                                                title="뒤로 이동"
                                                style={{
                                                    background: 'none', border: 'none',
                                                    color: idx === batchPptFiles.length - 1 ? 'rgba(255,255,255,0.2)' : 'var(--text-secondary)',
                                                    cursor: idx === batchPptFiles.length - 1 ? 'default' : 'pointer',
                                                    padding: '2px', display: 'flex', alignItems: 'center'
                                                }}
                                            >
                                                <ChevronRight size={13} />
                                            </button>
                                            <button
                                                type="button"
                                                onClick={() => removeBatchFile(idx)}
                                                title="파일 삭제"
                                                style={{ background: 'none', border: 'none', color: '#f87171', cursor: 'pointer', padding: '2px', display: 'flex', alignItems: 'center', marginLeft: '2px' }}
                                            >
                                                <X size={13} />
                                            </button>
                                        </div>
                                    </div>
                                ))}
                            </div>
                        </div>
                    )}
                </div>
            </div>

            {/* ── 실행 버튼 + 결과 리포트 (옵션 설정 위) ── */}
            <div style={{ paddingBottom: '4px', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                {localErrorMsg && (
                    <div className="animate-fade-in" style={{
                        padding: '12px 14px',
                        background: 'rgba(239, 68, 68, 0.12)',
                        color: '#fca5a5',
                        borderRadius: '10px',
                        border: '1px solid rgba(239, 68, 68, 0.35)',
                        fontSize: '13.5px',
                        fontWeight: 600,
                        display: 'flex',
                        alignItems: 'flex-start',
                        gap: '10px',
                        lineHeight: '1.5'
                    }}>
                        <AlertTriangle size={18} color="#f87171" style={{ flexShrink: 0, marginTop: '2px' }} />
                        <div style={{ flex: 1 }}>{localErrorMsg}</div>
                        <button
                            type="button"
                            onClick={() => setLocalErrorMsg(null)}
                            style={{ background: 'none', border: 'none', color: '#fca5a5', cursor: 'pointer', padding: '2px' }}
                            title="닫기"
                        >
                            <X size={15} />
                        </button>
                    </div>
                )}

                {localSuccessMsg && (
                    <div className="animate-fade-in" style={{
                        padding: '12px 14px',
                        background: 'rgba(16, 185, 129, 0.12)',
                        color: '#6ee7b7',
                        borderRadius: '10px',
                        border: '1px solid rgba(16, 185, 129, 0.35)',
                        fontSize: '13.5px',
                        fontWeight: 600,
                        display: 'flex',
                        alignItems: 'flex-start',
                        gap: '10px',
                        lineHeight: '1.5'
                    }}>
                        <CheckCircle2 size={18} color="#10b981" style={{ flexShrink: 0, marginTop: '2px' }} />
                        <div style={{ flex: 1 }}>{localSuccessMsg}</div>
                        <button
                            type="button"
                            onClick={() => setLocalSuccessMsg(null)}
                            style={{ background: 'none', border: 'none', color: '#6ee7b7', cursor: 'pointer', padding: '2px' }}
                            title="닫기"
                        >
                            <X size={15} />
                        </button>
                    </div>
                )}

                <button
                    id="btn-batch-process"
                    className="interactive"
                    onClick={handleBatchProcess}
                    disabled={batchPptFiles.length === 0 || isProcessingBatch || !hasAnyOptionSelected}
                    style={{
                        width: '100%',
                        padding: '16px',
                        background: (batchPptFiles.length === 0 || isProcessingBatch || !hasAnyOptionSelected) ? 'rgba(255,255,255,0.05)' : 'linear-gradient(135deg, #a855f7, #3b82f6)',
                        color: (batchPptFiles.length === 0 || isProcessingBatch || !hasAnyOptionSelected) ? 'var(--text-muted)' : 'white',
                        border: 'none',
                        borderRadius: '12px',
                        fontSize: '16px',
                        fontWeight: 700,
                        cursor: (batchPptFiles.length === 0 || isProcessingBatch || !hasAnyOptionSelected) ? 'not-allowed' : 'pointer',
                        display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '10px'
                    }}
                >
                    {isProcessingBatch ? (
                        <><Loader2 size={20} className="animate-spin" /> {processingStep || (mergeToOneFile && batchPptFiles.length > 1 ? '일괄 편집 및 하나의 PPT로 병합 중...' : '폴더에 순차적으로 적용 및 저장 중...')}</>
                    ) : (
                        <><Sparkles size={20} /> {mergeToOneFile && batchPptFiles.length > 1 ? '일괄 편집 및 하나의 PPT 파일로 병합 실행' : '저장할 폴더/위치 선택 및 일괄 편집 실행'}</>
                    )}
                </button>

                {pendingDownload && (
                    <div style={{
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        gap: '12px',
                        padding: '10px 14px',
                        borderRadius: '10px',
                        background: 'rgba(59, 130, 246, 0.1)',
                        border: '1px solid rgba(59, 130, 246, 0.35)',
                        flexWrap: 'wrap'
                    }}>
                        <span style={{ fontSize: '13px', color: 'var(--text-primary)', fontWeight: 500 }}>
                            생성된 결과 파일: <strong>{pendingDownload.fileName}</strong>
                        </span>
                        <button
                            type="button"
                            onClick={handleManualDownload}
                            style={{
                                display: 'flex',
                                alignItems: 'center',
                                gap: '6px',
                                padding: '7px 14px',
                                borderRadius: '8px',
                                border: 'none',
                                background: '#3b82f6',
                                color: 'white',
                                fontSize: '13px',
                                fontWeight: 700,
                                cursor: 'pointer'
                            }}
                        >
                            <Download size={15} /> 결과 파일 직접 다운로드
                        </button>
                    </div>
                )}

                {batchReport.length > 0 && (
                    <div className="animate-slide-up" style={{
                        marginTop: '4px',
                        background: 'rgba(255,255,255,0.02)',
                        border: '1px solid var(--panel-border)',
                        borderRadius: '12px',
                        padding: '16px',
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '12px'
                    }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', borderBottom: '1px solid var(--panel-border)', paddingBottom: '8px' }}>
                            <Info size={16} color="#a855f7" />
                            <span style={{ fontWeight: 700, fontSize: '14px', color: 'var(--text-primary)' }}>일괄 편집 세부 처리 결과 리포트</span>
                        </div>
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', maxHeight: '220px', overflowY: 'auto', paddingRight: '4px' }}>
                            {batchReport.map((rep, idx) => (
                                <div key={idx} style={{
                                    display: 'flex',
                                    flexDirection: 'column',
                                    gap: '6px',
                                    padding: '10px',
                                    borderRadius: '8px',
                                    background: rep.status === 'success' ? 'rgba(16, 185, 129, 0.05)' : 'rgba(239, 68, 68, 0.08)',
                                    borderLeft: `3px solid ${rep.status === 'success' ? '#10b981' : '#ef4444'}`
                                }}>
                                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                                        <span style={{ fontSize: '13px', fontWeight: 600, color: 'var(--text-primary)', wordBreak: 'break-all' }}>{rep.fileName}</span>
                                        <span style={{
                                            fontSize: '11px',
                                            fontWeight: 700,
                                            padding: '2px 6px',
                                            borderRadius: '4px',
                                            background: rep.status === 'success' ? 'rgba(16, 185, 129, 0.15)' : 'rgba(239, 68, 68, 0.15)',
                                            color: rep.status === 'success' ? '#10b981' : '#ef4444'
                                        }}>
                                            {rep.status === 'success' ? '수정 완료' : '오류 / 미저장'}
                                        </span>
                                    </div>
                                    <div style={{ fontSize: '12px', color: rep.status === 'success' ? 'var(--text-secondary)' : '#fca5a5', lineHeight: '1.4' }}>
                                        {rep.detail}
                                    </div>
                                </div>
                            ))}
                        </div>
                    </div>
                )}
            </div>

            <div style={{
                border: '1px solid var(--panel-border)',
                borderRadius: '12px', padding: '24px',
                background: 'rgba(255, 255, 255, 0.02)',
                display: 'flex', flexDirection: 'column', gap: '20px'
            }}>
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                        <Settings size={20} color="#a855f7" />
                        <h3 style={{ margin: 0, fontSize: '16px', color: 'var(--text-primary)' }}>2. 일괄 편집 옵션 설정</h3>
                    </div>
                    <button
                        type="button"
                        onClick={handleToggleAllOptions}
                        title={allOptionsEnabled ? '전체 옵션 해제' : '전체 옵션 선택'}
                        style={{
                            display: 'flex', alignItems: 'center', gap: '7px',
                            padding: '7px 14px', borderRadius: '8px', cursor: 'pointer',
                            background: allOptionsEnabled ? 'rgba(16, 185, 129, 0.15)' : 'rgba(168, 85, 247, 0.12)',
                            border: `1px solid ${allOptionsEnabled ? '#10b981' : '#a855f7'}`,
                            color: allOptionsEnabled ? '#10b981' : '#c084fc',
                            fontWeight: 700, fontSize: '13px',
                            transition: 'all 0.2s ease'
                        }}
                    >
                        {allOptionsEnabled
                            ? <><ToggleRight size={17} /> 전체 옵션 해제</>
                            : <><ToggleLeft size={17} /> 전체 옵션 선택</>
                        }
                    </button>
                </div>

                {/* 옵션 A: 단어 수정 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)' }}>
                    <div style={{ fontWeight: 600, fontSize: '14px', marginBottom: '8px', color: 'var(--text-primary)' }}>
                        옵션 A: 수정할 단어 규칙 입력 (선택)
                    </div>
                    <input
                        type="text"
                        placeholder="예: 어플리케이션(애플리케이션), 컬럼(칼럼)"
                        value={replaceRules}
                        onChange={(e) => setReplaceRules(e.target.value)}
                        style={{
                            width: '100%', padding: '12px 16px', borderRadius: '8px',
                            background: 'rgba(0,0,0,0.2)', border: '1px solid var(--panel-border)',
                            color: 'var(--text-primary)', fontSize: '14px', marginBottom: '8px'
                        }}
                    />
                    <div style={{ fontSize: '12.5px', color: 'var(--text-secondary)' }}>
                        형식: <code>기존단어(새로운단어)</code> (복수는 쉼표로 구분)
                    </div>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '6px', marginTop: '6px' }}>
                        <span style={{ display: 'inline-block', width: '6px', height: '6px', borderRadius: '50%', background: 'var(--success-color)' }}></span>
                        <span style={{ fontSize: '12px', color: 'var(--success-color)', fontWeight: 600 }}>브라우저 자동 영구보전 기능 적용됨</span>
                    </div>
                </div>

                {/* 옵션 B: 폰트 교체 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)' }}>
                    <div style={{ fontWeight: 600, fontSize: '14px', marginBottom: '8px', color: 'var(--text-primary)' }}>
                        옵션 B: 일괄 변경할 폰트 입력 (선택)
                    </div>
                    <input
                        type="text"
                        placeholder="예: Arial(KoPub돋움체 Bold), Calibri(Pretendard)"
                        value={fontRules}
                        onChange={(e) => setFontRules(e.target.value)}
                        style={{
                            width: '100%', padding: '12px 16px', borderRadius: '8px',
                            background: 'rgba(0,0,0,0.2)', border: '1px solid var(--panel-border)',
                            color: 'var(--text-primary)', fontSize: '14px', marginBottom: '8px'
                        }}
                    />
                    <div style={{ fontSize: '12.5px', color: 'var(--text-secondary)' }}>
                        형식: <code>기존폰트(변경폰트)</code> (복수는 쉼표로 구분)
                    </div>
                </div>

                {/* 옵션 C: 폰트 크기 변경 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)' }}>
                    <div style={{ fontWeight: 600, fontSize: '14px', marginBottom: '8px', color: 'var(--text-primary)' }}>
                        옵션 C: 변경할 폰트 크기 입력 (선택)
                    </div>
                    <input
                        type="text"
                        placeholder="예: 7.9(10.0), 12(14)"
                        value={fontSize}
                        onChange={(e) => setFontSize(e.target.value)}
                        style={{
                            width: '100%', padding: '12px 16px', borderRadius: '8px',
                            background: 'rgba(0,0,0,0.2)', border: '1px solid var(--panel-border)',
                            color: 'var(--text-primary)', fontSize: '14px', marginBottom: '8px'
                        }}
                    />
                    <div style={{ fontSize: '12.5px', color: 'var(--text-secondary)' }}>
                        형식: <code>기존크기(변경크기)</code> (단일 숫자 입력 시 전체 적용)
                    </div>

                    {/* 추가 옵션: 소수점 폰트 크기 반올림/올림 반영 및 작은 폰트 보정 (안쪽으로 인덴트하여 명확히 구분) */}
                    <div style={{
                        marginLeft: '28px',
                        marginTop: '12px',
                        padding: '14px 16px',
                        background: 'rgba(0, 0, 0, 0.22)',
                        borderRadius: '8px',
                        border: '1px solid var(--panel-border)',
                        borderLeft: '3px solid #a855f7',
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '12px'
                    }}>

                        {/* 작은 폰트 가독성 자동 보정 옵션 (슬라이드 전체: 표 및 텍스트 상자) */}
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                            <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontWeight: 600, fontSize: '13.5px', color: 'var(--text-primary)' }}>
                                <input
                                    type="checkbox"
                                    checked={optimizeTableFont}
                                    onChange={(e) => setOptimizeTableFont(e.target.checked)}
                                    style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#a855f7' }}
                                />
                                추가 옵션: 작은 폰트 가독성 자동 보정 ({optimizeTableFontThreshold || 8.5}pt 이하 ➔ {optimizeTableFontTargetSize || 10}pt 변경)
                            </label>

                            {optimizeTableFont && (
                                <div className="animate-slide-up" style={{ paddingLeft: '24px', display: 'flex', flexDirection: 'column', gap: '8px', marginTop: '2px' }}>
                                    <div style={{ display: 'flex', alignItems: 'center', gap: '16px', flexWrap: 'wrap', fontSize: '13px', color: 'var(--text-primary)' }}>
                                        {/* 보정 기준 */}
                                        <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                                            <span style={{ fontWeight: 600, color: 'var(--text-secondary)' }}>보정 기준:</span>
                                            <input
                                                type="number"
                                                step="0.5"
                                                min="1"
                                                max="72"
                                                value={optimizeTableFontThreshold}
                                                onChange={(e) => setOptimizeTableFontThreshold(e.target.value)}
                                                placeholder="8.5"
                                                style={{
                                                    width: '65px',
                                                    padding: '4px 8px',
                                                    borderRadius: '6px',
                                                    border: '1px solid var(--panel-border)',
                                                    background: 'var(--bg-primary)',
                                                    color: 'var(--text-primary)',
                                                    fontSize: '13px',
                                                    fontWeight: 700,
                                                    textAlign: 'center'
                                                }}
                                            />
                                            <span style={{ color: 'var(--text-secondary)' }}>pt 이하 ➔</span>
                                        </div>

                                        {/* 변경할 폰트 크기 */}
                                        <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                                            <span style={{ fontWeight: 600, color: 'var(--text-primary)' }}>변경할 폰트 크기:</span>
                                            <input
                                                type="number"
                                                step="0.5"
                                                min="1"
                                                max="72"
                                                value={optimizeTableFontTargetSize}
                                                onChange={(e) => setOptimizeTableFontTargetSize(e.target.value)}
                                                placeholder="10"
                                                style={{
                                                    width: '65px',
                                                    padding: '4px 8px',
                                                    borderRadius: '6px',
                                                    border: '1px solid var(--accent-purple, #a855f7)',
                                                    background: 'var(--bg-primary)',
                                                    color: 'var(--text-primary)',
                                                    fontSize: '13px',
                                                    fontWeight: 700,
                                                    textAlign: 'center'
                                                }}
                                            />
                                            <span style={{ color: 'var(--text-primary)', fontWeight: 700 }}>pt</span>
                                        </div>

                                        {/* 적용 대상 범위: 전체(표 + 텍스트 상자) vs 표만 */}
                                        <div style={{ display: 'flex', alignItems: 'center', gap: '10px', marginLeft: '6px' }}>
                                            <span style={{ color: 'var(--text-secondary)', fontSize: '12px', fontWeight: 600 }}>적용 대상:</span>
                                            <label style={{ display: 'flex', alignItems: 'center', gap: '4px', cursor: 'pointer', fontSize: '12.5px', color: 'var(--text-primary)' }}>
                                                <input
                                                    type="radio"
                                                    name="optimizeSmallFontScope"
                                                    value="all"
                                                    checked={optimizeSmallFontScope === 'all'}
                                                    onChange={() => setOptimizeSmallFontScope('all')}
                                                    style={{ cursor: 'pointer', accentColor: '#a855f7' }}
                                                />
                                                <strong>슬라이드 전체 (표 + 텍스트 상자)</strong>
                                            </label>
                                            <label style={{ display: 'flex', alignItems: 'center', gap: '4px', cursor: 'pointer', fontSize: '12.5px', color: 'var(--text-secondary)' }}>
                                                <input
                                                    type="radio"
                                                    name="optimizeSmallFontScope"
                                                    value="table"
                                                    checked={optimizeSmallFontScope === 'table'}
                                                    onChange={() => setOptimizeSmallFontScope('table')}
                                                    style={{ cursor: 'pointer', accentColor: '#a855f7' }}
                                                />
                                                <span>표(테이블)만</span>
                                            </label>
                                        </div>
                                    </div>

                                    <div style={{ fontSize: '12.5px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                                        💡 {optimizeSmallFontScope === 'all' ? '슬라이드 전체의 모든 텍스트 상자 및 표(테이블)에서' : '표(테이블) 내부에서'} 너무 작게 축소된 글씨({optimizeTableFontThreshold || 8.5}pt 이하)를 입력하신 권장 크기({optimizeTableFontTargetSize || 10}pt)로 일괄 변경합니다. (표 사이즈는 100% 유지)
                                    </div>
                                </div>
                            )}
                        </div>
                    </div>
                </div>

                {/* 옵션 D: 텍스트 디자인 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            type="checkbox"
                            checked={applyDesignChecked}
                            onChange={(e) => setApplyDesignChecked(e.target.checked)}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                        />
                        옵션 D: 텍스트 윤곽선 디자인 일괄 변경 적용(흰색 실선, 투명도 100%, 너비 0.75)
                    </label>

                    {applyDesignChecked && (
                        <div className="animate-slide-up" style={{ paddingLeft: '28px', display: 'flex', flexDirection: 'column', gap: '8px' }}>
                            <input
                                type="text"
                                placeholder="특정 단어가 포함된 텍스트 박스만 변경할 경우 입력 (비워두면 전체 적용)"
                                value={designTargetText}
                                onChange={(e) => setDesignTargetText(e.target.value)}
                                style={{
                                    width: '100%', padding: '10px 14px', borderRadius: '8px',
                                    background: 'rgba(0,0,0,0.2)', border: '1px solid var(--panel-border)',
                                    color: 'var(--text-primary)', fontSize: '13.5px'
                                }}
                            />
                        </div>
                    )}
                </div>

                {/* 옵션 E: 테이블 표준 디자인 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            type="checkbox"
                            checked={applyTableDesignChecked}
                            onChange={(e) => {
                                const checked = e.target.checked;
                                setApplyTableDesignChecked(checked);
                                if (checked) {
                                    setApplyFirstRowHeaderStyle(true);
                                    setApplyFirstColHeaderStyle(true);
                                }
                            }}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                        />
                        옵션 E: 테이블(표) 표준 디자인 일괄 변경 적용
                    </label>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 모든 표 테두리 실선 0.5pt (#7F7F7F)가 기본 적용되며, 첫 행 및 첫 열의 특별 포맷팅을 하위 옵션으로 선택 제어할 수 있습니다.
                    </div>

                    <div style={{
                        marginLeft: '28px',
                        padding: '14px 16px',
                        background: 'rgba(0, 0, 0, 0.22)',
                        borderRadius: '8px',
                        border: '1px solid var(--panel-border)',
                        borderLeft: '3px solid ' + (applyTableDesignChecked ? '#a855f7' : 'rgba(255, 255, 255, 0.15)'),
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '12px',
                        marginTop: '8px',
                        opacity: applyTableDesignChecked ? 1 : 0.45,
                        pointerEvents: applyTableDesignChecked ? 'auto' : 'none',
                        transition: 'all 0.3s ease'
                    }}>
                        {/* 하위 1: 첫 번째 행(헤더) 특별 포맷팅 */}
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '8px' }}>
                                <label style={{
                                    display: 'flex',
                                    alignItems: 'center',
                                    gap: '8px',
                                    cursor: applyTableDesignChecked ? 'pointer' : 'not-allowed',
                                    fontSize: '13px',
                                    color: applyTableDesignChecked ? 'var(--text-primary)' : 'var(--text-muted)',
                                    fontWeight: 600
                                }}>
                                    <input
                                        type="checkbox"
                                        checked={applyFirstRowHeaderStyle}
                                        disabled={!applyTableDesignChecked}
                                        onChange={(e) => setApplyFirstRowHeaderStyle(e.target.checked)}
                                        style={{
                                            width: '16px',
                                            height: '16px',
                                            cursor: applyTableDesignChecked ? 'pointer' : 'not-allowed',
                                            accentColor: '#a855f7'
                                        }}
                                    />
                                    첫 번째 행(헤더) 특별 포맷팅 적용
                                </label>

                                {applyFirstRowHeaderStyle && applyTableDesignChecked && (
                                    <div style={{ display: 'flex', alignItems: 'center', gap: '6px', paddingLeft: '24px' }}>
                                        <span style={{ fontSize: '12px', color: 'var(--text-secondary)' }}>헤더 폰트 크기:</span>
                                        <select
                                            value={tableHeaderFontSize}
                                            onChange={(e) => setTableHeaderFontSize(e.target.value)}
                                            style={{
                                                padding: '4px 8px', borderRadius: '6px',
                                                background: 'rgba(0,0,0,0.3)', border: '1px solid var(--panel-border)',
                                                color: 'var(--text-primary)', fontSize: '12.5px', fontWeight: 600,
                                                cursor: 'pointer'
                                            }}
                                        >
                                            <option value="9">9 pt</option>
                                            <option value="9.5">9.5 pt</option>
                                            <option value="10">10 pt</option>
                                            <option value="10.5">10.5 pt</option>
                                            <option value="11">11 pt (기본)</option>
                                            <option value="11.5">11.5 pt</option>
                                            <option value="12">12 pt</option>
                                            <option value="13">13 pt</option>
                                            <option value="14">14 pt</option>
                                        </select>
                                    </div>
                                )}
                            </div>
                            <div style={{ fontSize: '12px', color: 'var(--text-muted)', lineHeight: '1.4', paddingLeft: '24px' }}>
                                (첫 행 배경 RGB(0,114,186), 글자 흰색 {tableHeaderFontSize}pt KoPub돋움체 Bold, 가운데 정렬, 첫 행 내부 실선 흰색 적용)
                            </div>

                            {/* 하위 1-1: 1개 행으로 된 표는 첫 행 헤더 특별 포맷팅 제외 */}
                            {applyFirstRowHeaderStyle && (
                                <div style={{ paddingLeft: '24px', marginTop: '4px', display: 'flex', flexDirection: 'column', gap: '2px' }}>
                                    <label style={{
                                        display: 'flex',
                                        alignItems: 'center',
                                        gap: '8px',
                                        cursor: applyTableDesignChecked ? 'pointer' : 'not-allowed',
                                        fontSize: '12.5px',
                                        color: applyTableDesignChecked ? 'var(--text-primary)' : 'var(--text-muted)',
                                        fontWeight: 600
                                    }}>
                                        <input
                                            type="checkbox"
                                            checked={excludeSingleRowHeaderStyle}
                                            disabled={!applyTableDesignChecked || !applyFirstRowHeaderStyle}
                                            onChange={(e) => setExcludeSingleRowHeaderStyle(e.target.checked)}
                                            style={{
                                                width: '15px',
                                                height: '15px',
                                                cursor: (applyTableDesignChecked && applyFirstRowHeaderStyle) ? 'pointer' : 'not-allowed',
                                                accentColor: '#a855f7'
                                            }}
                                        />
                                        1개 행으로 된 표는 첫 행 특별 포맷팅 제외
                                    </label>
                                    <div style={{ fontSize: '11.5px', color: 'var(--text-muted)', paddingLeft: '23px', lineHeight: '1.3' }}>
                                        (표가 단 1개의 행으로만 구성된 경우, 헤더 파란색 배경 및 흰색 글씨를 적용하지 않고 본문 서식으로 유지합니다.)
                                    </div>
                                </div>
                            )}
                        </div>

                        {/* 하위 2: 첫 번째 열(구분열) 특별 포맷팅 */}
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '8px' }}>
                                <label style={{
                                    display: 'flex',
                                    alignItems: 'center',
                                    gap: '8px',
                                    cursor: applyTableDesignChecked ? 'pointer' : 'not-allowed',
                                    fontSize: '13px',
                                    color: applyTableDesignChecked ? 'var(--text-primary)' : 'var(--text-muted)',
                                    fontWeight: 600
                                }}>
                                    <input
                                        type="checkbox"
                                        checked={applyFirstColHeaderStyle}
                                        disabled={!applyTableDesignChecked}
                                        onChange={(e) => setApplyFirstColHeaderStyle(e.target.checked)}
                                        style={{
                                            width: '16px',
                                            height: '16px',
                                            cursor: applyTableDesignChecked ? 'pointer' : 'not-allowed',
                                            accentColor: '#a855f7'
                                        }}
                                    />
                                    첫 번째 열(구분열) 특별 포맷팅 적용 (2번째 행부터 적용)
                                </label>

                                {applyFirstColHeaderStyle && applyTableDesignChecked && (
                                    <div style={{ display: 'flex', alignItems: 'center', gap: '6px', paddingLeft: '24px' }}>
                                        <span style={{ fontSize: '12px', color: 'var(--text-secondary)' }}>1열 폰트 크기:</span>
                                        <select
                                            value={tableFirstColFontSize}
                                            onChange={(e) => setTableFirstColFontSize(e.target.value)}
                                            style={{
                                                padding: '4px 8px', borderRadius: '6px',
                                                background: 'rgba(0,0,0,0.3)', border: '1px solid var(--panel-border)',
                                                color: 'var(--text-primary)', fontSize: '12.5px', fontWeight: 600,
                                                cursor: 'pointer'
                                            }}
                                        >
                                            <option value="8">8 pt</option>
                                            <option value="8.5">8.5 pt</option>
                                            <option value="9">9 pt</option>
                                            <option value="9.5">9.5 pt</option>
                                            <option value="10">10 pt (가독성 권장)</option>
                                            <option value="10.5">10.5 pt</option>
                                            <option value="11">11 pt</option>
                                            <option value="12">12 pt</option>
                                        </select>
                                    </div>
                                )}
                            </div>
                            <div style={{ fontSize: '12px', color: 'var(--text-muted)', lineHeight: '1.4', paddingLeft: '24px' }}>
                                (첫 열 2번째 행부터 배경 #F2F2F2, 글자 검은색 {tableFirstColFontSize}pt KoPub돋움체 Bold, 가운데 정렬)
                            </div>
                        </div>

                        {/* 하위 3: 표 본문(데이터 셀) 가독성 폰트 크기 자동 조정 */}
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '8px' }}>
                                <label style={{
                                    display: 'flex',
                                    alignItems: 'center',
                                    gap: '8px',
                                    cursor: applyTableDesignChecked ? 'pointer' : 'not-allowed',
                                    fontSize: '13px',
                                    color: applyTableDesignChecked ? 'var(--text-primary)' : 'var(--text-muted)',
                                    fontWeight: 600
                                }}>
                                    <input
                                        type="checkbox"
                                        checked={applyTableBodyStyle}
                                        disabled={!applyTableDesignChecked}
                                        onChange={(e) => setApplyTableBodyStyle(e.target.checked)}
                                        style={{
                                            width: '16px',
                                            height: '16px',
                                            cursor: applyTableDesignChecked ? 'pointer' : 'not-allowed',
                                            accentColor: '#a855f7'
                                        }}
                                    />
                                    표 본문(데이터 셀) 가독성 폰트 크기 자동 조정 (표 크기 유지)
                                </label>
                                
                                {applyTableBodyStyle && applyTableDesignChecked && (
                                    <div style={{ display: 'flex', alignItems: 'center', gap: '6px', paddingLeft: '24px' }}>
                                        <span style={{ fontSize: '12px', color: 'var(--text-secondary)' }}>본문 폰트 크기:</span>
                                        <select
                                            value={tableBodyFontSize}
                                            onChange={(e) => setTableBodyFontSize(e.target.value)}
                                            style={{
                                                padding: '4px 8px', borderRadius: '6px',
                                                background: 'rgba(0,0,0,0.3)', border: '1px solid var(--panel-border)',
                                                color: 'var(--text-primary)', fontSize: '12.5px', fontWeight: 600,
                                                cursor: 'pointer'
                                            }}
                                        >
                                            <option value="9">9 pt</option>
                                            <option value="9.5">9.5 pt</option>
                                            <option value="10">10 pt (가독성 권장)</option>
                                            <option value="10.5">10.5 pt</option>
                                            <option value="11">11 pt</option>
                                            <option value="12">12 pt</option>
                                        </select>
                                    </div>
                                )}
                            </div>
                            <div style={{ fontSize: '12px', color: 'var(--text-muted)', lineHeight: '1.4', paddingLeft: '24px' }}>
                                (표의 너비와 행 높이는 유지하면서, 셀에 비해 너무 작게 들어간 글자(7~8pt)를 지정한 폰트 크기로 시원하게 확대합니다.)
                            </div>
                        </div>
                    </div>
                </div>

                {/* 옵션 F: 특수문자 일괄 변경 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            id="checkbox-option-f"
                            type="checkbox"
                            checked={applySpecialCharClean}
                            onChange={(e) => setApplySpecialCharClean(e.target.checked)}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                        />
                        옵션 F: 특수문자 일괄 변경 기능 적용
                    </label>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 PPT 본문 텍스트 내 Non-Breaking Space(줄바꿈 없는 공백)와 중간점(·, •, - 등)을 정제합니다.
                    </div>

                    <div style={{
                        marginLeft: '28px',
                        padding: '14px 16px',
                        background: 'rgba(0, 0, 0, 0.22)',
                        borderRadius: '8px',
                        border: '1px solid var(--panel-border)',
                        borderLeft: '3px solid ' + (applySpecialCharClean ? '#a855f7' : 'rgba(255, 255, 255, 0.15)'),
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '12px',
                        marginTop: '8px',
                        opacity: applySpecialCharClean ? 1 : 0.45,
                        pointerEvents: applySpecialCharClean ? 'auto' : 'none',
                        transition: 'all 0.3s ease'
                    }}>
                        <label style={{
                            display: 'flex',
                            alignItems: 'center',
                            gap: '8px',
                            cursor: applySpecialCharClean ? 'pointer' : 'not-allowed',
                            fontSize: '13px',
                            color: applySpecialCharClean ? 'var(--text-primary)' : 'var(--text-muted)',
                            fontWeight: 600
                        }}>
                            <input
                                type="checkbox"
                                checked={replaceNbs}
                                disabled={!applySpecialCharClean}
                                onChange={(e) => setReplaceNbs(e.target.checked)}
                                style={{
                                    width: '16px',
                                    height: '16px',
                                    cursor: applySpecialCharClean ? 'pointer' : 'not-allowed',
                                    accentColor: '#a855f7'
                                }}
                            />
                            줄바꿈 없는 공백 (Non-Breaking Space, \xa0) 일반 공백으로 변환
                        </label>

                        <label style={{
                            display: 'flex',
                            alignItems: 'center',
                            gap: '8px',
                            cursor: applySpecialCharClean ? 'pointer' : 'not-allowed',
                            fontSize: '13px',
                            color: applySpecialCharClean ? 'var(--text-primary)' : 'var(--text-muted)',
                            fontWeight: 600
                        }}>
                            <input
                                type="checkbox"
                                checked={unifyBullets}
                                disabled={!applySpecialCharClean}
                                onChange={(e) => setUnifyBullets(e.target.checked)}
                                style={{
                                    width: '16px',
                                    height: '16px',
                                    cursor: applySpecialCharClean ? 'pointer' : 'not-allowed',
                                    accentColor: '#a855f7'
                                }}
                            />
                            중간점 혼용 (· vs • vs -)을 •로 통일 (텍스트 내부의 구분용)
                        </label>

                        <label style={{
                            display: 'flex',
                            alignItems: 'center',
                            gap: '8px',
                            cursor: applySpecialCharClean ? 'pointer' : 'not-allowed',
                            fontSize: '13px',
                            color: applySpecialCharClean ? 'var(--text-primary)' : 'var(--text-muted)',
                            fontWeight: 600
                        }}>
                            <input
                                id="checkbox-clean-vt"
                                type="checkbox"
                                checked={clean_vertical_tab}
                                disabled={!applySpecialCharClean}
                                onChange={(e) => set_clean_vertical_tab(e.target.checked)}
                                style={{
                                    width: '16px',
                                    height: '16px',
                                    cursor: applySpecialCharClean ? 'pointer' : 'not-allowed',
                                    accentColor: '#a855f7'
                                }}
                            />
                            세로 탭(Vertical Tab) 품질검토 오류 수정 (\v → \n 변환)
                        </label>
                    </div>
                </div>

                {/* 옵션 G: 동일 제목 일련번호 추가 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            id="checkbox-option-g"
                            type="checkbox"
                            checked={add_title_page_numbers}
                            onChange={(e) => set_add_title_page_numbers(e.target.checked)}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                        />
                        옵션 G: 동일 제목 슬라이드 일련번호(페이지 수) 자동 추가
                    </label>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 PPT 상단 제목이 동일하게 여러 장 연속될 경우, 자동으로 제목 뒤에 일련번호를 주입합니다.<br />
                        <span style={{ color: 'var(--accent-blue)', fontWeight: 'bold' }}>예: "2.1 예시 제목"이 10장 연속 시 ➜ "2.1 예시 제목 (1/10)" ... "2.1 예시 제목 (10/10)"</span>
                    </div>

                    {/* 하위 옵션: 괄호 앞 공백 추가 */}
                    <div style={{
                        marginLeft: '28px',
                        padding: '12px 16px',
                        background: 'rgba(0, 0, 0, 0.22)',
                        borderRadius: '8px',
                        border: '1px solid var(--panel-border)',
                        borderLeft: '3px solid ' + (add_title_page_numbers ? '#a855f7' : 'rgba(255, 255, 255, 0.15)'),
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '8px',
                        marginTop: '8px',
                        opacity: add_title_page_numbers ? 1 : 0.45,
                        pointerEvents: add_title_page_numbers ? 'auto' : 'none',
                        transition: 'all 0.3s ease'
                    }}>
                        <label style={{
                            display: 'flex',
                            alignItems: 'center',
                            gap: '8px',
                            cursor: 'pointer',
                            fontSize: '13px',
                            color: 'var(--text-primary)',
                            fontWeight: 600
                        }}>
                            <input
                                type="checkbox"
                                checked={add_space_before_parenthesis}
                                onChange={(e) => set_add_space_before_parenthesis(e.target.checked)}
                                style={{
                                    width: '16px',
                                    height: '16px',
                                    cursor: 'pointer',
                                    accentColor: '#a855f7'
                                }}
                            />
                            제목 뒷부분 괄호 기호 앞에 공백(스페이스) 추가
                        </label>
                        <div style={{ fontSize: '12px', color: 'var(--text-muted)', lineHeight: '1.4', paddingLeft: '24px' }}>
                            (예: "2.1 예시 제목(1/2)" ➜ <span style={{ color: 'var(--accent-blue)', fontWeight: 'bold' }}>"2.1 예시 제목 (1/2)"</span>로 자동 스페이스 보정)
                        </div>

                        <label style={{
                            display: 'flex',
                            alignItems: 'center',
                            gap: '8px',
                            cursor: 'pointer',
                            fontSize: '13px',
                            color: 'var(--text-primary)',
                            fontWeight: 600,
                            marginTop: '4px'
                        }}>
                            <input
                                id="checkbox-fix-title-numbering"
                                type="checkbox"
                                checked={fix_title_numbering}
                                onChange={(e) => set_fix_title_numbering(e.target.checked)}
                                style={{
                                    width: '16px',
                                    height: '16px',
                                    cursor: 'pointer',
                                    accentColor: '#a855f7'
                                }}
                            />
                            상단 넘버링 분석 및 오류 자동 수정 (장·절·항 순차성 단절 및 기존 (1/N) 오표기 교정)
                        </label>
                        <div style={{ fontSize: '12px', color: 'var(--text-muted)', lineHeight: '1.4', paddingLeft: '24px' }}>
                            1레벨(대주제) ➜ 2레벨(중분류) ➜ 3레벨(소분류) 계층 번호 불일치/순차성 단절 및 어긋난 <span style={{ color: 'var(--accent-blue)', fontWeight: 'bold' }}>(1/N)</span> 번호를 자동으로 교정합니다.
                        </div>
                    </div>
                </div>

                {/* 옵션 H: 글자 색상 일괄 매핑 변경 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <div style={{ fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        옵션 H: 글자 색상 일괄 매핑 변경 (선택)
                    </div>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                        <textarea
                            id="input-textcolor-rules"
                            value={textColorRules}
                            onChange={(e) => setTextColorRules(e.target.value)}
                            placeholder="기존색상(변경할색상) 형식으로 입력하세요.&#10;예: rgb(255,0,0)(rgb(0,0,255)) 또는 255,0,0(0,0,255)"
                            style={{
                                width: '100%', height: '56px', padding: '10px 12px',
                                background: 'rgba(0,0,0,0.2)', border: '1px solid var(--panel-border)',
                                borderRadius: '6px', color: 'var(--text-primary)', fontSize: '13px',
                                fontFamily: 'monospace', resize: 'vertical', outline: 'none',
                                lineHeight: '1.5'
                            }}
                        />
                        <div style={{ fontSize: '12.5px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                            💡 PPT 내 텍스트의 글자 색상을 찾아 일괄 변경합니다. 다중 규칙은 **줄바꿈(엔터)** 또는 **세미콜론(<code>;</code>)**으로 구분합니다.<br />
                            <span style={{ color: 'var(--accent-blue)', fontWeight: 700 }}>형식: rgb(255,0,0)(rgb(0,0,255)) 또는 255,0,0(0,0,255)</span>
                        </div>
                        
                    </div>
                </div>

                {/* 옵션 I: 단락 한글 단어 잘림 방지 (Hangul Word Wrap) */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            id="checkbox-option-i"
                            type="checkbox"
                            checked={preventWordWrap}
                            onChange={(e) => setPreventWordWrap(e.target.checked)}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                        />
                        옵션 I: 단락 한글 단어 잘림 방지 (Hangul Word Wrap) 적용
                    </label>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 글자 끝에서 단어가 뚝 끊겨서 줄바꿈되는 현상을 해결합니다. 한글 단어가 온전한 상태로 가독성 높게 다음 줄로 정렬됩니다.
                    </div>
                    
                </div>

                {/* 옵션 J: 대체 텍스트 일괄 제거 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            id="checkbox-option-j"
                            type="checkbox"
                            checked={clearAltText}
                            onChange={(e) => setClearAltText(e.target.checked)}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                        />
                        옵션 J: 개체(도형, 이미지 등)의 대체 텍스트 일괄 제거 적용
                    </label>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 PPTX 파일 내의 이미지, 도형, 표 등 모든 개체에 설정된 대체 텍스트 제목 및 설명(descr, title)을 일괄 삭제합니다.
                    </div>
                </div>

                {/* 옵션 K: 언어 태그/맞춤법 오류 표시 보정 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            id="checkbox-option-k"
                            type="checkbox"
                            checked={fixLangErrFlags}
                            onChange={(e) => setFixLangErrFlags(e.target.checked)}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                        />
                        옵션 K: 언어 태그/맞춤법 오류 표시 보정
                    </label>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 한글 텍스트가 영어(en-US)로 잘못 태깅되어 PowerPoint 맞춤법 검사기가 빨간 밑줄로 표시하는 오탐을 제거합니다. 한글이 포함된 텍스트런의 언어 태그를 ko-KR로 보정하고, 저장된 맞춤법 오류 표시(err) 플래그를 모두 지웁니다.
                    </div>
                </div>

                {/* 옵션 L: 슬라이드 노트 일괄 삭제 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            id="checkbox-option-l"
                            type="checkbox"
                            checked={clearSpeakerNotes}
                            onChange={(e) => setClearSpeakerNotes(e.target.checked)}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                        />
                        옵션 L: 슬라이드 노트(발표자 메모) 내용 일괄 삭제 적용
                    </label>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 PPT 파일 내 모든 슬라이드에 작성된 발표자 노트(슬라이드 노트) 내용을 일괄 삭제하여 문서를 정제합니다. 외부 제출용 또는 배포용 자료에서 비공개 메모를 안전하게 제거할 때 유용합니다.
                    </div>
                </div>

                {/* 옵션 M: 입력된 파일 순서로 슬라이드 시작 번호 순차 지정 (연속 번호 부여) */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '8px' }}>
                        <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                            <input
                                id="checkbox-option-m"
                                type="checkbox"
                                checked={applySequentialSlideNum}
                                onChange={(e) => setApplySequentialSlideNum(e.target.checked)}
                                style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                            />
                            옵션 M: 입력된 파일 순서로 슬라이드 시작 번호 순차 지정 (연속 번호 부여)
                        </label>
                        {applySequentialSlideNum && (
                            <div style={{ display: 'flex', alignItems: 'center', gap: '6px', marginLeft: '28px' }}>
                                <span style={{ fontSize: '13px', color: 'var(--text-secondary)', fontWeight: 500 }}>첫 파일 시작 번호:</span>
                                <input
                                    type="number"
                                    min="0"
                                    max="9999"
                                    value={initialFirstSlideNum}
                                    onChange={(e) => setInitialFirstSlideNum(Math.max(0, parseInt(e.target.value, 10) || 0))}
                                    style={{
                                        width: '70px',
                                        padding: '4px 8px',
                                        fontSize: '13px',
                                        fontWeight: 700,
                                        textAlign: 'center',
                                        color: 'var(--text-primary)',
                                        background: 'var(--bg-primary)',
                                        border: '1px solid var(--panel-border)',
                                        borderRadius: '6px'
                                    }}
                                />
                                <span style={{ fontSize: '12px', color: 'var(--text-muted)' }}>페이지</span>
                            </div>
                        )}
                    </div>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 여러 개의 PPT 파일을 업로드했을 때, <strong>입력된 파일 순서대로 앞 파일의 마지막 페이지 번호 다음 번호를 다음 파일의 슬라이드 시작 번호(firstSlideNum)로 자동 지정</strong>합니다.<br/>
                        <span style={{ color: 'var(--accent-blue)', fontSize: '12px' }}>예: 1번째 파일(4장) ➔ 1~4페이지 종료 시, 2번째 파일은 자동으로 5페이지부터 시작 (5~N페이지)</span>
                    </div>
                </div>

                {/* 옵션 N: 슬라이드 마스터 서식 다시 설정 자동화 (홈 > 다시 설정 & 상단 목차 텍스트 맞춤: 중간) */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            id="checkbox-option-p"
                            type="checkbox"
                            checked={applyFormatReset}
                            onChange={(e) => setApplyFormatReset(e.target.checked)}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                        />
                        옵션 N: 슬라이드 마스터 서식 다시 설정 자동화 (홈 ➔ 다시 설정 & 상단 목차 텍스트 맞춤: 중간)
                    </label>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 PowerPoint의 <strong>[홈] ➔ [슬라이드] ➔ [다시 설정]</strong> 기능을 일괄 자동화합니다. 각 슬라이드가 참조하는 슬라이드 레이아웃/마스터의 표준 서식(위치, 크기, 여백, 단락 정렬, 폰트 스타일)을 플레이스홀더에 1:1로 완전 동기화하며, 특히 <strong>슬라이드 상단의 목차·헤더·소분류 텍스트 상자의 텍스트 맞춤을 '중간(Middle, 세로 가운데 맞춤)'으로 일괄 설정</strong>합니다.<br/>
                        <span style={{ color: 'var(--accent-blue)', fontSize: '12px' }}>
                            수동으로 슬라이드마다 [홈] ➔ [다시 설정]을 누르지 않아도 슬라이드 마스터의 표준 서식과 상단 목차 세로 가운데 정렬이 한 번에 적용됩니다.
                        </span>
                    </div>
                </div>

                {/* 옵션 O: 글머리표 첫 줄 내어쓰기 간격 일괄 통일 (기본 0.24CM) */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            id="checkbox-option-o"
                            type="checkbox"
                            checked={applyBulletSpacing}
                            onChange={(e) => setApplyBulletSpacing(e.target.checked)}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#10b981' }}
                        />
                        옵션 O: 글머리표 첫 줄 내어쓰기 간격 일괄 통일 (기본 0.24CM)
                    </label>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 슬라이드 내 모든 글머리표(▪, •, -, 번호 등) 기호와 본문 첫 글자 사이의 간격 및 줄바꿈 내어쓰기를 지정한 크기(CM)로 일괄 통일합니다.
                    </div>

                    <div style={{
                        marginLeft: '28px',
                        padding: '14px 16px',
                        background: 'rgba(0, 0, 0, 0.22)',
                        borderRadius: '8px',
                        border: '1px solid var(--panel-border)',
                        borderLeft: '3px solid ' + (applyBulletSpacing ? '#10b981' : 'rgba(255, 255, 255, 0.15)'),
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '12px',
                        marginTop: '8px',
                        opacity: applyBulletSpacing ? 1 : 0.45,
                        pointerEvents: applyBulletSpacing ? 'auto' : 'none',
                        transition: 'all 0.3s ease'
                    }}>
                        {/* 첫 줄 내어쓰기 간격(Hanging Indent) 직접 지정 및 프리셋 */}
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                            <div style={{ display: 'flex', alignItems: 'center', gap: '10px', fontSize: '13px', flexWrap: 'wrap' }}>
                                <span style={{ fontWeight: 600, color: 'var(--text-primary)' }}>
                                    첫 줄 내어쓰기 간격:
                                </span>
                                <input
                                    type="number"
                                    min="0"
                                    max="5"
                                    step="0.01"
                                    value={bulletIndentCm}
                                    onChange={(e) => setBulletIndentCm(e.target.value)}
                                    disabled={!applyBulletSpacing}
                                    style={{
                                        width: '70px',
                                        padding: '4px 8px',
                                        borderRadius: '4px',
                                        border: '1px solid var(--panel-border)',
                                        background: 'var(--bg-primary)',
                                        color: 'var(--text-primary)',
                                        fontSize: '13px',
                                        textAlign: 'center',
                                        fontWeight: 600
                                    }}
                                />
                                <span style={{ fontWeight: 600, color: 'var(--text-primary)' }}>CM</span>
                                <span style={{ color: 'var(--text-muted)', fontSize: '12px' }}>
                                    (글머리표 기호와 본문 첫 글자 사이의 간격, 기본값: 0.24CM)
                                </span>
                            </div>

                            {/* 빠른 추천 프리셋 버튼 */}
                            <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap', paddingTop: '2px' }}>
                                <span style={{ fontSize: '12px', color: 'var(--text-secondary)', fontWeight: 600 }}>추천 간격:</span>
                                {['0.15', '0.20', '0.24', '0.30', '0.40', '0.50'].map((val) => (
                                    <button
                                        key={val}
                                        type="button"
                                        disabled={!applyBulletSpacing}
                                        onClick={() => setBulletIndentCm(val)}
                                        style={{
                                            padding: '2px 8px',
                                            borderRadius: '4px',
                                            border: '1px solid ' + (bulletIndentCm === val ? '#10b981' : 'var(--panel-border)'),
                                            background: bulletIndentCm === val ? 'rgba(16, 185, 129, 0.25)' : 'var(--bg-primary)',
                                            color: bulletIndentCm === val ? '#10b981' : 'var(--text-secondary)',
                                            fontSize: '11px',
                                            cursor: applyBulletSpacing ? 'pointer' : 'not-allowed',
                                            fontWeight: bulletIndentCm === val ? 700 : 500
                                        }}
                                    >
                                        {val} CM {val === '0.24' ? '(기본값)' : ''}
                                    </button>
                                ))}
                            </div>
                        </div>

                        {/* 하위 체크박스 1: 빈 단락 제거 */}
                        <label style={{
                            display: 'flex',
                            alignItems: 'center',
                            gap: '8px',
                            cursor: applyBulletSpacing ? 'pointer' : 'not-allowed',
                            fontSize: '13px',
                            color: applyBulletSpacing ? 'var(--text-primary)' : 'var(--text-muted)',
                            fontWeight: 600
                        }}>
                            <input
                                type="checkbox"
                                checked={removeEmptyParasInBullets}
                                disabled={!applyBulletSpacing}
                                onChange={(e) => setRemoveEmptyParasInBullets(e.target.checked)}
                                style={{ width: '16px', height: '16px', accentColor: '#10b981' }}
                            />
                            글머리표 사이의 불필요한 빈 줄(엔터 공백) 자동 제거 (아래로 떨어지는 벌어짐 방지)
                        </label>

                        {/* 하위 체크박스 2: 줄간격 통일 및 배율 선택 (1.0줄, 1.2줄, 1.5줄) */}
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                            <label style={{
                                display: 'flex',
                                alignItems: 'center',
                                gap: '8px',
                                cursor: applyBulletSpacing ? 'pointer' : 'not-allowed',
                                fontSize: '13px',
                                color: applyBulletSpacing ? 'var(--text-primary)' : 'var(--text-muted)',
                                fontWeight: 600
                            }}>
                                <input
                                    id="checkbox-unify-line-spacing"
                                    type="checkbox"
                                    checked={unifyBulletLineSpacing}
                                    disabled={!applyBulletSpacing}
                                    onChange={(e) => setUnifyBulletLineSpacing(e.target.checked)}
                                    style={{ width: '16px', height: '16px', accentColor: '#10b981' }}
                                />
                                글머리 단락 줄간격(Line Spacing) 일괄 균일화 (현재: {bulletLineSpacingVal}줄)
                            </label>

                            {unifyBulletLineSpacing && (
                                <div className="animate-slide-up" style={{ paddingLeft: '24px', display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                                    <span style={{ fontSize: '12px', color: 'var(--text-secondary)', fontWeight: 600 }}>줄간격 선택:</span>
                                    {[
                                        { val: '1.0', label: '1.0줄 (기본값)' },
                                        { val: '1.1', label: '1.1줄' },
                                        { val: '1.2', label: '1.2줄' },
                                        { val: '1.5', label: '1.5줄' }
                                    ].map((item) => (
                                        <button
                                            key={item.val}
                                            type="button"
                                            disabled={!applyBulletSpacing || !unifyBulletLineSpacing}
                                            onClick={() => setBulletLineSpacingVal(item.val)}
                                            style={{
                                                padding: '3px 10px',
                                                borderRadius: '5px',
                                                border: '1px solid ' + (bulletLineSpacingVal === item.val ? '#10b981' : 'var(--panel-border)'),
                                                background: bulletLineSpacingVal === item.val ? 'rgba(16, 185, 129, 0.25)' : 'var(--bg-primary)',
                                                color: bulletLineSpacingVal === item.val ? '#10b981' : 'var(--text-secondary)',
                                                fontSize: '12px',
                                                cursor: (applyBulletSpacing && unifyBulletLineSpacing) ? 'pointer' : 'not-allowed',
                                                fontWeight: bulletLineSpacingVal === item.val ? 700 : 500,
                                                display: 'flex',
                                                alignItems: 'center',
                                                gap: '5px',
                                                transition: 'all 0.15s ease'
                                            }}
                                        >
                                            <span style={{
                                                display: 'inline-block',
                                                width: '6px',
                                                height: '6px',
                                                borderRadius: '50%',
                                                background: bulletLineSpacingVal === item.val ? '#10b981' : 'transparent',
                                                border: '1px solid ' + (bulletLineSpacingVal === item.val ? '#10b981' : 'var(--text-muted)')
                                            }}></span>
                                            {item.label}
                                        </button>
                                    ))}
                                    <div style={{ display: 'flex', alignItems: 'center', gap: '4px', marginLeft: '4px' }}>
                                        <input
                                            type="number"
                                            min="0.5"
                                            max="3.0"
                                            step="0.1"
                                            value={bulletLineSpacingVal}
                                            onChange={(e) => setBulletLineSpacingVal(e.target.value)}
                                            disabled={!applyBulletSpacing || !unifyBulletLineSpacing}
                                            style={{
                                                width: '55px',
                                                padding: '2px 6px',
                                                borderRadius: '4px',
                                                border: '1px solid var(--panel-border)',
                                                background: 'var(--bg-primary)',
                                                color: 'var(--text-primary)',
                                                fontSize: '12px',
                                                textAlign: 'center',
                                                fontWeight: 600
                                            }}
                                        />
                                        <span style={{ fontSize: '12px', color: 'var(--text-secondary)' }}>줄</span>
                                    </div>
                                </div>
                            )}
                        </div>
                    </div>
                </div>

                {/* 옵션 P: 다중 PPT 파일을 하나의 통합 PPT 파일로 합치기 (병합) [최하단] */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            id="checkbox-option-n"
                            type="checkbox"
                            checked={mergeToOneFile}
                            onChange={(e) => setMergeToOneFile(e.target.checked)}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                        />
                        옵션 P: 다중 PPT 파일을 하나의 통합 PPT 파일로 합치기 (병합)
                    </label>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 여러 개의 PPT 파일을 일괄 수정한 뒤, <strong>순서대로 결합하여 1개의 PPTX 파일로 통합 저장</strong>합니다. (미선택 시 기본 개별 ZIP 압축 파일로 다운로드됩니다.)
                    </div>
                </div>

                {/* 옵션 Q: PPT 파일 정보(제목 · 만든이) 일괄 변경 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            id="checkbox-option-q"
                            type="checkbox"
                            checked={applyDocMetadata}
                            onChange={(e) => setApplyDocMetadata(e.target.checked)}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                        />
                        옵션 Q: PPT 파일 정보(제목 · 만든이) 일괄 변경
                    </label>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 PowerPoint <strong>[파일 ➔ 정보 ➔ 속성]</strong>에 저장되는 문서의 <strong>제목</strong>과 <strong>만든이(및 최종 수정한 사람)</strong> 메타데이터를 입력한 값으로 일괄 변경합니다. (비워둔 항목은 기존 값 유지)
                    </div>
                    <div style={{
                        marginLeft: '28px',
                        padding: '12px 16px',
                        background: 'rgba(0, 0, 0, 0.22)',
                        borderRadius: '8px',
                        border: '1px solid var(--panel-border)',
                        borderLeft: '3px solid ' + (applyDocMetadata ? '#a855f7' : 'rgba(255, 255, 255, 0.15)'),
                        display: 'grid',
                        gridTemplateColumns: 'repeat(auto-fit, minmax(240px, 1fr))',
                        gap: '12px',
                        opacity: applyDocMetadata ? 1 : 0.45,
                        pointerEvents: applyDocMetadata ? 'auto' : 'none',
                        transition: 'all 0.2s ease'
                    }}>
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                            <label htmlFor="input-doc-meta-title" style={{ fontSize: '12px', fontWeight: 600, color: 'var(--text-primary)' }}>
                                파일 정보 제목 (dc:title)
                            </label>
                            <input
                                id="input-doc-meta-title"
                                type="text"
                                value={docMetaTitle}
                                disabled={!applyDocMetadata}
                                onChange={(e) => {
                                    setDocMetaTitle(e.target.value);
                                    try { localStorage.setItem('ppt_doc_meta_title', e.target.value); } catch { /* ignore */ }
                                }}
                                placeholder="예: 공공의료 AI 정보화전략계획(ISP) 수립"
                                style={{
                                    padding: '8px 12px',
                                    borderRadius: '6px',
                                    border: '1px solid var(--panel-border)',
                                    background: 'var(--bg-primary)',
                                    color: 'var(--text-primary)',
                                    fontSize: '13px'
                                }}
                            />
                        </div>
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                            <label htmlFor="input-doc-meta-creator" style={{ fontSize: '12px', fontWeight: 600, color: 'var(--text-primary)' }}>
                                만든이 (dc:creator / 최종 수정한 사람)
                            </label>
                            <input
                                id="input-doc-meta-creator"
                                type="text"
                                value={docMetaCreator}
                                disabled={!applyDocMetadata}
                                onChange={(e) => {
                                    setDocMetaCreator(e.target.value);
                                    try { localStorage.setItem('ppt_doc_meta_creator', e.target.value); } catch { /* ignore */ }
                                }}
                                placeholder="예: ㈜한국아이티컨설팅"
                                style={{
                                    padding: '8px 12px',
                                    borderRadius: '6px',
                                    border: '1px solid var(--panel-border)',
                                    background: 'var(--bg-primary)',
                                    color: 'var(--text-primary)',
                                    fontSize: '13px'
                                }}
                            />
                        </div>
                    </div>
                </div>

                {/* 옵션 R: 그림 용량 줄이기 */}
                <div style={{ background: 'var(--bg-secondary)', padding: '16px', borderRadius: '8px', border: '1px solid var(--panel-border)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer', fontWeight: 600, fontSize: '14px', color: 'var(--text-primary)' }}>
                        <input
                            id="checkbox-option-r"
                            type="checkbox"
                            checked={applyImageCompress}
                            onChange={(e) => setApplyImageCompress(e.target.checked)}
                            style={{ width: '18px', height: '18px', cursor: 'pointer', accentColor: '#a855f7' }}
                        />
                        옵션 R: 그림 용량 줄이기 (슬라이드에 보이는 크기에 맞춰 그림 축소·재압축)
                    </label>
                    <div style={{ paddingLeft: '28px', fontSize: '13px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                        💡 다른 옵션으로 편집한 뒤 마지막에 <strong>그림만 보이는 크기에 맞춰 줄여</strong> 파일 용량을 낮춥니다. 글자·표·도형은 그대로이며, 줄여도 이득이 없는 그림은 손대지 않습니다.
                    </div>
                    <div style={{
                        marginLeft: '28px', display: 'flex', flexWrap: 'wrap', gap: '8px',
                        opacity: applyImageCompress ? 1 : 0.45, pointerEvents: applyImageCompress ? 'auto' : 'none', transition: 'all 0.2s ease'
                    }}>
                        {COMPRESS_PRESETS.map(p => (
                            <label key={p.id} title={p.desc} style={{
                                display: 'flex', alignItems: 'center', gap: '6px', fontSize: '13px', cursor: 'pointer', padding: '6px 10px', borderRadius: '6px',
                                border: '1px solid ' + (imageCompressPreset === p.id ? '#a855f7' : 'var(--panel-border)'),
                                background: imageCompressPreset === p.id ? 'rgba(168, 85, 247, 0.1)' : 'transparent', color: 'var(--text-primary)'
                            }}>
                                <input type="radio" name="batch-image-compress" id={`radio-compress-${p.id}`} checked={imageCompressPreset === p.id} disabled={!applyImageCompress}
                                    onChange={() => setImageCompressPreset(p.id)} style={{ accentColor: '#a855f7' }} />
                                {p.label}
                            </label>
                        ))}
                    </div>
                </div>

                {/* ── 하단 일괄 편집 실행 버튼 ── */}
                <div style={{ marginTop: '12px' }}>
                    <button
                        id="btn-batch-process-bottom"
                        className="interactive"
                        onClick={handleBatchProcess}
                        disabled={batchPptFiles.length === 0 || isProcessingBatch || !hasAnyOptionSelected}
                        style={{
                            width: '100%',
                            padding: '16px',
                            background: (batchPptFiles.length === 0 || isProcessingBatch || !hasAnyOptionSelected) ? 'rgba(255,255,255,0.05)' : 'linear-gradient(135deg, #a855f7, #3b82f6)',
                            color: (batchPptFiles.length === 0 || isProcessingBatch || !hasAnyOptionSelected) ? 'var(--text-muted)' : 'white',
                            border: 'none',
                            borderRadius: '12px',
                            fontSize: '16px',
                            fontWeight: 700,
                            cursor: (batchPptFiles.length === 0 || isProcessingBatch || !hasAnyOptionSelected) ? 'not-allowed' : 'pointer',
                            display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '10px',
                            boxShadow: (batchPptFiles.length === 0 || isProcessingBatch || !hasAnyOptionSelected) ? 'none' : '0 4px 14px rgba(168, 85, 247, 0.35)'
                        }}
                    >
                        {isProcessingBatch ? (
                            <><Loader2 size={20} className="animate-spin" /> {processingStep || (mergeToOneFile && batchPptFiles.length > 1 ? '일괄 편집 및 하나의 PPT로 병합 중...' : '폴더에 순차적으로 적용 및 저장 중...')}</>
                        ) : (
                            <><Sparkles size={20} /> {mergeToOneFile && batchPptFiles.length > 1 ? '일괄 편집 및 하나의 PPT 파일로 병합 실행' : '저장할 폴더/위치 선택 및 일괄 편집 실행'}</>
                        )}
                    </button>
                </div>
            </div>
        </div>
    );
}
