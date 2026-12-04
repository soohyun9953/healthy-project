import React, { useState, useRef, useEffect, useCallback } from 'react';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { extractStructuredFileContent } from '../utils/fileExtractor.js';
import { pptValidatorHistoryDB } from '../utils/pptValidatorHistoryDB.js';
import { 
  FileUp, 
  ShieldAlert, 
  CheckCircle2, 
  AlertTriangle, 
  Download, 
  RefreshCw, 
  FileSpreadsheet,
  AlertCircle,
  ChevronRight,
  HelpCircle,
  Info,
  Plus,
  Trash2,
  Sparkles,
  History,
  X
} from 'lucide-react';

// 오탈자 내장 사전 정의
const TYPO_DICTIONARY = {
  // 맞춤법 오류
  '역활': { correction: '역할', desc: '역할(役割)의 잘못된 표기입니다.', type: '맞춤법' },
  '되서': { correction: '돼서', desc: '되어서의 축약형인 돼서로 써야 합니다.', type: '맞춤법' },
  '바램': { correction: '바람', desc: '바라다에서 파생된 명사는 바람이 맞습니다.', type: '맞춤법' },
  '않하고': { correction: '안 하고', desc: '부정을 뜻하는 부사 안과 하다의 합성어인 안 하고가 맞습니다.', type: '맞춤법' },
  '몇일': { correction: '며칠', desc: '몇 일은 며칠의 잘못된 표기입니다.', type: '맞춤법' },
  '일일히': { correction: '일일이', desc: '일일이(하나씩 하나씩)가 표준어입니다.', type: '맞춤법' },
  '문안히': { correction: '무난히', desc: '무난히(별일 없이/어렵지 않게)가 문맥상 올바릅니다.', type: '맞춤법' },
  '어의없다': { correction: '어이없다', desc: '어처구니없다 또는 어이없다가 올바른 표기입니다.', type: '맞춤법' },
  '않돼': { correction: '안 돼', desc: '안 되어의 축약형인 안 돼가 표준 표기입니다.', type: '맞춤법' },
  '안돼다': { correction: '안되다', desc: '일이나 현상이 좋지 않게 흘러갈 때는 안되다가 표준어입니다.', type: '맞춤법' },
  '갯수': { correction: '개수', desc: '개수(個數)가 맞춤법에 부합하는 올바른 표기입니다.', type: '맞춤법' },
  '댓가': { correction: '대가', desc: '대가(代價)가 맞춤법에 부합하는 올바른 표기입니다. 사이시옷이 들어가지 않습니다.', type: '맞춤법' },
  '바꼈다': { correction: '바뀌었다', desc: '바뀌었다가 줄어든 말은 바뀌었다로 표기해야 합니다.', type: '맞춤법' },
  '가게부': { correction: '가계부', desc: '가계부(家計簿)가 올바른 표기입니다.', type: '맞춤법' },
  '금새': { correction: '금세', desc: '금세(금시에의 준말)가 올바른 맞춤법 표기입니다.', type: '맞춤법' },
  '희안하다': { correction: '희한하다', desc: '희한하다(稀罕-)가 올바른 표기입니다.', type: '맞춤법' },
  '설레임': { correction: '설렘', desc: '설레다의 명사형은 설렘이 올바른 맞춤법입니다.', type: '맞춤법' },
  '와부': { correction: '외부', desc: '외부(外部)의 오타 표기입니다.', type: '맞춤법' },
  '제사하다': { correction: '제시하다', desc: '비즈니스 제안 맥락상 제시하다의 오타 표기입니다.', type: '맞춤법' },
  '계발하다': { correction: '개발하다', desc: '소프트웨어 개발 맥락상 개발하다의 오타 표기입니다.', type: '맞춤법' },
  
  // 외래어 표기법 오류
  '아키텍쳐': { correction: '아키텍처', desc: '외래어 표기법에 의하면 아키텍처(Architecture)가 표준입니다.', type: '외래어 표기' },
  '컴퍼넌트': { correction: '컴포넌트', desc: '컴포넌트(Component)가 올바른 외래어 표기입니다.', type: '외래어 표기' },
  '데이타베이스': { correction: '데이터베이스', desc: '데이터베이스(Database)가 올바른 표준 외래어 표기입니다.', type: '외래어 표기' },
  '라이센스': { correction: '라이선스', desc: '라이선스(License)가 올바른 표준 외래어 표기입니다.', type: '외래어 표기' },
  '스케쥴': { correction: '스케줄', desc: '스케줄(Schedule)이 올바른 표준 외래어 표기입니다.', type: '외래어 표기' },
  '레포트': { correction: '리포트', desc: '리포트(Report)가 외래어 표기법에 부합합니다.', type: '외래어 표기' },
  '플렛폼': { correction: '플랫폼', desc: '플랫폼(Platform)이 표준 외래어 표기입니다.', type: '외래어 표기' },
  '디렉토리': { correction: '디렉터리', desc: '디렉터리(Directory)가 표준 외래어 표기입니다.', type: '외래어 표기' },
  '가테고리': { correction: '카테고리', desc: '카테고리(Category)가 올바른 표기입니다.', type: '외래어 표기' },
  '포퍼먼스': { correction: '퍼포먼스', desc: '퍼포먼스(Performance)가 올바른 외래어 표기입니다.', type: '외래어 표기' },
  '프로세씽': { correction: '프로세싱', desc: '프로세싱(Processing)이 올바른 외래어 표기입니다.', type: '외래어 표기' },
  '인터페이서': { correction: '인터페이스', desc: '인터페이스(Interface)가 표준 표기입니다.', type: '외래어 표기' },
  '코뮤니케이션': { correction: '커뮤니케이션', desc: '커뮤니케이션(Communication)이 올바른 외래어 표기입니다.', type: '외래어 표기' },
  '넷트웍': { correction: '네트워크', desc: '네트워크(Network)가 올바른 표준 외래어 표기입니다.', type: '외래어 표기' },
  '메세지': { correction: '메시지', desc: '메시지(Message)가 표준 외래어 표기법에 부합합니다.', type: '외래어 표기' },
  '네비게이션': { correction: '내비게이션', desc: '내비게이션(Navigation)이 표준 외래어 표기입니다.', type: '외래어 표기' },
  '카다로그': { correction: '카탈로그', desc: '카탈로그(Catalogue)가 올바른 표준 외래어 표기입니다.', type: '외래어 표기' },
  '심포지움': { correction: '심포지엄', desc: '심포지엄(Symposium)이 올바른 외래어 표기입니다.', type: '외래어 표기' },
  '컨퍼런스': { correction: '콘퍼런스', desc: '콘퍼런스(Conference)가 올바른 표준 외래어 표기입니다.', type: '외래어 표기' },
  
  // 비즈니스/용어 혼동 및 순화어
  '가이도라인': { correction: '가이드라인', desc: '가이드라인(Guideline)의 오타 표기입니다.', type: '순화어/비즈니스' },
  '임프라': { correction: '인프라', desc: '인프라(Infrastructure)의 오타 표기입니다.', type: '순화어/비즈니스' },
  '구비서류': { correction: '제출서류', desc: '구비서류는 제출서류 또는 갖춤서류로 순화하여 사용하는 것이 권장됩니다.', type: '순화어/비즈니스' },
  '시말서': { correction: '경위서', desc: '시말서는 경위서로 순화하여 쓰는 것이 비즈니스 표준에 가깝습니다.', type: '순화어/비즈니스' },
  '노하우': { correction: '비법/비결', desc: '노하우(Know-how) 대신 비법, 전문 비결 등으로 순화하여 사용하는 것이 권장됩니다.', type: '순화어/비즈니스' },
  '바이어': { correction: '구매자/거래처', desc: '바이어(Buyer) 대신 구매자 또는 거래처로 명시하는 것이 권장됩니다.', type: '순화어/비즈니스' },
  '옵티마이징': { correction: '최적화', desc: '외래어 용어 대신 순화어인 최적화를 권장합니다.', type: '순화어/비즈니스' },
  
};

// 오탈자 매칭 시 한국어 단어 경계 및 오탐 분석 헬퍼 함수 (스네이크 케이스 준수)
const validate_typo_match = (text, typo) => {
  let index = text.indexOf(typo);
  while (index !== -1) {
    const prev_char = index > 0 ? text[index - 1] : '';
    const next_char = index + typo.length < text.length ? text[index + typo.length] : '';

    const is_korean_or_alphanumeric = (char) => {
      if (!char) return false;
      return /[a-zA-Z0-9가-힣ㄱ-ㅎㅏ-ㅣ]/.test(char);
    };

    // 1. 앞 문자 검증: 매칭된 단어 바로 앞에 한글이나 알파벳/숫자가 연속해서 오면 다른 단어의 일부로 판단하여 제외
    // 예: '영역활성화'에서 '역활' 앞의 '영'
    let is_prev_valid = true;
    if (is_korean_or_alphanumeric(prev_char)) {
      is_prev_valid = false;
    }

    // 2. 뒤 문자 검증: 매칭된 단어 바로 뒤에 한글이나 알파벳/숫자가 오되, 조사인 경우는 매칭 허용
    // 한국어 조사의 대표적인 예: '이', '가', '을', '를', '은', '는', '에', '의', '도', '만', '과', '와', '로', '으로' 등
    // 단, 조사 뒤에 추가로 한글이 더 오면 조사 결합이 아닌 다른 단어의 일부일 확률이 높음 (예: '역활성화' -> '성', '화'가 추가로 붙음)
    let is_next_valid = true;
    if (is_korean_or_alphanumeric(next_char)) {
      const particle_regex = /^(이|가|을|를|은|는|에|의|도|만|과|와|로|로써|로서|으로|까지|부터|요|만)\b|^[.,;:!?()\s]/;
      const remaining_text = text.substring(index + typo.length);
      // 조사가 결합되었거나 바로 문장 부호/공백이 오는 경우라면 유효한 오탈자 매칭으로 봄
      if (!particle_regex.test(remaining_text)) {
        is_next_valid = false;
      }
    }

    if (is_prev_valid && is_next_valid) {
      return true;
    }

    index = text.indexOf(typo, index + 1);
  }
  return false;
};

// 한글 동사/형용사 어미 변화형을 자동으로 생성해 사전에 추가해주는 알고리즘 헬퍼 함수
const generate_conjugation_rules = (dict) => {
  const extended_dict = { ...dict };
  
  // 국어 어미 변화 정의 (하다 계열)
  const HADA_ENDINGS = [
    { suffix: '합니다', corr_suffix: '합니다' },
    { suffix: '하고', corr_suffix: '하고' },
    { suffix: '한', corr_suffix: '한' },
    { suffix: '할', corr_suffix: '할' },
    { suffix: '하며', corr_suffix: '하며' },
    { suffix: '하면', corr_suffix: '하면' },
    { suffix: '하므로', corr_suffix: '하므로' },
    { suffix: '하여', corr_suffix: '하여' },
    { suffix: '했다', corr_suffix: '했다' },
    { suffix: '했음', corr_suffix: '했음' },
    { suffix: '함', corr_suffix: '함' },
    { suffix: '하되', corr_suffix: '하되' },
    { suffix: '하는', corr_suffix: '하는' },
    { suffix: '하신', corr_suffix: '하신' }
  ];

  // 되다 계열 어미 변화 정의
  const DOEDA_ENDINGS = [
    { suffix: '됩니다', corr_suffix: '됩니다' },
    { suffix: '되고', corr_suffix: '되고' },
    { suffix: '된', corr_suffix: '된' },
    { suffix: '될', corr_suffix: '될' },
    { suffix: '되며', corr_suffix: '되며' },
    { suffix: '되면', corr_suffix: '되면' },
    { suffix: '되므로', corr_suffix: '되므로' },
    { suffix: '되어', corr_suffix: '되어' },
    { suffix: '됐다', corr_suffix: '됐다' },
    { suffix: '됐음', corr_suffix: '됐음' },
    { suffix: '됨', corr_suffix: '됨' },
    { suffix: '되되', corr_suffix: '되되' },
    { suffix: '되는', corr_suffix: '되는' }
  ];

  Object.keys(dict).forEach(key => {
    const item = dict[key];
    
    // 1. ~하다 계열 파생
    if (key.endsWith('하다') && item.correction.endsWith('하다')) {
      const typo_stem = key.substring(0, key.length - 2); // '제사'
      const corr_stem = item.correction.substring(0, item.correction.length - 2); // '제시'
      
      HADA_ENDINGS.forEach(ending => {
        const derived_typo = typo_stem + ending.suffix;
        const derived_corr = corr_stem + ending.corr_suffix;
        if (!extended_dict[derived_typo]) {
          extended_dict[derived_typo] = {
            correction: derived_corr,
            desc: `어미 변화 규칙: [${key} ➜ ${item.correction}]의 파생형 오류입니다.`,
            type: item.type
          };
        }
      });
    }

    // 2. ~되다 계열 파생
    if (key.endsWith('되다') && item.correction.endsWith('되다')) {
      const typo_stem = key.substring(0, key.length - 2);
      const corr_stem = item.correction.substring(0, item.correction.length - 2);
      
      DOEDA_ENDINGS.forEach(ending => {
        const derived_typo = typo_stem + ending.suffix;
        const derived_corr = corr_stem + ending.corr_suffix;
        if (!extended_dict[derived_typo]) {
          extended_dict[derived_typo] = {
            correction: derived_corr,
            desc: `어미 변화 규칙: [${key} ➜ ${item.correction}]의 파생형 오류입니다.`,
            type: item.type
          };
        }
      });
    }
  });

  return extended_dict;
};

// 동일 단어 중복 검출 시 단어 경계(Boundary) 유효성 검사 헬퍼 함수 (스네이크 케이스 준수)
const check_word_boundary = (text, match_index, matched_length, duplicated_word) => {
  const start1 = match_index;
  const end1 = start1 + duplicated_word.length;
  const start2 = match_index + matched_length - duplicated_word.length;
  const end2 = match_index + matched_length;

  const is_alphanumeric = (char) => {
    if (!char) return false;
    return /[a-zA-Z0-9가-힣ㄱ-ㅎㅏ-ㅣ]/.test(char);
  };

  const word_start_char = duplicated_word[0];
  const word_end_char = duplicated_word[duplicated_word.length - 1];

  // 첫 번째 유닛의 앞 경계 검사
  if (is_alphanumeric(word_start_char)) {
    const char_before1 = text[start1 - 1];
    if (is_alphanumeric(char_before1)) return false;
  }

  // 첫 번째 유닛의 뒤 경계 검사
  if (is_alphanumeric(word_end_char)) {
    const char_after1 = text[end1];
    // 두 번째 유닛과 바로 붙어 있지 않은 경우에만 뒤 문자 검사
    if (end1 !== start2 && is_alphanumeric(char_after1)) return false;
  }

  // 두 번째 유닛의 앞 경계 검사
  if (is_alphanumeric(word_start_char)) {
    const char_before2 = text[start2 - 1];
    // 첫 번째 유닛과 바로 붙어 있지 않은 경우에만 앞 문자 검사
    if (end1 !== start2 && is_alphanumeric(char_before2)) return false;
  }

  // 두 번째 유닛의 뒤 경계 검사
  if (is_alphanumeric(word_end_char)) {
    const char_after2 = text[end2];
    if (is_alphanumeric(char_after2)) return false;
  }

  return true;
};

// ── 로마자 변환 헬퍼 함수 ─────────────────────────
const roman_to_int = (roman) => {
  const map = {
    'I': 1, 'II': 2, 'III': 3, 'IV': 4, 'V': 5,
    'VI': 6, 'VII': 7, 'VIII': 8, 'IX': 9, 'X': 10
  };
  return map[roman.toUpperCase()] || null;
};

// ── 개인정보/민감정보 패턴 검출 헬퍼 ─────────────────────────
// 문서 본문에 남아있으면 안 되는 대표적인 개인정보 패턴을 정규식으로 탐지한다.
const PII_PATTERNS = [
  { key: '주민등록번호', regex: /\b\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])[-\s]?[1-4]\d{6}\b/g, guide: '주민등록번호로 의심되는 패턴이 발견되었습니다. 제출 산출물에 실제 개인정보가 노출되지 않도록 확인해 주세요.' },
  { key: '휴대전화번호', regex: /\b01[016789][-\s]?\d{3,4}[-\s]?\d{4}\b/g, guide: '휴대전화번호로 의심되는 패턴이 발견되었습니다. 예시/샘플 데이터인지, 실제 개인 연락처인지 확인해 주세요.' },
  { key: '일반전화번호', regex: /\b0(2|[3-6]\d)[-\s]\d{3,4}[-\s]\d{4}\b/g, guide: '유선전화번호로 의심되는 패턴이 발견되었습니다. 대표번호(기관 공식 연락처)가 아니라면 노출 여부를 확인해 주세요.' },
  { key: '이메일주소', regex: /\b[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}\b/g, guide: '이메일 주소가 발견되었습니다. 담당자 공식 연락처가 아닌 개인 이메일이 노출된 것은 아닌지 확인해 주세요.' }
];

// 한 문단(text)에서 PII 패턴을 모두 찾아 {key, matched, guide} 배열로 반환
const find_pii_matches = (text) => {
  const found = [];
  PII_PATTERNS.forEach(({ key, regex, guide }) => {
    const matches = text.match(regex);
    if (matches) {
      matches.forEach(matched => found.push({ key, matched, guide }));
    }
  });
  return found;
};

// ── 폰트 통일성: 도형에서 실제 글자에 적용되는 폰트 수집 ─────────────────
// run(a:r, a:fld)의 글자에 한글 등 동아시아 문자가 있으면 ea 폰트, 숫자·영문만 있으면 latin 폰트를 쓴다
// (PowerPoint 표시 방식과 같음). run 에 없으면 도형 lstStyle 의 해당 문단 수준(lvlNpPr) 기본 폰트. 테마 폰트(+mn-ea 등) 제외.
const collect_applied_fonts = (shapeNode) => {
  const fonts = new Set();
  const kids = (el) => Array.from(el?.childNodes || []).filter(n => n.nodeType === 1);
  const child = (el, name) => kids(el).find(n => n.nodeName === name || n.localName === name.split(':').pop()) || null;
  const face = (rPr, tag) => {
    const el = rPr ? child(rPr, tag) : null;
    const tf = el ? el.getAttribute('typeface') : null;
    return tf && !tf.startsWith('+') ? tf : null;
  };
  const txBodies = Array.from(shapeNode.getElementsByTagName('p:txBody')).concat(Array.from(shapeNode.getElementsByTagName('a:txBody')));
  txBodies.forEach(txBody => {
    const lstStyle = child(txBody, 'a:lstStyle');
    kids(txBody).filter(n => n.localName === 'p').forEach(p => {
      const pPr = child(p, 'a:pPr');
      const lvl = parseInt(pPr?.getAttribute('lvl') || '0', 10) || 0;
      const lvlDef = lstStyle ? child(child(lstStyle, `a:lvl${lvl + 1}pPr`), 'a:defRPr') : null;
      kids(p).filter(n => n.localName === 'r' || n.localName === 'fld').forEach(run => {
        const text = Array.from(run.getElementsByTagName('a:t')).map(t => t.textContent || '').join('');
        if (!text.trim()) return;
        const rPr = child(run, 'a:rPr');
        const ea = face(rPr, 'a:ea') || face(lvlDef, 'a:ea');
        const latin = face(rPr, 'a:latin') || face(lvlDef, 'a:latin');
        // 글자 종류에 따라 실제로 쓰이는 폰트: 한글·한자·전각·로마숫자(Ⅰ~Ⅹ) → ea, 숫자·영문만 있으면 → latin
        const hasEastAsian = /[\u1100-\u11ff\u2150-\u218f\u3000-\u9fff\uac00-\ud7af\uff00-\uffef]/.test(text);
        const tf = hasEastAsian ? (ea || latin) : (latin || ea);
        if (tf) fonts.add(tf);
      });
    });
  });
  return fonts;
};

// ── 괄호 짝 불일치 검출 헬퍼 ─────────────────────────
// 한 문단/문장 내에서 "(" 와 ")" 개수가 다른 경우, 스택 기반으로 정확히
// 어느 괄호가 짝을 이루지 못했는지 위치와 주변 문맥을 찾아 반환한다.
// 단, 문서에서 글머리 기호나 예시 표기로 흔히 단독 사용되는 "예시)", "예)", "에시)", "ex)" 및 "숫자)" 형태는
// 여는 괄호 "("가 없더라도 짝 불일치 오류에서 제외한다.
const find_paren_mismatches = (text) => {
  if (!text.includes('(') && !text.includes(')')) return [];

  // 단독 글머리/예시 기호로 볼 수 있는 ")" : 문단 시작·공백·쉼표 뒤의 "1)", "1.1)", "가)", "나)", "예)", "예시)", "ex)"
  const isBulletClose = (i) => /(?:^|[\s,·:;])(?:\d+(?:\.\d+)*|[가나다라마바사아자차카타파하]|예|예시|에시|ex)\s*$/i.test(text.slice(0, i));

  // 1차: 모든 괄호를 그대로 짝지음 → "(1/6)", "(페이지 3)", "(1~3)" 같은 정상 괄호가 오검출되지 않음
  // 2차: 글머리 기호 ")"를 짝 검사에서 빼고 다시 짝지음 → "1) 항목", "(참고: 1) 가, 2) 나)" 처리
  // 두 결과 중 짝 없는 괄호가 적은 쪽을 채택
  const match = (skipBullets) => {
    const out = [];
    const st = [];
    const skipped = [];
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (ch === '(') st.push(i);
      else if (ch === ')') {
        if (skipBullets && isBulletClose(i)) { skipped.push(i); continue; }
        if (st.length > 0) st.pop();
        else out.push({ index: i, char: ')' });
      }
    }
    // 남은 여는 괄호는 그 뒤에 건너뛴 글머리 ")" 중 마지막 것으로 닫음 (예: "(참고: 1) 가, 2) 나)")
    while (st.length && skipped.length && skipped[skipped.length - 1] > st[st.length - 1]) { st.pop(); skipped.pop(); }
    st.forEach(idx => out.push({ index: idx, char: '(' }));
    return out;
  };
  const plain = match(false);
  const unmatched = plain.length === 0 ? plain : [plain, match(true)].sort((x, y) => x.length - y.length)[0];
  unmatched.sort((a, b) => a.index - b.index);

  return unmatched.map(({ index, char }) => {
    const start = Math.max(0, index - 15);
    const end = Math.min(text.length, index + 16);
    const context = (start > 0 ? '…' : '') + text.slice(start, end) + (end < text.length ? '…' : '');
    return {
      char,
      context,
      guide: char === '('
        ? `여는 괄호 "("에 대응하는 닫는 괄호 ")"를 찾지 못했습니다.`
        : `닫는 괄호 ")"에 대응하는 여는 괄호 "("를 찾지 못했습니다.`
    };
  });
};

// AI 맞춤법 검사 1회 호출당 허용하는 최대 문자 수. 이를 초과하는 대용량 문서는
// 슬라이드 단위로 청크 분할해 순차 호출 후 결과를 병합한다 (긴 문서에서 뒷부분
// 슬라이드가 토큰 한도 초과로 조용히 누락되는 것을 방지).
const MAX_CHARS_PER_TYPO_CALL = 30000;

// slides_text_map(슬라이드번호 -> 텍스트줄 배열)을 문자 수 기준으로 여러 청크로 분할.
// 한 슬라이드 단위는 쪼개지 않고, 청크 누적 길이가 한도를 넘기 직전에 새 청크를 시작한다.
const splitSlidesMapIntoChunks = (slides_text_map, maxChunkSize = MAX_CHARS_PER_TYPO_CALL) => {
  const slideNums = Object.keys(slides_text_map);
  const chunks = [];
  let currentChunk = {};
  let currentLength = 0;

  slideNums.forEach(slide_num => {
    const slideText = slides_text_map[slide_num].join('\n');
    if (currentLength > 0 && currentLength + slideText.length > maxChunkSize) {
      chunks.push(currentChunk);
      currentChunk = {};
      currentLength = 0;
    }
    currentChunk[slide_num] = slides_text_map[slide_num];
    currentLength += slideText.length;
  });
  if (Object.keys(currentChunk).length > 0) {
    chunks.push(currentChunk);
  }
  return chunks.length > 0 ? chunks : [slides_text_map];
};

// Gemini API를 직접 호출하여 문맥적인 오탈자 및 맞춤법을 진단받는 비동기 함수 (청크 1개분)
const call_gemini_ai_typos_chunk = async (file_name, slides_text_map, key, llmProvider = 'gemini', omniRouteModel = 'auto') => {
  let document_content = '';
  Object.keys(slides_text_map).forEach(slide_num => {
    document_content += `[Slide ${slide_num}]\n${slides_text_map[slide_num].join('\n')}\n\n`;
  });

  const prompt = `당신은 공공 IT 사업 제안서·수행계획서·설계서 분야에 특화된 한국어 맞춤법 및 문서 교정 전문가입니다.
아래 슬라이드 텍스트를 **극도로 엄격(Strict Mode)**하게 분석하여, 다음 6가지 유형의 오류를 빠짐없이 찾아 주세요.

[검사 유형 및 기준]
1. **오타·오자**: 자모 오입력으로 인한 명백한 오타. 예) 제사합니다→제시합니다, 와부→외부, 아키텍쳐→아키텍처
2. **혼동 어휘**: 의미가 달라지는 동음이의어/유사어 오용. 예) 결재(決裁)↔결제(決濟), 대표(代表)↔데표, 계발(啓發)↔개발(開發)
3. **외래어 표기**: 국립국어원 외래어 표기법 위반. 예) 메세지→메시지, 레포트→리포트, 스케쥴→스케줄, 플렛폼→플랫폼
4. **띄어쓰기 오류**: 조사·어미·의존명사 등 표준 띄어쓰기 위반. 예) 확인바랍니다→확인 바랍니다, 될수있는→될 수 있는
5. **이중 피동·이중 부정**: 비문법적 표현. 예) ~되어지다(→~되다), ~지 않을 수가 없다
6. **비격식·구어체 표현**: 공문서에 어울리지 않는 표현. 예) 이것보다→이보다, 좀→다소

[절대 지적 금지 항목]
- 복합명사 붙여쓰기 (예: 데이터전송, 클라우드인프라)
- 숫자+의존명사 (예: 3개, 5단계, 2개월)
- 영문 약어 및 전문 기술 용어 (예: AI, API, ISP, ISMP, UI, UX)
- 고유명사(기관명, 시스템명)
- 슬라이드 번호·날짜 등 형식 데이터

[응답 규칙]
- 반드시 아래 JSON 배열 형식으로만 응답하십시오. 다른 텍스트·마크다운·설명을 절대 포함하지 마십시오.
- 오류가 없을 경우 빈 배열 []을 반환하십시오.
- 동일 슬라이드에서 여러 오류가 있을 경우 각각 별도 항목으로 반환하십시오.

[응답 JSON 형식]
[
  {
    "slideNum": <슬라이드번호 (숫자)>,
    "originalText": "<오류가 포함된 문장 전체>",
    "typo": "<오류 단어 또는 구절>",
    "correction": "<교정 단어 또는 구절>",
    "desc": "<오류 유형 및 간략 설명>"
  }
]

[검토할 슬라이드 텍스트]
${document_content}`;

  let response;
  if (llmProvider === 'omniroute') {
    const omni_key = localStorage.getItem('omniroute_api_key') || '';
    const gemini_key = (localStorage.getItem('gemini_api_key') || '').split(',')[0]?.trim();
    const auth_bearer = omni_key || gemini_key || 'omniroute';

    const headers = {
      'Content-Type': 'application/json',
      'Authorization': `Bearer ${auth_bearer}`
    };
    if (gemini_key) {
      headers['x-goog-api-key'] = gemini_key;
      headers['x-api-key'] = gemini_key;
    }

    response = await fetch(`http://localhost:20128/v1/chat/completions`, {
      method: 'POST',
      headers,
      body: JSON.stringify({
        model: omniRouteModel || 'auto',
        messages: [{ role: 'user', content: prompt }],
        temperature: 0.1,
        max_tokens: 8192,
        response_format: { type: 'json_object' }
      })
    });
  } else {
    const cleanKey = String(key || '').split(',')[0]?.trim();
    response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'x-goog-api-key': cleanKey
      },
      body: JSON.stringify({
        contents: [{ role: "user", parts: [{ text: prompt }] }],
        generationConfig: {
          responseMimeType: 'application/json'
        }
      })
    });
  }

  if (!response.ok) {
    const err_text = await response.text();
    throw new Error(`AI API 호출 실패: ${err_text}`);
  }

  const res_json = await response.json();
  let text_response = '';
  if (llmProvider === 'omniroute') {
    text_response = res_json.choices[0].message.content;
  } else {
    text_response = res_json.candidates[0].content.parts[0].text;
  }
  
  try {
    return JSON.parse(text_response.trim()).map(item => ({
      fileName: file_name,
      slideNum: parseInt(item.slideNum || '1', 10),
      sentence: item.originalText,
      typo: item.typo,
      correction: item.correction,
      type: 'AI 맞춤법 (Gemini)',
      desc: item.desc,
      isAi: true
    }));
  } catch (err) {
    console.error('Gemini JSON 파싱 오류:', err, text_response);
    return [];
  }
};

// Gemini API를 직접 호출하여 문맥적인 오탈자 및 맞춤법을 진단받는 비동기 함수 (대용량 문서 청크 분할 처리)
const call_gemini_ai_typos = async (file_name, slides_text_map, api_key, llmProvider = 'gemini', omniRouteModel = 'auto') => {
  let key = '';
  if (llmProvider === 'gemini') {
    const keys = String(api_key).split(',').map(k => k.trim()).filter(k => k.match(/^(AIza|AQ\.)/));
    if (keys.length === 0) {
      throw new Error('유효한 Gemini API 키가 없습니다. 설정 탭에서 API 키를 등록해 주세요.');
    }
    key = keys[0];
  }

  const chunks = splitSlidesMapIntoChunks(slides_text_map);
  if (chunks.length <= 1) {
    return call_gemini_ai_typos_chunk(file_name, slides_text_map, key, llmProvider, omniRouteModel);
  }

  const allResults = [];
  for (let i = 0; i < chunks.length; i++) {
    if (i > 0) await new Promise(resolve => setTimeout(resolve, 1500));
    const chunkResults = await call_gemini_ai_typos_chunk(file_name, chunks[i], key, llmProvider, omniRouteModel);
    allResults.push(...chunkResults);
  }
  return allResults;
};

// 외부 전문 맞춤법 검사 API를 호출하는 비동기 함수 (선택 옵션)
const call_external_spell_check = async (file_name, slides_text_map, api_url) => {
  if (!api_url || !api_url.trim()) {
    throw new Error('외부 맞춤법 검사 API URL이 설정되지 않았습니다. 설정에서 API 주소를 입력해 주세요.');
  }

  const results = [];

  for (const slide_num of Object.keys(slides_text_map)) {
    const text = slides_text_map[slide_num].join('\n');
    if (!text.trim()) continue;

    try {
      const response = await fetch(api_url.trim(), {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ text, slide: parseInt(slide_num, 10) })
      });

      if (!response.ok) {
        console.warn(`외부 API 슬라이드 ${slide_num} 호출 실패: ${response.status}`);
        continue;
      }

      const data = await response.json();

      // 외부 API 응답 규격: { errors: [{ typo, correction, desc, sentence }] }
      if (Array.isArray(data.errors)) {
        data.errors.forEach(item => {
          if (item.typo && item.correction) {
            results.push({
              fileName: file_name,
              slideNum: parseInt(slide_num, 10),
              sentence: item.sentence || text,
              typo: item.typo,
              correction: item.correction,
              type: '외부 맞춤법 API',
              desc: item.desc || '외부 맞춤법 검사 API 검출 항목',
              isAi: true
            });
          }
        });
      }
    } catch (err) {
      console.warn(`외부 API 슬라이드 ${slide_num} 오류:`, err.message);
    }
  }

  return results;
};

export default function PptValidator({ apiKey, llmProvider = 'gemini', omniRouteModel = 'auto' }) {
  const [pptFiles, setPptFiles] = useState([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [isValidated, setIsValidated] = useState(false);
  
  // 검증 옵션 분리 상태
  const [checkTypos, setCheckTypos] = useState(true);
  const [check_ai_typos, set_check_ai_typos] = useState(false);
  const [check_external_api, set_check_external_api] = useState(false);
  const [external_api_url, set_external_api_url] = useState('');
  const [external_server_status, set_external_server_status] = useState('unknown'); // 'unknown' | 'checking' | 'running' | 'stopped'
  const [checkNumbering, setCheckNumbering] = useState(true);
  const [checkAltText, setCheckAltText] = useState(true);
  const [checkForbiddenWords, setCheckForbiddenWords] = useState(true);
  const [checkEngKoMixed, setCheckEngKoMixed] = useState(true);
  // 추가 옵션: 동일 단어 중복 검증 (스네이크 케이스 규칙 적용)
  const [check_duplicate_words, set_check_duplicate_words] = useState(true);
  const [checkPageRange, setCheckPageRange] = useState(true);
  const [checkMacImages, setCheckMacImages] = useState(true);
  const [checkPII, setCheckPII] = useState(true);
  const [checkOverflow, setCheckOverflow] = useState(true);
  const [checkFontConsistency, setCheckFontConsistency] = useState(true);
  const [checkParenMismatch, setCheckParenMismatch] = useState(true);

  // 결과 데이터 저장
  const [typoResults, setTypoResults] = useState([]);
  const [macImageResults, setMacImageResults] = useState([]);
  const [numberingResults, setNumberingResults] = useState([]);
  const [altTextResults, setAltTextResults] = useState([]);
  const [forbiddenResults, setForbiddenResults] = useState([]);
  const [engKoMixedResults, setEngKoMixedResults] = useState([]);
  // 동일 단어 중복 검증 결과 저장 (스네이크 케이스 규칙 적용)
  const [duplicate_results, set_duplicate_results] = useState([]);
  const [pageRangeResults, setPageRangeResults] = useState([]);
  const [piiResults, setPiiResults] = useState([]);
  const [overflowResults, setOverflowResults] = useState([]);
  const [fontResults, setFontResults] = useState([]);
  const [parenResults, setParenResults] = useState([]);
  const [fileStats, setFileStats] = useState([]); // [{ name: '', typos: 0, numberingErrors: 0, altTextErrors: 0, forbiddenErrors: 0, engKoMixedErrors: 0, duplicateErrors: 0, startPage: 1, endPage: 1, totalSlides: 1 }]
  const [showHistory, setShowHistory] = useState(false);
  const [historyList, setHistoryList] = useState([]);

  const [activeResultTab, setActiveResultTab] = useState('summary'); // summary, typo, numbering, altText, forbidden
  const [userDictText, setUserDictText] = useState(() => {
    return localStorage.getItem('ppt_validator_user_dict') || '';
  }); // 사용자 정의 사전 입력란
  const [userDictTab, setUserDictTab] = useState('table'); // 'table' 또는 'text'
  const dictFileInputRef = useRef(null);
  const [showDictModal, setShowDictModal] = useState(false);
  const [dictFilterCategory, setDictFilterCategory] = useState('전체');

  // 현재 사용자 사전을 [{typo, correction}] 리스트로 파싱하는 헬퍼
  const get_user_dict_list = () => {
    const list = [];
    if (!userDictText.trim()) return list;
    const lines = userDictText.split('\n');
    lines.forEach(line => {
      const parts = line.split(/[=➜➔>:\-]/);
      if (parts.length >= 2) {
        const typo = parts[0].trim();
        const correction = parts[1].trim();
        if (typo && correction) {
          list.push({ typo, correction });
        }
      }
    });
    return list;
  };

  // 리스트를 다시 userDictText로 동기화
  const save_user_dict_list = (list) => {
    const text = list.map(item => `${item.typo} ➜ ${item.correction}`).join('\n');
    setUserDictText(text);
  };

  // 행 추가
  const handle_add_dict_row = (typo, correction) => {
    if (!typo || !correction) return;
    const list = get_user_dict_list();
    if (list.some(item => item.typo === typo)) {
      alert('이미 등록된 오탈자 단어입니다.');
      return;
    }
    list.push({ typo, correction });
    save_user_dict_list(list);
  };

  // 행 삭제
  const handle_delete_dict_row = (typo) => {
    const list = get_user_dict_list();
    const filtered = list.filter(item => item.typo !== typo);
    save_user_dict_list(filtered);
  };

  // 엑셀 내보내기 (다운로드)
  const handle_export_dict_excel = () => {
    const list = get_user_dict_list();
    if (list.length === 0) {
      alert('내보낼 오탈자 규칙이 없습니다. 먼저 규칙을 등록해 주세요.');
      return;
    }
    const data = list.map(item => ({
      '오탈자 단어': item.typo,
      '교정 단어': item.correction
    }));
    const worksheet = XLSX.utils.json_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, '사용자 정의 사전');
    XLSX.writeFile(workbook, '오탈자_사용자정의사전.xlsx');
  };

  // 템플릿 다운로드
  const handle_download_dict_template = () => {
    const sample_data = [
      { '오탈자 단어': '아키택처', '교정 단어': '아키텍처' },
      { '오탈자 단어': '스프링부터', '교정 단어': '스프링부트' }
    ];
    const worksheet = XLSX.utils.json_to_sheet(sample_data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, '템플릿');
    XLSX.writeFile(workbook, '오탈자_사전_템플릿.xlsx');
  };

  // 엑셀 가져오기 (업로드)
  const handle_import_dict_excel = (e) => {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheet_name = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheet_name];
        const json = XLSX.utils.sheet_to_json(worksheet);

        const list = get_user_dict_list();
        let added_count = 0;

        json.forEach(row => {
          const typo = (row['오탈자 단어'] || row['오탈자'] || row['typo'] || '').toString().trim();
          const correction = (row['교정 단어'] || row['교정'] || row['correction'] || '').toString().trim();

          if (typo && correction) {
            if (!list.some(item => item.typo === typo)) {
              list.push({ typo, correction });
              added_count++;
            }
          }
        });

        if (added_count > 0) {
          save_user_dict_list(list);
          alert(`엑셀 파일에서 ${added_count}개의 규칙을 성공적으로 가져왔습니다.`);
        } else {
          alert('가져올 새로운 규칙이 없거나 엑셀 포맷이 잘못되었습니다. [오탈자 단어], [교정 단어] 헤더가 포함되어 있는지 확인해 주세요.');
        }
      } catch (err) {
        console.error('엑셀 파싱 실패:', err);
        alert('엑셀 파일을 읽는 도중 오류가 발생했습니다.');
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = '';
  };

  const [forbiddenWordsText, setForbiddenWordsText] = useState(() => {
    const saved = localStorage.getItem('ppt_validator_forbidden_words');
    return saved !== null ? saved : "미정\n임시\nTBD\n검토필요\n작성중";
  }); // 특정 점검 단어 입력란
  const fileInputRef = useRef(null);

  useEffect(() => {
    localStorage.setItem('ppt_validator_user_dict', userDictText);
  }, [userDictText]);

  useEffect(() => {
    localStorage.setItem('ppt_validator_forbidden_words', forbiddenWordsText);
  }, [forbiddenWordsText]);

  // 파일 지원 여부 판별 헬퍼
  const isSupportedDocument = (fileName) => {
    const lower = (fileName || '').toLowerCase();
    const validExts = ['.pptx', '.hwpx', '.pdf', '.md', '.markdown', '.txt', '.docx', '.doc', '.xlsx', '.xls', '.csv'];
    return validExts.some(ext => lower.endsWith(ext));
  };

  // 파일 업로드 핸들러
  const handleFileChange = (e) => {
    const files = Array.from(e.target.files).filter(f => isSupportedDocument(f.name));
    if (files.length > 0) {
      setPptFiles(prev => [...prev, ...files]);
      setIsValidated(false);
    }
  };

  const handleDragOver = (e) => {
    e.preventDefault();
  };

  const handleDrop = (e) => {
    e.preventDefault();
    const files = Array.from(e.dataTransfer.files).filter(f => isSupportedDocument(f.name));
    if (files.length > 0) {
      setPptFiles(prev => [...prev, ...files]);
      setIsValidated(false);
    }
  };

  const removeFile = (index) => {
    setPptFiles(prev => prev.filter((_, i) => i !== index));
    setIsValidated(false);
  };

  const clearAllFiles = () => {
    setPptFiles([]);
    setIsValidated(false);
    setTypoResults([]);
    setNumberingResults([]);
    setAltTextResults([]);
    setForbiddenResults([]);
    setEngKoMixedResults([]);
    set_duplicate_results([]);
    setPageRangeResults([]);
    setMacImageResults([]);
    setPiiResults([]);
    setOverflowResults([]);
    setFontResults([]);
    setParenResults([]);
    setFileStats([]);
  };

  // ── 검증 이력 저장/재열람 ─────────────────────────
  const refreshHistory = useCallback(() => {
    pptValidatorHistoryDB.getAll().then(setHistoryList).catch(err => console.error('검증 이력 로드 실패:', err));
  }, []);

  useEffect(() => {
    refreshHistory();
  }, [refreshHistory]);

  const persistValidationToHistory = useCallback((result) => {
    pptValidatorHistoryDB.saveRecord(result).then(refreshHistory).catch(err => console.error('검증 이력 저장 실패:', err));
  }, [refreshHistory]);

  const handleLoadHistory = (record) => {
    setTypoResults(record.typoResults || []);
    setNumberingResults(record.numberingResults || []);
    setAltTextResults(record.altTextResults || []);
    setForbiddenResults(record.forbiddenResults || []);
    setEngKoMixedResults(record.engKoMixedResults || []);
    set_duplicate_results(record.duplicateResults || []);
    setPageRangeResults(record.pageRangeResults || []);
    setMacImageResults(record.macImageResults || []);
    setPiiResults(record.piiResults || []);
    setOverflowResults(record.overflowResults || []);
    setFontResults(record.fontResults || []);
    setParenResults(record.parenResults || []);
    setFileStats(record.stats || []);
    setIsValidated(true);
    setActiveResultTab('summary');
    setShowHistory(false);
  };

  const handleDeleteHistory = (id) => {
    pptValidatorHistoryDB.deleteRecord(id).then(refreshHistory).catch(err => console.error('검증 이력 삭제 실패:', err));
  };

  // 사용자 정의 사전 파싱
  const parseUserDictionary = () => {
    const dict = {};
    if (!userDictText.trim()) return dict;

    const lines = userDictText.split('\n');
    lines.forEach(line => {
      const parts = line.split(/[=➜➔>:\-]/);
      if (parts.length >= 2) {
        const typo = parts[0].trim();
        const correction = parts[1].trim();
        if (typo && correction) {
          dict[typo] = {
            correction,
            desc: `사용자가 정의한 오탈자 교정 규칙입니다. (${typo} ➜ ${correction})`,
            type: '사용자 정의'
          };
        }
      }
    });
    return dict;
  };

  // PPTX 검증 핵심 프로세스
  const handleValidate = async () => {
    if (pptFiles.length === 0) return;
    if (!checkTypos && !checkNumbering && !checkAltText && !checkForbiddenWords && !checkEngKoMixed && !check_duplicate_words && !checkPageRange && !checkPII && !checkOverflow && !checkFontConsistency && !checkParenMismatch) {
      alert('오탈자, 넘버링, 대체텍스트, 특정 단어, 영어/한글 혼용 단어, 동일 단어 중복, 페이지 범위, 개인정보 패턴, 텍스트 잘림, 폰트 통일성, 괄호 짝 불일치 분석 중 최소 하나 이상의 검증 옵션을 선택해야 합니다.');
      return;
    }
    setIsProcessing(true);
    
    const allTypos = [];
    const allNumberings = [];
    const allAltTexts = [];
    const allForbiddens = [];
    const allEngKoMixed = [];
    const all_duplicates = [];
    const allPageRanges = [];
    const allMacImageErrors = [];
    const allPii = [];
    const allOverflows = [];
    const allFontIssues = [];
    const allParenMismatches = [];
    const stats = [];
    const userDict = parseUserDictionary();
    const mergedDict = generate_conjugation_rules({ ...TYPO_DICTIONARY, ...userDict });

    try {
      for (const file of pptFiles) {
        let fileTyposCount = 0;
        let fileNumErrorsCount = 0;
        let fileAltErrorsCount = 0;
        let fileForbiddenCount = 0;
        let fileEngKoMixedCount = 0;
        let file_duplicate_count = 0;
        let fileMacImageCount = 0;
        let filePiiCount = 0;
        let fileOverflowCount = 0;
        let fileFontIssueCount = 0;
        let fileParenCount = 0;
        const fileFontUsages = []; // 폰트 통일성 검사용: 이 파일에서 발견된 {slideNum, shapeName, typeface, text} 누적

        const slides_text_map = {};

        const lowerName = (file.name || '').toLowerCase();
        const is_hwpx = lowerName.endsWith('.hwpx');
        const is_pptx = lowerName.endsWith('.pptx');
        const is_other = !is_hwpx && !is_pptx;

        let isFilePatched = false;
        let patchCount = 0;

        if (is_other) {
          // PDF, MD, Word(DOCX), Excel(XLSX), Text 등 범용 문서 검증
          try {
            const structured = await extractStructuredFileContent(file);
            const pageMap = structured.pageMap || { 1: [structured.text] };
            const pageNums = Object.keys(pageMap).map(n => parseInt(n, 10)).sort((a, b) => a - b);
            const totalPages = pageNums.length > 0 ? Math.max(...pageNums) : 1;

            for (const pNum of pageNums) {
              const paragraphs = pageMap[pNum] || [];
              if (!slides_text_map[pNum]) {
                slides_text_map[pNum] = [];
              }

              for (const paragraph_text of paragraphs) {
                if (!paragraph_text || !paragraph_text.trim()) continue;
                const text = paragraph_text.trim();
                slides_text_map[pNum].push(text);

                // 1) 오탈자 점검
                if (checkTypos) {
                  Object.keys(mergedDict).forEach(typo => {
                    if (text.includes(typo) && validate_typo_match(text, typo)) {
                      const exists = allTypos.some(t => 
                        t.fileName === file.name && 
                        t.slideNum === pNum && 
                        t.sentence === text && 
                        t.typo === typo
                      );
                      if (!exists) {
                        const info = mergedDict[typo];
                        allTypos.push({
                          fileName: file.name,
                          slideNum: pNum,
                          sentence: text,
                          typo,
                          correction: info.correction,
                          type: info.type,
                          desc: info.desc
                        });
                        fileTyposCount++;
                      }
                    }
                  });
                }

                // 2) 특정 단어(금지어) 검증
                if (checkForbiddenWords && forbiddenWordsText.trim()) {
                  const targetWords = forbiddenWordsText.split('\n')
                    .map(w => w.trim())
                    .filter(w => w.length > 0);
                  targetWords.forEach(word => {
                    if (text.includes(word)) {
                      const exists = allForbiddens.some(e => 
                        e.fileName === file.name && 
                        e.slideNum === pNum && 
                        e.sentence === text && 
                        e.word === word
                      );
                      if (!exists) {
                        allForbiddens.push({
                          fileName: file.name,
                          slideNum: pNum,
                          sentence: text,
                          word,
                          error: `지정 단어 검출 (${word})`,
                          guide: `문서 본문 내에 점검 지정 단어인 "${word}"가 포함되어 있습니다. 최종 제출 시 적절한 표현인지 확인해 주세요.`
                        });
                        fileForbiddenCount++;
                      }
                    }
                  });
                }

                // 2-1) 개인정보/민감정보 패턴 검출
                if (checkPII) {
                  find_pii_matches(text).forEach(({ key, matched, guide }) => {
                    const exists = allPii.some(e =>
                      e.fileName === file.name &&
                      e.slideNum === pNum &&
                      e.sentence === text &&
                      e.matched === matched
                    );
                    if (!exists) {
                      allPii.push({
                        fileName: file.name,
                        slideNum: pNum,
                        sentence: text,
                        type: key,
                        matched,
                        guide
                      });
                      filePiiCount++;
                    }
                  });
                }

                // 2-2) 괄호 짝 불일치 검출
                if (checkParenMismatch) {
                  find_paren_mismatches(text).forEach(({ char, context, guide }) => {
                    const exists = allParenMismatches.some(e =>
                      e.fileName === file.name &&
                      e.slideNum === pNum &&
                      e.sentence === text &&
                      e.context === context &&
                      e.char === char
                    );
                    if (!exists) {
                      allParenMismatches.push({
                        fileName: file.name,
                        slideNum: pNum,
                        sentence: text,
                        char,
                        context,
                        guide
                      });
                      fileParenCount++;
                    }
                  });
                }

                // 3) 영어/한글 혼용 단어 검증
                if (checkEngKoMixed) {
                  const words = text.split(/\s+/);
                  words.forEach(word => {
                    const cleanWord = word.replace(/^[.,;:!?()\[\]"']+|[.,;:!?()\[\]"']+$/g, '');
                    const mixRegex = /[a-zA-Z][가-힣ㄱ-ㅎㅏ-ㅣ]|[가-힣ㄱ-ㅎㅏ-ㅣ][a-zA-Z]/;
                    if (mixRegex.test(cleanWord)) {
                      const exists = allEngKoMixed.some(e => 
                        e.fileName === file.name && 
                        e.slideNum === pNum && 
                        e.word === cleanWord &&
                        e.sentence === text
                      );
                      if (!exists) {
                        allEngKoMixed.push({
                          fileName: file.name,
                          slideNum: pNum,
                          sentence: text,
                          word: cleanWord,
                          error: '영어/한글 혼용 단어 검출',
                          guide: `단어 "${cleanWord}" 내에 영어와 한글이 공백 없이 혼용되어 표시되어 있습니다. 오타가 아닌지 확인해 주세요.`
                        });
                        fileEngKoMixedCount++;
                      }
                    }
                  });
                }

                // 4) 동일 단어 중복 검증
                if (check_duplicate_words) {
                  const matches = [...text.matchAll(/(\S{2,})\s*\1/g)];
                  matches.forEach(match => {
                    const matched_full_str = match[0];
                    const duplicated_word = match[1];
                    const match_index = match.index;
                    
                    if (!check_word_boundary(text, match_index, matched_full_str.length, duplicated_word)) {
                      return;
                    }

                    const exists = all_duplicates.some(d => 
                      d.fileName === file.name && 
                      d.slideNum === pNum && 
                      d.word === duplicated_word &&
                      d.sentence === text
                    );
                    if (!exists) {
                      all_duplicates.push({
                        fileName: file.name,
                        slideNum: pNum,
                        sentence: text,
                        word: duplicated_word,
                        error: `동일 단어 중복 기재 (${duplicated_word} ${duplicated_word})`,
                        guide: `동일한 단어/기호("${duplicated_word}")가 연속으로 중복 기재되었습니다. 오탈자인지 확인 후 수정해 주세요.`
                      });
                      file_duplicate_count++;
                    }
                  });
                }
              }
            }

            // 페이지 범위 통계 등록
            if (checkPageRange) {
              allPageRanges.push({
                fileName: file.name,
                startPage: 1,
                endPage: totalPages,
                totalSlides: totalPages,
                isCoverMissing: false
              });
            }
          } catch (docErr) {
            console.error(`문서 파싱 실패 (${file.name}):`, docErr);
          }
        } else {
          // PPTX 또는 HWPX 문서 검증
          let arrayBuffer = await file.arrayBuffer();
          let zip;

          try {
            zip = await JSZip.loadAsync(arrayBuffer);
          } catch (zipErr) {
            const errorMsg = zipErr.message || '';
            if (errorMsg.includes('CRC32') || errorMsg.includes('Corrupted') || errorMsg.includes('zip') || errorMsg.includes('inflate')) {
              console.warn(`[CRC-32 오류 감지] 로컬 파이썬 서버를 활용한 복구 시도 시작: ${file.name}`);
              try {
                const formData = new FormData();
                formData.append('file', file);

                const fixResponse = await fetch('http://localhost:8000/fix-pptx', {
                  method: 'POST',
                  body: formData
                });

                if (fixResponse.ok) {
                  const fixedBlob = await fixResponse.blob();
                  arrayBuffer = await fixedBlob.arrayBuffer();
                  zip = await JSZip.loadAsync(arrayBuffer);
                  isFilePatched = true;
                  patchCount = parseInt(fixResponse.headers.get('X-Patched-Count') || '0', 10);
                  console.log(`[CRC-32 복구 성공] 더미 이미지 패치 완료. 패치 수: ${patchCount}개`);
                } else {
                  throw new Error(`로컬 복구 서버 응답 실패: ${fixResponse.statusText}`);
                }
              } catch (patchErr) {
                console.error(`[CRC-32 복구 실패]`, patchErr);
                throw new Error(`파일 압축 구조(CRC-32)가 손상되었으며, 로컬 복구 서버(http://localhost:8000)를 통한 복구도 실패했습니다. 서버 실행 상태를 확인해 주세요. (에러: ${patchErr.message})`);
              }
            } else {
              throw zipErr;
            }
          }
        
          if (is_hwpx) {
          const section_files = Object.keys(zip.files).filter(p => 
            p.startsWith('Contents/section') && p.endsWith('.xml')
          ).sort((a, b) => {
            const numA = parseInt(a.replace(/[^\d]/g, ''), 10);
            const numB = parseInt(b.replace(/[^\d]/g, ''), 10);
            return numA - numB;
          });
          
          let currentHwpxPage = 1;
          let prevVertpos = -1;

          for (let sIdx = 0; sIdx < section_files.length; sIdx++) {
            const section_path = section_files[sIdx];
            const section_xml_str = await zip.file(section_path).async('text');
            
            const parser = new DOMParser();
            const xmlDoc = parser.parseFromString(section_xml_str, 'application/xml');
            if (xmlDoc.getElementsByTagName('parsererror').length > 0) continue;
            
            const allNodes = xmlDoc.getElementsByTagName('*');
            for (let i = 0; i < allNodes.length; i++) {
              const node = allNodes[i];
              const localName = node.localName || node.tagName.split(':').pop();
              if (localName === 'p') {
                const childs = node.getElementsByTagName('*');
                let hasPageBreak = false;
                
                for (let k = 0; k < childs.length; k++) {
                  const cName = childs[k].localName || childs[k].tagName.split(':').pop();
                  if (cName === 'pageBreak') {
                    hasPageBreak = true;
                  }
                  if (cName === 'lineseg') {
                    const vertpos = parseInt(childs[k].getAttribute('vertpos') || '0', 10);
                    if (prevVertpos >= 0 && vertpos < prevVertpos && (prevVertpos - vertpos > 8000)) {
                      currentHwpxPage++;
                    }
                    prevVertpos = vertpos;
                  }
                }

                if (hasPageBreak && prevVertpos >= 0) {
                  currentHwpxPage++;
                  prevVertpos = -1;
                }

                const slideNum = currentHwpxPage;
                
                let p_text_list = [];
                for (let k = 0; k < childs.length; k++) {
                  const cName = childs[k].localName || childs[k].tagName.split(':').pop();
                  if (cName === 't') {
                    p_text_list.push(childs[k].textContent || '');
                  }
                }
                const paragraph_text = p_text_list.join('').trim();
                
                if (paragraph_text) {
                  const slideNum = currentHwpxPage;
                  if (!slides_text_map[slideNum]) {
                    slides_text_map[slideNum] = [];
                  }
                  slides_text_map[slideNum].push(paragraph_text);

                  // 1) 오탈자 점검
                  if (checkTypos) {
                    Object.keys(mergedDict).forEach(typo => {
                      if (paragraph_text.includes(typo) && validate_typo_match(paragraph_text, typo)) {
                        const exists = allTypos.some(t => 
                          t.fileName === file.name && 
                          t.slideNum === slideNum && 
                          t.sentence === paragraph_text && 
                          t.typo === typo
                        );
                        if (!exists) {
                          const info = mergedDict[typo];
                          allTypos.push({
                            fileName: file.name,
                            slideNum,
                            sentence: paragraph_text,
                            typo,
                            correction: info.correction,
                            type: info.type,
                            desc: info.desc
                          });
                          fileTyposCount++;
                        }
                      }
                    });
                  }
                  
                  // 2) 특정 단어 검증
                  if (checkForbiddenWords && forbiddenWordsText.trim()) {
                    const targetWords = forbiddenWordsText.split('\n')
                      .map(w => w.trim())
                      .filter(w => w.length > 0);
                    targetWords.forEach(word => {
                      if (paragraph_text.includes(word)) {
                        const exists = allForbiddens.some(e => 
                          e.fileName === file.name && 
                          e.slideNum === slideNum && 
                          e.sentence === paragraph_text && 
                          e.word === word
                        );
                        if (!exists) {
                          allForbiddens.push({
                            fileName: file.name,
                            slideNum,
                            sentence: paragraph_text,
                            word,
                            error: `지정 단어 검출 (${word})`,
                            guide: `문서 본문 내에 점검 지정 단어인 "${word}"가 포함되어 있습니다. 최종 제출 시 적절한 표현인지 확인해 주세요.`
                          });
                          fileForbiddenCount++;
                        }
                      }
                    });
                  }

                  // 2-1) 개인정보/민감정보 패턴 검출
                  if (checkPII) {
                    find_pii_matches(paragraph_text).forEach(({ key, matched, guide }) => {
                      const exists = allPii.some(e =>
                        e.fileName === file.name &&
                        e.slideNum === slideNum &&
                        e.sentence === paragraph_text &&
                        e.matched === matched
                      );
                      if (!exists) {
                        allPii.push({
                          fileName: file.name,
                          slideNum,
                          sentence: paragraph_text,
                          type: key,
                          matched,
                          guide
                        });
                        filePiiCount++;
                      }
                    });
                  }

                  // 2-2) 괄호 짝 불일치 검출
                  if (checkParenMismatch) {
                    find_paren_mismatches(paragraph_text).forEach(({ char, context, guide }) => {
                      const exists = allParenMismatches.some(e =>
                        e.fileName === file.name &&
                        e.slideNum === slideNum &&
                        e.sentence === paragraph_text &&
                        e.context === context &&
                        e.char === char
                      );
                      if (!exists) {
                        allParenMismatches.push({
                          fileName: file.name,
                          slideNum,
                          sentence: paragraph_text,
                          char,
                          context,
                          guide
                        });
                        fileParenCount++;
                      }
                    });
                  }

                  // 3) 영어/한글 혼용 단어 검증
                  if (checkEngKoMixed) {
                    const words = paragraph_text.split(/\s+/);
                    words.forEach(word => {
                      const cleanWord = word.replace(/^[.,;:!?()\[\]"']+|[.,;:!?()\[\]"']+$/g, '');
                      const mixRegex = /[a-zA-Z][가-힣ㄱ-ㅎㅏ-ㅣ]|[가-힣ㄱ-ㅎㅏ-ㅣ][a-zA-Z]/;
                      if (mixRegex.test(cleanWord)) {
                        const exists = allEngKoMixed.some(e => 
                          e.fileName === file.name && 
                          e.slideNum === slideNum && 
                          e.word === cleanWord &&
                          e.sentence === paragraph_text
                        );
                        if (!exists) {
                          allEngKoMixed.push({
                            fileName: file.name,
                            slideNum,
                            sentence: paragraph_text,
                            word: cleanWord,
                            error: '영어/한글 혼용 단어 검출',
                            guide: `단어 "${cleanWord}" 내에 영어와 한글이 공백 없이 혼용되어 표시되어 있습니다. 오타가 아닌지 혹은 의도된 결합 표기인지 확인해 주세요.`
                          });
                          fileEngKoMixedCount++;
                        }
                      }
                    });
                  }
                  
                  // 4) 동일 단어 중복 검증
                  if (check_duplicate_words) {
                    const matches = [...paragraph_text.matchAll(/(\S{2,})\s*\1/g)];
                    matches.forEach(match => {
                      const duplicated_word = match[1];
                      const matched_text = match[0];
                      
                      const is_numeric = /^[0-9.,()\-/[\]\s]+$/.test(duplicated_word);
                      if (is_numeric) return;

                      if (!check_word_boundary(paragraph_text, match.index, match[0].length, duplicated_word)) return;

                      const exists = all_duplicates.some(e => 
                        e.fileName === file.name && 
                        e.slideNum === slideNum && 
                        e.sentence === paragraph_text && 
                        e.word === matched_text
                      );
                      if (!exists) {
                        all_duplicates.push({
                          fileName: file.name,
                          slideNum,
                          sentence: paragraph_text,
                          word: matched_text,
                          duplicateWord: duplicated_word,
                          error: '동일 단어 중복 검출',
                          guide: `문서 본문 내에 동일한 단어 "${duplicated_word}"가 연속으로 중복 기재되어 있습니다. ("${matched_text}")`
                        });
                        file_duplicate_count++;
                      }
                    });
                  }
                }
              }
            }
          }

          const calculatedTotalPages = Math.max(1, currentHwpxPage);

          allPageRanges.push({
            fileName: file.name,
            startPage: 1,
            endPage: calculatedTotalPages,
            totalSlides: calculatedTotalPages
          });
        } else {
        // 1. 모든 슬라이드 파일 추출 및 정렬 (presentation.xml sldIdLst 표시 순서 우선)
        const rawSlideFiles = Object.keys(zip.files).filter(p => 
          /^ppt\/slides\/slide\d+\.xml$/.test(p)
        ).sort((a, b) => {
          const numA = parseInt(a.replace(/[^\d]/g, ''), 10);
          const numB = parseInt(b.replace(/[^\d]/g, ''), 10);
          return numA - numB;
        });

        const resolveZipPath = (basePath, target) => {
          if (!target) return '';
          if (target.startsWith('/')) return target.slice(1);
          const parts = basePath.split('/').slice(0, -1);
          target.split('/').forEach(seg => {
            if (seg === '..') parts.pop();
            else if (seg && seg !== '.') parts.push(seg);
          });
          return parts.join('/');
        };

        const readPartRelsList = async (partPath) => {
          const segs = partPath.split('/');
          const fn = segs.pop();
          const relsPath = `${segs.join('/')}/_rels/${fn}.rels`;
          if (!zip.files[relsPath]) return [];
          try {
            const relsText = await zip.file(relsPath).async('text');
            const rDoc = new DOMParser().parseFromString(relsText, 'application/xml');
            const relEls = rDoc.getElementsByTagName('Relationship');
            const out = [];
            for (let ri = 0; ri < relEls.length; ri++) {
              const r = relEls[ri];
              if (r.getAttribute('TargetMode') === 'External') continue;
              out.push({
                id: r.getAttribute('Id') || '',
                type: r.getAttribute('Type') || '',
                target: resolveZipPath(partPath, r.getAttribute('Target') || '')
              });
            }
            return out;
          } catch {
            return [];
          }
        };

        let slideFiles = rawSlideFiles;
        try {
          if (zip.files['ppt/presentation.xml']) {
            const presDoc = new DOMParser().parseFromString(await zip.file('ppt/presentation.xml').async('text'), 'application/xml');
            const presRels = await readPartRelsList('ppt/presentation.xml');
            const presRelMap = new Map(presRels.map(r => [r.id, r.target]));
            const ordered = [];
            const sldIdLst = presDoc.getElementsByTagNameNS('*', 'sldIdLst')[0];
            if (sldIdLst) {
              const sldIds = sldIdLst.getElementsByTagNameNS('*', 'sldId');
              for (let si = 0; si < sldIds.length; si++) {
                const el = sldIds[si];
                const rid = el.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || el.getAttribute('r:id');
                const t = rid ? presRelMap.get(rid) : null;
                if (t && zip.files[t] && !ordered.includes(t)) ordered.push(t);
              }
            }
            if (ordered.length > 0) {
              rawSlideFiles.forEach(f => { if (!ordered.includes(f)) ordered.push(f); });
              slideFiles = ordered;
            }
          }
        } catch {
          slideFiles = rawSlideFiles;
        }

        // 레이아웃·마스터의 개체 틀(placeholder) 좌표(x, y, cx, cy) 캐시 (상속 도형 좌표 복원용)
        const phXfrmCache = new Map();
        const extractPhXfrmsFromXml = (doc) => {
          const map = {};
          const nodes = doc.getElementsByTagName('*');
          for (let ni = 0; ni < nodes.length; ni++) {
            const sp = nodes[ni];
            const ln = sp.localName || sp.tagName.split(':').pop();
            if (ln !== 'sp') continue;
            const childs = sp.getElementsByTagName('*');
            let phType = '', phIdx = '', hasPh = false;
            let offNode = null, extNode = null;
            for (let ci = 0; ci < childs.length; ci++) {
              const c = childs[ci];
              const cn = c.localName || c.tagName.split(':').pop();
              if (cn === 'ph') {
                hasPh = true;
                phType = c.getAttribute('type') || '';
                phIdx = c.getAttribute('idx') || '';
              } else if (cn === 'off' && !offNode) {
                offNode = c;
              } else if (cn === 'ext' && !extNode) {
                extNode = c;
              }
            }
            if (!hasPh || !offNode) continue;
            const box = {
              x: parseInt(offNode.getAttribute('x') || '0', 10),
              y: parseInt(offNode.getAttribute('y') || '0', 10),
              cx: extNode ? parseInt(extNode.getAttribute('cx') || '0', 10) : null,
              cy: extNode ? parseInt(extNode.getAttribute('cy') || '0', 10) : null
            };
            const effType = phType || 'body';
            if (phIdx) map[`${effType}|${phIdx}`] = box;
            if (phIdx) map[`idx:${phIdx}`] = box;
            if (phType && !map[`type:${phType}`]) map[`type:${phType}`] = box;
          }
          return map;
        };

        const getLayoutPhXfrms = async (slidePath) => {
          const sRels = await readPartRelsList(slidePath);
          const layoutRel = sRels.find(r => /slideLayout$/.test(r.type));
          if (!layoutRel || !layoutRel.target || !zip.files[layoutRel.target]) return {};
          const layoutPath = layoutRel.target;
          if (phXfrmCache.has(layoutPath)) return phXfrmCache.get(layoutPath);
          let merged = {};
          try {
            const lRels = await readPartRelsList(layoutPath);
            const masterRel = lRels.find(r => /slideMaster$/.test(r.type));
            if (masterRel && masterRel.target && zip.files[masterRel.target]) {
              const masterPath = masterRel.target;
              if (!phXfrmCache.has(masterPath)) {
                const mDoc = new DOMParser().parseFromString(await zip.file(masterPath).async('text'), 'application/xml');
                phXfrmCache.set(masterPath, extractPhXfrmsFromXml(mDoc));
              }
              merged = { ...phXfrmCache.get(masterPath) };
            }
            const lDoc = new DOMParser().parseFromString(await zip.file(layoutPath).async('text'), 'application/xml');
            merged = { ...merged, ...extractPhXfrmsFromXml(lDoc) };
          } catch {
            merged = {};
          }
          phXfrmCache.set(layoutPath, merged);
          return merged;
        };

        // 미디어 리소스 목록 추출 (맥 이미지 누락 대조용)
        const mediaFiles = Object.keys(zip.files).filter(p => p.startsWith('ppt/media/'));
        const mediaFilesLower = mediaFiles.map(m => m.toLowerCase());
 
        const slideList = []; // 각 슬라이드의 타이틀 정보 및 텍스트 데이터 수집용
        const detectedPages = []; // 파일별 감지된 페이지 번호 수집용

        // 2. 각 슬라이드 XML 해석
        for (let sIdx = 0; sIdx < slideFiles.length; sIdx++) {
          const slidePath = slideFiles[sIdx];
          const slideNum = sIdx + 1;
          const slideXmlStr = await zip.file(slidePath).async('text');
          const layoutPhMap = await getLayoutPhXfrms(slidePath);
          
          const parser = new DOMParser();
          const xmlDoc = parser.parseFromString(slideXmlStr, 'application/xml');
          
          if (xmlDoc.getElementsByTagName('parsererror').length > 0) continue;

          // 슬라이드 내 모든 shape(<p:sp>) 노드 추출
          const allNodes = xmlDoc.getElementsByTagName('*');
          const shapes = [];

          for (let i = 0; i < allNodes.length; i++) {
            const node = allNodes[i];
            const localName = node.localName || node.tagName.split(':').pop();
            if (localName === 'sp') {
              // 텍스트 및 좌표값 추출
              let x = null, y = null, cx = null, cy = null;
              let textContent = '';

              // 2-1. 좌표 값(off 및 ext) 찾기
              const offNodes = node.getElementsByTagName('a:off');
              const extNodes = node.getElementsByTagName('a:ext');
              
              // 네임스페이스 매칭 안될 경우 대비 폴백 순회
              const childs = node.getElementsByTagName('*');
              let offNode = offNodes.length > 0 ? offNodes[0] : null;
              let extNode = extNodes.length > 0 ? extNodes[0] : null;
              
              if (!offNode || !extNode) {
                for (let k = 0; k < childs.length; k++) {
                  const cNode = childs[k];
                  const cName = cNode.localName || cNode.tagName.split(':').pop();
                  if (cName === 'off') offNode = cNode;
                  if (cName === 'ext') extNode = cNode;
                }
              }

              if (offNode) {
                x = parseInt(offNode.getAttribute('x') || '0', 10);
                y = parseInt(offNode.getAttribute('y') || '0', 10);
              }
              if (extNode) {
                cx = parseInt(extNode.getAttribute('cx') || '0', 10);
                cy = parseInt(extNode.getAttribute('cy') || '0', 10);
              }

              // 2-2. Shape 이름 및 ph 속성 추출
              let shapeName = '';
              let phType = '';
              let phIdx = '';
              let hasPh = false;
              for (let k = 0; k < childs.length; k++) {
                const cNode = childs[k];
                const cName = cNode.localName || cNode.tagName.split(':').pop();
                if (cName === 'cNvPr') {
                  shapeName = cNode.getAttribute('name') || '';
                }
                if (cName === 'ph') {
                  hasPh = true;
                  phType = cNode.getAttribute('type') || '';
                  phIdx = cNode.getAttribute('idx') || '';
                }
              }

              // 슬라이드 XML에 좌표가 생략된 개체 틀(placeholder)은 레이아웃/마스터 좌표를 상속
              if (hasPh && (x === null || y === null)) {
                const effType = phType || 'body';
                const inherited = (phIdx && layoutPhMap[`${effType}|${phIdx}`])
                  || (phIdx && layoutPhMap[`idx:${phIdx}`])
                  || (phType && layoutPhMap[`type:${phType}`])
                  || null;
                if (inherited) {
                  if (x === null) x = inherited.x;
                  if (y === null) y = inherited.y;
                  if (cx === null) cx = inherited.cx;
                  if (cy === null) cy = inherited.cy;
                }
              }

              // 2-3. 텍스트 추출 (문단 단위 보존, 런 단위 결합)
              const pNodes = node.getElementsByTagName('a:p');
              let pTexts = [];
              if (pNodes.length > 0) {
                for (let pIdx = 0; pIdx < pNodes.length; pIdx++) {
                  const pEl = pNodes[pIdx];
                  const tEls = pEl.getElementsByTagName('a:t');
                  let pStr = '';
                  for (let tIdx = 0; tIdx < tEls.length; tIdx++) {
                    pStr += (tEls[tIdx].textContent || '');
                  }
                  if (pStr.trim()) pTexts.push(pStr.trim());
                }
                textContent = pTexts.join(' ').trim();
              } else {
                const tNodes = node.getElementsByTagName('a:t');
                let tList = [];
                for (let k = 0; k < tNodes.length; k++) {
                  tList.push(tNodes[k].textContent || '');
                }
                textContent = tList.join('').trim();
              }

              if (textContent) {
                const isTitleShape = phType === 'title' || phType === 'ctrTitle' || shapeName.includes('제목') || shapeName.toLowerCase().includes('title');
                shapes.push({ x, y, cx, cy, text: textContent, shapeName, phType, isTitleShape });
                if (!slides_text_map[slideNum]) {
                  slides_text_map[slideNum] = [];
                }
                slides_text_map[slideNum].push(textContent);

                // 3-0-1. 텍스트 잘림(자동 축소) 위험 진단: PowerPoint가 도형에 텍스트가
                // 넘칠 때 자동으로 기록하는 a:normAutofit의 fontScale 값을 감지
                if (checkOverflow) {
                  const bodyPrNodes = node.getElementsByTagName('a:bodyPr');
                  const bodyPr = bodyPrNodes.length > 0 ? bodyPrNodes[0] : null;
                  if (bodyPr) {
                    const autofitNodes = bodyPr.getElementsByTagName('a:normAutofit');
                    if (autofitNodes.length > 0) {
                      const fontScaleAttr = autofitNodes[0].getAttribute('fontScale');
                      if (fontScaleAttr) {
                        const fontScalePct = Math.round(parseInt(fontScaleAttr, 10) / 1000);
                        if (fontScalePct > 0 && fontScalePct < 100) {
                          const exists = allOverflows.some(e =>
                            e.fileName === file.name &&
                            e.slideNum === slideNum &&
                            e.shapeName === shapeName
                          );
                          if (!exists) {
                            allOverflows.push({
                              fileName: file.name,
                              slideNum,
                              shapeName: shapeName || '(이름 없음)',
                              text: textContent.slice(0, 60),
                              fontScalePct,
                              guide: `PowerPoint가 이 도형의 글자 크기를 원래의 ${fontScalePct}%로 자동 축소했습니다. 텍스트가 도형 크기에 비해 많아 잘림/축소가 발생했을 가능성이 있습니다.`
                            });
                            fileOverflowCount++;
                          }
                        }
                      }
                    }
                  }
                }

                // 3-0-2. 폰트 통일성 검사용 사용 폰트 수집 (문서 전체 분석 후 소수 폰트 판별)
                if (checkFontConsistency) {
                  // 실제 글자가 있는 run에 적용되는 폰트만 수집 (run 서식 → 문단 수준별 목록 기본값 순)
                  // 쓰이지 않는 목록 수준 기본값(lstStyle lvl2~9)이나 문단 끝 서식(endParaRPr)의 폰트는 제외
                  const fontTypefaces = collect_applied_fonts(node);
                  fontTypefaces.forEach(typeface => {
                    fileFontUsages.push({ slideNum, shapeName: shapeName || '(이름 없음)', typeface, text: textContent.slice(0, 40) });
                  });
                }
              }
            }
          }

          // 3. 오탈자 점검 수행 (모든 텍스트 대상)
          if (checkTypos) {
            shapes.forEach(shape => {
              const text = shape.text;
              
              // 등록된 사전 키워드들 검사
              Object.keys(mergedDict).forEach(typo => {
                // 한글 조사 등 경계 고려 정규식 생성
                // 예: '역활이', '역활을'도 잡히도록 단어 포함 여부 검증
                if (text.includes(typo) && validate_typo_match(text, typo)) {
                  // 문장 내 중복 검출 방지
                  const exists = allTypos.some(t => 
                    t.fileName === file.name && 
                    t.slideNum === slideNum && 
                    t.sentence === text && 
                    t.typo === typo
                  );

                  if (!exists) {
                    const info = mergedDict[typo];
                    allTypos.push({
                      fileName: file.name,
                      slideNum,
                      sentence: text,
                      typo,
                      correction: info.correction,
                      type: info.type,
                      desc: info.desc
                    });
                    fileTyposCount++;
                  }
                }
              });
            });
          }

          // 3-2. 대체텍스트 검색 및 추출 수행
          if (checkAltText) {
            const cNvPrs = xmlDoc.getElementsByTagName('*');
            for (let i = 0; i < cNvPrs.length; i++) {
              const node = cNvPrs[i];
              const localName = node.localName || node.tagName.split(':').pop();
              if (localName === 'cNvPr') {
                const name = node.getAttribute('name') || '';
                const descr = node.getAttribute('descr') || '';
                const parentNode = node.parentNode;
                const parentName = parentNode ? (parentNode.localName || parentNode.tagName.split(':').pop()) : '';
                
                // 그림(pic), 비디오, 그룹, 스마트아트 등 대체텍스트가 필요한 성격의 개체들 체크
                const isVisualElement = parentName === 'pic' || parentName === 'graphicFrame' || parentName === 'grpSp' || 
                  name.toLowerCase().includes('picture') || name.toLowerCase().includes('그림') || 
                  name.toLowerCase().includes('image') || name.toLowerCase().includes('이미지') ||
                  name.toLowerCase().includes('chart') || name.toLowerCase().includes('차트') ||
                  name.toLowerCase().includes('diagram') || name.toLowerCase().includes('다이어그램');
                
                if (isVisualElement && descr.trim()) {
                  const exists = allAltTexts.some(e => 
                    e.fileName === file.name && 
                    e.slideNum === slideNum && 
                    e.objName === name &&
                    e.descr === descr
                  );
                  if (!exists) {
                    allAltTexts.push({
                      fileName: file.name,
                      slideNum,
                      objName: name,
                      descr: descr,
                      guide: '개체에 등록되어 있는 대체텍스트 내용입니다.'
                    });
                    fileAltErrorsCount++;
                  }
                }
              }
            }
          }

          // 3-3. 특정 단어 검증 수행
          if (checkForbiddenWords && forbiddenWordsText.trim()) {
            const targetWords = forbiddenWordsText.split('\n')
              .map(w => w.trim())
              .filter(w => w.length > 0);

            shapes.forEach(shape => {
              const text = shape.text;
              targetWords.forEach(word => {
                if (text.includes(word)) {
                  const exists = allForbiddens.some(e => 
                    e.fileName === file.name && 
                    e.slideNum === slideNum && 
                    e.sentence === text && 
                    e.word === word
                  );
                  if (!exists) {
                    allForbiddens.push({
                      fileName: file.name,
                      slideNum,
                      sentence: text,
                      word,
                      error: `지정 단어 검출 (${word})`,
                      guide: `문서 본문 내에 점검 지정 단어인 "${word}"가 포함되어 있습니다. 최종 제출 시 적절한 표현인지 확인해 주세요.`
                    });
                    fileForbiddenCount++;
                  }
                }
              });
            });
          }

          // 3-3-1. 개인정보/민감정보 패턴 검출
          if (checkPII) {
            shapes.forEach(shape => {
              find_pii_matches(shape.text).forEach(({ key, matched, guide }) => {
                const exists = allPii.some(e =>
                  e.fileName === file.name &&
                  e.slideNum === slideNum &&
                  e.sentence === shape.text &&
                  e.matched === matched
                );
                if (!exists) {
                  allPii.push({
                    fileName: file.name,
                    slideNum,
                    sentence: shape.text,
                    type: key,
                    matched,
                    guide
                  });
                  filePiiCount++;
                }
              });
            });
          }

          // 3-3-2. 괄호 짝 불일치 검출
          if (checkParenMismatch) {
            shapes.forEach(shape => {
              find_paren_mismatches(shape.text).forEach(({ char, context, guide }) => {
                const exists = allParenMismatches.some(e =>
                  e.fileName === file.name &&
                  e.slideNum === slideNum &&
                  e.sentence === shape.text &&
                  e.context === context &&
                  e.char === char
                );
                if (!exists) {
                  allParenMismatches.push({
                    fileName: file.name,
                    slideNum,
                    sentence: shape.text,
                    char,
                    context,
                    guide
                  });
                  fileParenCount++;
                }
              });
            });
          }

          // 3-4. 영어/한글 혼용 단어 검증 수행
          if (checkEngKoMixed) {
            shapes.forEach(shape => {
              const text = shape.text;
              const words = text.split(/\s+/);
              words.forEach(word => {
                const cleanWord = word.replace(/^[.,;:!?()\[\]"']+|[.,;:!?()\[\]"']+$/g, '');
                const mixRegex = /[a-zA-Z][가-힣ㄱ-ㅎㅏ-ㅣ]|[가-힣ㄱ-ㅎㅏ-ㅣ][a-zA-Z]/;
                if (mixRegex.test(cleanWord)) {
                  const exists = allEngKoMixed.some(e => 
                    e.fileName === file.name && 
                    e.slideNum === slideNum && 
                    e.word === cleanWord &&
                    e.sentence === text
                  );
                  if (!exists) {
                    allEngKoMixed.push({
                      fileName: file.name,
                      slideNum,
                      sentence: text,
                      word: cleanWord,
                      error: '영어/한글 혼용 단어 검출',
                      guide: `단어 "${cleanWord}" 내에 영어와 한글이 공백 없이 혼용되어 표시되어 있습니다. 오타가 아닌지(예: re에이전트 등) 혹은 의도된 결합 표기인지 확인해 주세요.`
                    });
                    fileEngKoMixedCount++;
                  }
                }
              });
            });
          }

          // 3-5. 동일 단어 중복 검증 수행
          if (check_duplicate_words) {
            shapes.forEach(shape => {
              const text = shape.text;
              const matches = [...text.matchAll(/(\S{2,})\s*\1/g)];
              matches.forEach(match => {
                const duplicated_word = match[1];
                const matched_text = match[0];
                
                // 숫자로만 구성되었거나 숫자와 결합된 단순 기호 시퀀스인 경우 중복 검사 제외
                const is_numeric = /^[0-9.,()\-/[\]\s]+$/.test(duplicated_word);
                if (is_numeric) return;

                // 단어 경계가 제대로 지켜지지 않은 경우 제외 (예: xxxse sexxx 등)
                if (!check_word_boundary(text, match.index, match[0].length, duplicated_word)) return;

                const exists = all_duplicates.some(e => 
                  e.fileName === file.name && 
                  e.slideNum === slideNum && 
                  e.sentence === text && 
                  e.word === matched_text
                );
                if (!exists) {
                  all_duplicates.push({
                    fileName: file.name,
                    slideNum,
                    sentence: text,
                    word: matched_text,
                    duplicateWord: duplicated_word,
                    error: '동일 단어 중복 검출',
                    guide: `문서 본문 내에 동일한 단어 "${duplicated_word}"가 연속으로 중복 기재되어 있습니다. ("${matched_text}")`
                  });
                  file_duplicate_count++;
                }
              });
            });
          }

          // 4. 슬라이드 상단 타이틀 수집 및 넘버링 분류 준비
          // 보통 상단 타이틀은 Y 좌표가 약 1,300,000 EMU 이하인 개체에 해당
          // 전체 슬라이드 X 중앙선은 대략 6,000,000 EMU
          // 3-6. 맥 이미지 누락 검증 수행
          if (checkMacImages) {
            const slideRelsPath = slidePath.replace('ppt/slides/slide', 'ppt/slides/_rels/slide') + '.rels';
            let relsMap = {};
            if (zip.files[slideRelsPath]) {
              try {
                const relsXmlStr = await zip.file(slideRelsPath).async('text');
                const relsDoc = parser.parseFromString(relsXmlStr, 'application/xml');
                const relationships = relsDoc.getElementsByTagName('Relationship');
                for (let rIdx = 0; rIdx < relationships.length; rIdx++) {
                  const rel = relationships[rIdx];
                  const rId = rel.getAttribute('Id');
                  const target = rel.getAttribute('Target');
                  const type = rel.getAttribute('Type');
                  relsMap[rId] = { target, type };
                }
              } catch (relsErr) {
                console.warn(`${slideRelsPath} 관계 파일 파싱 실패:`, relsErr);
              }
            }

            const blipNodes = xmlDoc.getElementsByTagName('*');
            const blips = [];
            for (let bIdx = 0; bIdx < blipNodes.length; bIdx++) {
              const bNode = blipNodes[bIdx];
              const bName = bNode.localName || bNode.tagName.split(':').pop();
              if (bName === 'blip') {
                let rEmbed = bNode.getAttribute('r:embed') || bNode.getAttribute('embed') || bNode.getAttribute('r:link') || bNode.getAttribute('link');
                if (!rEmbed) {
                  const embedAttr = bNode.getAttributeNodeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed') || 
                                    bNode.getAttributeNodeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'link');
                  if (embedAttr) rEmbed = embedAttr.value;
                }
                if (rEmbed) {
                  blips.push(rEmbed);
                }
              }
            }

            blips.forEach(rId => {
              const relInfo = relsMap[rId];
              if (!relInfo) {
                const exists = allMacImageErrors.some(e => 
                  e.fileName === file.name && 
                  e.slideNum === slideNum && 
                  e.rId === rId
                );
                if (!exists) {
                  allMacImageErrors.push({
                    fileName: file.name,
                    slideNum,
                    errorType: '관계 정의 누락 (Relationship Missing)',
                    rId,
                    targetPath: '없음',
                    desc: `슬라이드 내 이미지가 관계 ID "${rId}"를 참조하고 있으나, 관계 정의(.rels) 파일에 해당 ID가 누락되어 이미지가 표시되지 않습니다.`
                  });
                  fileMacImageCount++;
                }
              } else {
                const target = relInfo.target;
                let cleanTarget = target;
                if (target.startsWith('../')) {
                  cleanTarget = 'ppt/' + target.replace('../', '');
                } else if (target.startsWith('media/')) {
                  cleanTarget = 'ppt/' + target;
                } else if (!target.startsWith('ppt/')) {
                  cleanTarget = 'ppt/media/' + target;
                }

                const cleanTargetLower = cleanTarget.toLowerCase();
                const fileExists = mediaFilesLower.includes(cleanTargetLower);
                const isExternal = target.includes('://') || target.startsWith('/') || /^[a-zA-Z]:/.test(target);

                if (isExternal) {
                  const exists = allMacImageErrors.some(e => 
                    e.fileName === file.name && 
                    e.slideNum === slideNum && 
                    e.rId === rId
                  );
                  if (!exists) {
                    allMacImageErrors.push({
                      fileName: file.name,
                      slideNum,
                      errorType: '외부 절대 경로 참조 (External Link)',
                      rId,
                      targetPath: target,
                      desc: `이미지가 외부 절대 경로 "${target}"로 연결되어 있어 다른 기기에서 열었을 때 깨질 수 있습니다.`
                    });
                    fileMacImageCount++;
                  }
                } else if (!fileExists) {
                  const exists = allMacImageErrors.some(e => 
                    e.fileName === file.name && 
                    e.slideNum === slideNum && 
                    e.rId === rId
                  );
                  if (!exists) {
                    allMacImageErrors.push({
                      fileName: file.name,
                      slideNum,
                      errorType: '이미지 파일 누락 (Media File Missing)',
                      rId,
                      targetPath: cleanTarget,
                      desc: `관계 정의 상 이미지 경로는 "${cleanTarget}"이나, PPTX 파일 내부에 리소스 파일이 실제로 누락되어 있습니다.`
                    });
                    fileMacImageCount++;
                  }
                }
              }
            });
          }

          if (checkNumbering) {
            // 💡 [규칙 1~6] 표준 상단 영역 목차 헤더 수집
            let level1Text = ''; // 1레벨 (우측 대주제)
            let level2Text = ''; // 2레벨 (좌측상단 중분류)
            let level3Text = ''; // 3레벨 (좌측하단 소분류/메인타이틀)
            let rightPageText = '';

            const roman_regex = /^\s*(I|II|III|IV|V|VI|VII|VIII|IX|X)[\.\s]/i;
            const num_regex = /^\s*([0-9]+(\.[0-9]+)*)[\s\.]/;
            const year_regex = /^\s*(19|20)\d{2}\b/;

            // 상단 영역에 위치한 도형들(y<1300000 또는 제목 도형) 수집
            const topHeaderShapes = shapes.filter(s => {
              if (!s.text || !s.text.trim()) return false;
              const trimmed = s.text.trim();
              // 규칙 6: 3레벨 이후("<"로 시작)는 3레벨 넘버링 검증 대상에서 제외
              if (trimmed.startsWith('<')) return false;
              // 연도 표기(예: 2026 가트너...) 제외
              if (year_regex.test(trimmed)) return false;
              // 본문 긴 요약문(거버닝 메시지) 제외
              if (trimmed.length > 60) return false;
              // 파이프('|')로 구분된 본문 항목/과제 배너(예: "8. ... | 과제 9. ...") 제외
              if (trimmed.includes('|')) return false;

              if (s.isTitleShape) return true;
              if (s.y !== null && s.y < 1300000) return true;
              return false;
            });

            let level1FromRight = false;
            topHeaderShapes.forEach(s => {
              const txt = s.text.trim();
              const hasRoman = roman_regex.test(txt);
              const numM = txt.match(num_regex);
              const isRightArea = s.x !== null && s.x >= 5500000;

              // 1레벨 판별: 우측 영역(x>=5500000)의 장 번호 또는 로마자 장 제목 (좌측/중앙 본문 'N. 항목'이 우측 대주제를 덮어쓰지 않도록 보호)
              if (hasRoman && (isRightArea || !level1FromRight)) {
                level1Text = txt;
                if (isRightArea) level1FromRight = true;
              } else if (numM) {
                const parts = numM[1].split('.');
                if (parts.length === 1 && isRightArea) {
                  // 1레벨 (예: 우측 상단 7. 기대효과 분석)
                  level1Text = txt;
                  level1FromRight = true;
                } else if (parts.length === 2) {
                  // 2레벨 (예: 7.2 정량적 기대효과)
                  level2Text = txt;
                } else if (parts.length >= 3) {
                  // 3레벨 (예: 7.2.3 항목별 정량적 기대효과 산출)
                  level3Text = txt;
                }
              } else if (s.isTitleShape || s.shapeName.includes('제목') || s.shapeName.toLowerCase().includes('title')) {
                // 숫자는 없지만 명시적 제목 개체
                if (!level3Text) level3Text = txt;
              }

              // 우측 페이지 번호
              if (s.x !== null && s.x >= 6000000) {
                const pM = txt.match(/(?:Page|P\.|-)?\s*(\d+)\s*(?:-)?$/i);
                if (pM && !numM && !hasRoman) {
                  rightPageText = txt;
                }
              }
            });

            // 규칙 4: 3레벨이 하위에 없는 경우 2레벨이 3레벨로 작성되어 지는 경우 (간지/개요 등)
            if (!level3Text && level2Text) {
              level3Text = level2Text;
            }

            slideList.push({
              slideNum,
              level1: level1Text,
              level2: level2Text,
              level3: level3Text,
              rightTitle: rightPageText
            });

            if (rightPageText) {
              const pageMatch = rightPageText.match(/(?:Page|P\.|-)?\s*(\d+)\s*(?:-)?$/i);
              if (pageMatch) {
                detectedPages.push(parseInt(pageMatch[1], 10));
              }
            }
          }
        }

        // 6. 폰트 통일성 분석: 파일 전체에서 사용된 폰트를 집계해, 다수 폰트(표준 폰트)와
        // 다른 소수 폰트가 사용된 위치를 결과로 등록한다.
        if (checkFontConsistency && fileFontUsages.length > 0) {
          const fontCounts = {};
          fileFontUsages.forEach(({ typeface }) => {
            fontCounts[typeface] = (fontCounts[typeface] || 0) + 1;
          });
          const sortedFonts = Object.entries(fontCounts).sort((a, b) => b[1] - a[1]);
          if (sortedFonts.length > 1) {
            const dominantFont = sortedFonts[0][0];
            fileFontUsages.forEach(({ slideNum, shapeName, typeface, text }) => {
              if (typeface !== dominantFont) {
                const exists = allFontIssues.some(e =>
                  e.fileName === file.name &&
                  e.slideNum === slideNum &&
                  e.shapeName === shapeName &&
                  e.typeface === typeface
                );
                if (!exists) {
                  allFontIssues.push({
                    fileName: file.name,
                    slideNum,
                    shapeName,
                    typeface,
                    dominantFont,
                    text,
                    guide: `이 문서에서 가장 많이 사용된 폰트는 "${dominantFont}"인데, 이 위치는 "${typeface}" 폰트를 사용하고 있습니다. 의도된 강조가 아니라면 폰트를 통일해 주세요.`
                  });
                  fileFontIssueCount++;
                }
              }
            });
          }
        }

        let startPage = 1;
        try {
          const presXmlStr = await zip.file('ppt/presentation.xml').async('text');
          const presParser = new DOMParser();
          const presDoc = presParser.parseFromString(presXmlStr, 'application/xml');
          let presEl = presDoc.getElementsByTagName('p:presentation')[0] || presDoc.getElementsByTagName('presentation')[0];
          if (!presEl) {
            const allEls = presDoc.getElementsByTagName('*');
            for (let i = 0; i < allEls.length; i++) {
              const el = allEls[i];
              const localName = el.localName || el.tagName.split(':').pop();
              if (localName === 'presentation') {
                presEl = el;
                break;
              }
            }
          }
          if (presEl) {
            const attrVal = presEl.getAttribute('firstSlideNum');
            if (attrVal !== null && attrVal !== undefined) {
              startPage = parseInt(attrVal, 10);
            }
          }
        } catch (presErr) {
          console.warn('ppt/presentation.xml 파싱 실패. 기본값 1 적용:', presErr);
        }
        const endPage = startPage + slideFiles.length - 1;
        allPageRanges.push({
          fileName: file.name,
          startPage,
          endPage,
          totalSlides: slideFiles.length
        });

        // 💡 [규칙 1~6] 표준 상단 넘버링 규칙 정밀 검증
        if (checkNumbering) {
          let lastL1Val = null;
          let lastL1Text = '';
          let lastL2NumStr = null;
          let lastL2SubVal = null;
          let lastL3NumStr = null;
          let lastL3L2Prefix = null;
          let lastL3SubVal = null;
          let lastAltInfo = null;

          const roman_map = { I:1, II:2, III:3, IV:4, V:5, VI:6, VII:7, VIII:8, IX:9, X:10 };
          const roman_regex = /^\s*(I|II|III|IV|V|VI|VII|VIII|IX|X)[\.\s]/i;
          const num_regex = /^\s*([0-9]+(\.[0-9]+)*)[\s\.]/;

          for (let i = 0; i < slideList.length; i++) {
            const slide = slideList[i];
            const { level1, level2, level3, rightTitle } = slide;

            // 1) 1레벨(우측 대주제) 검증
            let currentL1Val = null;
            if (level1) {
              const rM = level1.match(roman_regex);
              const nM = level1.match(num_regex);
              if (rM) {
                currentL1Val = roman_map[rM[1].toUpperCase()] || null;
              } else if (nM) {
                currentL1Val = parseInt(nM[1], 10);
              }

              if (currentL1Val !== null && lastL1Val !== null && currentL1Val !== lastL1Val) {
                if (currentL1Val !== lastL1Val + 1) {
                  allNumberings.push({
                    fileName: file.name,
                    slideNum: slide.slideNum,
                    area: '1레벨 (우측 대주제)',
                    text: level1,
                    error: `대주제(1레벨) 순차성 단절`,
                    guide: `대주제 장 번호가 순차적으로 1씩 증가하지 않고 단절되었습니다. (이전: ${lastL1Val}장 ➜ 현재: ${currentL1Val}장)`
                  });
                  fileNumErrorsCount++;
                }
              }
              if (currentL1Val !== null) {
                lastL1Val = currentL1Val;
                lastL1Text = level1;
              }
            }

            // 💡 1) 2레벨(좌측상단 중분류) 검증: " " (공백)은 아무것도 없는 것으로 인식!
            const cleanL2 = (level2 || '').trim();
            const m2 = cleanL2 ? cleanL2.match(num_regex) : null;
            const l2Parts = (m2 && m2[1].split('.').length === 2) ? m2[1].split('.').map(n => parseInt(n, 10)) : null;

            if (l2Parts) {
              const majorPart = l2Parts[0];
              const subPart = l2Parts[1];
              const l2NumStr = m2[1];

              // 1레벨(대주제)과 상위 계층 일치 검증
              if (lastL1Val !== null && majorPart !== lastL1Val) {
                allNumberings.push({
                  fileName: file.name,
                  slideNum: slide.slideNum,
                  area: '2레벨 (좌측상단 중분류)',
                  text: cleanL2,
                  error: `2레벨 상위 계층 불일치 (${l2NumStr})`,
                  guide: `현재 대주제(1레벨) 번호는 "${lastL1Val}"인데, 중분류(2레벨)의 앞자리 번호는 "${majorPart}"로 서로 모순됩니다.`
                });
                fileNumErrorsCount++;
              }

              // 동일 1레벨 내에서 2레벨 순차 증가 검증
              if (lastL2NumStr && l2NumStr !== lastL2NumStr) {
                const prevParts = lastL2NumStr.split('.').map(n => parseInt(n, 10));
                if (prevParts[0] === majorPart && subPart !== lastL2SubVal + 1) {
                  allNumberings.push({
                    fileName: file.name,
                    slideNum: slide.slideNum,
                    area: '2레벨 (좌측상단 중분류)',
                    text: cleanL2,
                    error: `2레벨 중분류 순차성 단절 (${l2NumStr})`,
                    guide: `중분류 일련번호가 순차적으로 증가하지 않고 단절되었습니다. (이전: ${lastL2NumStr} ➜ 현재: ${l2NumStr})`
                  });
                  fileNumErrorsCount++;
                }
              }

              lastL2NumStr = l2NumStr;
              lastL2SubVal = subPart;
            }

            // 💡 2) 3레벨(좌측하단 소분류/메인타이틀) 검증
            // [사용자 규칙] 2레벨이 없는 것은 3레벨에 X.X 형태로 순차적으로 넘버링되는 것이 규칙!
            const cleanL3 = (level3 || '').trim();

            if (cleanL3) {
              const m3 = cleanL3.match(num_regex);
              const altMatch = cleanL3.match(/\((\d+)\/(\d+)\)\s*$/);
              const pureTitle = cleanL3.replace(/\s*\(\d+\/\d+\)\s*$/, '').trim();
              const l3MainTitle = pureTitle.split('>')[0].trim();
              const l4SubTopic = pureTitle.includes('>') ? pureTitle.split('>').slice(1).join('>').trim() : '';

              if (m3) {
                const rawNum = m3[1];
                const parts = rawNum.split('.').map(n => parseInt(n, 10));

                // 💡 [규칙 반영] 2레벨이 없는 슬라이드는 3레벨에 X.X 형태로 순차적으로 넘버링되는 것이 규칙!
                if (parts.length === 2) {
                  const majorPart = parts[0];
                  const subPart = parts[1];

                  // 1레벨(대주제)과 상위 번호 일치 검증
                  if (lastL1Val !== null && majorPart !== lastL1Val) {
                    allNumberings.push({
                      fileName: file.name,
                      slideNum: slide.slideNum,
                      area: '3레벨 (좌측하단 소분류)',
                      text: cleanL3,
                      error: `상위 계층 불일치 (${rawNum})`,
                      guide: `현재 대주제(1레벨) 번호는 "${lastL1Val}"인데, 제목 번호의 앞자리는 "${majorPart}"입니다.`
                    });
                    fileNumErrorsCount++;
                  }

                  // 3레벨에 온 X.X 형태의 순차적 넘버링 검증
                  if (lastL2NumStr && rawNum !== lastL2NumStr) {
                    const prevParts = lastL2NumStr.split('.').map(n => parseInt(n, 10));
                    if (prevParts[0] === majorPart && subPart !== lastL2SubVal + 1) {
                      allNumberings.push({
                        fileName: file.name,
                        slideNum: slide.slideNum,
                        area: '3레벨 (좌측하단 소분류)',
                        text: cleanL3,
                        error: `2레벨 순차성 단절 (${rawNum})`,
                        guide: `2레벨 없는 슬라이드의 3레벨 일련번호(X.X)가 순차적으로 증가하지 않고 단절되었습니다. (이전: ${lastL2NumStr} ➜ 현재: ${rawNum})`
                      });
                      fileNumErrorsCount++;
                    }
                  }

                  // 3레벨의 X.X가 2레벨 및 3레벨 상태로 승계됨
                  lastL2NumStr = rawNum;
                  lastL2SubVal = subPart;
                  lastL3NumStr = rawNum;
                  lastL3L2Prefix = rawNum;
                  lastL3SubVal = null;
                  if (altMatch) {
                    lastAltInfo = { pureTitle, l3MainTitle, l4SubTopic, curPage: parseInt(altMatch[1], 10), totPage: parseInt(altMatch[2], 10) };
                  } else {
                    lastAltInfo = { pureTitle, l3MainTitle, l4SubTopic, curPage: 1, totPage: 1 };
                  }

                } else if (parts.length >= 3) {
                  // 일반적인 3레벨 X.X.X 형태
                  const l2Prefix = `${parts[0]}.${parts[1]}`;
                  const l3SubVal = parts[2];

                  // 2레벨과의 상위 계층 번호 일치 검증 (슬라이드에 명시적 2레벨이 있는 경우)
                  if (cleanL2 && lastL2NumStr && l2Prefix !== lastL2NumStr) {
                    allNumberings.push({
                      fileName: file.name,
                      slideNum: slide.slideNum,
                      area: '3레벨 (좌측하단 소분류)',
                      text: cleanL3,
                      error: `3레벨 상위 계층 불일치 (${rawNum})`,
                      guide: `소제목 번호("${rawNum}")의 상위 계층은 "${l2Prefix}"이나, 현재 중분류는 "${lastL2NumStr}"입니다.`
                    });
                    fileNumErrorsCount++;
                  }

                  // 3레벨 번호의 l2Prefix를 통해 2레벨 상시 동기화
                  lastL2NumStr = l2Prefix;
                  lastL2SubVal = parts[1];

                  // 💡 2레벨 변경 감지: 3레벨 접두사(l2Prefix) 기준!
                  const isL2Changed = lastL3L2Prefix !== null && l2Prefix !== lastL3L2Prefix;

                  if (isL2Changed) {
                    // 2레벨 자체의 순차성 점검 (동일 1레벨 내에서 2레벨이 1씩 증가하는지)
                    const prevL2Parts = lastL3L2Prefix.split('.').map(n => parseInt(n, 10));
                    if (prevL2Parts[0] === parts[0]) {
                      const prevSub = prevL2Parts[1];
                      const curSub = parts[1];
                      if (curSub !== prevSub + 1) {
                        allNumberings.push({
                          fileName: file.name,
                          slideNum: slide.slideNum,
                          area: '2레벨 (중분류 번호)',
                          text: cleanL3,
                          error: `2레벨 중분류 순차성 단절 (${l2Prefix})`,
                          guide: `중분류 일련번호가 순차적으로 증가하지 않고 단절되었습니다. (이전: ${lastL3L2Prefix} ➜ 현재: ${l2Prefix})`
                        });
                        fileNumErrorsCount++;
                      }
                    }

                    // 새로운 2레벨 하위의 첫 3레벨 소분류 시작 번호 점검 (.1 권장, 단 선행 2레벨 단독 슬라이드가 있었던 경우 .2 허용)
                    const hasPriorL2Standalone = (lastL3NumStr === l2Prefix) || (lastL3SubVal === null);
                    const isValidStartVal = (l3SubVal === 1) || (l3SubVal === 2 && hasPriorL2Standalone);

                    if (!isValidStartVal) {
                      allNumberings.push({
                        fileName: file.name,
                        slideNum: slide.slideNum,
                        area: '3레벨 (좌측하단 소분류)',
                        text: cleanL3,
                        error: `3레벨 소분류 시작 번호 오류 (${rawNum})`,
                        guide: `중분류가 변경("${lastL3L2Prefix}" ➜ "${l2Prefix}")된 후 첫 소분류는 "${l2Prefix}.1"부터 순차 시작해야 합니다. (현재: ${rawNum})`
                      });
                      fileNumErrorsCount++;
                    }

                    // 새 목차인데 연속 페이지 표기가 붙어있으면 1부터 시작해야 함
                    if (altMatch) {
                      const curPage = parseInt(altMatch[1], 10);
                      if (curPage !== 1) {
                        allNumberings.push({
                          fileName: file.name,
                          slideNum: slide.slideNum,
                          area: '3레벨 (좌측하단 소분류)',
                          text: cleanL3,
                          error: `연속 페이지 시작 번호 오류`,
                          guide: `새로운 연속 목차가 시작될 때는 1페이지부터 시작해야 합니다. (현재: ${curPage}/${altMatch[2]})`
                        });
                        fileNumErrorsCount++;
                      }
                    }
                  } else if (lastL3NumStr !== null) {
                    // 동일 2레벨 내에서의 검증
                    if (rawNum === lastL3NumStr) {
                      // 동일 3레벨 번호: 4레벨 세부 주제(>)가 변경되거나 동일 세부 주제가 연속되는 경우
                      const isSameDetailTopic = (lastAltInfo && lastAltInfo.l3MainTitle === l3MainTitle && lastAltInfo.l4SubTopic === l4SubTopic);

                      if (isSameDetailTopic) {
                        // 동일 세부 주제 연속 -> (순번/총페이지수) 점검
                        if (!altMatch) {
                          allNumberings.push({
                            fileName: file.name,
                            slideNum: slide.slideNum,
                            area: '3레벨 (좌측하단 소분류)',
                            text: cleanL3,
                            error: `연속 슬라이드 페이지 표기 누락 (${rawNum})`,
                            guide: `이전 슬라이드와 동일한 소제목("${pureTitle}")이 연속되고 있으나, 제목 끝에 "(순번/총페이지수)" (예: (1/2), (2/2)) 표기가 누락되었습니다.`
                          });
                          fileNumErrorsCount++;
                        } else if (lastAltInfo) {
                          const curPage = parseInt(altMatch[1], 10);
                          const totPage = parseInt(altMatch[2], 10);
                          if (totPage !== lastAltInfo.totPage) {
                            allNumberings.push({
                              fileName: file.name,
                              slideNum: slide.slideNum,
                              area: '3레벨 (좌측하단 소분류)',
                              text: cleanL3,
                              error: `연속 페이지 총 페이지수 불일치`,
                              guide: `연속된 목차의 총 페이지수(분모)가 이전 슬라이드(${lastAltInfo.totPage}장)와 현재 슬라이드(${totPage}장)가 일치하지 않습니다.`
                            });
                            fileNumErrorsCount++;
                          }
                          if (curPage !== lastAltInfo.curPage + 1) {
                            allNumberings.push({
                              fileName: file.name,
                              slideNum: slide.slideNum,
                              area: '3레벨 (좌측하단 소분류)',
                              text: cleanL3,
                              error: `연속 페이지 순번 단절`,
                              guide: `연속 페이지 번호(분자)가 순차적으로 증가하지 않았습니다. (이전: ${lastAltInfo.curPage} ➜ 현재: ${curPage})`
                            });
                            fileNumErrorsCount++;
                          }
                        }
                      } else if (altMatch) {
                        // 동일 3레벨 내에서 4레벨 세부 주제가 바뀌었는데 연속 페이지 표기가 있는 경우 -> 1부터 시작해야 함
                        const curPage = parseInt(altMatch[1], 10);
                        if (curPage !== 1) {
                          allNumberings.push({
                            fileName: file.name,
                            slideNum: slide.slideNum,
                            area: '3레벨 (좌측하단 소분류)',
                            text: cleanL3,
                            error: `연속 페이지 시작 번호 오류`,
                            guide: `새로운 세부 목차가 시작될 때는 1페이지부터 시작해야 합니다. (현재: ${curPage}/${altMatch[2]})`
                          });
                          fileNumErrorsCount++;
                        }
                      }
                    } else {
                      // 3레벨 번호가 순차적으로 1씩 증가해야 하는 경우 (예: 5.2.4 ➜ 5.2.5)
                      if (lastL3SubVal !== null && l3SubVal !== lastL3SubVal + 1) {
                        allNumberings.push({
                          fileName: file.name,
                          slideNum: slide.slideNum,
                          area: '3레벨 (좌측하단 소분류)',
                          text: cleanL3,
                          error: `3레벨 소분류 순차성 단절 (${rawNum})`,
                          guide: `소분류 번호가 순차적으로 1씩 증가하지 않고 단절되었습니다. (이전: ${lastL3NumStr} ➜ 현재: ${rawNum})`
                        });
                        fileNumErrorsCount++;
                      }
                      if (altMatch) {
                        const curPage = parseInt(altMatch[1], 10);
                        if (curPage !== 1) {
                          allNumberings.push({
                            fileName: file.name,
                            slideNum: slide.slideNum,
                            area: '3레벨 (좌측하단 소분류)',
                            text: cleanL3,
                            error: `연속 페이지 시작 번호 오류`,
                            guide: `새로운 연속 목차가 시작될 때는 1페이지부터 시작해야 합니다. (현재: ${curPage}/${altMatch[2]})`
                          });
                          fileNumErrorsCount++;
                        }
                      }
                    }
                  } else {
                    // 최초 3레벨 진입 시 .1 권장 (단 선행 2레벨 단독 슬라이드가 있었던 경우 .2 허용)
                    const hasPriorL2Standalone = (lastL2NumStr === l2Prefix);
                    const isValidStartVal = (l3SubVal === 1) || (l3SubVal === 2 && hasPriorL2Standalone);

                    if (!isValidStartVal) {
                      allNumberings.push({
                        fileName: file.name,
                        slideNum: slide.slideNum,
                        area: '3레벨 (좌측하단 소분류)',
                        text: cleanL3,
                        error: `3레벨 소분류 시작 번호 오류 (${rawNum})`,
                        guide: `새로운 중분류 하위의 첫 소분류는 ${l2Prefix}.1부터 순차 시작해야 합니다. (현재: ${rawNum})`
                      });
                      fileNumErrorsCount++;
                    }
                  }

                  lastL3NumStr = rawNum;
                  lastL3L2Prefix = l2Prefix;
                  lastL3SubVal = l3SubVal;
                  if (altMatch) {
                    lastAltInfo = { pureTitle, l3MainTitle, l4SubTopic, curPage: parseInt(altMatch[1], 10), totPage: parseInt(altMatch[2], 10) };
                  } else {
                    lastAltInfo = { pureTitle, l3MainTitle, l4SubTopic, curPage: 1, totPage: 1 };
                  }
                }
              }
            }

            // 우측 페이지 번호 시퀀스 검증
            if (rightTitle) {
              const pMatch = rightTitle.match(/(?:Page|P\.|-)?\s*(\d+)\s*(?:-)?$/i);
              if (pMatch) {
                // 페이지 번호 검증 유지
              }
            }
          }
        }
        }
        }

        if (check_ai_typos && (apiKey || llmProvider === 'omniroute')) {
          try {
            const aiTypos = await call_gemini_ai_typos(file.name, slides_text_map, apiKey, llmProvider, omniRouteModel);
            aiTypos.forEach(t => {
              allTypos.push(t);
              fileTyposCount++;
            });
          } catch (err) {
            console.error("AI 오탈자 검증 중 오류 발생:", err);
          }
        }

        if (check_external_api && external_api_url) {
          try {
            const ext_typos = await call_external_spell_check(file.name, slides_text_map, external_api_url);
            ext_typos.forEach(t => {
              allTypos.push(t);
              fileTyposCount++;
            });
          } catch (err) {
            console.error("외부 맞춤법 API 검증 중 오류 발생:", err);
          }
        }

        stats.push({
          name: file.name,
          typos: fileTyposCount,
          numberingErrors: fileNumErrorsCount,
          altTextErrors: fileAltErrorsCount,
          forbiddenErrors: fileForbiddenCount,
          engKoMixedErrors: fileEngKoMixedCount,
          duplicateErrors: file_duplicate_count,
          macImageErrors: fileMacImageCount,
          piiErrors: filePiiCount,
          overflowErrors: fileOverflowCount,
          fontIssues: fileFontIssueCount,
          parenErrors: fileParenCount,
          startPage: allPageRanges[allPageRanges.length - 1]?.startPage ?? 1,
          endPage: allPageRanges[allPageRanges.length - 1]?.endPage ?? 1,
          totalSlides: allPageRanges[allPageRanges.length - 1]?.totalSlides ?? 1,
          isFilePatched: isFilePatched,
          patchCount: patchCount
        });
      }

      // 각 파일별 시작 페이지 맵 구성
      const startPageMap = {};
      stats.forEach(s => {
        startPageMap[s.name] = s.startPage;
      });

      // 모든 검출 결과 객체들에 displayPageNum 추가
      const addDisplayPageNum = (list) => {
        return list.map(item => {
          const start = startPageMap[item.fileName] || 1;
          const displayPageNum = start + item.slideNum - 1;
          return { ...item, displayPageNum };
        });
      };

      const finalTypos = addDisplayPageNum(allTypos);
      const finalNumberings = addDisplayPageNum(allNumberings);
      const finalAltTexts = addDisplayPageNum(allAltTexts);
      const finalForbiddens = addDisplayPageNum(allForbiddens);
      const finalEngKoMixed = addDisplayPageNum(allEngKoMixed);
      const finalDuplicates = addDisplayPageNum(all_duplicates);
      const finalMacImages = addDisplayPageNum(allMacImageErrors);
      const finalPii = addDisplayPageNum(allPii);
      const finalOverflows = addDisplayPageNum(allOverflows);
      const finalFontIssues = addDisplayPageNum(allFontIssues);
      const finalParenMismatches = addDisplayPageNum(allParenMismatches);

      setTypoResults(finalTypos);
      setNumberingResults(finalNumberings);
      setAltTextResults(finalAltTexts);
      setForbiddenResults(finalForbiddens);
      setEngKoMixedResults(finalEngKoMixed);
      set_duplicate_results(finalDuplicates);

      // 파일 간 슬라이드 번호 연속성(연결 상태) 사후 판정
      for (let pIdx = 0; pIdx < allPageRanges.length; pIdx++) {
        const cur = allPageRanges[pIdx];
        if (pIdx === 0) {
          cur.continuityStatus = '시작 파일';
          cur.isContinuous = true;
          cur.detail = `첫 번째 파일 (${cur.startPage}p ~ ${cur.endPage}p, 총 ${cur.totalSlides}장)`;
        } else {
          const prev = allPageRanges[pIdx - 1];
          const expectedStart = prev.endPage + 1;
          if (cur.startPage === expectedStart) {
            cur.continuityStatus = `정상 연결 (${prev.endPage}p ➔ ${cur.startPage}p)`;
            cur.isContinuous = true;
            cur.detail = `이전 파일(${prev.fileName})의 마지막 ${prev.endPage}p에 이어 ${cur.startPage}p부터 정상 시작됨`;
          } else {
            cur.continuityStatus = `단절 불일치 (예상 ${expectedStart}p ➔ 실제 ${cur.startPage}p)`;
            cur.isContinuous = false;
            cur.detail = `이전 파일(${prev.fileName})의 마지막 ${prev.endPage}p에 이어 ${expectedStart}p부터 시작해야 하나 실제 ${cur.startPage}p로 설정되어 연결이 단절되었습니다.`;
          }
        }
      }

      setPageRangeResults(allPageRanges);
      setMacImageResults(finalMacImages);
      setPiiResults(finalPii);
      setOverflowResults(finalOverflows);
      setFontResults(finalFontIssues);
      setParenResults(finalParenMismatches);
      setFileStats(stats);
      setIsValidated(true);
      setActiveResultTab('summary');

      persistValidationToHistory({
        fileNames: pptFiles.map(f => f.name),
        stats,
        typoResults: finalTypos,
        numberingResults: finalNumberings,
        altTextResults: finalAltTexts,
        forbiddenResults: finalForbiddens,
        engKoMixedResults: finalEngKoMixed,
        duplicateResults: finalDuplicates,
        pageRangeResults: allPageRanges,
        macImageResults: finalMacImages,
        piiResults: finalPii,
        overflowResults: finalOverflows,
        fontResults: finalFontIssues,
        parenResults: finalParenMismatches
      });
    } catch (err) {
      console.error('검증 중 오류 발생:', err);
      alert(`검증 오류 발생: ${err.message}`);
    } finally {
      setIsProcessing(false);
    }
  };

  // 점검 결과를 엑셀 파일로 추출
  const handleExportToExcel = () => {
    if (
      typoResults.length === 0 && 
      numberingResults.length === 0 && 
      altTextResults.length === 0 && 
      forbiddenResults.length === 0 &&
      engKoMixedResults.length === 0 &&
      duplicate_results.length === 0 &&
      pageRangeResults.length === 0 &&
      macImageResults.length === 0 &&
      piiResults.length === 0 &&
      overflowResults.length === 0 &&
      fontResults.length === 0 &&
      parenResults.length === 0
    ) {
      alert('출력할 검증 결과 데이터가 존재하지 않습니다.');
      return;
    }

    const workbook = XLSX.utils.book_new();

    const startPageMap = {};
    fileStats.forEach(s => {
      startPageMap[s.name] = s.startPage;
    });

    const getSafeDisplayPage = (item) => {
      if (item.displayPageNum !== undefined && item.displayPageNum !== null && !isNaN(item.displayPageNum)) {
        return item.displayPageNum;
      }
      const start = startPageMap[item.fileName] || 1;
      return start + item.slideNum - 1;
    };

    // 1. 오탈자 시트 데이터 구성
    if (checkTypos || check_ai_typos) {
      const typoRows = typoResults.map((t, idx) => ({
        '순번': idx + 1,
        '대상 파일명': t.fileName,
        '페이지수': `${t.slideNum} 페이지`,
        '표시 페이지수': `${getSafeDisplayPage(t)} 페이지`,
        '의심 단어': t.typo,
        '추천 교정안': t.correction,
        '검증 구분': t.type,
        '교정 가이드': t.desc,
        '검출 문장(전체)': t.sentence
      }));
      const typoSheet = XLSX.utils.json_to_sheet(typoRows);
      XLSX.utils.book_append_sheet(workbook, typoSheet, '오탈자_점검결과');
    }

    // 2. 넘버링 시트 데이터 구성
    if (checkNumbering) {
      const numberingRows = numberingResults.map((n, idx) => ({
        '순번': idx + 1,
        '대상 파일명': n.fileName,
        '페이지수': `${n.slideNum} 페이지`,
        '표시 페이지수': `${getSafeDisplayPage(n)} 페이지`,
        '검증 영역': n.area,
        '표기 텍스트': n.text,
        '검출 오류': n.error,
        '올바른 규칙 가이드': n.guide
      }));
      const numberingSheet = XLSX.utils.json_to_sheet(numberingRows);
      XLSX.utils.book_append_sheet(workbook, numberingSheet, '넘버링_점검결과');
    }

    // 3. 대체텍스트 시트 데이터 구성
    if (checkAltText) {
      const altRows = altTextResults.map((a, idx) => ({
        '순번': idx + 1,
        '대상 파일명': a.fileName,
        '페이지수': `${a.slideNum} 페이지`,
        '표시 페이지수': `${getSafeDisplayPage(a)} 페이지`,
        '대상 개체명': a.objName,
        '대체텍스트 내용': a.descr,
        '참고': a.guide
      }));
      const altSheet = XLSX.utils.json_to_sheet(altRows);
      XLSX.utils.book_append_sheet(workbook, altSheet, '대체텍스트_검색결과');
    }

    // 4. 지정 단어 시트 데이터 구성
    if (checkForbiddenWords) {
      const forbiddenRows = forbiddenResults.map((f, idx) => ({
        '순번': idx + 1,
        '대상 파일명': f.fileName,
        '페이지수': `${f.slideNum} 페이지`,
        '표시 페이지수': `${getSafeDisplayPage(f)} 페이지`,
        '검출 지정 단어': f.word,
        '검출 오류': f.error,
        '올바른 규칙 가이드': f.guide,
        '검출 문장(전체)': f.sentence
      }));
      const forbiddenSheet = XLSX.utils.json_to_sheet(forbiddenRows);
      XLSX.utils.book_append_sheet(workbook, forbiddenSheet, '지정단어_점검결과');
    }

    // 5. 영한 혼용 단어 시트 데이터 구성
    if (checkEngKoMixed) {
      const engKoMixedRows = engKoMixedResults.map((e, idx) => ({
        '순번': idx + 1,
        '대상 파일명': e.fileName,
        '페이지수': `${e.slideNum} 페이지`,
        '표시 페이지수': `${getSafeDisplayPage(e)} 페이지`,
        '검출 단어': e.word,
        '검출 오류': e.error,
        '올바른 규칙 가이드': e.guide,
        '검출 문장(전체)': e.sentence
      }));
      const engKoMixedSheet = XLSX.utils.json_to_sheet(engKoMixedRows);
      XLSX.utils.book_append_sheet(workbook, engKoMixedSheet, '영한혼용_점검결과');
    }

    // 6. 동일 단어 중복 시트 데이터 구성
    if (check_duplicate_words) {
      const duplicateRows = duplicate_results.map((d, idx) => ({
        '순번': idx + 1,
        '대상 파일명': d.fileName,
        '페이지수': `${d.slideNum} 페이지`,
        '표시 페이지수': `${getSafeDisplayPage(d)} 페이지`,
        '중복 표현': d.word,
        '검출 단어': d.duplicateWord,
        '검출 오류': d.error,
        '올바른 규칙 가이드': d.guide,
        '검출 문장(전체)': d.sentence
      }));
      const duplicateSheet = XLSX.utils.json_to_sheet(duplicateRows);
      XLSX.utils.book_append_sheet(workbook, duplicateSheet, '중복단어_점검결과');
    }

    // 7. 페이지 범위 및 수량 분석 시트 데이터 구성
    if (checkPageRange) {
      const pageRangeRows = pageRangeResults.map((p, idx) => ({
        '순번': idx + 1,
        '파일명': p.fileName,
        '시작페이지': p.startPage,
        '최종 페이지': p.endPage,
        '총 페이지수': p.totalSlides,
        '슬라이드 번호 연결 상태': p.continuityStatus || (idx === 0 ? '시작 파일' : '-')
      }));
      const pageRangeSheet = XLSX.utils.json_to_sheet(pageRangeRows);
      XLSX.utils.book_append_sheet(workbook, pageRangeSheet, '페이지범위_분석결과');
    }

    // 8. 맥 이미지 누락 시트 데이터 구성
    if (checkMacImages) {
      const macImageRows = macImageResults.map((m, idx) => ({
        '순번': idx + 1,
        '대상 파일명': m.fileName,
        '페이지수': `${m.slideNum} 페이지`,
        '표시 페이지수': `${getSafeDisplayPage(m)} 페이지`,
        '오류 유형': m.errorType,
        '관계 ID': m.rId,
        '대상 경로': m.targetPath,
        '상세 설명': m.desc
      }));
      const macImageSheet = XLSX.utils.json_to_sheet(macImageRows);
      XLSX.utils.book_append_sheet(workbook, macImageSheet, '맥이미지_누락결과');
    }

    // 9. 개인정보/민감정보 패턴 시트 데이터 구성
    if (checkPII) {
      const piiRows = piiResults.map((p, idx) => ({
        '순번': idx + 1,
        '대상 파일명': p.fileName,
        '페이지수': `${p.slideNum} 페이지`,
        '표시 페이지수': `${getSafeDisplayPage(p)} 페이지`,
        '유형': p.type,
        '검출된 패턴': p.matched,
        '가이드': p.guide,
        '검출 문장(전체)': p.sentence
      }));
      const piiSheet = XLSX.utils.json_to_sheet(piiRows);
      XLSX.utils.book_append_sheet(workbook, piiSheet, '개인정보_검출결과');
    }

    // 10. 텍스트 잘림(자동 축소) 시트 데이터 구성
    if (checkOverflow) {
      const overflowRows = overflowResults.map((o, idx) => ({
        '순번': idx + 1,
        '대상 파일명': o.fileName,
        '페이지수': `${o.slideNum} 페이지`,
        '표시 페이지수': `${getSafeDisplayPage(o)} 페이지`,
        '도형명': o.shapeName,
        '자동축소 비율(%)': o.fontScalePct,
        '텍스트 일부': o.text,
        '가이드': o.guide
      }));
      const overflowSheet = XLSX.utils.json_to_sheet(overflowRows);
      XLSX.utils.book_append_sheet(workbook, overflowSheet, '텍스트잘림_진단결과');
    }

    // 11. 폰트 통일성 시트 데이터 구성
    if (checkFontConsistency) {
      const fontRows = fontResults.map((f, idx) => ({
        '순번': idx + 1,
        '대상 파일명': f.fileName,
        '페이지수': `${f.slideNum} 페이지`,
        '표시 페이지수': `${getSafeDisplayPage(f)} 페이지`,
        '도형명': f.shapeName,
        '표준 폰트': f.dominantFont,
        '사용된 폰트': f.typeface,
        '텍스트 일부': f.text,
        '가이드': f.guide
      }));
      const fontSheet = XLSX.utils.json_to_sheet(fontRows);
      XLSX.utils.book_append_sheet(workbook, fontSheet, '폰트통일성_점검결과');
    }

    // 12. 괄호 짝 불일치 시트 데이터 구성
    if (checkParenMismatch) {
      const parenRows = parenResults.map((p, idx) => ({
        '순번': idx + 1,
        '대상 파일명': p.fileName,
        '페이지수': `${p.slideNum} 페이지`,
        '표시 페이지수': `${getSafeDisplayPage(p)} 페이지`,
        '짝 없는 괄호': p.char,
        '오류 발생 위치(주변 문맥)': p.context,
        '가이드': p.guide,
        '검출 문장(전체)': p.sentence
      }));
      const parenSheet = XLSX.utils.json_to_sheet(parenRows);
      XLSX.utils.book_append_sheet(workbook, parenSheet, '괄호짝불일치_점검결과');
    }

    // 모든 시트의 열 너비 서식 적용 (💡 대상 파일명 셀 너비 300픽셀 설정 및 전체 열 최적화)
    const formatSheetColumns = (sheet) => {
      if (!sheet || !sheet['!ref']) return;
      const range = XLSX.utils.decode_range(sheet['!ref']);
      const cols = [];
      for (let C = range.s.c; C <= range.e.c; ++C) {
        const cellAddress = XLSX.utils.encode_cell({ r: range.s.r, c: C });
        const cell = sheet[cellAddress];
        const header = cell ? String(cell.v).trim() : '';

        // 💡 [사용자 요청] 대상 파일명 셀의 너비를 300픽셀로 설정
        if (header === '대상 파일명' || header === '파일명' || header === '대상 파일' || header.includes('파일명')) {
          cols[C] = { wpx: 300 };
        } else if (header === '순번' || header === '번호') {
          cols[C] = { wpx: 55 };
        } else if (header.includes('페이지')) {
          cols[C] = { wpx: 105 };
        } else if (header.includes('문장') || header.includes('내용') || header.includes('텍스트 일부')) {
          cols[C] = { wch: 45 };
        } else if (header.includes('가이드') || header.includes('오류') || header.includes('설명')) {
          cols[C] = { wch: 35 };
        } else {
          cols[C] = { wch: 18 };
        }
      }
      sheet['!cols'] = cols;
    };

    workbook.SheetNames.forEach(sheetName => {
      formatSheetColumns(workbook.Sheets[sheetName]);
    });

    // 엑셀 파일 다운로드 실행
    const dateStr = new Date().toISOString().split('T')[0].replace(/-/g, '');
    XLSX.writeFile(workbook, `PPT_산출물_검증결과_${dateStr}.xlsx`);
  };

  return (
    <div style={{ padding: '24px', display: 'flex', flexDirection: 'column', gap: '24px', minHeight: 'calc(100vh - 120px)', color: 'var(--text-primary)' }}>
      
      {/* 타이틀 및 가이드 배너 */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: 'linear-gradient(135deg, rgba(225, 29, 72, 0.15), rgba(168, 85, 247, 0.05))', border: '1px solid rgba(225, 29, 72, 0.25)', padding: '24px', borderRadius: '16px', backdropFilter: 'blur(10px)' }}>
        <div>
          <h2 style={{ display: 'flex', alignItems: 'center', gap: '10px', fontSize: '22px', fontWeight: 800, margin: 0, color: 'var(--text-primary)' }}>
            <ShieldAlert size={28} color="#e11d48" /> 표준산출물 종합 검증 (PPT / HWPX / PDF / MD / Word / Excel)
          </h2>
          <p style={{ margin: '8px 0 0 0', fontSize: '14px', color: 'var(--text-secondary)', lineHeight: '1.6' }}>
            다양한 포맷의 산출물 문서(PPTX, HWPX, PDF, Markdown, Word, Excel)를 업로드하면 텍스트 내의 **오탈자(비즈니스/외래어/맞춤법)**와 **중복 단어, 영한 혼용 단어, 금지어** 등을 정교하게 분석합니다.<br />
            (PPTX의 경우 상단 헤더 넘버링 및 대체텍스트 점검을 지원하며, HWPX/PDF/Word/Excel/MD는 문서 구조 및 단락 기반 검증이 수행됩니다.)
          </p>
        </div>
        <div style={{ display: 'flex', gap: '12px' }}>
          <button
            onClick={() => setShowHistory(v => !v)}
            style={{ padding: '10px 16px', background: showHistory ? 'rgba(225, 29, 72, 0.18)' : 'rgba(255,255,255,0.05)', color: showHistory ? '#fb7185' : 'var(--text-primary)', border: '1px solid var(--panel-border)', borderRadius: '8px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '8px', fontSize: '13px', fontWeight: 600 }}
          >
            <History size={15} /> 검증 이력{historyList.length > 0 ? ` (${historyList.length})` : ''}
          </button>
          <button
            onClick={clearAllFiles}
            disabled={pptFiles.length === 0}
            style={{ padding: '10px 16px', background: 'rgba(255,255,255,0.05)', color: pptFiles.length > 0 ? 'var(--text-primary)' : 'var(--text-muted)', border: '1px solid var(--panel-border)', borderRadius: '8px', cursor: pptFiles.length > 0 ? 'pointer' : 'not-allowed', display: 'flex', alignItems: 'center', gap: '8px', fontSize: '13px', fontWeight: 600 }}
          >
            <RefreshCw size={15} /> 초기화
          </button>
        </div>
      </div>

      {/* 검증 이력 패널 */}
      {showHistory && (
        <div style={{ background: 'rgba(255,255,255,0.02)', border: '1px solid var(--panel-border)', borderRadius: '16px', padding: '20px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '14px' }}>
            <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 800, display: 'flex', alignItems: 'center', gap: '8px' }}>
              <History size={20} color="#e11d48" /> 검증 이력 (최근 {historyList.length}건, 세션 간 유지)
            </h3>
            <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
              {historyList.length > 0 && (
                <button
                  onClick={() => {
                    if (window.confirm('저장된 검증 이력을 모두 삭제하시겠습니까?')) {
                      pptValidatorHistoryDB.clearAll().then(refreshHistory);
                    }
                  }}
                  style={{ padding: '6px 12px', background: 'rgba(239,68,68,0.1)', color: '#ef4444', border: '1px solid rgba(239,68,68,0.3)', borderRadius: '6px', cursor: 'pointer', fontSize: '12px', fontWeight: 600 }}
                >
                  전체 삭제
                </button>
              )}
              <button
                onClick={() => setShowHistory(false)}
                style={{ padding: '6px', background: 'transparent', border: 'none', color: 'var(--text-muted)', cursor: 'pointer', display: 'flex' }}
              >
                <X size={18} />
              </button>
            </div>
          </div>
          {historyList.length === 0 ? (
            <div style={{ padding: '30px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
              저장된 검증 이력이 없습니다. 검증을 실행하면 자동으로 이력이 저장됩니다.
            </div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', maxHeight: '320px', overflowY: 'auto' }}>
              {historyList.map((record) => {
                const totalIssues = (record.typoResults?.length || 0) + (record.numberingResults?.length || 0) +
                  (record.altTextResults?.length || 0) + (record.forbiddenResults?.length || 0) +
                  (record.engKoMixedResults?.length || 0) + (record.duplicateResults?.length || 0) +
                  (record.macImageResults?.length || 0) + (record.piiResults?.length || 0) +
                  (record.overflowResults?.length || 0) + (record.fontResults?.length || 0) + (record.parenResults?.length || 0);
                return (
                  <div key={record.id} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '12px 16px', background: 'rgba(255,255,255,0.02)', border: '1px solid var(--panel-border)', borderRadius: '10px' }}>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '4px', overflow: 'hidden' }}>
                      <span style={{ fontSize: '13.5px', fontWeight: 700, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={(record.fileNames || []).join(', ')}>
                        {(record.fileNames || []).join(', ') || '(파일명 없음)'}
                      </span>
                      <span style={{ fontSize: '11.5px', color: 'var(--text-muted)' }}>
                        {new Date(record.createdAt).toLocaleString('ko-KR')} · 총 {totalIssues}건 검출
                      </span>
                    </div>
                    <div style={{ display: 'flex', gap: '6px', flexShrink: 0 }}>
                      <button
                        onClick={() => handleLoadHistory(record)}
                        style={{ padding: '6px 12px', background: 'rgba(225, 29, 72, 0.12)', color: '#fb7185', border: '1px solid rgba(225, 29, 72, 0.3)', borderRadius: '6px', cursor: 'pointer', fontSize: '12px', fontWeight: 700 }}
                      >
                        불러오기
                      </button>
                      <button
                        onClick={() => handleDeleteHistory(record.id)}
                        style={{ padding: '6px', background: 'transparent', border: 'none', color: 'var(--text-muted)', cursor: 'pointer', display: 'flex' }}
                      >
                        <Trash2 size={15} />
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      )}

      {/* 메인 콘텐츠 영역 (2열 레이아웃) */}
      <div style={{ display: 'grid', gridTemplateColumns: '1.2fr 1fr', gap: '24px' }}>
        
        {/* 좌측: 파일 드롭존 및 업로드 파일 목록 */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '24px' }}>
          
          {/* 드롭존 카드 */}
          <div 
            onDragOver={handleDragOver}
            onDrop={handleDrop}
            onClick={() => fileInputRef.current?.click()}
            style={{ 
              background: 'var(--panel-bg)', 
              border: '2px dashed var(--panel-border)', 
              borderRadius: '16px', 
              padding: '40px 20px', 
              textAlign: 'center', 
              cursor: 'pointer',
              transition: 'all 0.3s ease',
              display: 'flex',
              flexDirection: 'column',
              alignItems: 'center',
              justifyContent: 'center',
              gap: '14px'
            }}
            className="interactive-card"
          >
            <div style={{ width: '64px', height: '64px', borderRadius: '50%', background: 'rgba(225, 29, 72, 0.08)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#e11d48' }}>
              <FileUp size={32} />
            </div>
            <div>
              <p style={{ margin: 0, fontSize: '16px', fontWeight: 700, color: 'var(--text-primary)' }}>
                검증할 표준산출물 파일을 여기에 끌어다 놓으세요
              </p>
              <p style={{ margin: '6px 0 10px 0', fontSize: '13px', color: 'var(--text-muted)' }}>
                또는 컴퓨터에서 파일 찾아보기 (복수 파일 동시 지원)
              </p>
              {/* 지원 포맷 뱃지 태그 목록 */}
              <div style={{ display: 'flex', justifyContent: 'center', gap: '6px', flexWrap: 'wrap' }}>
                <span style={{ fontSize: '11px', background: 'rgba(249, 115, 22, 0.15)', color: '#f97316', padding: '2px 8px', borderRadius: '6px', fontWeight: 700 }}>PPTX</span>
                <span style={{ fontSize: '11px', background: 'rgba(16, 185, 129, 0.15)', color: '#10b981', padding: '2px 8px', borderRadius: '6px', fontWeight: 700 }}>HWPX</span>
                <span style={{ fontSize: '11px', background: 'rgba(239, 68, 68, 0.15)', color: '#ef4444', padding: '2px 8px', borderRadius: '6px', fontWeight: 700 }}>PDF</span>
                <span style={{ fontSize: '11px', background: 'rgba(37, 99, 235, 0.15)', color: '#3b82f6', padding: '2px 8px', borderRadius: '6px', fontWeight: 700 }}>MD (Markdown)</span>
                <span style={{ fontSize: '11px', background: 'rgba(59, 130, 246, 0.15)', color: '#60a5fa', padding: '2px 8px', borderRadius: '6px', fontWeight: 700 }}>Word (DOCX)</span>
                <span style={{ fontSize: '11px', background: 'rgba(34, 197, 94, 0.15)', color: '#22c55e', padding: '2px 8px', borderRadius: '6px', fontWeight: 700 }}>Excel (XLSX)</span>
              </div>
            </div>
            <input 
              ref={fileInputRef}
              type="file" 
              accept=".pptx,.hwpx,.pdf,.md,.markdown,.txt,.docx,.doc,.xlsx,.xls,.csv" 
              multiple 
              onChange={handleFileChange}
              style={{ display: 'none' }}
            />
          </div>

          {/* 업로드 파일 리스트 */}
          <div style={{ background: 'var(--panel-bg)', border: '1px solid var(--panel-border)', borderRadius: '16px', padding: '20px', display: 'flex', flexDirection: 'column', gap: '14px' }}>
            <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 700, display: 'flex', alignItems: 'center', gap: '8px' }}>
              대기 중인 파일 <span style={{ background: 'rgba(225, 29, 72, 0.1)', color: '#e11d48', padding: '2px 8px', borderRadius: '10px', fontSize: '12px', fontWeight: 800 }}>{pptFiles.length}</span>
            </h3>
            
            {pptFiles.length === 0 ? (
              <div style={{ padding: '30px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13px' }}>
                검증 대기 중인 파일이 없습니다.
              </div>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', maxHeight: '220px', overflowY: 'auto', paddingRight: '4px' }}>
                {pptFiles.map((file, idx) => (
                  <div key={idx} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: 'rgba(255,255,255,0.02)', border: '1px solid var(--panel-border)', padding: '10px 14px', borderRadius: '10px' }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '10px', overflow: 'hidden' }}>
                      <span style={{ fontSize: '12px', background: 'rgba(255,255,255,0.08)', color: 'var(--text-secondary)', width: '22px', height: '22px', borderRadius: '50%', display: 'inline-flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0 }}>
                        {idx + 1}
                      </span>
                      <span style={{ fontSize: '13.5px', fontWeight: 600, color: 'var(--text-primary)', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                        {file.name}
                      </span>
                      <span style={{ fontSize: '11px', color: 'var(--text-muted)', flexShrink: 0 }}>
                        ({(file.size / 1024 / 1024).toFixed(2)} MB)
                      </span>
                    </div>
                    <button 
                      onClick={() => removeFile(idx)}
                      style={{ background: 'transparent', border: 'none', color: '#ef4444', cursor: 'pointer', fontSize: '12px', fontWeight: 600 }}
                    >
                      삭제
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* 검증 옵션 설정 */}
          <div style={{ 
            background: 'var(--panel-bg)', 
            border: '1px solid var(--panel-border)', 
            borderRadius: '16px', 
            padding: '20px', 
            display: 'flex', 
            flexDirection: 'column', 
            gap: '14px' 
          }}>
            <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 700, display: 'flex', alignItems: 'center', gap: '8px', color: 'var(--text-primary)' }}>
              <ShieldAlert size={17} color="#e11d48" /> 검증 옵션 설정
            </h3>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
              {/* 1. 오탈자 검증 */}
              <div 
                onClick={() => setCheckTypos(prev => !prev)}
                style={{ 
                  background: checkTypos ? 'rgba(225, 29, 72, 0.05)' : 'rgba(255, 255, 255, 0.01)', 
                  border: checkTypos ? '1px solid rgba(225, 29, 72, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px', 
                  padding: '12px 16px', 
                  cursor: 'pointer', 
                  display: 'flex', 
                  alignItems: 'center', 
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input 
                  type="checkbox" 
                  checked={checkTypos} 
                  onChange={(e) => {
                    e.stopPropagation();
                    setCheckTypos(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#e11d48' }}
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>오탈자 검증</span>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>맞춤법 및 외래어 오류 검출</span>
                </div>
              </div>

              {/* 1-2. AI 오탈자 정밀 검증 */}
              <div 
                onClick={() => set_check_ai_typos(prev => !prev)}
                style={{ 
                  background: check_ai_typos ? 'rgba(99, 102, 241, 0.05)' : 'rgba(255, 255, 255, 0.01)', 
                  border: check_ai_typos ? '1px solid rgba(99, 102, 241, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px', 
                  padding: '12px 16px', 
                  cursor: 'pointer', 
                  display: 'flex', 
                  alignItems: 'center', 
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input 
                  type="checkbox" 
                  checked={check_ai_typos} 
                  onChange={(e) => {
                    e.stopPropagation();
                    set_check_ai_typos(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#6366f1' }}
                />
                <div style={{ display: 'flex', flex: 1, flexDirection: 'column', gap: '2px' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                    <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>AI 오탈자 정밀 검증</span>
                    <Sparkles size={14} style={{ color: '#6366f1' }} />
                  </div>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>Gemini AI를 이용한 실시간 문맥 맞춤법 및 문맥 오류 진단</span>
                </div>
              </div>

              {/* 외부 전문 맞춤법 검사 API 연동 옵션 */}
              <div
                onClick={() => {
                  const next = !check_external_api;
                  set_check_external_api(next);
                  // 체크박스 ON 시 로컬 서버 URL 자동 입력
                  if (next && !external_api_url) {
                    set_external_api_url('http://localhost:8000/check');
                    set_external_server_status('unknown');
                  }
                }}
                style={{
                  background: check_external_api ? 'rgba(234, 179, 8, 0.05)' : 'rgba(255, 255, 255, 0.01)',
                  border: check_external_api ? '1px solid rgba(234, 179, 8, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px',
                  padding: '12px 16px',
                  cursor: 'pointer',
                  display: 'flex',
                  alignItems: 'flex-start',
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input
                  type="checkbox"
                  checked={check_external_api}
                  onChange={(e) => {
                    e.stopPropagation();
                    const next = e.target.checked;
                    set_check_external_api(next);
                    if (next && !external_api_url) {
                      set_external_api_url('http://localhost:8000/check');
                      set_external_server_status('unknown');
                    }
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#eab308', marginTop: '2px' }}
                />
                <div style={{ display: 'flex', flex: 1, flexDirection: 'column', gap: '8px' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                    <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>외부 전문 맞춤법 API 연동</span>
                    <span style={{ fontSize: '10px', background: 'rgba(234, 179, 8, 0.15)', color: '#eab308', padding: '1px 6px', borderRadius: '4px', fontWeight: 700 }}>옵션</span>
                  </div>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>로컬 맞춤법 서버 또는 사내 API와 실시간 연동 (체크 시 자동 입력)</span>

                  {check_external_api && (
                    <div onClick={(e) => e.stopPropagation()} style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>

                      {/* URL 입력창 */}
                      <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                        <input
                          type="text"
                          placeholder="http://localhost:8000/check"
                          value={external_api_url}
                          onChange={(e) => { set_external_api_url(e.target.value); set_external_server_status('unknown'); }}
                          style={{
                            flex: 1,
                            padding: '7px 10px',
                            borderRadius: '6px',
                            border: '1px solid rgba(234, 179, 8, 0.5)',
                            background: 'rgba(234, 179, 8, 0.05)',
                            color: 'var(--text-primary)',
                            fontSize: '12px',
                            fontFamily: 'monospace',
                            outline: 'none',
                            boxSizing: 'border-box'
                          }}
                        />
                        {/* 서버 상태 확인 버튼 */}
                        <button
                          onClick={async () => {
                            set_external_server_status('checking');
                            try {
                              const health_url = external_api_url.replace('/check', '/health').replace('/check/', '/health');
                              const res = await fetch(health_url, { signal: AbortSignal.timeout(3000) });
                              set_external_server_status(res.ok ? 'running' : 'stopped');
                            } catch {
                              set_external_server_status('stopped');
                            }
                          }}
                          style={{
                            padding: '7px 12px',
                            borderRadius: '6px',
                            border: '1px solid rgba(234, 179, 8, 0.5)',
                            background: 'rgba(234, 179, 8, 0.1)',
                            color: '#eab308',
                            fontSize: '11px',
                            fontWeight: 700,
                            cursor: 'pointer',
                            whiteSpace: 'nowrap'
                          }}
                        >
                          {external_server_status === 'checking' ? '확인 중...' : '상태 확인'}
                        </button>
                      </div>

                      {/* 서버 상태 표시 */}
                      {external_server_status !== 'unknown' && (
                        <div style={{
                          display: 'flex', alignItems: 'flex-start', gap: '8px',
                          padding: '10px 12px', borderRadius: '8px',
                          background: external_server_status === 'running'
                            ? 'rgba(34, 197, 94, 0.08)'
                            : external_server_status === 'checking'
                            ? 'rgba(234, 179, 8, 0.08)'
                            : 'rgba(239, 68, 68, 0.08)',
                          border: `1px solid ${
                            external_server_status === 'running' ? 'rgba(34,197,94,0.3)'
                            : external_server_status === 'checking' ? 'rgba(234,179,8,0.3)'
                            : 'rgba(239,68,68,0.3)'
                          }`
                        }}>
                          <span style={{ fontSize: '16px', lineHeight: 1 }}>
                            {external_server_status === 'running' ? '🟢' : external_server_status === 'checking' ? '🟡' : '🔴'}
                          </span>
                          <div style={{ display: 'flex', flexDirection: 'column', gap: '4px', flex: 1 }}>
                            <span style={{ fontSize: '12px', fontWeight: 700,
                              color: external_server_status === 'running' ? '#22c55e'
                                : external_server_status === 'checking' ? '#eab308' : '#ef4444'
                            }}>
                              {external_server_status === 'running' ? '서버 정상 실행 중' : external_server_status === 'checking' ? '서버 상태 확인 중...' : '서버가 실행되지 않음'}
                            </span>
                            {external_server_status === 'stopped' && (
                              <div style={{ fontSize: '11px', color: 'var(--text-muted)', lineHeight: 1.6 }}>
                                <div>📁 서버 실행 방법:</div>
                                <div style={{ marginTop: '4px', display: 'flex', flexDirection: 'column', gap: '3px' }}>
                                  <div>① 파일 탐색기에서 아래 경로를 열어주세요</div>
                                  <code style={{
                                    display: 'block', padding: '4px 8px',
                                    background: 'rgba(0,0,0,0.2)', borderRadius: '4px',
                                    fontSize: '10px', userSelect: 'all',
                                    color: '#fbbf24', wordBreak: 'break-all'
                                  }}>
                                    C:\Users\JEJU_MEC_3\Desktop\AI Coding\spell-check-server
                                  </code>
                                  <div>② <strong>서버실행.bat</strong> 파일을 더블클릭하세요</div>
                                  <div>③ 서버 시작 후 [상태 확인] 버튼을 다시 눌러주세요</div>
                                </div>
                              </div>
                            )}
                            {external_server_status === 'running' && (
                              <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>
                                ✅ 검증 시 맞춤법 서버가 자동으로 연동됩니다
                              </span>
                            )}
                          </div>
                        </div>
                      )}

                    </div>
                  )}
                </div>
              </div>

              {/* 2. 넘버링 및 목차 검증 */}
              <div 
                onClick={() => setCheckNumbering(prev => !prev)}
                style={{ 
                  background: checkNumbering ? 'rgba(168, 85, 247, 0.05)' : 'rgba(255, 255, 255, 0.01)', 
                  border: checkNumbering ? '1px solid rgba(168, 85, 247, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px', 
                  padding: '12px 16px', 
                  cursor: 'pointer', 
                  display: 'flex', 
                  alignItems: 'center', 
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input 
                  type="checkbox" 
                  checked={checkNumbering} 
                  onChange={(e) => {
                    e.stopPropagation();
                    setCheckNumbering(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#a855f7' }}
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>넘버링 및 목차 검증</span>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>페이지 순서 및 타이틀 중복 점검</span>
                </div>
              </div>

              {/* 3. 대체텍스트 검색 및 추출 */}
              <div 
                onClick={() => setCheckAltText(prev => !prev)}
                style={{ 
                  background: checkAltText ? 'rgba(6, 182, 212, 0.05)' : 'rgba(255, 255, 255, 0.01)', 
                  border: checkAltText ? '1px solid rgba(6, 182, 212, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px', 
                  padding: '12px 16px', 
                  cursor: 'pointer', 
                  display: 'flex', 
                  alignItems: 'center', 
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input 
                  type="checkbox" 
                  checked={checkAltText} 
                  onChange={(e) => {
                    e.stopPropagation();
                    setCheckAltText(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#06b6d4' }}
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>대체텍스트 검색 및 추출</span>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>시각 개체(그림/차트)에 작성된 대체텍스트(descr) 내용 검색 및 수집</span>
                </div>
              </div>

              {/* 4. 특정 단어(금지어) 포함 검증 */}
              <div 
                onClick={() => setCheckForbiddenWords(prev => !prev)}
                style={{ 
                  background: checkForbiddenWords ? 'rgba(236, 72, 153, 0.05)' : 'rgba(255, 255, 255, 0.01)', 
                  border: checkForbiddenWords ? '1px solid rgba(236, 72, 153, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px', 
                  padding: '12px 16px', 
                  cursor: 'pointer', 
                  display: 'flex', 
                  alignItems: 'center', 
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input 
                  type="checkbox" 
                  checked={checkForbiddenWords} 
                  onChange={(e) => {
                    e.stopPropagation();
                    setCheckForbiddenWords(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#ec4899' }}
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>특정 단어(금지어) 포함 검증</span>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>지정한 검토 필요 단어가 문서 본문에 포함되어 있는지 점검</span>
                </div>
              </div>

              {/* 5. 영어/한글 혼용 단어 검증 */}
              <div 
                onClick={() => setCheckEngKoMixed(prev => !prev)}
                style={{ 
                  background: checkEngKoMixed ? 'rgba(99, 102, 241, 0.05)' : 'rgba(255, 255, 255, 0.01)', 
                  border: checkEngKoMixed ? '1px solid rgba(99, 102, 241, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px', 
                  padding: '12px 16px', 
                  cursor: 'pointer', 
                  display: 'flex', 
                  alignItems: 'center', 
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input 
                  type="checkbox" 
                  checked={checkEngKoMixed} 
                  onChange={(e) => {
                    e.stopPropagation();
                    setCheckEngKoMixed(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#6366f1' }}
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>영어/한글 혼용 단어 검증</span>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>영어와 한글이 공백 없이 한 단어로 혼용되어 표시된 단어(예: re에이전트) 검출</span>
                </div>
              </div>

              {/* 6. 동일 단어 중복 검증 */}
              <div 
                onClick={() => set_check_duplicate_words(prev => !prev)}
                style={{ 
                  background: check_duplicate_words ? 'rgba(249, 115, 22, 0.05)' : 'rgba(255, 255, 255, 0.01)', 
                  border: check_duplicate_words ? '1px solid rgba(249, 115, 22, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px', 
                  padding: '12px 16px', 
                  cursor: 'pointer', 
                  display: 'flex', 
                  alignItems: 'center', 
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input 
                  type="checkbox" 
                  checked={check_duplicate_words} 
                  onChange={(e) => {
                    e.stopPropagation();
                    set_check_duplicate_words(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#f97316' }}
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>동일 단어 중복 검증</span>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>동일 단어/기호가 연속으로 두 번 기재된 오탈자(예: (ISP)(ISP), 데이터 데이터) 검출</span>
                </div>
              </div>

              {/* 7. 페이지 범위 및 수량 분석 */}
              <div 
                onClick={() => setCheckPageRange(prev => !prev)}
                style={{ 
                  background: checkPageRange ? 'rgba(20, 184, 166, 0.05)' : 'rgba(255, 255, 255, 0.01)', 
                  border: checkPageRange ? '1px solid rgba(20, 184, 166, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px', 
                  padding: '12px 16px', 
                  cursor: 'pointer', 
                  display: 'flex', 
                  alignItems: 'center', 
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input 
                  type="checkbox" 
                  checked={checkPageRange} 
                  onChange={(e) => {
                    e.stopPropagation();
                    setCheckPageRange(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#14b8a6' }}
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>페이지 범위 및 수량 분석</span>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>각 파일의 시작 페이지, 최종 페이지 번호 및 총 페이지수(슬라이드 수) 분석</span>
                </div>
              </div>

              {/* 8. 맥(Mac) 이미지 누락 검증 */}
              <div 
                onClick={() => setCheckMacImages(prev => !prev)}
                style={{ 
                  background: checkMacImages ? 'rgba(16, 185, 129, 0.05)' : 'rgba(255, 255, 255, 0.01)', 
                  border: checkMacImages ? '1px solid rgba(16, 185, 129, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px', 
                  padding: '12px 16px', 
                  cursor: 'pointer', 
                  display: 'flex', 
                  alignItems: 'center', 
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input 
                  type="checkbox" 
                  checked={checkMacImages} 
                  onChange={(e) => {
                    e.stopPropagation();
                    setCheckMacImages(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#10b981' }}
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>맥(Mac) 이미지 누락 검증</span>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>맥 OS 파워포인트 저장 시 발생하는 일부 이미지(Media) 리소스 누락/깨짐 여부 검출</span>
                </div>
              </div>

              {/* 9. 개인정보/민감정보 패턴 검출 */}
              <div
                onClick={() => setCheckPII(prev => !prev)}
                style={{
                  background: checkPII ? 'rgba(244, 63, 94, 0.05)' : 'rgba(255, 255, 255, 0.01)',
                  border: checkPII ? '1px solid rgba(244, 63, 94, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px',
                  padding: '12px 16px',
                  cursor: 'pointer',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input
                  type="checkbox"
                  checked={checkPII}
                  onChange={(e) => {
                    e.stopPropagation();
                    setCheckPII(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#f43f5e' }}
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>개인정보/민감정보 패턴 검출</span>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>주민등록번호, 전화번호, 이메일 주소 등 문서에 남아있으면 안 되는 패턴 검출</span>
                </div>
              </div>

              {/* 10. 텍스트 잘림(자동 축소) 위험 진단 - PPTX 전용 */}
              <div
                onClick={() => setCheckOverflow(prev => !prev)}
                style={{
                  background: checkOverflow ? 'rgba(249, 115, 22, 0.05)' : 'rgba(255, 255, 255, 0.01)',
                  border: checkOverflow ? '1px solid rgba(249, 115, 22, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px',
                  padding: '12px 16px',
                  cursor: 'pointer',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input
                  type="checkbox"
                  checked={checkOverflow}
                  onChange={(e) => {
                    e.stopPropagation();
                    setCheckOverflow(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#f97316' }}
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>텍스트 잘림(자동 축소) 위험 진단 <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>(PPTX 전용)</span></span>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>PowerPoint가 텍스트 초과로 도형 글자를 자동 축소한 위치를 검출 (텍스트 잘림 위험 신호)</span>
                </div>
              </div>

              {/* 11. 폰트 통일성 검사 - PPTX 전용 */}
              <div
                onClick={() => setCheckFontConsistency(prev => !prev)}
                style={{
                  background: checkFontConsistency ? 'rgba(168, 85, 247, 0.05)' : 'rgba(255, 255, 255, 0.01)',
                  border: checkFontConsistency ? '1px solid rgba(168, 85, 247, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px',
                  padding: '12px 16px',
                  cursor: 'pointer',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input
                  type="checkbox"
                  checked={checkFontConsistency}
                  onChange={(e) => {
                    e.stopPropagation();
                    setCheckFontConsistency(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#a855f7' }}
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>폰트 통일성 검사 <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>(PPTX 전용)</span></span>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>문서 내 가장 많이 쓰인 폰트(표준 폰트)와 다른 폰트가 사용된 위치를 검출</span>
                </div>
              </div>

              {/* 12. 괄호 짝 불일치 검출 */}
              <div
                onClick={() => setCheckParenMismatch(prev => !prev)}
                style={{
                  background: checkParenMismatch ? 'rgba(234, 179, 8, 0.05)' : 'rgba(255, 255, 255, 0.01)',
                  border: checkParenMismatch ? '1px solid rgba(234, 179, 8, 0.4)' : '1px solid var(--panel-border)',
                  borderRadius: '10px',
                  padding: '12px 16px',
                  cursor: 'pointer',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '12px',
                  transition: 'all 0.2s ease'
                }}
              >
                <input
                  type="checkbox"
                  checked={checkParenMismatch}
                  onChange={(e) => {
                    e.stopPropagation();
                    setCheckParenMismatch(e.target.checked);
                  }}
                  style={{ width: '16px', height: '16px', cursor: 'pointer', accentColor: '#eab308' }}
                />
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>괄호 짝 불일치 검출</span>
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>"(" 와 ")" 개수가 맞지 않는 문장을 찾아 정확히 어느 괄호가 짝이 안 맞는지 위치를 표시</span>
                </div>
              </div>
            </div>

            <button
              onClick={handleValidate}
              disabled={pptFiles.length === 0 || isProcessing}
              style={{
                width: '100%',
                padding: '14px',
                background: (pptFiles.length === 0 || isProcessing) ? 'rgba(255,255,255,0.05)' : 'linear-gradient(135deg, #e11d48, #a855f7)',
                color: (pptFiles.length === 0 || isProcessing) ? 'var(--text-muted)' : 'white',
                border: 'none',
                borderRadius: '10px',
                fontSize: '15px',
                fontWeight: 700,
                cursor: (pptFiles.length === 0 || isProcessing) ? 'not-allowed' : 'pointer',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                gap: '10px',
                transition: 'all 0.3s ease',
                marginTop: '6px'
              }}
            >
              {isProcessing ? (
                <><RefreshCw size={18} className="animate-spin" /> 문서 구조 해독 및 규칙 검증 중...</>
              ) : (
                <><ShieldAlert size={18} /> 검증 프로세스 실행</>
              )}
            </button>
          </div>
        </div>

        {/* 우측: 검사 사전 및 금지어/검색어 설정 */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '24px' }}>
          
          {/* 사용자 정의 검증 사전 등록 */}
          <div style={{ background: 'var(--panel-bg)', border: '1px solid var(--panel-border)', borderRadius: '16px', padding: '20px', display: 'flex', flexDirection: 'column', gap: '14px' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 700, display: 'flex', alignItems: 'center', gap: '8px' }}>
                <HelpCircle size={17} color="var(--accent-purple)" /> 사용자 정의 검사 규칙
              </h3>
              {/* 탭 컨트롤러 */}
              <div style={{ display: 'flex', background: 'rgba(255,255,255,0.05)', borderRadius: '8px', padding: '2px' }}>
                <button
                  onClick={() => setUserDictTab('table')}
                  style={{
                    padding: '4px 10px',
                    fontSize: '11px',
                    fontWeight: 700,
                    border: 'none',
                    borderRadius: '6px',
                    background: userDictTab === 'table' ? 'var(--panel-border)' : 'transparent',
                    color: userDictTab === 'table' ? 'var(--text-primary)' : 'var(--text-muted)',
                    cursor: 'pointer',
                    transition: 'all 0.2s ease'
                  }}
                >
                  표 편집
                </button>
                <button
                  onClick={() => setUserDictTab('text')}
                  style={{
                    padding: '4px 10px',
                    fontSize: '11px',
                    fontWeight: 700,
                    border: 'none',
                    borderRadius: '6px',
                    background: userDictTab === 'text' ? 'var(--panel-border)' : 'transparent',
                    color: userDictTab === 'text' ? 'var(--text-primary)' : 'var(--text-muted)',
                    cursor: 'pointer',
                    transition: 'all 0.2s ease'
                  }}
                >
                  텍스트 편집
                </button>
              </div>
            </div>

            <p style={{ margin: 0, fontSize: '12px', color: 'var(--text-secondary)', lineHeight: '1.4' }}>
              프로젝트 고유 명사나 내장 사전에 없는 오탈자 규칙을 설정해 검출 정확도를 향상시킬 수 있습니다.
            </p>

            {userDictTab === 'text' ? (
              <textarea
                value={userDictText}
                onChange={(e) => setUserDictText(e.target.value)}
                placeholder={`예시 입력:
프로젝트명 ➜ 건강한 프로젝트
아키택처 ➜ 아키텍처
스프링부터 ➜ 스프링부트`}
                style={{
                  width: '100%',
                  height: '180px',
                  padding: '12px',
                  background: 'rgba(0,0,0,0.2)',
                  border: '1px solid var(--panel-border)',
                  borderRadius: '10px',
                  color: 'var(--text-primary)',
                  fontSize: '13px',
                  fontFamily: 'monospace',
                  lineHeight: '1.6',
                  resize: 'none',
                  outline: 'none'
                }}
              />
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
                {/* 엑셀 관리 버튼바 */}
                <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                  <button
                    onClick={() => dictFileInputRef.current?.click()}
                    style={{
                      flex: 1,
                      padding: '8px 10px',
                      background: 'rgba(99, 102, 241, 0.1)',
                      border: '1px solid rgba(99, 102, 241, 0.2)',
                      borderRadius: '8px',
                      color: '#818cf8',
                      fontSize: '11.5px',
                      fontWeight: 700,
                      cursor: 'pointer',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center',
                      gap: '4px',
                      transition: 'all 0.2s ease'
                    }}
                  >
                    <FileSpreadsheet size={13} />
                    가져오기
                  </button>
                  <button
                    onClick={handle_export_dict_excel}
                    style={{
                      flex: 1,
                      padding: '8px 10px',
                      background: 'rgba(255, 255, 255, 0.05)',
                      border: '1px solid var(--panel-border)',
                      borderRadius: '8px',
                      color: 'var(--text-primary)',
                      fontSize: '11.5px',
                      fontWeight: 700,
                      cursor: 'pointer',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center',
                      gap: '4px',
                      transition: 'all 0.2s ease'
                    }}
                  >
                    <Download size={13} />
                    내보내기
                  </button>
                  <button
                    onClick={handle_download_dict_template}
                    style={{
                      padding: '8px 10px',
                      background: 'rgba(255, 255, 255, 0.02)',
                      border: '1px dashed var(--panel-border)',
                      borderRadius: '8px',
                      color: 'var(--text-secondary)',
                      fontSize: '11px',
                      cursor: 'pointer',
                      transition: 'all 0.2s ease'
                    }}
                  >
                    템플릿 받기
                  </button>
                  <input
                    type="file"
                    ref={dictFileInputRef}
                    onChange={handle_import_dict_excel}
                    accept=".xlsx, .xls"
                    style={{ display: 'none' }}
                  />
                </div>

                {/* 행 추가 영역 */}
                <div style={{ display: 'flex', gap: '6px' }}>
                  <input
                    id="new-typo-input"
                    type="text"
                    placeholder="오타 단어"
                    style={{
                      flex: 1,
                      padding: '8px 10px',
                      background: 'rgba(0,0,0,0.2)',
                      border: '1px solid var(--panel-border)',
                      borderRadius: '8px',
                      color: 'var(--text-primary)',
                      fontSize: '12px',
                      outline: 'none'
                    }}
                  />
                  <input
                    id="new-corr-input"
                    type="text"
                    placeholder="올바른 단어"
                    style={{
                      flex: 1,
                      padding: '8px 10px',
                      background: 'rgba(0,0,0,0.2)',
                      border: '1px solid var(--panel-border)',
                      borderRadius: '8px',
                      color: 'var(--text-primary)',
                      fontSize: '12px',
                      outline: 'none'
                    }}
                  />
                  <button
                    onClick={() => {
                      const typoInput = document.getElementById('new-typo-input');
                      const corrInput = document.getElementById('new-corr-input');
                      if (typoInput && corrInput) {
                        const tVal = typoInput.value.trim();
                        const cVal = corrInput.value.trim();
                        if (tVal && cVal) {
                          handle_add_dict_row(tVal, cVal);
                          typoInput.value = '';
                          corrInput.value = '';
                        } else {
                          alert('단어를 입력해 주세요.');
                        }
                      }
                    }}
                    style={{
                      padding: '8px 12px',
                      background: 'linear-gradient(135deg, #a855f7, #6366f1)',
                      border: 'none',
                      borderRadius: '8px',
                      color: 'white',
                      fontSize: '12px',
                      fontWeight: 700,
                      cursor: 'pointer',
                      display: 'flex',
                      alignItems: 'center',
                      gap: '4px'
                    }}
                  >
                    <Plus size={14} />
                    추가
                  </button>
                </div>

                {/* 그리드형 표 */}
                <div style={{ maxHeight: '200px', overflowY: 'auto', border: '1px solid var(--panel-border)', borderRadius: '8px', background: 'rgba(0,0,0,0.1)' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px' }}>
                    <thead>
                      <tr style={{ background: 'rgba(255,255,255,0.03)', borderBottom: '1px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                        <th style={{ padding: '8px', textAlign: 'left', fontWeight: 600 }}>오탈자 단어</th>
                        <th style={{ padding: '8px', textAlign: 'left', fontWeight: 600 }}>교정 단어</th>
                        <th style={{ padding: '8px', textAlign: 'center', width: '50px', fontWeight: 600 }}>삭제</th>
                      </tr>
                    </thead>
                    <tbody>
                      {get_user_dict_list().length === 0 ? (
                        <tr>
                          <td colSpan={3} style={{ padding: '20px', textAlign: 'center', color: 'var(--text-muted)' }}>
                            등록된 사용자 정의 규칙이 없습니다.
                          </td>
                        </tr>
                      ) : (
                        get_user_dict_list().map((item, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid rgba(255,255,255,0.02)' }}>
                            <td style={{ padding: '8px', color: '#f43f5e', fontWeight: 600 }}>{item.typo}</td>
                            <td style={{ padding: '8px', color: 'var(--success-color)', fontWeight: 600 }}>{item.correction}</td>
                            <td style={{ padding: '8px', textAlign: 'center' }}>
                              <button
                                onClick={() => handle_delete_dict_row(item.typo)}
                                style={{
                                  background: 'transparent',
                                  border: 'none',
                                  color: 'var(--text-muted)',
                                  cursor: 'pointer',
                                  padding: '4px',
                                  borderRadius: '4px',
                                  display: 'inline-flex',
                                  alignItems: 'center',
                                  justifyContent: 'center',
                                  transition: 'all 0.2s'
                                }}
                                onMouseEnter={(e) => e.currentTarget.style.color = '#ef4444'}
                                onMouseLeave={(e) => e.currentTarget.style.color = 'var(--text-muted)'}
                              >
                                <Trash2 size={13} />
                              </button>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', fontSize: '11.5px', color: 'var(--text-secondary)', marginTop: '4px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '11px', color: 'var(--text-muted)' }}>
                <Info size={12} />
                <span>내장 사전에 있는 규칙은 기본적으로 적용됩니다.</span>
              </div>
              <button
                onClick={() => setShowDictModal(true)}
                style={{
                  background: 'rgba(99, 102, 241, 0.1)',
                  color: '#818cf8',
                  border: '1px solid rgba(99, 102, 241, 0.2)',
                  borderRadius: '6px',
                  padding: '3px 8px',
                  fontSize: '11px',
                  fontWeight: 600,
                  cursor: 'pointer',
                  transition: 'all 0.2s'
                }}
                onMouseEnter={(e) => {
                  e.currentTarget.style.background = 'rgba(99, 102, 241, 0.2)';
                  e.currentTarget.style.borderColor = 'rgba(99, 102, 241, 0.4)';
                }}
                onMouseLeave={(e) => {
                  e.currentTarget.style.background = 'rgba(99, 102, 241, 0.1)';
                  e.currentTarget.style.borderColor = 'rgba(99, 102, 241, 0.2)';
                }}
              >
                표준 사전 보기
              </button>
            </div>
          </div>

          {/* 특정 검색/금지 단어 지정 */}
          <div style={{ background: 'var(--panel-bg)', border: '1px solid var(--panel-border)', borderRadius: '16px', padding: '20px', display: 'flex', flexDirection: 'column', gap: '14px' }}>
            <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 700, display: 'flex', alignItems: 'center', gap: '8px' }}>
              <HelpCircle size={17} color="#ec4899" /> 특정 점검 단어 지정 (선택)
            </h3>
            <p style={{ margin: 0, fontSize: '12.5px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
              문서 본문에 포함되면 안 되는 금지어나 검토가 필요한 단어들을 <strong>한 줄에 하나씩</strong> 입력해 주세요.
            </p>
            <textarea
              value={forbiddenWordsText}
              onChange={(e) => setForbiddenWordsText(e.target.value)}
              placeholder={`예시 입력:
미정
임시
TBD
검토필요
작성중`}
              style={{
                width: '100%',
                height: '140px',
                padding: '12px',
                background: 'rgba(0,0,0,0.2)',
                border: '1px solid var(--panel-border)',
                borderRadius: '10px',
                color: 'var(--text-primary)',
                fontSize: '13px',
                fontFamily: 'monospace',
                lineHeight: '1.6',
                resize: 'none',
                outline: 'none'
              }}
            />
            <div style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '11px', color: 'var(--text-muted)' }}>
              <Info size={12} />
              <span>'특정 단어(금지어) 포함 검증' 옵션이 켜져 있어야 작동합니다.</span>
            </div>
          </div>

        </div>

      </div>

      {/* 하단: 검증 결과 보고 대시보드 */}
      {isValidated && (
        <div style={{ background: 'var(--panel-bg)', border: '1px solid var(--panel-border)', borderRadius: '16px', padding: '24px', display: 'flex', flexDirection: 'column', gap: '20px', animation: 'fadeIn 0.4s ease' }}>
          
          {/* 검증 요약 요약바 */}
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid var(--panel-border)', paddingBottom: '16px' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
              <CheckCircle2 size={24} color="var(--success-color)" />
              <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 800 }}>산출물 검증 완료 리포트</h3>
            </div>
            
            <button
              onClick={handleExportToExcel}
              style={{
                padding: '10px 18px',
                background: 'linear-gradient(135deg, #10b981, #059669)',
                color: 'white',
                border: 'none',
                borderRadius: '8px',
                cursor: 'pointer',
                fontWeight: 700,
                fontSize: '13px',
                display: 'flex',
                alignItems: 'center',
                gap: '8px',
                transition: 'opacity 0.3s'
              }}
              onMouseEnter={(e) => e.target.style.opacity = '0.9'}
              onMouseLeave={(e) => e.target.style.opacity = '1'}
            >
              <FileSpreadsheet size={16} /> 검증 결과 엑셀로 내려받기
            </button>
          </div>

          {/* 종합 요약 카드 */}
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(8, 1fr)', gap: '16px' }}>
            <div style={{ background: 'rgba(255,255,255,0.02)', border: '1px solid var(--panel-border)', padding: '16px 20px', borderRadius: '12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <span style={{ fontSize: '13px', color: 'var(--text-secondary)', fontWeight: 600 }}>검증 파일 수</span>
              <span style={{ fontSize: '24px', fontWeight: 900, color: 'var(--text-primary)' }}>{pptFiles.length}개 파일</span>
            </div>
            <div style={{ background: checkTypos ? 'rgba(239, 68, 68, 0.05)' : 'rgba(255, 255, 255, 0.01)', border: checkTypos ? '1px solid rgba(239, 68, 68, 0.15)' : '1px solid var(--panel-border)', padding: '16px 20px', borderRadius: '12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <span style={{ fontSize: '13px', color: checkTypos ? '#f87171' : 'var(--text-muted)', fontWeight: 600 }}>검출된 오탈자 건수</span>
              <span style={{ fontSize: '24px', fontWeight: 900, color: checkTypos ? '#ef4444' : 'var(--text-muted)' }}>{checkTypos ? `${typoResults.length}건` : '비활성'}</span>
            </div>
            <div style={{ background: checkNumbering ? 'rgba(245, 158, 11, 0.05)' : 'rgba(255, 255, 255, 0.01)', border: checkNumbering ? '1px solid rgba(245, 158, 11, 0.15)' : '1px solid var(--panel-border)', padding: '16px 20px', borderRadius: '12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <span style={{ fontSize: '13px', color: checkNumbering ? '#fbbf24' : 'var(--text-muted)', fontWeight: 600 }}>넘버링 위반 건수</span>
              <span style={{ fontSize: '24px', fontWeight: 900, color: checkNumbering ? '#f59e0b' : 'var(--text-muted)' }}>{checkNumbering ? `${numberingResults.length}건` : '비활성'}</span>
            </div>
            <div style={{ background: checkAltText ? 'rgba(6, 182, 212, 0.05)' : 'rgba(255, 255, 255, 0.01)', border: checkAltText ? '1px solid rgba(6, 182, 212, 0.15)' : '1px solid var(--panel-border)', padding: '16px 20px', borderRadius: '12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <span style={{ fontSize: '13px', color: checkAltText ? '#22d3ee' : 'var(--text-muted)', fontWeight: 600 }}>대체텍스트 검출 건수</span>
              <span style={{ fontSize: '24px', fontWeight: 900, color: checkAltText ? '#06b6d4' : 'var(--text-muted)' }}>{checkAltText ? `${altTextResults.length}건` : '비활성'}</span>
            </div>
            <div style={{ background: checkForbiddenWords ? 'rgba(236, 72, 153, 0.05)' : 'rgba(255, 255, 255, 0.01)', border: checkForbiddenWords ? '1px solid rgba(236, 72, 153, 0.15)' : '1px solid var(--panel-border)', padding: '16px 20px', borderRadius: '12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <span style={{ fontSize: '13px', color: checkForbiddenWords ? '#f472b6' : 'var(--text-muted)', fontWeight: 600 }}>특정 단어 검출 건수</span>
              <span style={{ fontSize: '24px', fontWeight: 900, color: checkForbiddenWords ? '#ec4899' : 'var(--text-muted)' }}>{checkForbiddenWords ? `${forbiddenResults.length}건` : '비활성'}</span>
            </div>
            <div style={{ background: checkEngKoMixed ? 'rgba(99, 102, 241, 0.05)' : 'rgba(255, 255, 255, 0.01)', border: checkEngKoMixed ? '1px solid rgba(99, 102, 241, 0.15)' : '1px solid var(--panel-border)', padding: '16px 20px', borderRadius: '12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <span style={{ fontSize: '13px', color: checkEngKoMixed ? '#818cf8' : 'var(--text-muted)', fontWeight: 600 }}>영한 혼용 검출 건수</span>
              <span style={{ fontSize: '24px', fontWeight: 900, color: checkEngKoMixed ? '#6366f1' : 'var(--text-muted)' }}>{checkEngKoMixed ? `${engKoMixedResults.length}건` : '비활성'}</span>
            </div>
            <div style={{ background: check_duplicate_words ? 'rgba(249, 115, 22, 0.05)' : 'rgba(255, 255, 255, 0.01)', border: check_duplicate_words ? '1px solid rgba(249, 115, 22, 0.15)' : '1px solid var(--panel-border)', padding: '16px 20px', borderRadius: '12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <span style={{ fontSize: '13px', color: check_duplicate_words ? '#fb923c' : 'var(--text-muted)', fontWeight: 600 }}>동일 단어 중복 건수</span>
              <span style={{ fontSize: '24px', fontWeight: 900, color: check_duplicate_words ? '#f97316' : 'var(--text-muted)' }}>{check_duplicate_words ? `${duplicate_results.length}건` : '비활성'}</span>
            </div>
            <div style={{ background: checkMacImages ? 'rgba(16, 185, 129, 0.05)' : 'rgba(255, 255, 255, 0.01)', border: checkMacImages ? '1px solid rgba(16, 185, 129, 0.15)' : '1px solid var(--panel-border)', padding: '16px 20px', borderRadius: '12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <span style={{ fontSize: '13px', color: checkMacImages ? '#34d399' : 'var(--text-muted)', fontWeight: 600 }}>맥 이미지 누락 건수</span>
              <span style={{ fontSize: '24px', fontWeight: 900, color: checkMacImages ? '#10b981' : 'var(--text-muted)' }}>{checkMacImages ? `${macImageResults.length}건` : '비활성'}</span>
            </div>
            <div style={{ background: checkPII ? 'rgba(244, 63, 94, 0.05)' : 'rgba(255, 255, 255, 0.01)', border: checkPII ? '1px solid rgba(244, 63, 94, 0.15)' : '1px solid var(--panel-border)', padding: '16px 20px', borderRadius: '12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <span style={{ fontSize: '13px', color: checkPII ? '#fb7185' : 'var(--text-muted)', fontWeight: 600 }}>개인정보 패턴 검출 건수</span>
              <span style={{ fontSize: '24px', fontWeight: 900, color: checkPII ? '#f43f5e' : 'var(--text-muted)' }}>{checkPII ? `${piiResults.length}건` : '비활성'}</span>
            </div>
            <div style={{ background: checkOverflow ? 'rgba(249, 115, 22, 0.05)' : 'rgba(255, 255, 255, 0.01)', border: checkOverflow ? '1px solid rgba(249, 115, 22, 0.15)' : '1px solid var(--panel-border)', padding: '16px 20px', borderRadius: '12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <span style={{ fontSize: '13px', color: checkOverflow ? '#fb923c' : 'var(--text-muted)', fontWeight: 600 }}>텍스트 잘림 위험 건수</span>
              <span style={{ fontSize: '24px', fontWeight: 900, color: checkOverflow ? '#f97316' : 'var(--text-muted)' }}>{checkOverflow ? `${overflowResults.length}건` : '비활성'}</span>
            </div>
            <div style={{ background: checkFontConsistency ? 'rgba(168, 85, 247, 0.05)' : 'rgba(255, 255, 255, 0.01)', border: checkFontConsistency ? '1px solid rgba(168, 85, 247, 0.15)' : '1px solid var(--panel-border)', padding: '16px 20px', borderRadius: '12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <span style={{ fontSize: '13px', color: checkFontConsistency ? '#c084fc' : 'var(--text-muted)', fontWeight: 600 }}>폰트 불일치 건수</span>
              <span style={{ fontSize: '24px', fontWeight: 900, color: checkFontConsistency ? '#a855f7' : 'var(--text-muted)' }}>{checkFontConsistency ? `${fontResults.length}건` : '비활성'}</span>
            </div>
            <div style={{ background: checkParenMismatch ? 'rgba(234, 179, 8, 0.05)' : 'rgba(255, 255, 255, 0.01)', border: checkParenMismatch ? '1px solid rgba(234, 179, 8, 0.15)' : '1px solid var(--panel-border)', padding: '16px 20px', borderRadius: '12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <span style={{ fontSize: '13px', color: checkParenMismatch ? '#facc15' : 'var(--text-muted)', fontWeight: 600 }}>괄호 짝 불일치 건수</span>
              <span style={{ fontSize: '24px', fontWeight: 900, color: checkParenMismatch ? '#eab308' : 'var(--text-muted)' }}>{checkParenMismatch ? `${parenResults.length}건` : '비활성'}</span>
            </div>
            {(() => {
              const invalidCount = pageRangeResults.filter(p => p.isContinuous === false).length;
              const hasData = pageRangeResults.length > 0;
              const isAllValid = hasData && invalidCount === 0;

              return (
                <div 
                  onClick={() => hasData && setActiveResultTab('pageRange')}
                  style={{ 
                    background: !hasData 
                      ? 'rgba(255, 255, 255, 0.01)' 
                      : isAllValid 
                        ? 'rgba(16, 185, 129, 0.05)' 
                        : 'rgba(239, 68, 68, 0.05)', 
                    border: !hasData 
                      ? '1px solid var(--panel-border)' 
                      : isAllValid 
                        ? '1px solid rgba(16, 185, 129, 0.2)' 
                        : '1px solid rgba(239, 68, 68, 0.25)', 
                    padding: '16px 20px', 
                    borderRadius: '12px', 
                    display: 'flex', 
                    flexDirection: 'column', 
                    gap: '6px',
                    cursor: hasData ? 'pointer' : 'default',
                    transition: 'all 0.2s ease'
                  }}
                  title={hasData ? "클릭 시 페이지 범위 분석 탭으로 이동" : ""}
                >
                  <span style={{ 
                    fontSize: '13px', 
                    color: !hasData 
                      ? 'var(--text-muted)' 
                      : isAllValid 
                        ? '#34d399' 
                        : '#f87171', 
                    fontWeight: 600 
                  }}>
                    페이지범위 분석결과
                  </span>
                  <span style={{ 
                    fontSize: '24px', 
                    fontWeight: 900, 
                    color: !hasData 
                      ? 'var(--text-muted)' 
                      : isAllValid 
                        ? '#10b981' 
                        : '#ef4444' 
                  }}>
                    {!hasData ? '-' : isAllValid ? '정상 (0건)' : `비정상 ${invalidCount}건`}
                  </span>
                </div>
              );
            })()}
          </div>

          {/* 결과 상세 확인 테이블 탭 */}
          <div style={{ marginTop: '10px' }}>
            <div style={{ display: 'flex', gap: '8px', borderBottom: '1px solid var(--panel-border)', paddingBottom: '10px' }}>
              <button 
                onClick={() => setActiveResultTab('summary')}
                style={{
                  padding: '8px 16px',
                  background: activeResultTab === 'summary' ? 'rgba(255,255,255,0.06)' : 'transparent',
                  border: 'none',
                  borderRadius: '6px',
                  color: activeResultTab === 'summary' ? 'var(--text-primary)' : 'var(--text-muted)',
                  cursor: 'pointer',
                  fontWeight: 700,
                  fontSize: '13.5px'
                }}
              >
                📊 파일별 점검 요약
              </button>
              {checkTypos && (
                <button 
                  onClick={() => setActiveResultTab('typo')}
                  style={{
                    padding: '8px 16px',
                    background: activeResultTab === 'typo' ? 'rgba(239, 68, 68, 0.1)' : 'transparent',
                    border: 'none',
                    borderRadius: '6px',
                    color: activeResultTab === 'typo' ? '#ef4444' : 'var(--text-muted)',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13.5px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  ❌ 오탈자 ({typoResults.length})
                </button>
              )}
              {checkNumbering && (
                <button 
                  onClick={() => setActiveResultTab('numbering')}
                  style={{
                    padding: '8px 16px',
                    background: activeResultTab === 'numbering' ? 'rgba(245, 158, 11, 0.1)' : 'transparent',
                    border: 'none',
                    borderRadius: '6px',
                    color: activeResultTab === 'numbering' ? '#f59e0b' : 'var(--text-muted)',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13.5px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  ⚠️ 넘버링 규칙성 ({numberingResults.length})
                </button>
              )}
              {checkAltText && (
                <button 
                  onClick={() => setActiveResultTab('altText')}
                  style={{
                    padding: '8px 16px',
                    background: activeResultTab === 'altText' ? 'rgba(6, 182, 212, 0.1)' : 'transparent',
                    border: 'none',
                    borderRadius: '6px',
                    color: activeResultTab === 'altText' ? '#06b6d4' : 'var(--text-muted)',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13.5px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  🖼️ 대체텍스트 검색 ({altTextResults.length})
                </button>
              )}
              {checkForbiddenWords && (
                <button 
                  onClick={() => setActiveResultTab('forbidden')}
                  style={{
                    padding: '8px 16px',
                    background: activeResultTab === 'forbidden' ? 'rgba(236, 72, 153, 0.1)' : 'transparent',
                    border: 'none',
                    borderRadius: '6px',
                    color: activeResultTab === 'forbidden' ? '#ec4899' : 'var(--text-muted)',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13.5px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  🔍 특정 단어 검출 ({forbiddenResults.length})
                </button>
              )}
              {checkEngKoMixed && (
                <button 
                  onClick={() => setActiveResultTab('engKoMixed')}
                  style={{
                    padding: '8px 16px',
                    background: activeResultTab === 'engKoMixed' ? 'rgba(99, 102, 241, 0.1)' : 'transparent',
                    border: 'none',
                    borderRadius: '6px',
                    color: activeResultTab === 'engKoMixed' ? '#6366f1' : 'var(--text-muted)',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13.5px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  🔤 영한 혼용 단어 ({engKoMixedResults.length})
                </button>
              )}
              {check_duplicate_words && (
                <button 
                  onClick={() => setActiveResultTab('duplicate')}
                  style={{
                    padding: '8px 16px',
                    background: activeResultTab === 'duplicate' ? 'rgba(249, 115, 22, 0.1)' : 'transparent',
                    border: 'none',
                    borderRadius: '6px',
                    color: activeResultTab === 'duplicate' ? '#f97316' : 'var(--text-muted)',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13.5px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  🔁 동일 단어 중복 ({duplicate_results.length})
                </button>
              )}
              {checkPageRange && (
                <button 
                  onClick={() => setActiveResultTab('pageRange')}
                  style={{
                    padding: '8px 16px',
                    background: activeResultTab === 'pageRange' ? 'rgba(20, 184, 166, 0.1)' : 'transparent',
                    border: 'none',
                    borderRadius: '6px',
                    color: activeResultTab === 'pageRange' ? '#14b8a6' : 'var(--text-muted)',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13.5px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  📄 페이지 범위 분석 ({pageRangeResults.length})
                  {pageRangeResults.filter(p => p.isContinuous === false).length > 0 && (
                    <span style={{
                      marginLeft: '6px',
                      padding: '2px 7px',
                      borderRadius: '10px',
                      fontSize: '11px',
                      fontWeight: 700,
                      background: '#ef4444',
                      color: 'white'
                    }}>
                      비정상 {pageRangeResults.filter(p => p.isContinuous === false).length}개
                    </span>
                  )}
                </button>
              )}
              {checkMacImages && (
                <button 
                  onClick={() => setActiveResultTab('macImages')}
                  style={{
                    padding: '8px 16px',
                    background: activeResultTab === 'macImages' ? 'rgba(16, 185, 129, 0.1)' : 'transparent',
                    border: 'none',
                    borderRadius: '6px',
                    color: activeResultTab === 'macImages' ? '#10b981' : 'var(--text-muted)',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13.5px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  🖼️ 맥 이미지 누락 ({macImageResults.length})
                </button>
              )}
              {checkPII && (
                <button
                  onClick={() => setActiveResultTab('pii')}
                  style={{
                    padding: '8px 16px',
                    background: activeResultTab === 'pii' ? 'rgba(244, 63, 94, 0.1)' : 'transparent',
                    border: 'none',
                    borderRadius: '6px',
                    color: activeResultTab === 'pii' ? '#f43f5e' : 'var(--text-muted)',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13.5px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  🔒 개인정보 패턴 ({piiResults.length})
                </button>
              )}
              {checkOverflow && (
                <button
                  onClick={() => setActiveResultTab('overflow')}
                  style={{
                    padding: '8px 16px',
                    background: activeResultTab === 'overflow' ? 'rgba(249, 115, 22, 0.1)' : 'transparent',
                    border: 'none',
                    borderRadius: '6px',
                    color: activeResultTab === 'overflow' ? '#f97316' : 'var(--text-muted)',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13.5px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  ✂️ 텍스트 잘림 위험 ({overflowResults.length})
                </button>
              )}
              {checkFontConsistency && (
                <button
                  onClick={() => setActiveResultTab('font')}
                  style={{
                    padding: '8px 16px',
                    background: activeResultTab === 'font' ? 'rgba(168, 85, 247, 0.1)' : 'transparent',
                    border: 'none',
                    borderRadius: '6px',
                    color: activeResultTab === 'font' ? '#a855f7' : 'var(--text-muted)',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13.5px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  🔤 폰트 불일치 ({fontResults.length})
                </button>
              )}
              {checkParenMismatch && (
                <button
                  onClick={() => setActiveResultTab('paren')}
                  style={{
                    padding: '8px 16px',
                    background: activeResultTab === 'paren' ? 'rgba(234, 179, 8, 0.1)' : 'transparent',
                    border: 'none',
                    borderRadius: '6px',
                    color: activeResultTab === 'paren' ? '#eab308' : 'var(--text-muted)',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13.5px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  ( ) 괄호 짝 불일치 ({parenResults.length})
                </button>
              )}
            </div>

            {/* 탭 1: 파일별 점검 요약 */}
            {activeResultTab === 'summary' && (
              <div style={{ marginTop: '16px', overflowX: 'auto' }}>
                <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13.5px' }}>
                  <thead>
                    <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                      <th style={{ padding: '12px 8px', fontWeight: 700 }}>파일명</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '130px' }}>오탈자 의심</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '130px' }}>넘버링 오류</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '140px' }}>대체텍스트 검출</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '140px' }}>특정 단어 검출</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '140px' }}>영한 혼용 검출</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '140px' }}>중복 단어 검출</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '140px' }}>맥 이미지 누락</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '130px' }}>개인정보 패턴</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '130px' }}>텍스트 잘림 위험</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '130px' }}>폰트 불일치</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '130px' }}>괄호 짝 불일치</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '100px' }}>시작페이지</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '100px' }}>최종 페이지</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '100px' }}>총 페이지수</th>
                      <th style={{ padding: '12px 8px', fontWeight: 700, width: '100px' }}>종합 상태</th>
                    </tr>
                  </thead>
                  <tbody>
                    {fileStats.map((stat, idx) => {
                      const totalErrors = 
                        (checkTypos ? stat.typos : 0) + 
                        (checkNumbering ? stat.numberingErrors : 0) +
                        (checkAltText ? stat.altTextErrors : 0) +
                        (checkForbiddenWords ? stat.forbiddenErrors : 0) +
                        (checkEngKoMixed ? stat.engKoMixedErrors : 0) +
                        (check_duplicate_words ? stat.duplicateErrors : 0) +
                        (checkMacImages ? stat.macImageErrors : 0) +
                        (checkPII ? stat.piiErrors : 0) +
                        (checkOverflow ? stat.overflowErrors : 0) +
                        (checkFontConsistency ? stat.fontIssues : 0) +
                        (checkParenMismatch ? stat.parenErrors : 0);
                      return (
                        <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }}>
                          <td style={{ padding: '14px 8px', fontWeight: 600 }}>
                            <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                              <span>{stat.name}</span>
                              {stat.isFilePatched && (
                                <span style={{
                                  display: 'inline-flex',
                                  alignItems: 'center',
                                  gap: '4px',
                                  width: 'fit-content',
                                  fontSize: '10px',
                                  background: 'rgba(239, 68, 68, 0.1)',
                                  color: '#ef4444',
                                  padding: '2px 8px',
                                  borderRadius: '4px',
                                  fontWeight: 700
                                }}>
                                  🔧 CRC-32 복구됨 (손상 이미지 {stat.patchCount}개 대체)
                                </span>
                              )}
                            </div>
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkTypos ? 'var(--text-muted)' : stat.typos > 0 ? '#ef4444' : 'var(--text-muted)', fontWeight: 700 }}>
                            {checkTypos ? (stat.typos > 0 ? `${stat.typos}건` : '없음') : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkNumbering ? 'var(--text-muted)' : stat.numberingErrors > 0 ? '#f59e0b' : 'var(--text-muted)', fontWeight: 700 }}>
                            {checkNumbering ? (stat.numberingErrors > 0 ? `${stat.numberingErrors}건` : '없음') : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkAltText ? 'var(--text-muted)' : stat.altTextErrors > 0 ? '#06b6d4' : 'var(--text-muted)', fontWeight: 700 }}>
                            {checkAltText ? (stat.altTextErrors > 0 ? `${stat.altTextErrors}건` : '없음') : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkForbiddenWords ? 'var(--text-muted)' : stat.forbiddenErrors > 0 ? '#ec4899' : 'var(--text-muted)', fontWeight: 700 }}>
                            {checkForbiddenWords ? (stat.forbiddenErrors > 0 ? `${stat.forbiddenErrors}건` : '없음') : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkEngKoMixed ? 'var(--text-muted)' : stat.engKoMixedErrors > 0 ? '#6366f1' : 'var(--text-muted)', fontWeight: 700 }}>
                            {checkEngKoMixed ? (stat.engKoMixedErrors > 0 ? `${stat.engKoMixedErrors}건` : '없음') : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !check_duplicate_words ? 'var(--text-muted)' : stat.duplicateErrors > 0 ? '#f97316' : 'var(--text-muted)', fontWeight: 700 }}>
                            {check_duplicate_words ? (stat.duplicateErrors > 0 ? `${stat.duplicateErrors}건` : '없음') : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkMacImages ? 'var(--text-muted)' : stat.macImageErrors > 0 ? '#10b981' : 'var(--text-muted)', fontWeight: 700 }}>
                            {checkMacImages ? (stat.macImageErrors > 0 ? `${stat.macImageErrors}건` : '없음') : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkPII ? 'var(--text-muted)' : stat.piiErrors > 0 ? '#f43f5e' : 'var(--text-muted)', fontWeight: 700 }}>
                            {checkPII ? (stat.piiErrors > 0 ? `${stat.piiErrors}건` : '없음') : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkOverflow ? 'var(--text-muted)' : stat.overflowErrors > 0 ? '#f97316' : 'var(--text-muted)', fontWeight: 700 }}>
                            {checkOverflow ? (stat.overflowErrors > 0 ? `${stat.overflowErrors}건` : '없음') : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkFontConsistency ? 'var(--text-muted)' : stat.fontIssues > 0 ? '#a855f7' : 'var(--text-muted)', fontWeight: 700 }}>
                            {checkFontConsistency ? (stat.fontIssues > 0 ? `${stat.fontIssues}건` : '없음') : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkParenMismatch ? 'var(--text-muted)' : stat.parenErrors > 0 ? '#eab308' : 'var(--text-muted)', fontWeight: 700 }}>
                            {checkParenMismatch ? (stat.parenErrors > 0 ? `${stat.parenErrors}건` : '없음') : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkPageRange ? 'var(--text-muted)' : 'var(--text-secondary)', fontWeight: 600 }}>
                            {checkPageRange ? `${stat.startPage}p` : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkPageRange ? 'var(--text-muted)' : 'var(--text-secondary)', fontWeight: 600 }}>
                            {checkPageRange ? `${stat.endPage}p` : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px', color: !checkPageRange ? 'var(--text-muted)' : 'var(--text-secondary)', fontWeight: 600 }}>
                            {checkPageRange ? `${stat.totalSlides}장` : '비활성'}
                          </td>
                          <td style={{ padding: '14px 8px' }}>
                            {totalErrors === 0 ? (
                              <span style={{ background: 'rgba(16, 185, 129, 0.1)', color: '#10b981', padding: '4px 8px', borderRadius: '6px', fontSize: '11.5px', fontWeight: 800 }}>이상 없음</span>
                            ) : (
                              <span style={{ background: 'rgba(239, 68, 68, 0.1)', color: '#ef4444', padding: '4px 8px', borderRadius: '6px', fontSize: '11.5px', fontWeight: 800 }}>검토 필요</span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}

            {/* 탭 2: 오탈자 상세 목록 */}
            {activeResultTab === 'typo' && (
              <div style={{ marginTop: '16px' }}>
                {typoResults.length === 0 ? (
                  <div style={{ padding: '40px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
                    🎉 검출된 오탈자 의심 단어가 없습니다!
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '180px' }}>파일명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>슬라이드(물리)</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>표시 페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '110px' }}>의심 단어</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '110px' }}>교정 추천</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '80px' }}>유형</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700 }}>검출 문장</th>
                        </tr>
                      </thead>
                      <tbody>
                        {typoResults.map((t, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }} className="table-row-hover">
                            <td style={{ padding: '12px 8px', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '180px' }} title={t.fileName}>
                              {t.fileName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', fontWeight: 600 }}>
                              {t.slideNum} 순서
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {t.displayPageNum} 페이지
                            </td>
                            <td style={{ padding: '12px 8px', color: '#ef4444', fontWeight: 700 }}>{t.typo}</td>
                            <td style={{ padding: '12px 8px', color: 'var(--success-color)', fontWeight: 700 }}>
                              {t.correction}
                            </td>
                            <td style={{ padding: '12px 8px' }}>
                              {t.isAi ? (
                                <span style={{ 
                                  background: 'rgba(99, 102, 241, 0.15)', 
                                  color: '#818cf8',
                                  padding: '3px 8px', 
                                  borderRadius: '6px', 
                                  fontSize: '11px',
                                  fontWeight: 700,
                                  display: 'inline-flex',
                                  alignItems: 'center',
                                  gap: '4px'
                                }}>
                                  <Sparkles size={11} />
                                  AI 맞춤법
                                </span>
                              ) : (
                                <span style={{ background: 'rgba(255,255,255,0.06)', padding: '2px 6px', borderRadius: '4px', fontSize: '11px' }}>{t.type}</span>
                              )}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', lineBreak: 'anywhere' }}>
                              {/* 매칭 단어 하이라이트 효과 */}
                              {t.sentence.split(t.typo).map((chunk, cIdx, arr) => (
                                <span key={cIdx}>
                                  {chunk}
                                  {cIdx < arr.length - 1 && <span style={{ background: 'rgba(239, 68, 68, 0.25)', color: '#ff8a8a', padding: '0 2px', borderRadius: '3px', fontWeight: 700 }}>{t.typo}</span>}
                                </span>
                              ))}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {/* 탭 3: 넘버링 규칙성 오류 목록 */}
            {activeResultTab === 'numbering' && (
              <div style={{ marginTop: '16px' }}>
                {numberingResults.length === 0 ? (
                  <div style={{ padding: '40px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
                    🎉 검출된 상단 헤더 넘버링 오류가 없습니다!
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '180px' }}>파일명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>슬라이드(물리)</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>표시 페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>영역</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '120px' }}>표기 텍스트</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '180px' }}>검출된 오류</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700 }}>권장 교정 가이드</th>
                        </tr>
                      </thead>
                      <tbody>
                        {numberingResults.map((n, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }} className="table-row-hover">
                            <td style={{ padding: '12px 8px', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '180px' }} title={n.fileName}>
                              {n.fileName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', fontWeight: 600 }}>
                              {n.slideNum} 순서
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {n.displayPageNum} 페이지
                            </td>
                            <td style={{ padding: '12px 8px' }}>
                              <span style={{ 
                                background: n.area === '좌측 타이틀' ? 'rgba(99, 102, 241, 0.1)' : 'rgba(236, 72, 153, 0.1)', 
                                color: n.area === '좌측 타이틀' ? '#818cf8' : '#f472b6', 
                                padding: '2px 6px', 
                                borderRadius: '4px', 
                                fontSize: '11px',
                                fontWeight: 700
                              }}>
                                {n.area}
                              </span>
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700, fontStyle: 'italic' }}>
                              {n.text}
                            </td>
                            <td style={{ padding: '12px 8px', color: '#f59e0b', fontWeight: 700 }}>
                              {n.error}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                              {n.guide}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {/* 탭 4: 대체텍스트 검색 목록 */}
            {activeResultTab === 'altText' && (
              <div style={{ marginTop: '16px' }}>
                {altTextResults.length === 0 ? (
                  <div style={{ padding: '40px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
                    🎉 검출된 대체텍스트 정보가 없습니다!
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '180px' }}>파일명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>슬라이드(물리)</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>표시 페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '150px' }}>대상 개체명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '250px' }}>대체텍스트 내용</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700 }}>참고 사항</th>
                        </tr>
                      </thead>
                      <tbody>
                        {altTextResults.map((alt, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }} className="table-row-hover">
                            <td style={{ padding: '12px 8px', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '180px' }} title={alt.fileName}>
                              {alt.fileName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', fontWeight: 600 }}>
                              {alt.slideNum} 순서
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {alt.displayPageNum} 페이지
                            </td>
                            <td style={{ padding: '12px 8px', color: '#06b6d4', fontWeight: 700 }}>
                              {alt.objName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {alt.descr}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                              {alt.guide}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {/* 탭 5: 특정 단어 검출 목록 */}
            {activeResultTab === 'forbidden' && (
              <div style={{ marginTop: '16px' }}>
                {forbiddenResults.length === 0 ? (
                  <div style={{ padding: '40px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
                    🎉 본문 내에 지정한 특정 단어가 검출되지 않았습니다!
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '180px' }}>파일명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>슬라이드(물리)</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>표시 페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '120px' }}>검출된 단어</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '120px' }}>상태</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700 }}>검출 문장(하이라이트)</th>
                        </tr>
                      </thead>
                      <tbody>
                        {forbiddenResults.map((forb, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }} className="table-row-hover">
                            <td style={{ padding: '12px 8px', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '180px' }} title={forb.fileName}>
                              {forb.fileName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', fontWeight: 600 }}>
                              {forb.slideNum} 순서
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {forb.displayPageNum} 페이지
                            </td>
                            <td style={{ padding: '12px 8px', color: '#ec4899', fontWeight: 700 }}>
                              {forb.word}
                            </td>
                            <td style={{ padding: '12px 8px', color: '#f59e0b', fontWeight: 700 }}>
                              {forb.error}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', lineBreak: 'anywhere' }}>
                              {forb.sentence.split(forb.word).map((chunk, cIdx, arr) => (
                                <span key={cIdx}>
                                  {chunk}
                                  {cIdx < arr.length - 1 && (
                                    <span style={{ background: 'rgba(236, 72, 153, 0.25)', color: '#f472b6', padding: '0 2px', borderRadius: '3px', fontWeight: 700 }}>
                                      {forb.word}
                                    </span>
                                  )}
                                </span>
                              ))}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {/* 탭 6: 영한 혼용 단어 검출 목록 */}
            {activeResultTab === 'engKoMixed' && (
              <div style={{ marginTop: '16px' }}>
                {engKoMixedResults.length === 0 ? (
                  <div style={{ padding: '40px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
                    🎉 영어와 한글이 공백 없이 혼용된 단어가 검출되지 않았습니다!
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '180px' }}>파일명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>슬라이드(물리)</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>표시 페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '150px' }}>검출 단어</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '120px' }}>상태</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700 }}>검출 문장(하이라이트)</th>
                        </tr>
                      </thead>
                      <tbody>
                        {engKoMixedResults.map((e, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }} className="table-row-hover">
                            <td style={{ padding: '12px 8px', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '180px' }} title={e.fileName}>
                              {e.fileName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', fontWeight: 600 }}>
                              {e.slideNum} 순서
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {e.displayPageNum} 페이지
                            </td>
                            <td style={{ padding: '12px 8px', color: '#6366f1', fontWeight: 700 }}>
                              {e.word}
                            </td>
                            <td style={{ padding: '12px 8px', color: '#f59e0b', fontWeight: 700 }}>
                              {e.error}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', lineBreak: 'anywhere' }}>
                              {e.sentence.split(e.word).map((chunk, cIdx, arr) => (
                                <span key={cIdx}>
                                  {chunk}
                                  {cIdx < arr.length - 1 && (
                                    <span style={{ background: 'rgba(99, 102, 241, 0.25)', color: '#818cf8', padding: '0 2px', borderRadius: '3px', fontWeight: 700 }}>
                                      {e.word}
                                    </span>
                                  )}
                                </span>
                              ))}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {/* 탭 7: 동일 단어 중복 검출 목록 */}
            {activeResultTab === 'duplicate' && (
              <div style={{ marginTop: '16px' }}>
                {duplicate_results.length === 0 ? (
                  <div style={{ padding: '40px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
                    🎉 본문 내에 연속으로 기재된 중복 단어가 검출되지 않았습니다!
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '180px' }}>파일명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>슬라이드(물리)</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>표시 페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '150px' }}>중복 표현</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '120px' }}>상태</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700 }}>검출 문장(하이라이트)</th>
                        </tr>
                      </thead>
                      <tbody>
                        {duplicate_results.map((dup, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }} className="table-row-hover">
                            <td style={{ padding: '12px 8px', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '180px' }} title={dup.fileName}>
                              {dup.fileName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', fontWeight: 600 }}>
                              {dup.slideNum} 순서
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {dup.displayPageNum} 페이지
                            </td>
                            <td style={{ padding: '12px 8px', color: '#f97316', fontWeight: 700 }}>
                              {dup.word}
                            </td>
                            <td style={{ padding: '12px 8px', color: '#f59e0b', fontWeight: 700 }}>
                              {dup.error}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', lineBreak: 'anywhere' }}>
                              {dup.sentence.split(dup.word).map((chunk, cIdx, arr) => (
                                <span key={cIdx}>
                                  {chunk}
                                  {cIdx < arr.length - 1 && (
                                    <span style={{ background: 'rgba(249, 115, 22, 0.25)', color: '#fb923c', padding: '0 2px', borderRadius: '3px', fontWeight: 700 }}>
                                      {dup.word}
                                    </span>
                                  )}
                                </span>
                              ))}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {/* 탭 8: 페이지 범위 분석 결과 목록 */}
            {activeResultTab === 'pageRange' && (
              <div style={{ marginTop: '16px' }}>
                {pageRangeResults.length > 0 && (
                  <div style={{
                    marginBottom: '16px',
                    padding: '12px 16px',
                    borderRadius: '8px',
                    background: pageRangeResults.filter(p => p.isContinuous === false).length > 0 ? 'rgba(239, 68, 68, 0.1)' : 'rgba(16, 185, 129, 0.1)',
                    border: `1px solid ${pageRangeResults.filter(p => p.isContinuous === false).length > 0 ? 'rgba(239, 68, 68, 0.3)' : 'rgba(16, 185, 129, 0.3)'}`,
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    flexWrap: 'wrap',
                    gap: '8px'
                  }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                      <span style={{ fontSize: '16px' }}>{pageRangeResults.filter(p => p.isContinuous === false).length > 0 ? '⚠️' : '✅'}</span>
                      <span style={{ fontSize: '13.5px', fontWeight: 700, color: 'var(--text-primary)' }}>
                        슬라이드 시작 번호 연결성 분석:
                      </span>
                      <span style={{ fontSize: '13px', color: 'var(--text-secondary)' }}>
                        총 {pageRangeResults.length}개 파일 중 정상 연결 <strong>{pageRangeResults.filter(p => p.isContinuous !== false).length}개</strong>, 비정상 연결 <strong style={{ color: pageRangeResults.filter(p => p.isContinuous === false).length > 0 ? '#ef4444' : '#10b981' }}>{pageRangeResults.filter(p => p.isContinuous === false).length}개</strong>
                      </span>
                    </div>
                  </div>
                )}
                {pageRangeResults.length === 0 ? (
                  <div style={{ padding: '40px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
                    🎉 페이지 범위 분석 데이터가 없습니다. 먼저 파일 검증을 진행해 주세요.
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '220px' }}>파일명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '95px' }}>시작페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '95px' }}>최종 페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '95px' }}>총 장수</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '150px' }}>번호 연결 상태</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700 }}>연결 분석 및 상세 내용</th>
                        </tr>
                      </thead>
                      <tbody>
                        {pageRangeResults.map((p, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }} className="table-row-hover">
                            <td style={{ padding: '12px 8px', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '220px' }} title={p.fileName}>
                              {p.fileName}
                            </td>
                            <td style={{ padding: '12px 8px', color: '#14b8a6', fontWeight: 700 }}>
                              {p.startPage} 페이지
                            </td>
                            <td style={{ padding: '12px 8px', color: '#14b8a6', fontWeight: 700 }}>
                              {p.endPage} 페이지
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {p.totalSlides} 장
                            </td>
                            <td style={{ padding: '12px 8px' }}>
                              <span style={{
                                display: 'inline-flex',
                                alignItems: 'center',
                                gap: '4px',
                                padding: '3px 8px',
                                borderRadius: '6px',
                                fontSize: '11px',
                                fontWeight: 700,
                                background: p.isContinuous ? 'rgba(16, 185, 129, 0.15)' : 'rgba(239, 68, 68, 0.15)',
                                color: p.isContinuous ? '#10b981' : '#f87171',
                                border: `1px solid ${p.isContinuous ? 'rgba(16, 185, 129, 0.3)' : 'rgba(239, 68, 68, 0.3)'}`
                              }}>
                                {p.isContinuous ? (idx === 0 ? '🏁 시작 파일' : '✅ 정상 연결') : '❌ 단절/불일치'}
                              </span>
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                              {p.detail || `시작 번호 ${p.startPage}p부터 최종 번호 ${p.endPage}p까지 총 ${p.totalSlides}장`}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {/* 탭 9: 맥 이미지 누락 검출 목록 */}
            {activeResultTab === 'macImages' && (
              <div style={{ marginTop: '16px' }}>
                {macImageResults.length === 0 ? (
                  <div style={{ padding: '40px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
                    🎉 맥 저장으로 인한 이미지 누락/깨짐 오류가 검출되지 않았습니다!
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '180px' }}>파일명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>슬라이드(물리)</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>표시 페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '150px' }}>오류 유형</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '100px' }}>관계 ID</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '150px' }}>대상 경로</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700 }}>상세 가이드 설명</th>
                        </tr>
                      </thead>
                      <tbody>
                        {macImageResults.map((m, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }} className="table-row-hover">
                            <td style={{ padding: '12px 8px', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '180px' }} title={m.fileName}>
                              {m.fileName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', fontWeight: 600 }}>
                              {m.slideNum} 순서
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {m.displayPageNum} 페이지
                            </td>
                            <td style={{ padding: '12px 8px', color: '#10b981', fontWeight: 700 }}>
                              {m.errorType}
                            </td>
                            <td style={{ padding: '12px 8px', color: '#f59e0b', fontWeight: 700 }}>
                              {m.rId}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', fontFamily: 'monospace', fontSize: '11px', lineBreak: 'anywhere' }}>
                              {m.targetPath}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                              {m.desc}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {activeResultTab === 'pii' && (
              <div style={{ marginTop: '16px' }}>
                {piiResults.length === 0 ? (
                  <div style={{ padding: '40px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
                    🎉 개인정보/민감정보로 의심되는 패턴이 검출되지 않았습니다!
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '180px' }}>파일명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>슬라이드(물리)</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>표시 페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '110px' }}>유형</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '150px' }}>검출된 패턴</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700 }}>검출 문장</th>
                        </tr>
                      </thead>
                      <tbody>
                        {piiResults.map((p, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }} className="table-row-hover">
                            <td style={{ padding: '12px 8px', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '180px' }} title={p.fileName}>
                              {p.fileName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', fontWeight: 600 }}>
                              {p.slideNum} 순서
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {p.displayPageNum} 페이지
                            </td>
                            <td style={{ padding: '12px 8px' }}>
                              <span style={{ background: 'rgba(244, 63, 94, 0.15)', color: '#fb7185', padding: '2px 8px', borderRadius: '6px', fontSize: '11px', fontWeight: 700 }}>{p.type}</span>
                            </td>
                            <td style={{ padding: '12px 8px', color: '#f43f5e', fontWeight: 700, fontFamily: 'monospace' }}>
                              {p.matched}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', lineBreak: 'anywhere' }}>
                              {p.sentence}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {activeResultTab === 'overflow' && (
              <div style={{ marginTop: '16px' }}>
                {overflowResults.length === 0 ? (
                  <div style={{ padding: '40px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
                    🎉 텍스트 잘림(자동 축소) 위험이 검출되지 않았습니다!
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '180px' }}>파일명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>슬라이드(물리)</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>표시 페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '150px' }}>도형명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '100px' }}>자동축소 비율</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700 }}>텍스트 일부 / 설명</th>
                        </tr>
                      </thead>
                      <tbody>
                        {overflowResults.map((o, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }} className="table-row-hover">
                            <td style={{ padding: '12px 8px', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '180px' }} title={o.fileName}>
                              {o.fileName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', fontWeight: 600 }}>
                              {o.slideNum} 순서
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {o.displayPageNum} 페이지
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)' }}>
                              {o.shapeName}
                            </td>
                            <td style={{ padding: '12px 8px', color: '#f97316', fontWeight: 700 }}>
                              {o.fontScalePct}%
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', lineHeight: '1.5' }}>
                              "{o.text}"<br />
                              <span style={{ fontSize: '11.5px' }}>{o.guide}</span>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {activeResultTab === 'font' && (
              <div style={{ marginTop: '16px' }}>
                {fontResults.length === 0 ? (
                  <div style={{ padding: '40px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
                    🎉 폰트 불일치가 검출되지 않았습니다!
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '180px' }}>파일명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>슬라이드(물리)</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>표시 페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '150px' }}>도형명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '130px' }}>표준 폰트</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '130px' }}>사용된 폰트</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700 }}>텍스트 일부</th>
                        </tr>
                      </thead>
                      <tbody>
                        {fontResults.map((f, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }} className="table-row-hover">
                            <td style={{ padding: '12px 8px', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '180px' }} title={f.fileName}>
                              {f.fileName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', fontWeight: 600 }}>
                              {f.slideNum} 순서
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {f.displayPageNum} 페이지
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)' }}>
                              {f.shapeName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--success-color)', fontWeight: 700 }}>
                              {f.dominantFont}
                            </td>
                            <td style={{ padding: '12px 8px', color: '#a855f7', fontWeight: 700 }}>
                              {f.typeface}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)' }}>
                              "{f.text}"
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {activeResultTab === 'paren' && (
              <div style={{ marginTop: '16px' }}>
                {parenResults.length === 0 ? (
                  <div style={{ padding: '40px 0', textAlign: 'center', color: 'var(--text-muted)', fontSize: '13.5px' }}>
                    🎉 괄호 짝 불일치가 검출되지 않았습니다!
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '180px' }}>파일명</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>슬라이드(물리)</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>표시 페이지</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '90px' }}>짝 없는 괄호</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700, width: '220px' }}>오류 발생 위치(주변 문맥)</th>
                          <th style={{ padding: '12px 8px', fontWeight: 700 }}>검출 문장(전체)</th>
                        </tr>
                      </thead>
                      <tbody>
                        {parenResults.map((p, idx) => (
                          <tr key={idx} style={{ borderBottom: '1px solid var(--panel-border)' }} className="table-row-hover">
                            <td style={{ padding: '12px 8px', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '180px' }} title={p.fileName}>
                              {p.fileName}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', fontWeight: 600 }}>
                              {p.slideNum} 순서
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-primary)', fontWeight: 700 }}>
                              {p.displayPageNum} 페이지
                            </td>
                            <td style={{ padding: '12px 8px', color: '#eab308', fontWeight: 900, fontFamily: 'monospace', fontSize: '16px' }}>
                              {p.char}
                            </td>
                            <td style={{ padding: '12px 8px', color: '#facc15', fontWeight: 600, fontFamily: 'monospace', lineBreak: 'anywhere' }}>
                              {p.context}
                            </td>
                            <td style={{ padding: '12px 8px', color: 'var(--text-secondary)', lineBreak: 'anywhere' }}>
                              {p.sentence}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

          </div>

        </div>
      )}

      {/* 내장 오탈자 표준 사전 보기 모달 */}
      {showDictModal && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          width: '100%',
          height: '100%',
          background: 'rgba(0, 0, 0, 0.65)',
          backdropFilter: 'blur(8px)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          zIndex: 9999,
          padding: '20px'
        }}>
          <div style={{
            background: 'var(--panel-bg)',
            border: '1px solid var(--panel-border)',
            borderRadius: '16px',
            width: '100%',
            maxWidth: '650px',
            maxHeight: '85vh',
            display: 'flex',
            flexDirection: 'column',
            boxShadow: '0 20px 25px -5px rgba(0,0,0,0.3)',
            animation: 'fadeIn 0.2s ease-out'
          }}>
            {/* 헤더 */}
            <div style={{ padding: '18px 20px', borderBottom: '1px solid var(--panel-border)', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 700, color: 'var(--text-primary)', display: 'flex', alignItems: 'center', gap: '8px' }}>
                <Sparkles size={16} color="#818cf8" />
                내장 표준 오탈자 사전
              </h3>
              <button
                onClick={() => setShowDictModal(false)}
                style={{ background: 'transparent', border: 'none', color: 'var(--text-secondary)', cursor: 'pointer', display: 'flex', alignItems: 'center' }}
              >
                <X size={18} />
              </button>
            </div>

            {/* 필터 탭 */}
            <div style={{ padding: '10px 20px', display: 'flex', gap: '6px', borderBottom: '1px solid rgba(255,255,255,0.03)', overflowX: 'auto' }}>
              {['전체', '맞춤법', '외래어 표기', '순화어/비즈니스', '띄어쓰기'].map(cat => (
                <button
                  key={cat}
                  onClick={() => setDictFilterCategory(cat)}
                  style={{
                    padding: '6px 12px',
                    borderRadius: '8px',
                    border: 'none',
                    fontSize: '12px',
                    fontWeight: 700,
                    cursor: 'pointer',
                    background: dictFilterCategory === cat ? 'linear-gradient(135deg, #a855f7, #6366f1)' : 'rgba(255,255,255,0.05)',
                    color: 'white',
                    transition: 'all 0.2s'
                  }}
                >
                  {cat}
                </button>
              ))}
            </div>

            {/* 본문 테이블 */}
            <div style={{ flex: 1, overflowY: 'auto', padding: '20px' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '13px', textAlign: 'left' }}>
                <thead>
                  <tr style={{ borderBottom: '2px solid var(--panel-border)', color: 'var(--text-secondary)' }}>
                    <th style={{ padding: '10px 8px', fontWeight: 600, width: '120px' }}>오타 단어</th>
                    <th style={{ padding: '10px 8px', fontWeight: 600, width: '120px' }}>교정 단어</th>
                    <th style={{ padding: '10px 8px', fontWeight: 600 }}>설명</th>
                    <th style={{ padding: '10px 8px', fontWeight: 600, width: '110px' }}>유형</th>
                  </tr>
                </thead>
                <tbody>
                  {Object.keys(TYPO_DICTIONARY)
                    .filter(key => dictFilterCategory === '전체' || TYPO_DICTIONARY[key].type === dictFilterCategory)
                    .map((typo, idx) => {
                      const item = TYPO_DICTIONARY[typo];
                      return (
                        <tr key={idx} style={{ borderBottom: '1px solid rgba(255,255,255,0.02)' }}>
                          <td style={{ padding: '10px 8px', color: '#f43f5e', fontWeight: 600 }}>{typo}</td>
                          <td style={{ padding: '10px 8px', color: 'var(--success-color)', fontWeight: 600 }}>{item.correction}</td>
                          <td style={{ padding: '10px 8px', color: 'var(--text-secondary)', fontSize: '12px' }}>{item.desc}</td>
                          <td style={{ padding: '10px 8px' }}>
                            <span style={{
                              background: item.type === '맞춤법' ? 'rgba(239, 68, 68, 0.1)' : 
                                          item.type === '외래어 표기' ? 'rgba(59, 130, 246, 0.1)' : 
                                          item.type === '띄어쓰기' ? 'rgba(245, 158, 11, 0.1)' : 'rgba(16, 185, 129, 0.1)',
                              color: item.type === '맞춤법' ? '#f87171' : 
                                     item.type === '외래어 표기' ? '#60a5fa' : 
                                     item.type === '띄어쓰기' ? '#fbbf24' : '#34d399',
                              padding: '2px 6px',
                              borderRadius: '4px',
                              fontSize: '11px',
                              fontWeight: 700
                            }}>
                              {item.type}
                            </span>
                          </td>
                        </tr>
                      );
                    })}
                </tbody>
              </table>
            </div>

            {/* 푸터 */}
            <div style={{ padding: '12px 20px', borderTop: '1px solid var(--panel-border)', textAlign: 'right' }}>
              <button
                onClick={() => setShowDictModal(false)}
                style={{
                  padding: '8px 16px',
                  background: 'rgba(255,255,255,0.08)',
                  border: 'none',
                  borderRadius: '8px',
                  color: 'var(--text-primary)',
                  fontSize: '12px',
                  fontWeight: 600,
                  cursor: 'pointer'
                }}
              >
                닫기
              </button>
            </div>
          </div>
        </div>
      )}

    </div>
  );
}
