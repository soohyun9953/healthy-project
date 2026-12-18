# 건강한 프로젝트

공공·보건의료 ISP/ISMP 사업 수행을 지원하는 브라우저 기반 AI 산출물 검증·편집 워크벤치입니다.  
별도 백엔드 DB 없이 브라우저(IndexedDB/localStorage)와 BYOK(사용자 직접 입력 API 키) 방식으로 동작합니다.

## 주요 기능

- **스마트 편집기 (`PptGenerator`)**
  - **PPT 일괄편집**: 폰트·줄간격·들여쓰기·상단 목차 넘버링(옵션 G)·단어 잘림 방지(옵션 I)·슬라이드 번호·서식 초기화·다중 PPT 병합(옵션 P)·메타데이터·이미지 용량 압축(옵션 R)
  - **PPT 목차 생성 / 목차별 분할 / 다이어그램 생성 / 스마트 애니메이션 / 엑셀 → PPT**
  - **문서 변환**: HWP → HWPX, PPT → HWPX 양식 융합, Markdown → Word(.docx)
- **산출물 품질 · 정합성 검증**
  - 문서 종합 검증(`DocumentValidator`), 맞춤법·오탈자 검증(`TypoValidator`), 표준산출물 PPT 검증(`PptValidator`), SSOT 요구사항 추적(`SSOTValidatorView`), PPTX 마스터 검사(`PptxMasterInspectorView`), 배치 자동 검수(`BatchAutomationView`)
- **기획 · 분석 도구**
  - 회의록 자동 생성(`MeetingMinutes`), AI PPT 기획(`AiPptDesigner`), ERD 생성(`ErdGenerator`), 법률 자문·MCP(`LawConsultant`), 인터뷰 캐스케이드(`InterviewCascadeView`), 통합 산출물 생성(`UniformDocGeneratorView`), 나라장터 검색(`G2bSearch`), 참고자료 보관함(`ReferenceLibrary`), 로컬 RAG 지식베이스(`RagKnowledgeBase`)

## 기술 스택

- **Frontend**: React 19, Vite 7, Lucide Icons
- **문서 처리**: `jszip`, `pptxgenjs`, `docx`, `docxtemplater`, `exceljs`, `xlsx`, `pdfjs-dist`, `hwpx-js`, `mermaid`, `marked`
- **서버리스 프록시 (Vercel)**:
  - `api/gemini-proxy.js`: Gemini API 키를 URL 쿼리가 아닌 `x-goog-api-key` 헤더로 전달 (키 미저장)
  - `api/g2b.js`: 조달청 나라장터 OpenAPI CORS 프록시

## 시작하기

```bash
# 의존성 설치
npm install

# 로컬 개발 서버 실행 (http://localhost:5173)
npm run dev

# 프로덕션 빌드
npm run build

# ESLint 검사
npm run lint

# 핵심 유틸 자동화 테스트 (Node.js 내장 테스트 러너)
npm test
```

## 배포

- **Vercel** (`main` 브랜치 푸시 시 자동 배포, `vercel.json` 설정 사용)
  - `gh-pages` 브랜치 푸시는 Vercel 빌드에서 제외됩니다.
- **GitHub Pages**: `npm run deploy` (`gh-pages -d dist`)

## 참고 사항

- **API 키**: 앱 우측 상단 설정에서 Gemini API 키(다중 키는 쉼표로 구분)와 나라장터 인증키를 입력합니다.
- **로컬 전용 기능**: 지식베이스 갱신(`POST /api/reindex`)과 로컬 맞춤법 서버(`http://localhost:8000`) 연동은 로컬 PC 환경에서만 동작합니다.
- **비공개 작업 파일**: `public/rag_data.json`, `scratch/`, `.gemini/`는 `.gitignore`에 포함되어 저장소와 배포 사이트에 올라가지 않습니다.
