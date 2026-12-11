# xlsx2pdf — 엑셀(xlsx) → PDF 변환 모듈

## 프로젝트 개요
- 외부 사용자가 올린 xlsx를 Excel 인쇄 결과와 최대한 같게 PDF로 변환하는 순수 Java 모듈
- 대상 서비스: Spring 4.2.5 웹 애플리케이션, 운영 서버 Windows Server 2016
- 자세한 기능·설정·한계는 README.md 참고

## 반드시 지킬 제약
- **Java 1.8 문법만 사용** (var, List.of, String.isBlank, Files.readString 등 Java 9+ API 금지)
- **의존성은 Apache License 2.0만**: poi-ooxml 4.1.2, poi-scratchpad 4.1.2(선택), pdfbox 2.0.x
  - POI 버전을 올리거나 다른 라이브러리를 추가하지 말 것 (필요하면 먼저 물어볼 것)
  - LibreOffice 등 외부 프로그램 실행 금지 (운영 환경에서 사용 불가)
  - PDFBox 3.x로 올리지 말 것 (API가 다름)
  - 의존 라이브러리(전이 의존성 포함)를 바꾸면 `licenses/`(LICENSE·NOTICE 원문)와 `THIRD-PARTY-NOTICES.md`도 함께 갱신
    - 확인: `mvn dependency:list -DincludeScope=runtime`의 jar 목록이 THIRD-PARTY-NOTICES.md 표(이름·버전·원문 위치)와 일치해야 함
    - 원문은 jar 안 `META-INF/LICENSE`·`NOTICE`를 꺼내 `licenses/<이름>-<버전>/`에 둠 (NOTICE 없는 Apache 2.0은 `licenses/LICENSE-2.0.txt`로 갈음)
    - Apache 2.0이 아닌 라이선스는 추가 전에 먼저 물어볼 것 (현재 예외: curvesapi BSD-3, POI 의존성)
- **POI 스키마는 경량판(poi-ooxml-schemas)만 사용 가능**
  - `org.openxmlformats.*` CT 클래스는 POI 자체가 쓰는 클래스만 사용
  - 차트·도형처럼 경량판에 없을 수 있는 부분은 XML 문자열/DOM으로 직접 읽음 (ChartPainter, Shapes, Dml 참고)
  - XML 접두어는 파일마다 다르므로 `Drawings.xml(...)`로 접두어를 통일한 뒤 해석
- **보안 우선**
  - 모든 입력은 OoxmlSanitizer를 먼저 통과 (검사를 약하게 만드는 변경은 하지 말 것)
  - XML 파서는 DOCTYPE/외부 개체 금지 설정 필수
  - 네트워크·임의 파일 접근 금지, 글꼴은 설정된 폴더에서만 읽음
  - 쪽 수·셀 수·시간·그림 크기 제한을 우회하는 경로를 만들지 말 것
- 사용자에게 보여 줄 예외 메시지는 한국어, 내부 정보(경로·스택) 노출 금지

## 코드 규칙
- 패키지: `com.samsung.docgen` 아래 하위 패키지 (README 1장 표 참고)
  - `core`: ConversionOptions, ConversionReport, XlsxSecurityException, ConversionLimitException, OutputOptions, ProvenanceInfo, OfficeOutput, PdfOutput
  - `security`: OoxmlSanitizer(xlsx·docx·pptx), PdfSanitizer
  - `convert.xlsx`(XlsxToPdfConverter = 변환 공통 실행기·제한 적용, Page 등 렌더러), `convert.docx`, `convert.pptx`, `convert.pdf`, `convert.html`
  - `render.pdf`(Canvas, Graphics2D, 글꼴, 색, TextLayout), `render.html`(Html, SvgGraphics2D)
  - `template`(FieldLocator, DocumentValueReader, DocumentFiller), `template.xlsx`(XlsxEditor, CellFormat), `template.docx`·`pptx`·`pdf`(형식별 위치 찾기)
  - 웹 연동(컨트롤러 등)은 라이브러리(`src/`)에 넣지 않음
- 기능 시험 웹앱 `erms-web/` (패키지 `com.samsung.erms.web`, 별도 Maven 프로젝트 war, 배포 대상 아님, erms-web/README.md)
  - 라이브러리 공개 API만 사용 (내부 클래스 호출 금지)
  - 의존성은 Spring 4.2.5 MVC, JSTL(Apache taglibs) 1.2.5만, servlet-api는 provided. aopalliance(퍼블릭 도메인)는 제외해 둠
  - JSP: `/WEB-INF/views` 아래, `c:out` 이스케이프, `c:url`, 스크립트릿 없음, 자바스크립트는 `resources/js`
  - 사용자 오류(보안 검사 거부·제한 초과·입력 오류)는 400 + 메시지, 그 밖의 오류는 로그에만 남기고 일반 안내
- 공개 API: XlsxToPdfConverter, ConversionOptions, ConversionReport, OoxmlSanitizer, XlsxSecurityException, ConversionLimitException, XlsxEditor, CellFormat, XlsxToHtmlConverter, HtmlToXlsxConverter, PptxConverter, DocxConverter, PdfConverter, FieldLocator, DocumentValueReader, DocumentFiller, OutputOptions, ProvenanceInfo, PdfOcrProvider
  - 그 밖의 클래스는 패키지 사이에서 쓰기 위해 public이지만 내부 구현: 서비스 코드에서 직접 쓰지 않게 README에 표시
  - 다른 패키지에서 쓰지 않는 클래스·멤버는 public으로 만들지 말 것 (필요한 것만 public)
  - 렌더러(Page, DocxLayout, SlideRenderer 등)를 공개 변환기 밖에서 부르는 경로를 만들지 말 것 (보안 검사·제한 우회 방지)
- 주석·로그·예외 메시지는 한국어
- 좌표 단위는 pt, 쪽 좌표는 왼쪽 위 기준 (Canvas가 PDF 좌표로 변환)
- 처리 순서: 채우기 → 눈금선 → 테두리 → 글자 → 그림/도형/차트 → 머리글/바닥글 (Page.render)
- pptx: POI XSLF 그리기(DrawFactory)를 SlideRenderer가 덮어써 PowerPoint 규칙으로 보정, 출력은 VectorGraphics2D(PdfGraphics2D/SvgGraphics2D)
  - POI 4.1.2 그리기 오류(줄 높이, 표 셀 높이·테두리, tint/shade, 무늬 채우기, 선형 그라데이션 길이 등)는 SlideText/SlideTable/SlidePaint에서 보정
  - 글자 조각은 공백도 내보냄 (PDF 글자 추출·HTML 검색에서 단어 사이 공백 유지), 양쪽 맞춤 단어 조각은 단어와 공백을 따로
- docx: DocxReader(모델) → DocxLayout(Word 규칙으로 줄·쪽 배치, 그리기 명령 목록) → DocxPaint(VectorGraphics2D로 출력)
  - 배치 규칙은 Word "PDF로 저장" 결과를 재서 맞춘 것 (코드 주석에 "Word 측정"으로 표시): 근거 없이 바꾸지 말 것
  - Word는 위치를 0.12pt 단위로 반올림하므로 평균값으로 비교 (줄 간격이 18.96/19.08처럼 번갈아 나옴)

## 빌드·확인
- 빌드: `mvn -q compile` (JDK 8)
- 샘플 변환: `.\run-samples.ps1` (자동 생성 샘플 + `samples\`, `samples\security\` → `target\sample-output`, 실패 시 종료 코드 1)
  - 실행기는 `src/test/java/.../SampleRunner.java` (테스트 라이브러리 없이 main으로 실행, 배포 jar에 미포함)
- 시험 웹앱: `.\tomcat.ps1 stop` → `.\web-build.ps1` → `.\tomcat.ps1 run|debug` (http://localhost:8080/erms/, Tomcat 9.0.125: `..\tomcat` 또는 `CATALINA_HOME`)
  - VS Code: `.vscode/tasks.json`(빌드·실행·중지), `launch.json`(디버그 포트 8000 연결)은 git 포함, `settings.json`(JDK 경로)은 PC별이라 제외
  - 라이브러리 공개 API를 바꾸면 erms-web도 빌드해 화면에서 확인
- 변경 후에는 샘플 xlsx로 변환해 PDF를 직접 확인하고, Excel "PDF로 저장" 결과와 비교
- HTML 변환 변경 후에는 왕복(xlsx → HTML → xlsx)으로 값·형식·쪽이 원본과 같은지 확인 (run-samples.ps1의 HTML 확인)
  - HTML 해석은 직접 만든 HtmlDom/HtmlCss (jsoup 등 추가 금지), 외부 주소(그림·스타일시트)는 읽지 않음
  - HTML 속성으로 받은 XML 조각은 DOCTYPE 거부 + 스키마 검사(validate) 후에만 사용
- docx 변경 후에는 `samples\document.docx`, `samples\document2.docx`(make-docx-sample*.ps1로 생성)를 PDF·HTML로 변환해 Word "PDF로 저장"(docx-pdf.ps1) 결과와 줄 기준선·쪽 나누기를 비교
- pptx 변경 후에는 `samples\slides.pptx`(make-pptx-sample.ps1로 생성)를 PDF·HTML로 변환해 PowerPoint "PDF로 저장"(pptx-pdf.ps1) 결과와 비교
- 값 추출·양식 채우기 변경 후에는 FillCheck(SampleRunner에서 실행)로 형식별 추출 → 채우기 → 다시 읽기, 보호·이력, HTML data-loc 확인
  - 보호 변경 시 산출물을 Excel·Word·PowerPoint·Acrobat에서 열어 보호 인식, 틀린 암호 거부를 직접 확인
- PDF 입력은 PdfSanitizer(자바스크립트·실행 동작·내장 파일·XFA·열기 암호 거부)를 먼저 통과, 글꼴은 PdfFontMapper로 설정 폴더에서만
- 보안 관련 변경 후에는 거부되어야 하는 샘플(매크로, 외부 연결, XXE, zip bomb 등)이 계속 거부되는지 확인

## 알려진 한계 (개선 후보)
- 차트 세부 배치, 지원하지 않는 차트 종류(방사형·거품형 등), 일부 도형
- 머리글/바닥글 그림(&G), 메모 인쇄, 스파크라인
- HTML 왕복에서 복원 안 됨: 숨긴 행·열 내용, 조건부 서식 규칙·데이터 막대·아이콘, 차트·도형(그림으로 바뀜)
- pptx: 차트 그림 영역·범례 간격, 글자 그림자 등 효과, normAutofit 실행 중 축소, SmartArt 안 그림
- docx: SmartArt, VML 선·그룹, 세로 쓰기 글상자, 수식(글자만), 메모, 필드 다시 계산, 오른쪽→왼쪽 문서
- 스캔 PDF 글자 인식(OCR)은 미포함 (PdfOcrProvider 확장 지점만), PDF 영역 채우기는 회전한 쪽 미지원
- 샘플로 확인하지 못한 기능: 도형 그룹, 그림 회전·자르기, 음수 데이터 막대, x14 전용 아이콘 집합, WMF
