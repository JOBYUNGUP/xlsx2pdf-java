# XlsxToPdfConverter — 엑셀(xlsx) → PDF 변환 모듈 (순수 Java)

외부 프로그램 없이 **Java만으로** xlsx를 PDF로 변환합니다.
Excel의 "전체 통합 문서 인쇄"처럼 숨기지 않은 모든 시트를 인쇄 설정에 따라 쪽으로 나눠 출력하며,
외부 사용자가 올린 파일도 처리할 수 있도록 **변환 전 보안 검사**와 **자원 제한**을 적용합니다.

| 항목 | 내용 |
|---|---|
| 대상 환경 | Java 1.8, Spring 4.2.5, Windows Server 2016 (Linux도 가능) |
| 사용 라이브러리 | Apache POI 4.1.2, Apache PDFBox 2.0.37 |
| 라이선스 | 위 라이브러리는 **Apache License 2.0** (상용 사용·배포 가능, 소스 공개 의무 없음). POI가 함께 쓰는 curvesapi만 BSD 3-Clause. 전체 목록과 배포 시 고지 방법은 [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md), 원문은 `licenses/` |
| 외부 프로그램 | 없음 (LibreOffice, Office 불필요) |

---

## 1. 구성

최상위 패키지는 `com.samsung.docgen`이고, 아래처럼 하위 패키지로 나뉩니다.

```
com.samsung.docgen
 ├─ core        공통 옵션·결과, 예외, 산출물 보호·생성 이력
 ├─ security    업로드 검사 (OoxmlSanitizer: xlsx·docx·pptx, PdfSanitizer: PDF)
 ├─ convert     형식별 변환
 │   ├─ xlsx    xlsx → PDF 렌더러, 변환 공통 실행기(XlsxToPdfConverter)
 │   ├─ docx    docx → PDF·HTML
 │   ├─ pptx    pptx → PDF·HTML
 │   ├─ pdf     PDF → HTML
 │   └─ html    xlsx ↔ HTML
 ├─ render      형식과 무관한 출력 도구
 │   ├─ pdf     Canvas, Graphics2D(PDF), 글꼴, 색, 셀 글자 배치
 │   └─ html    HTML 공통 도구, SVG Graphics2D
 └─ template    값 추출·양식 채우기 (위치 FieldLocator)
     ├─ xlsx    XlsxEditor, CellFormat
     ├─ docx
     ├─ pptx
     └─ pdf
```

"공개 API" 열에 ○ 표시한 클래스만 서비스 코드에서 직접 사용하세요. 나머지는 패키지가 나뉘면서 `public`이 되었지만 내부 구현입니다. 직접 호출하면 보안 검사(`OoxmlSanitizer`·`PdfSanitizer`)와 쪽 수·셀 수·시간 제한을 거치지 않으므로 사용하지 마세요. 이후 버전에서 예고 없이 바뀔 수 있습니다.

| 패키지 | 클래스 | 공개 API | 역할 |
|---|---|---|---|
| `core` | `ConversionOptions` | ○ | 설정 (글꼴 폴더, 제한값 등) |
| `core` | `ConversionReport` | ○ | 결과 (쪽 수, 제거한 외부 링크, 경고) |
| `core` | `XlsxSecurityException` | ○ | 보안 검사 불통과 예외 (`IOException` 하위) |
| `core` | `ConversionLimitException` | ○ | 쪽·셀·시간 제한 초과 예외 (`XlsxSecurityException` 하위) |
| `core` | `OutputOptions`, `ProvenanceInfo` | ○ | 산출물 보호(편집 보호·PDF 인쇄 금지)와 생성 이력 |
| `core` | `OfficeOutput`, `PdfOutput` | | 산출물에 보호·이력 적용 |
| `security` | `OoxmlSanitizer` | ○ | 업로드 파일(xlsx·docx·pptx) 보안 검사·정리 |
| `security` | `PdfSanitizer` | | PDF 보안 검사 |
| `convert.xlsx` | `XlsxToPdfConverter` | ○ | 변환 진입점 (스레드 안전, Spring 싱글톤 빈) |
| `convert.xlsx` | `Page`, `PrintLayout`, `SheetModel` | | 쪽 나누기, 셀 배치, 셀 그리기 |
| `convert.xlsx` | `Styles`, `TableStyles`, `CondFormats`, `Icons` | | 셀 서식, 표 스타일, 조건부 서식, 아이콘 |
| `convert.xlsx` | `CellValues`, `NumFmt`, `TextStyle`, `ExcelLineMetrics` | | 값 표시 형식, 글자 서식, 줄 간격 |
| `convert.xlsx` | `Drawings`, `Shapes`, `ChartPainter`, `Dml` | | 그림, 도형, 차트 |
| `convert.xlsx` | `HeaderFooter`, `Context`, `CellLook` | | 머리글/바닥글, 변환 1건 공유 객체, 셀 최종 서식 |
| `convert.docx` | `DocxConverter` | ○ | Word(docx) → PDF·HTML (Word 쪽 나누기 그대로, HTML은 쪽마다 SVG 하나) (5.6 참고) |
| `convert.docx` | `DocxReader`, `DocxModel`, `DocxStyles`, `DocxProps`, `DocxNumbering`, `DocxXml` | | docx 읽기 (스타일 상속, 번호 매기기, 표·글상자·그림·도형·각주·미주·머리글/바닥글) |
| `convert.docx` | `DocxLayout`, `DocxPaint` | | Word 규칙으로 줄·쪽 배치 (줄 높이, 간격, 표 행 나눔, 떠 있는 개체 배치, 구역·단) 후 그리기 |
| `convert.pptx` | `PptxConverter` | ○ | PowerPoint(pptx) → PDF·HTML (슬라이드 하나 = PDF 한 쪽 / HTML의 SVG 하나) (5.5 참고) |
| `convert.pptx` | `SlideRenderer`, `SlideText`, `SlideTable`, `SlidePaint`, `SlideDiagram` | | 슬라이드 그리기 (POI 그리기 + PowerPoint 글자 배치·색·그라데이션·표·SmartArt 보정) |
| `convert.pdf` | `PdfConverter` | ○ | PDF → HTML (쪽 그림 + 투명 글자 층, 위치 표시) (5.7 참고) |
| `convert.pdf` | `PdfOcrProvider` | ○ | 스캔 PDF 글자 인식 연결 지점 (OCR 자체는 미포함) |
| `convert.pdf` | `PdfFontMapper` | | PDF에 넣어지지 않은 글꼴을 설정 폴더 글꼴로 대체 |
| `convert.html` | `XlsxToHtmlConverter` | ○ | xlsx → HTML (Excel 화면 모양, 셀 서식은 CSS 클래스) (5.4 참고) |
| `convert.html` | `HtmlToXlsxConverter` | ○ | HTML → xlsx (이 모듈이 만든 HTML은 원래 엑셀로 복원, 일반 HTML 표도 변환) (5.4 참고) |
| `convert.html` | `HtmlSheetWriter`, `HtmlXlsxBuilder`, `HtmlDom`, `HtmlCss`, `HtmlCellText`, `HtmlTables` | | HTML 출력, HTML 해석·엑셀 생성 |
| `render.pdf` | `Canvas`, `GraphicsCanvas`, `VectorGraphics2D`, `PdfGraphics2D` | | PDF 그리기, Graphics2D → PDF 벡터 출력 |
| `render.pdf` | `FontRegistry`, `DocFonts`, `Colors`, `TextLayout`, `VectorImages` | | 글꼴, 색, 셀 글자 줄바꿈, EMF/WMF |
| `render.html` | `Html`, `SvgGraphics2D` | | HTML 공통 도구, Graphics2D → SVG |
| `template` | `FieldLocator` | ○ | 문서 안 위치(셀·표 칸·문단·도형·PDF 영역·양식 필드)를 나타내는 문자열 값 (5.7 참고) |
| `template` | `DocumentValueReader` | ○ | 입력 파일의 좌표에서 값 꺼내기, 생성 이력 읽기 (5.7 참고) |
| `template` | `DocumentFiller` | ○ | 양식 파일의 좌표에 값 넣어 산출물 만들기 (5.7 참고) |
| `template` | `FieldValues` | | 추출 값 ↔ 문자열 규칙 |
| `template.xlsx` | `XlsxEditor` | ○ | xlsx 열기·편집(값·수식·그림·서식·병합) 후 xlsx/PDF로 저장 (5.3 참고) |
| `template.xlsx` | `CellFormat` | ○ | `XlsxEditor`에 적용할 셀 서식 |
| `template.docx`, `template.pptx`, `template.pdf` | `DocxFields`, `PptxFields`, `PdfFields` | | 형식별 위치 찾기·값 읽기·채우기 |

컨트롤러 같은 웹 연동 코드는 이 모듈에 넣지 말고 서비스 쪽 패키지에 두세요. 그래야 다른 시스템에서도 이 모듈을 그대로 쓸 수 있습니다.

### 처리 흐름

```
업로드 스트림
  │ ① 크기 제한을 두고 임시 폴더에 저장
  ▼
OoxmlSanitizer ─ ② ZIP 구조·형식·매크로·외부 연결·XXE·위험 함수 검사 → 문제 있으면 거부
  │            ③ 외부 주소 링크는 무력화 → 정리된 파일 생성
  ▼
Apache POI ─ ④ 읽기 전용으로 열기
  ▼
쪽 나누기 ─ ⑤ 인쇄 영역, 배율/자동 맞춤, 인쇄 제목, 수동 나누기, 쪽 순서, 가운데 맞춤
  ▼
그리기 (PDFBox) ─ ⑥ 채우기 → 눈금선 → 테두리 → 글자 → 그림·도형·차트 → 머리글/바닥글
  │               (쪽 수, 셀 수, 그림 크기, 처리 시간 제한 확인)
  ▼
PDF 출력 → 임시 파일 삭제
```

---

## 2. 의존성

```xml
<dependency>
    <groupId>org.apache.poi</groupId>
    <artifactId>poi-ooxml</artifactId>
    <version>4.1.2</version>
</dependency>
<!-- 선택: EMF/WMF 그림 표시. 없으면 해당 그림만 생략되고 경고에 기록됨 -->
<dependency>
    <groupId>org.apache.poi</groupId>
    <artifactId>poi-scratchpad</artifactId>
    <version>4.1.2</version>
</dependency>
<dependency>
    <groupId>org.apache.pdfbox</groupId>
    <artifactId>pdfbox</artifactId>
    <version>2.0.37</version>
</dependency>
```

- 이 모듈은 POI의 기본 스키마 jar(`poi-ooxml-schemas`, 경량판)에 들어 있는 클래스만 사용하도록 작성했습니다.
  전체 스키마(`ooxml-schemas`)를 추가할 필요가 없습니다.
- PDFBox 3.x가 아닌 **2.0.x**를 사용합니다. 2.0.x 계열의 최신 버전으로 올려도 됩니다.

---

## 3. 설치

### 3.1 Windows Server 2016

추가로 설치할 프로그램은 없습니다. 글꼴은 기본으로 `%WINDIR%\Fonts`에서 읽습니다.
엑셀 양식에 쓴 글꼴(맑은 고딕, 굴림, 바탕, Calibri, Arial 등)이 서버에 설치되어 있어야 Excel과 같은 줄바꿈·쪽 나누기가 나옵니다.
양식에 나눔고딕 등 별도 글꼴을 썼다면 서버에도 설치하세요.

### 3.2 Linux 서버 (참고)

Windows 글꼴을 복사해 쓰면 라이선스 위반이 될 수 있으므로 오픈 글꼴을 설치하세요.

```bash
apt-get install fonts-nanum fonts-crosextra-carlito fonts-crosextra-caladea fonts-liberation
```

- `Carlito`, `Caladea`, `Liberation`은 각각 Calibri, Cambria, Arial/Times New Roman과 **글자 폭이 같은** 글꼴이라 자동으로 대신 사용합니다.
- 맑은 고딕과 폭이 같은 오픈 글꼴은 없습니다. `defaultFontFamily`를 `나눔고딕`으로 지정하면 되지만 줄바꿈 위치가 조금 달라질 수 있습니다.

### 3.3 JVM 메모리

POI는 시트 XML 전체를 메모리에 올립니다. 동시 변환 2건 기준으로 **힙 1GB 이상**을 권장합니다.
2만 행(8열) 시트 변환 시 약 280MB를 사용했습니다.

---

## 4. Spring 설정

```xml
<bean id="xlsxConversionOptions" class="com.samsung.docgen.core.ConversionOptions">
    <property name="fontDirectories">
        <list><value>C:/Windows/Fonts</value></list>
    </property>
    <property name="defaultFontFamily" value="맑은 고딕"/>   <!-- XML 파일 인코딩은 UTF-8 -->
    <property name="maxConcurrent" value="2"/>               <!-- 동시 변환 수 -->
    <property name="timeoutSeconds" value="120"/>            <!-- 1건 제한 시간 -->
    <property name="maxPages" value="500"/>                  <!-- 최대 쪽 수 -->
</bean>

<bean id="xlsxToPdfConverter" class="com.samsung.docgen.convert.xlsx.XlsxToPdfConverter">
    <constructor-arg ref="xlsxConversionOptions"/>
</bean>
```

기본값을 그대로 쓸 때는 `<bean id="xlsxToPdfConverter" class="com.samsung.docgen.convert.xlsx.XlsxToPdfConverter"/>`만으로 충분합니다.
변환기를 만들 때 글꼴 폴더를 한 번 검색하며, 기본 글꼴을 찾지 못하면 `IllegalStateException`이 발생해 애플리케이션 시작 시점에 알 수 있습니다.

### 4.1 설정 항목

| 속성 | 기본값 | 설명 |
|---|---|---|
| `fontDirectories` | `%WINDIR%\Fonts` | 글꼴을 찾을 폴더 (하위 폴더 포함) |
| `defaultFontFamily` | `맑은 고딕` | 서버에 없는 글꼴 대신 쓸 글꼴. 없으면 나눔고딕·굴림 등을 차례로 찾음 |
| `fallbackFontFamilies` | 맑은 고딕, 굴림, 돋움, 바탕, Arial, Segoe UI Symbol 등 | 글자(한자, 기호 등)가 없을 때 차례로 찾는 글꼴 |
| `fontSubstitutes` | Calibri→Carlito 등 | 서버에 없는 글꼴을 폭이 같은 글꼴로 바꿈 |
| `locale` | `ko_KR` | 날짜·숫자 표시 기준 (기본 날짜 형식 `yyyy-mm-dd`, 요일 `aaa` 등) |
| `renderCharts` / `renderShapes` / `renderVectorImages` | `true` | 차트, 도형, EMF/WMF 그림 표시 여부 |
| `continuousPageNumbers` | `true` | 여러 시트의 쪽 번호를 이어서 매김 (`&P`, `&N`) |
| `hyperlinks` | `true` | http/https/mailto 하이퍼링크를 PDF 링크로 넣음 |
| `documentTitle` | 없음 | PDF 제목, 머리글/바닥글의 `&F` |
| `maxConcurrent` | `2` | 동시 변환 수 (넘는 요청은 대기) |
| `timeoutSeconds` | `120` | 1건 제한 시간 |
| `maxPages` | `500` | 최대 쪽 수 |
| `maxCells` | `2,000,000` | 출력할 셀 수 상한 (모든 쪽 합계) |
| `maxImages` / `maxImagePixels` | `500` / `40,000,000` | 그림 수, 그림 1개 화소 수 상한 |
| `vectorImageTimeoutMillis` | `10000` | EMF/WMF 그림 1개 처리 제한 시간 |
| `sanitizer` | 기본 검사기 | 업로드 크기 제한 등을 바꿀 때 지정 (5.1 참고) |
| `htmlGridlines` | 시트 설정 따름 | HTML에 눈금선 표시 (`null`이면 시트의 "눈금선 표시" 설정) |
| `htmlRoundTripData` | `true` | HTML에 원래 값·수식·형식·인쇄 설정을 넣어 엑셀로 복원할 수 있게 함 |
| `htmlImageScale` | `2` | HTML에 그림으로 넣는 도형·차트 해상도 배율 (1~4) |
| `htmlMaxBytes` | `100MB` | HTML → xlsx 변환에서 받을 HTML 최대 크기 |

---

## 5. 사용 방법

### 5.1 API

| 메서드 | 설명 |
|---|---|
| `ConversionReport convert(InputStream xlsx, OutputStream pdf)` | 스트림 변환. 스트림은 호출한 쪽에서 닫음 |
| `ConversionReport convert(File xlsx, File pdf)` | 파일 변환. 실패하면 대상 파일을 만들지 않음 |

| 예외 | 의미 | 처리 |
|---|---|---|
| `ConversionLimitException` | 쪽·셀·시간 제한 초과 | 메시지를 사용자에게 보여 줘도 됨 (HTTP 400/413) |
| `XlsxSecurityException` | 보안 검사 불통과, 손상된 파일 | 메시지를 사용자에게 보여 줘도 됨 (HTTP 400) |
| `IOException` | 그 밖의 오류 | 서버 로그에 기록, 사용자에게는 일반 오류 안내 (HTTP 500) |

업로드 크기 제한을 바꾸려면 검사기를 직접 만들어 설정합니다.

```xml
<bean id="xlsxSanitizer" class="com.samsung.docgen.security.OoxmlSanitizer">
    <constructor-arg value="20971520"/>   <!-- 업로드 파일 최대 20MB -->
    <constructor-arg value="3000"/>       <!-- ZIP 내부 항목 최대 수 -->
    <constructor-arg value="52428800"/>   <!-- 항목 1개 압축 해제 최대 50MB -->
    <constructor-arg value="157286400"/>  <!-- 전체 압축 해제 최대 150MB -->
</bean>
<!-- xlsxConversionOptions 안에 <property name="sanitizer" ref="xlsxSanitizer"/> 추가 -->
```

### 5.2 업로드 → PDF 다운로드 컨트롤러 예

```java
@Controller
public class ExcelPdfController {

    private static final Logger log = LoggerFactory.getLogger(ExcelPdfController.class);

    @Autowired
    private XlsxToPdfConverter converter;

    @RequestMapping(value = "/excel/pdf", method = RequestMethod.POST)
    public void toPdf(@RequestParam("file") MultipartFile file, HttpServletResponse response) throws IOException {
        ByteArrayOutputStream pdf = new ByteArrayOutputStream();
        try (InputStream in = file.getInputStream()) {
            ConversionReport report = converter.convert(in, pdf);
            if (!report.getRemovedItems().isEmpty() || !report.getWarnings().isEmpty()) {
                log.info("엑셀 변환: name={}, {}", file.getOriginalFilename(), report);
            }
        } catch (XlsxSecurityException e) {      // ConversionLimitException 포함
            log.warn("엑셀 변환 거부: name={}, reason={}", file.getOriginalFilename(), e.getMessage());
            response.sendError(HttpServletResponse.SC_BAD_REQUEST, e.getMessage());
            return;
        } catch (IOException e) {
            log.error("엑셀 변환 실패: name={}", file.getOriginalFilename(), e);
            response.sendError(HttpServletResponse.SC_INTERNAL_SERVER_ERROR, "PDF 변환 중 오류가 발생했습니다.");
            return;
        }
        response.setContentType("application/pdf");
        response.setHeader("Content-Disposition", "attachment; filename=\"converted.pdf\"");
        response.setContentLength(pdf.size());
        pdf.writeTo(response.getOutputStream());
    }
}
```

- PDF를 메모리에 먼저 만든 뒤 응답하므로 실패 시 깨진 파일이 내려가지 않습니다.
- 사용자 파일명을 다운로드 이름에 쓰려면 헤더 주입을 막기 위해 RFC 5987 방식으로 인코딩하세요.
- `multipartResolver`의 `maxUploadSize`도 검사기의 최대 크기와 맞춥니다.

### 5.3 엑셀 편집 (`XlsxEditor`)

양식 xlsx를 열어 값·수식·그림·서식·병합을 넣고, 다른 이름의 xlsx나 PDF로 저장합니다.

```java
try (XlsxEditor ed = XlsxEditor.open(new File("견적서_양식.xlsx"))) {   // 보안 검사 후 열기
    ed.selectSheet("견적서");                                          // 처음에는 첫 시트가 선택됨
    ed.setText("B2", "홍길동")
      .setDate("F2", LocalDate.now())
      .setNumber("C5", 15000)
      .setFormula("D5", "B5*C5")
      .setHyperlink("B20", "https://example.com", "안내 페이지");

    CellFormat header = new CellFormat()
            .fontName("맑은 고딕").fontSize(11).bold(true).fontColor("#FFFFFF")
            .background("#4472C4")
            .align(HorizontalAlignment.CENTER).verticalAlign(VerticalAlignment.CENTER)
            .border(BorderStyle.THIN, "#000000");
    ed.setFormat("B4:D4", header);
    ed.setFormat("C5:D10", new CellFormat().numberFormat("#,##0"));
    ed.merge("B1:D1", new CellFormat().align(HorizontalAlignment.CENTER).fontSize(16));
    ed.setOutline("B4:D10", BorderStyle.MEDIUM, "#000000");

    ed.addImage("F1", Files.readAllBytes(Paths.get("도장.png")), 60, 0);  // 너비 60pt, 높이는 비율 유지

    ed.saveAs(new File("견적서_홍길동.xlsx"));
    ed.saveAsPdf(new File("견적서_홍길동.pdf"), converter);            // converter: 싱글톤 XlsxToPdfConverter
}
```

| 구분 | 메서드 |
|---|---|
| 열기 | `XlsxEditor.open(File/InputStream[, OoxmlSanitizer])`, `XlsxEditor.create()` (빈 통합 문서) |
| 시트 | `selectSheet(이름/번호)`, `addSheet`, `getSheetNames`, `getCurrentSheetName` |
| 값 | `setText`, `setNumber`, `setBoolean`, `setDate`(Date·LocalDate·LocalDateTime), `setValue`(형식 자동), `setFormula`, `setHyperlink`, `clear`, `getText`(표시되는 문자열) |
| 그림 | `addImage(셀, 그림[, 너비pt, 높이pt])`, `addImageInRange(범위, 그림, 비율유지)` — PNG·JPEG·GIF |
| 서식 | `setFormat(범위, CellFormat)`, `setOutline`(바깥 테두리), `setColumnWidth`, `setRowHeight` |
| 병합 | `merge(범위[, CellFormat])`, `unmerge` |
| 인쇄 설정 | `setLandscape`, `setFitToPage(가로 쪽수, 세로 쪽수)`, `setPrintArea` |
| 저장 | `saveAs(File)`, `write(OutputStream)`, `saveAsPdf(File, 변환기)`, `writePdf(OutputStream, 변환기)` |

`CellFormat` 항목:

| 분류 | 메서드 |
|---|---|
| 글꼴 | `fontName`, `fontSize`, `bold`, `italic`, `underline`(한 줄·두 줄·회계용), `strikeout`, `fontColor`, `superscript`, `subscript` |
| 정렬 | `align`(가로), `verticalAlign`(세로), `wrapText`(줄 바꿈), `shrinkToFit`(셀에 맞춤), `indent`, `rotation`, `verticalText` |
| 채우기 | `background`, `noBackground` |
| 테두리 | `border`(네 변), `borderTop`/`Bottom`/`Left`/`Right`, `noBorder` — 선 종류는 POI `BorderStyle`(THIN, MEDIUM, THICK, DASHED, DOTTED, DOUBLE 등) |
| 표시 형식 | `numberFormat` (예: `#,##0`, `0.0%`, `yyyy-mm-dd`, `@`) |
| 보호 | `locked`, `hidden` (시트 보호 시 효과) |

- **지정한 항목만 바뀝니다.** 예를 들어 `new CellFormat().bold(true)`를 적용하면 굵게만 바뀌고 양식의 테두리·글꼴·표시 형식은 유지됩니다. 같은 서식은 재사용되어 서식 수가 불어나지 않습니다.
- 주소는 Excel 형식(`B3`, `A1:D5`)이고 현재 선택된 시트에 적용됩니다. 한 번에 다룰 수 있는 범위는 10만 셀까지입니다.
- 병합하면 Excel처럼 왼쪽 위 셀 값만 남습니다. 이미 병합된 영역과 겹치면 거부합니다.
- 보안: 열 때 `OoxmlSanitizer` 검사를 거치고, 외부 접근 함수(WEBSERVICE 등)·다른 통합 문서 참조 수식·http/https/mailto 외의 링크는 넣을 수 없습니다. 그림은 10MB, 4천만 화소, 통합 문서당 500개까지입니다.
- 잘못된 입력은 한국어 메시지의 `IllegalArgumentException`을 던집니다(사용자에게 보여 줘도 됨).
- 저장할 때 수식을 계산해 결과를 함께 저장하고, Excel에서 열 때 다시 계산하도록 표시합니다. 계산하지 못한 수식은 `getWarnings()`에 남습니다.
- 파일 전체를 메모리에 올리며 스레드 안전하지 않습니다. 요청마다 열고 `close` 하세요.

---

### 5.4 HTML 변환 (`XlsxToHtmlConverter`, `HtmlToXlsxConverter`)

```java
XlsxToPdfConverter pdf = new XlsxToPdfConverter(options);       // 글꼴·제한·동시 실행 수를 함께 씀
XlsxToHtmlConverter toHtml = new XlsxToHtmlConverter(pdf);       // 싱글톤으로 사용
HtmlToXlsxConverter toXlsx = new HtmlToXlsxConverter(pdf);

toHtml.convert(new File("견적서.xlsx"), new File("견적서.html"));  // xlsx → HTML (보안 검사 후)
toXlsx.convert(new File("견적서.html"), new File("견적서2.xlsx")); // HTML → xlsx
```

**xlsx → HTML**
- Excel 화면(시트 격자)과 같은 모양: 열 너비·행 높이·병합·글꼴·채우기·테두리·맞춤·회전·표시 형식·조건부 서식 색·표 스타일·하이퍼링크
- 셀 서식은 CSS 클래스로 묶고 같은 서식은 한 번만 정의해 용량을 줄입니다. 그림·도형·차트는 data URI 그림으로 넣어 HTML 파일 하나로 완결됩니다.
- 숨긴 시트·행·열은 출력하지 않습니다. 인쇄 설정은 화면에 보이지 않고 복원용 속성으로만 들어갑니다.

**HTML → xlsx**
- 이 모듈이 만든 HTML(`<meta name="generator" content="xlsx2html">`): 시트 이름·셀 위치·원래 값·수식·표시 형식(기본 형식 번호 포함)·열 너비·행 높이·병합·그림·인쇄 설정을 복원합니다.
- 일반 HTML: 바깥쪽 표 하나가 시트 하나가 됩니다 (`caption`은 첫 행, `thead` 먼저·`tfoot` 마지막). `rowspan`/`colspan`, 스타일시트·`style`·옛 속성(`bgcolor`, `align`, `border` 등)의 글꼴·색·채우기·테두리·맞춤, `br`·블록 줄바꿈, `http`/`https`/`mailto` 링크, data URI 그림(PNG·JPEG·GIF)을 옮깁니다. 숫자·`1,000`·백분율·`yyyy-mm-dd` 날짜·`TRUE`/`FALSE`는 값으로 바꾸고 `0012`처럼 앞자리 0이 있는 글자는 글자로 둡니다. 표가 없으면 보이는 글자를 줄마다 A열에 넣습니다.
- 문자 인코딩: BOM → `meta charset` → UTF-8 순서로 판단하고, UTF-8이 아니면 MS949(EUC-KR)로 읽습니다.
- 외부 파일·네트워크는 읽지 않습니다 (외부 스타일시트·외부 그림 주소는 무시하고 경고). `javascript:`·`file:` 링크는 넣지 않습니다.
- 위험한 함수(`WEBSERVICE` 등)나 외부 참조가 든 수식은 값만 가져옵니다. 인쇄 설정 XML은 DOCTYPE을 거부하고 스키마 검사를 통과한 것만 씁니다.
- 만든 xlsx도 `OoxmlSanitizer` 검사를 통과해야 내보냅니다. HTML 크기(`htmlMaxBytes`)·요소 수·중첩 깊이(512단계)·셀 수·시간 제한을 넘으면 `ConversionLimitException`/`XlsxSecurityException`.

**왕복(xlsx → HTML → xlsx)에서 돌아오지 않는 것**: 숨긴 행·열의 내용, 숨긴 시트, 조건부 서식 규칙(그 시점의 색만 고정 서식으로)·데이터 막대·아이콘, 차트·도형(그림으로 바뀜), 메모, 데이터 유효성, 정의된 이름(인쇄 영역·제목 제외).

### 5.5 PowerPoint 변환 (`PptxConverter`)

```java
PptxConverter ppt = new PptxConverter(pdf);   // 엑셀 변환기와 글꼴·제한·동시 실행 수를 함께 씀 (싱글톤)

ConversionReport r = ppt.toPdf(new File("발표.pptx"), new File("발표.pdf"));    // 슬라이드 크기 그대로 한 쪽씩
ppt.toHtml(new File("발표.pptx"), new File("발표.html"));                       // 슬라이드마다 SVG 하나
ppt.toPdf(inputStream, outputStream);                                           // 스트림도 가능 (스트림은 호출한 쪽에서 닫음)
```

- xlsx와 같은 보안 검사(`OoxmlSanitizer`, pptx 규칙)를 먼저 거칩니다. 실패하면 대상 파일을 만들지 않습니다.
- 숨긴 슬라이드, 발표자 메모, 애니메이션·전환 효과는 출력하지 않습니다 (숨긴 슬라이드 수는 경고에 기록).
- 글자는 선택·검색 가능한 글자로, 도형·선·그라데이션·무늬 채우기는 벡터로 출력합니다. JPEG 그림은 다시 압축하지 않고, 같은 그림은 한 번만 넣습니다.
- PowerPoint "PDF로 저장" 결과와 비교해 맞춘 규칙: 줄 높이·기준선, 첫 문단 앞 간격, 한글 줄바꿈(닫는 문장 부호 앞 금지), 번호 매기기·글머리 기호(Wingdings 포함), 양쪽 맞춤, 세로 쓰기, 색 변환(tint/shade는 선형 RGB), 그라데이션(선형 RGB 곡선 보간, 경로형), 무늬 채우기, 표 스타일(머리글·줄무늬·테두리), 그림 자르기·밝기·대비·회색조·투명도, 그림 도형 채우기.
- 차트는 엑셀 변환과 같은 차트 그리기(`ChartPainter`)를 슬라이드 테마 색·글꼴로 사용합니다. 값은 차트에 저장된 값을 씁니다 (포함된 엑셀 통합 문서는 보안 검사에서 제거).
- SmartArt는 PowerPoint가 저장해 둔 그림 부분(`ppt/diagrams/drawingN.xml`)으로 그립니다. 그 안의 그림 채우기는 생략합니다.
- HTML: 파일 하나로 완결(그림은 data URI), 외부 주소를 읽지 않고 스크립트가 없습니다. 글자는 SVG 글자(`textLength`로 폭을 맞춰 브라우저 글꼴이 달라도 줄 배치 유지), 글꼴 조합은 CSS 클래스로 묶어 용량을 줄입니다. 인쇄하면 슬라이드마다 한 쪽.
- 설정: `maxPages`(슬라이드 수), `timeoutSeconds`, `maxImages`, `maxImagePixels`, `renderCharts`, `renderVectorImages`, `hyperlinks`, `fontSubstitutes`, `documentTitle`이 적용됩니다.

### 5.6 Word 문서 변환 (`DocxConverter`)

```java
DocxConverter word = new DocxConverter(pdf);   // 엑셀 변환기와 글꼴·제한·동시 실행 수를 함께 씀 (싱글톤)

ConversionReport r = word.toPdf(new File("보고서.docx"), new File("보고서.pdf"));
word.toHtml(new File("보고서.docx"), new File("보고서.html"));                  // 쪽마다 SVG 하나
word.toPdf(inputStream, outputStream);                                          // 스트림도 가능 (스트림은 호출한 쪽에서 닫음)
```

- xlsx와 같은 보안 검사(`OoxmlSanitizer`, docx 규칙)를 먼저 거칩니다. 실패하면 대상 파일을 만들지 않습니다.
- Word처럼 직접 줄을 나누고 쪽을 나눕니다(외부 프로그램 없음). Word "PDF로 저장" 결과와 비교해 맞춘 규칙:
  - 글자: 글꼴별 줄 높이(맑은 고딕 등 한글 글꼴은 글꼴 높이 × 1.3), 한글 옆 공백 폭(글자 크기의 절반), 커닝, 밑줄·취소선 위치와 두께(글꼴 값), 위·아래 첨자, 형광펜, 문자 간격
  - 문단: 줄 간격(배수·최소·고정·문서 격자), 앞·뒤 간격(쪽 맨 위·구역 시작·쪽 나누기 뒤 규칙), 들여쓰기, 양쪽·균등 맞춤, 탭(채움 문자 포함), 테두리·음영, 다음 문단과 함께·줄 함께·외톨이 줄 방지, 번호 매기기·글머리 기호(Wingdings 글꼴 그대로)
  - 표: 테두리 두께를 행 높이에 포함, 병합, 행 나눔(조각은 들어간 줄까지, 세로 맞춤), 제목 행 반복, 표 안 표(뒤 빈 문단 숨김)
  - 쪽: 구역(다음 쪽·연속·홀수/짝수 쪽), 단, 첫 쪽·홀짝 머리글/바닥글(연속 구역 규칙 포함), 쪽 번호 다시 시작(홀짝 머리글 문서는 Word처럼 빈 쪽 삽입), 쪽 테두리, 세로 맞춤, 각주·미주(구분선 포함), PAGE·NUMPAGES·SECTIONPAGES 필드
  - 그림·도형: 줄 안 그림과 떠 있는 그림(정사각형·빽빽하게·위아래 배치), 글상자, 그룹, 미리 정한 도형 모양, 화살촉(크기 sm·med·lg), 그림 자르기, EMF/WMF, 차트
- 측정 결과(기능 종합 샘플 2종, 13쪽): 쪽 수·쪽 나누기 위치가 Word와 같고, 줄 기준선은 대부분 0.4pt 안에서 일치합니다.
  Word는 위치를 0.12pt 단위로 반올림하므로 쪽 끝에 0.2pt 차이로 걸린 표 행은 다른 쪽으로 갈 수 있습니다.
- HTML: 파일 하나로 완결(그림은 data URI), 외부 주소를 읽지 않고 스크립트가 없습니다. 기호 글꼴 글자는 비슷한 유니코드 글자로 바꿉니다.
- 설정: `maxPages`, `timeoutSeconds`, `maxCells`(문단·글자 조각 수 상한), `maxImages`, `maxImagePixels`, `renderCharts`, `renderVectorImages`, `hyperlinks`, `fontSubstitutes`, `documentTitle`이 적용됩니다.

### 5.7 평가값 추출·양식 채우기 (응용 시스템 연동)

응용 시스템이 맡는 것: 좌표 기준정보 저장, 화면, 업무 흐름. 라이브러리가 맡는 것: 위치 표현, HTML 위치 표시, 값 추출, 값 채우기, 보호·이력.

**좌표 (`FieldLocator`)** — 문자열로 DB에 그대로 저장합니다 (`FieldLocator.parse(s)`로 되읽고, 잘못된 형식은 한국어 예외).

| 형식 | 예 | 뜻 |
|---|---|---|
| xlsx | `xlsx:평가표!B3` | 시트·셀 |
| docx | `docx:table[1]/row[2]/cell[3]`, `docx:para[5]` | 본문 표·행·칸 (1부터), 본문 문단 번호 |
| pptx | `pptx:slide[2]/shape[4]`, `pptx:slide[2]/shape[5]/row[2]/cell[2]` | 슬라이드 번호(숨긴 슬라이드 포함)·도형 ID·표 칸 |
| pdf | `pdf:page[1]/rect(60,90,200,30)`, `pdf:field(name)` | 쪽·영역(pt, 왼쪽 위 기준), 양식 필드 이름 |

**기준정보 테이블 예** (응용 시스템)

| 평가항목 ID | 입력 좌표 (값 파일) | 출력 좌표 (양식) |
|---|---|---|
| SCORE_01 | `xlsx:점수!C5` | `docx:table[1]/row[2]/cell[3]` |
| NAME | `pdf:field(name)` | `pptx:slide[1]/shape[3]` |

**화면에서 위치 고르기** — HTML 변환 결과의 요소에 `data-loc` 속성이 있습니다 (`ConversionOptions.htmlFieldLocators`, 기본 켬).
xlsx는 `<td>`, docx는 SVG 글자, pptx는 도형·표 칸 글자, PDF는 글자 조각과 양식 필드 상자에 붙습니다.
화면 스크립트에서 클릭한 요소부터 위로 올라가며 `data-loc`를 찾아 저장하면 됩니다.
PDF에서 임의 영역을 고르려면 끌어 그린 사각형을 쪽 요소(`div.pg`, `data-page`·`data-w`·`data-h`는 pt)에 대한 비율로 pt로 바꿔 `FieldLocator.pdfRect(쪽, x, y, w, h)`를 만듭니다.

```javascript
el.addEventListener('click', e => {
  const t = e.target.closest('[data-loc]');
  if (t) saveLocator(itemId, t.dataset.loc);   // 응용 시스템 저장
});
```

**값 파일 → 산출물**

```java
DocumentValueReader reader = new DocumentValueReader(pdf);           // 변환기 싱글톤 공유
Map<String, FieldLocator> in = ...;                                    // 평가항목 ID → 입력 좌표
Map<String, String> values = reader.read(new File("평가값.xlsx"), in);  // ID → 값 (없으면 null)

Map<FieldLocator, String> out = ...;                                   // 출력 좌표 → 값 (화면 직접 입력 값도 여기에)
OutputOptions opt = new OutputOptions()
        .setReadOnly(true).setNoPrint(true)                            // 인쇄 금지는 PDF만
        .setOwnerPassword("관리자 암호")                                // 없으면 무작위
        .setCreator("user01").setCreatorSystem("평가시스템").setTraceId("REQ-0001");
new DocumentFiller(pdf).fill(new File("양식.docx"), new File("산출물.docx"), out, opt);
new DocxConverter(pdf).toPdf(new File("산출물.docx"), new File("산출물.pdf"), opt);   // 첨부용 PDF

ProvenanceInfo p = reader.readProvenance(new File("산출물.pdf"));       // 생성 이력 확인
```

- 값은 표시 형식과 상관없는 기준 문자열입니다: 숫자 `1234.5`, 날짜 `2026-12-09`(시각이 있으면 `2026-12-09 13:05:00`), 논리 `TRUE`/`FALSE`.
  엑셀 양식에 넣을 때는 숫자·날짜로 바꿔 셀 서식을 유지합니다 (텍스트 서식 셀, `007` 같은 앞자리 0은 글자 그대로).
- Word·PowerPoint에 넣을 때는 첫 글자 조각의 서식을 유지하고, 값의 줄 바꿈은 줄 나눔(Word)·새 문단(PowerPoint)입니다.
- PDF 양식 필드에 한글을 넣으면 기본 글꼴을 양식에 넣어 표시합니다. `setFlattenForm(true)`면 필드를 일반 내용으로 바꿉니다.
  PDF 영역에는 글자를 영역 크기에 맞춰(최대 12pt) 그립니다.
- 보호: xlsx 시트·통합 문서 보호 + 읽기 전용 권장, docx 읽기 전용 보호, pptx 쓰기 암호, PDF 암호화 권한(인쇄·복사·수정 금지, AES-128).
  Office 형식에는 인쇄 금지 기능이 없습니다. 편집 보호는 암호를 아는 사용자가 풀 수 있는 수준이며 암호화가 아닙니다.
- 생성 이력: Office는 문서 속성(만든 이, 사용자 지정 속성 `GeneratedBy`·`CreatorId`·`TraceId`·`GeneratedAt`), PDF는 문서 정보와 XMP.
- 입력·양식 파일은 모두 보안 검사를 거칩니다. PDF는 자바스크립트·실행·외부 전송 동작, 열 때 URI, 내장 파일, XFA, 열기 암호를 거부하고,
  권한 암호가 걸린 PDF(이 모듈의 보호 산출물 등)는 값 읽기만 되고 양식으로는 쓸 수 없습니다.
- **스캔한 PDF의 글자 인식(OCR)은 포함하지 않습니다** (Apache 2.0 순수 Java OCR이 없음). 사내 OCR을 `PdfOcrProvider`로 연결하면
  글자가 없는 PDF 영역을 300dpi 그림으로 넘겨받아 인식합니다: `reader.setOcrProvider(img -> ocrService.read(img));`

## 6. 지원 범위

### 6.1 인쇄 설정

| 기능 | 지원 |
|---|---|
| 인쇄 영역 (여러 영역 포함), 인쇄 영역이 없으면 사용 범위 | ○ |
| 용지 크기(A3/A4/A5/B4/B5/Letter/Legal 등), 방향, 여백 | ○ |
| 배율(%), 자동 맞춤(가로 N쪽 × 세로 N쪽, Excel처럼 정수 %로 계산) | ○ |
| 인쇄 제목(반복 행·열), 수동 쪽 나누기, 쪽 순서(행 우선/열 우선) | ○ |
| 페이지 가운데 맞춤(가로/세로), 눈금선 인쇄, 행·열 머리글 인쇄 | ○ |
| 머리글/바닥글: 왼쪽·가운데·오른쪽, `&P &N &D &T &F &A`, 글꼴·크기·굵게·기울임·밑줄·색, 첫 쪽/짝수 쪽 다르게 | ○ |
| 머리글/바닥글 그림(`&G`) | × |
| 숨긴 시트·행·열 제외 | ○ |

### 6.2 셀

| 기능 | 지원 |
|---|---|
| 열 너비·행 높이 (Excel 픽셀 계산식), 높이가 저장되지 않은 행의 자동 맞춤 | ○ |
| 글꼴(이름·크기·굵게·기울임·밑줄·이중 밑줄·취소선·위/아래 첨자·색), 셀 안 서식 있는 텍스트 | ○ |
| 채우기: 단색, 무늬(줄무늬·격자·점), 그라데이션 | ○ (그라데이션은 2색 선형) |
| 테두리: 13가지 선 종류, 대각선, 병합 셀 테두리, 인접 셀 테두리 우선순위 | ○ |
| 맞춤: 일반/왼쪽/가운데/오른쪽/채우기/양쪽/선택 영역 가운데, 들여쓰기, 위·가운데·아래 | ○ |
| 텍스트 줄바꿈(단어·한글 글자 단위), 축소 맞춤, 회전(±90°), 세로 쓰기 | ○ |
| 넘치는 텍스트가 옆 빈 셀로 이어짐, 칸보다 넓은 숫자는 `###` 또는 자릿수 축소 | ○ |
| 표시 형식: 숫자·통화·회계·백분율·분수·지수·날짜·시간, `[빨강]` 등 색, 조건 구역, 한국어 요일(`aaa`) | ○ |
| 수식: Excel이 저장한 계산값 사용. 계산값이 없는 파일(프로그램으로 생성)은 POI로 계산 | ○ |
| 셀 병합 | ○ |

### 6.3 조건부 서식과 표

| 기능 | 지원 |
|---|---|
| 셀 값/수식/상위·하위/평균 등 규칙의 글꼴·채우기·테두리·표시 형식 | ○ (POI 평가기 사용, POI가 지원하는 규칙) |
| 색조(2·3색), 데이터 막대(그라데이션·단색·테두리·음수 축, Excel 2010 확장 포함) | ○ |
| 아이콘 집합 20종(화살표, 신호등, 깃발, 기호, 별, 삼각형, 등급, 사분면, 상자), 사용자 지정 아이콘, 아이콘만 표시 | ○ |
| Excel 표(목록) 스타일: 기본 제공 스타일 전체, 머리글·요약 행·줄무늬·첫/마지막 열 | ○ |

### 6.4 그림·도형·차트

| 기능 | 지원 |
|---|---|
| 그림 PNG·JPEG·GIF·BMP (자르기, 회전 포함) | ○ |
| 그림 EMF·WMF (`poi-scratchpad` 필요, 래스터로 변환) | ○ |
| 도형: 사각형, 둥근 사각형, 타원, 삼각형, 마름모, 평행사변형, 육각형, 화살표 4방향, 선·화살표 연결선, 텍스트 상자, 그룹 | ○ |
| 그 밖의 도형 | 사각형으로 대체 (경고 기록) |
| 차트: 세로/가로 막대(묶은·누적·100% 누적), 꺾은선(곡선 포함), 영역, 원형, 도넛, 분산형, 3차원 차트는 2차원으로 | ○ |
| 차트: 제목, 범례, 축 제목, 눈금선, 데이터 레이블(값·백분율·항목), 요소별 색 | ○ |
| 차트: 방사형, 거품형, 주식형, 표면형, 콤보 차트의 보조 축, 추세선 | × (경고 기록) |
| 차트 시트 | ○ (쪽 전체에 차트) |
| 시트 여러 쪽에 걸친 그림·차트 | ○ (쪽마다 잘라서 출력) |

---

## 7. 보안

### 7.1 변환 전 검사 (`OoxmlSanitizer`)

**거부하는 파일** (`XlsxSecurityException`)

| 구분 | 검사 내용 | 막는 공격 |
|---|---|---|
| 형식 | ZIP 서명, `[Content_Types].xml`의 통합 문서 형식이 xlsx인지 | 확장자만 바꾼 파일 |
| 형식 | xlsm, xlsb, xltx/xltm | 매크로 |
| 크기 | 업로드 크기, 항목 수, **실제** 압축 해제 크기 (ZIP 헤더 값을 믿지 않음) | zip bomb, 메모리 고갈 |
| 경로 | `..`, 절대 경로, 역슬래시, `:`, 제어 문자, **중복 항목명** | Zip Slip, POI 4.1.2의 중복 항목 취약점(CVE-2025-31672) |
| 내용 | 매크로(vbaProject), ActiveX, OLE 개체, 외부 통합 문서 연결(DDE 포함), 데이터 연결, 쿼리 표, 매크로 시트 | 매크로·OLE·DDE |
| XML | DOCTYPE/ENTITY 선언 | XXE |
| 수식 | `WEBSERVICE`, `RTD`, `CALL`, `REGISTER.ID`, `IMAGE`, `DDE`, `EXEC`, 다른 통합 문서 참조 `[1]Sheet1!A1` | 외부 접근 |
| 미디어 | 이미지가 아닌 파일, 외부 주소를 참조하는 SVG·VML | 외부 접근 |

**무력화하고 변환** (`ConversionReport.getRemovedItems()`에 기록): 외부 주소를 가리키는 연결 그림 등 외부 관계,
http/https/mailto 이외의 하이퍼링크(`file://`, `\\서버\공유`, `C:\...`, `javascript:`). 대상 주소를 `about:blank`로 바꿉니다.

**pptx**: 같은 검사에 더해 pptm(매크로 사용)·vbaProject·ActiveX는 거부하고, 포함된 개체(OLE, `ppt/embeddings/`)와
그림이 아닌 미디어(소리·동영상)는 제거한 뒤 미리 보기 그림으로 변환합니다.

**docx**: 같은 검사에 더해 docm(매크로 사용)·vbaProject·ActiveX는 거부하고, 포함된 개체(OLE, `word/embeddings/`)는
제거한 뒤 미리 보기 그림으로 변환합니다. 외부 서식 파일(attachedTemplate) 같은 외부 관계는 `about:blank`로 바꿉니다.
필드 코드(INCLUDEPICTURE, INCLUDETEXT 등)는 저장된 결과 글자만 표시하며 아무것도 읽어 오지 않습니다.

### 7.2 변환 중 보호

| 항목 | 내용 |
|---|---|
| 외부 접근 없음 | 외부 프로그램을 실행하지 않고, 네트워크·파일 시스템에 접근하지 않음 (글꼴은 설정한 폴더에서만 읽고 문서에 포함된 글꼴은 사용하지 않음) |
| 수식 계산 | 저장된 계산값을 우선 사용. 계산은 값이 없는 셀에만 하며, 계산 오류·무한 재귀는 셀 단위로 무시 |
| 그림 | 디코딩 전에 헤더로 크기를 확인해 압축 폭탄 차단, 그림 수 제한, EMF/WMF는 별도 스레드에서 시간 제한 |
| 자원 제한 | 쪽 수, 셀 수, 처리 시간, 동시 변환 수 |
| XML | 차트 XML 등은 외부 개체·DOCTYPE을 금지한 파서로 읽음 |
| 출력 PDF | 자바스크립트·첨부 파일 없음. 링크는 http/https/mailto만 |

### 7.3 운영 시 함께 할 일

- POI 4.1.2는 2020년 버전입니다. 위 검사로 알려진 취약점(CVE-2025-31672 등)을 막지만, 가능하면 상위 버전 업그레이드도 검토하세요.
- PDFBox는 2.0.x 최신 버전을 유지하세요.
- Tomcat은 최소 권한 계정으로 실행하세요.

---

## 8. 검증 결과

Linux, OpenJDK, POI 4.1.2, PDFBox 2.0.19(API 호환 확인용)에서 Java 8 대상으로 컴파일해 확인했습니다.

| 시험 | 결과 |
|---|---|
| 서식 종합 샘플 (서식·테두리 13종·병합·회전·세로 쓰기·축소·채우기·들여쓰기·서식 있는 텍스트·표시 형식·오류 값·하이퍼링크) | 정상 |
| 조건부 서식 (색조·데이터 막대·아이콘 2종·수식·셀 값·상위 5) | 정상 |
| 표 스타일(TableStyleMedium9: 머리글·줄무늬·첫 열) | 정상 |
| 그림(PNG·JPEG·EMF), 도형 5종·연결선, 차트(막대·꺾은선·원형), 차트 시트 | 정상 |
| 인쇄 설정 (A4 가로/세로, 가로 1쪽 맞춤, 인쇄 제목, 수동 쪽 나누기, 가운데 맞춤, 머리글/바닥글, 눈금선) | 정상 |
| 계산값이 없는 수식(프로그램 생성 파일), 다른 프로그램이 저장한 파일 | 정상 |
| 2만 행 × 8열 | 445쪽, 약 5초, 힙 약 280MB |
| 보안 샘플 16종 (외부 그림, 위험 하이퍼링크, WEBSERVICE, 매크로, xlsm, 외부 연결, 외부 참조 수식 3종, XXE, 경로 조작, m3u8, 400MB zip bomb, ZIP 아닌 파일, 외부 SVG) | 모두 거부 또는 무력화 |
| xlsx → HTML → xlsx 왕복 (표시 형식 시험 파일 1만 셀·264쪽, 서식 종합 샘플 등 8종) | 셀 값·수식·형식·열 너비 일치, Excel이 보여 주는 글자 9,933칸 모두 일치, PDF 쪽 단위 동일 (조건부 서식 막대·아이콘, 차트·도형 테두리 제외) |
| 위험한 HTML (깊은 중첩, 300만 행, 100MB 초과, DOCTYPE 외부 개체, 위험 수식, `javascript:` 링크, 외부 그림, 깨진 태그, 임의 바이트) | 거부 또는 무력화, 만든 xlsx는 Excel에서 복구 없이 열림 |

구현은 했지만 샘플로 확인하지 못한 기능: 도형 그룹, 그림 회전·자르기, Excel 2010 데이터 막대의 음수 축, x14 전용 아이콘 집합(별·삼각형·상자), WMF.

**한계**: 시험 환경에 Microsoft Excel과 맑은 고딕이 없어 나눔고딕·Carlito로 대신 확인했고, Excel의 실제 인쇄 결과와
쪽마다 직접 비교하지는 못했습니다. **운영 전에 실제 업무 양식 몇 개를 Excel "PDF로 저장" 결과와 나란히 비교해 보세요.**

### 8.1 샘플 변환 실행

개발 PC(Windows, JDK 8, Maven)에서 샘플 xlsx를 PDF로 변환해 결과를 확인할 수 있습니다.

```powershell
.\run-samples.ps1                 # samples 폴더 사용
.\run-samples.ps1 D:\my-samples   # 다른 폴더 지정
```

스크립트 실행이 막혀 있으면 `powershell -ExecutionPolicy Bypass -File .\run-samples.ps1`로 실행합니다.

| 대상 | 기대 결과 |
|---|---|
| 자동 생성 기본 서식 샘플 (한글·한자·기호, 병합, 테두리, 채우기, 숫자 형식, 수식, 하이퍼링크) | 변환 성공 |
| 자동 생성 보안 샘플 7종 (ZIP 아닌 파일, XXE, WEBSERVICE, 외부 참조 수식, 경로 조작, 매크로, file:// 링크) | 거부 또는 무력화 |
| `samples\*.xlsx` | 변환 성공 |
| `samples\security\*.xlsx` | 거부(`XlsxSecurityException`) 또는 무력화(제거 항목 기록) |
| 편집기(`XlsxEditor`) 확인 | 값·서식·병합·그림 반영, 위험 입력 거부 |
| HTML 왕복 (기본 샘플, 편집 결과, `samples\*.xlsx`) | 보이는 셀의 값·수식·형식·병합·열 너비, PDF 쪽 수가 원본과 같음 |
| 일반 HTML 표, 위험한 HTML, 보안 샘플의 HTML 변환 | 값 추정·병합·링크 정상, 위험 요소 거부 또는 무력화 |
| 자동 생성 pptx와 `samples\*.pptx` (PDF·HTML) | 변환 성공, 슬라이드 수(숨긴 슬라이드 제외)·글자 일치, HTML에 스크립트·허용하지 않는 주소 없음 |
| pptx 보안 샘플 (ZIP 아닌 파일, xlsx를 pptx로, pptm, vbaProject, ActiveX, XXE, 경로 조작, 패키지 밖 참조, zip bomb) | PDF·HTML 모두 거부, 출력 파일 없음 |
| pptx 무력화 샘플 (OLE 개체, 소리, 외부 그림, `javascript:`·`file:` 링크) | 제거 후 변환, 출력에 위험 주소 없음 |
| pptx 쪽 수 제한 | `ConversionLimitException` |
| 자동 생성 docx와 `samples\*.docx` (PDF·HTML) | 변환 성공, 쪽 수·글자 일치, HTML에 스크립트·허용하지 않는 주소·기호 글꼴 전용 코드 없음 |
| docx 보안 샘플 (ZIP 아닌 파일, xlsx를 docx로, docm, vbaProject, ActiveX, XXE 2종, 경로 조작, 패키지 밖 참조, zip bomb) | PDF·HTML 모두 거부, 출력 파일 없음, 메시지에 내부 정보 없음 |
| docx 무력화 샘플 (OLE 개체, 외부 그림, 외부 서식 파일, `javascript:`·`file:` 링크) | 제거 후 변환, 출력에 위험 주소 없음 |
| docx 쪽 수 제한 | `ConversionLimitException`, 출력 파일 없음 |

- 결과 PDF는 `target\sample-output`에, 자동 생성 샘플은 `target\sample-output\generated`에, HTML 확인 결과는 `target\sample-output\html`에 저장됩니다.
- 파일마다 `[통과]`/`[실패]`와 쪽 수·처리 시간·제거 항목·경고를 출력하고, 하나라도 기대와 다르면 종료 코드 1을 반환합니다.
- 실행기(`src/test/java/com/samsung/docgen/SampleRunner.java`)는 테스트 라이브러리 없이 `main`으로 실행되며 배포 jar에는 포함되지 않습니다.
- 변환 결과를 같은 xlsx의 Excel "PDF로 저장" 결과와 나란히 비교하세요. 고객 자료가 담긴 샘플은 커밋하지 마세요.
- PowerPoint 비교용(개발 PC에 PowerPoint 필요): `make-pptx-sample.ps1`이 기능 종합 샘플 `samples\slides.pptx`를 만들고, `pptx-pdf.ps1 입력.pptx 출력.pdf`가 PowerPoint "PDF로 저장" 결과를 만듭니다.
- Word 비교용(개발 PC에 Word 필요): `make-docx-sample.ps1`(글자·목록·표·그림·구역)과 `make-docx-sample2.ps1`(긴 표·미주·2단·홀짝 머리글·쪽 번호 다시 시작·도형)이 `samples\document.docx`, `samples\document2.docx`를 만들고, `docx-pdf.ps1 입력.docx 출력.pdf`가 Word "PDF로 저장" 결과를 만듭니다.

### 8.2 기능 시험 웹앱 (`erms-web`)

브라우저에서 변환·위치 확인·값 추출·양식 채우기·생성 이력을 시험하는 Spring 4.2.5 MVC 웹앱입니다 (개발용, 배포 대상 아님).
라이브러리 jar에는 포함되지 않으며, 운영 서비스에서 Spring 설정·컨트롤러를 만들 때 참고할 수 있습니다.

```powershell
.\tomcat.ps1 stop; .\web-build.ps1; .\tomcat.ps1 run    # http://localhost:8080/erms/
```

Tomcat 9 설치·VS Code 작업·화면 목록은 [erms-web/README.md](erms-web/README.md)를 참고하세요.

---

## 9. 유의사항

### 9.1 Excel과 차이가 날 수 있는 부분

- **글꼴**: 서버에 없는 글꼴은 다른 글꼴로 바뀌어 줄바꿈·쪽 나누기 위치가 달라집니다. 양식에 쓴 글꼴을 서버에 설치하세요.
- **행 높이**: Excel에서 저장한 파일은 저장된 높이를 그대로 씁니다. 높이가 저장되지 않은 행(프로그램 생성 파일)은 내용에 맞춰 계산하며 Excel과 1~2px 다를 수 있습니다.
- **차트**: 주요 차트 종류와 요소만 그립니다. 글자 크기·여백·눈금 간격 등 세부 배치는 Excel과 다를 수 있습니다.
- **도형**: 6.4의 도형 외에는 사각형으로 대체되며, 그림자·3차원 효과·도형 안 그라데이션은 단색으로 표시됩니다.
- **조건부 서식**: 수식 기준값(`=$A$1` 같은 셀 참조는 지원)이 복잡한 수식이면 최소/최대값으로 대체합니다.
- **수식 계산**: Excel이 저장한 값을 쓰므로 Excel 인쇄와 같습니다. 단 계산값 없는 파일에서 POI가 지원하지 않는 함수는 빈 값으로 표시되고 경고에 기록됩니다.
- **지원하지 않음**: 머리글/바닥글 그림, 메모 인쇄, 스파크라인, 피벗 차트 단추, 양식 컨트롤, 워드아트, 오른쪽→왼쪽 시트.

**PowerPoint**: 차트 세부 배치(그림 영역 여백·범례 간격), 글자 그림자·네온 등 효과, 3차원, 자동 맞춤(normAutofit)의 실행 중 글자 축소,
SmartArt 안의 그림, 동영상·소리(미리 보기 그림만), OLE 개체(미리 보기 그림만), 잉크는 PowerPoint와 다르거나 생략됩니다.

**Word**: SmartArt, VML 선·그룹(옛 형식 도형), 세로 쓰기 글상자(가로로 표시), 수식(글자만), altChunk(포함된 다른 형식 문서),
ActiveX 컨트롤, 메모, 목차 등 필드의 다시 계산(저장된 결과를 표시), 오른쪽→왼쪽 문서는 Word와 다르거나 생략됩니다.
변경 내용 추적은 모두 적용한 최종본으로 표시합니다(삽입은 보통 글자로, 삭제는 생략, 변경 표시선 없음).
글꼴이 서버에 없으면 줄바꿈과 쪽 나누기가 달라지므로 문서에 쓴 글꼴(맑은 고딕 등)을 서버에 설치하세요.

표시하지 못한 요소는 `ConversionReport.getWarnings()`에 기록되므로 로그로 남겨 두면 원인을 찾기 쉽습니다.

### 9.2 운영

- **제한 시간**은 행·쪽 단위로 확인하므로, 파일을 여는 단계(POI 읽기)는 중간에 멈추지 않습니다. 업로드 크기 제한과 함께 사용하세요.
- EMF/WMF 처리 시간이 초과되면 해당 작업 스레드는 데몬 스레드로 남아 끝날 때까지 실행될 수 있습니다. 문제가 되면 `renderVectorImages`를 끄세요.
- **임시 파일**은 `java.io.tmpdir\xlsx2pdf\job*`에 만들고 변환 후 삭제합니다. 서버가 비정상 종료되면 남을 수 있으니 하루 지난 폴더를 지우는 정리 작업을 두세요.
- 변환기는 생성 시 글꼴 폴더를 검색합니다(수 초). 요청마다 만들지 말고 **싱글톤 빈 하나**를 쓰세요.

---

## 10. 문제 해결

| 증상 | 원인과 조치 |
|---|---|
| 시작 시 `기본 글꼴(...)을 찾을 수 없습니다` | `fontDirectories` 경로 확인. Windows는 `C:/Windows/Fonts` |
| 한글이 다른 글꼴로 나옴 / 경고 `서버에 없는 글꼴을 기본 글꼴로 대체` | 양식에 쓴 글꼴을 서버에 설치 |
| `####`가 표시됨 | 열 너비보다 숫자가 넓음 (Excel과 동일). 서버 글꼴이 Excel과 다르면 더 자주 나타남 |
| 쪽 수가 Excel과 다름 | 글꼴 차이, 또는 인쇄 영역/자동 맞춤 설정 확인 |
| EMF/WMF 그림이 안 나옴 | `poi-scratchpad` 의존성 추가 |
| `NoClassDefFoundError: org/openxmlformats/...` | POI 관련 jar 버전이 섞임. `poi`, `poi-ooxml`, `poi-ooxml-schemas`, `poi-scratchpad`를 모두 4.1.2로 맞춤 |
| `OutOfMemoryError` | 힙 늘림, `maxConcurrent` 줄임, 검사기의 압축 해제 크기 제한 줄임 |
