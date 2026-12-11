package com.samsung.docgen.template;

import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Collections;
import java.util.LinkedHashMap;
import java.util.Map;

import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackageAccess;
import org.apache.poi.openxml4j.opc.PackagePart;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFTextShape;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.template.docx.DocxFields;
import com.samsung.docgen.convert.docx.DocxReader;
import com.samsung.docgen.core.OfficeOutput;
import com.samsung.docgen.security.OoxmlSanitizer;
import com.samsung.docgen.core.OutputOptions;
import com.samsung.docgen.template.pdf.PdfFields;
import com.samsung.docgen.convert.pdf.PdfOcrProvider;
import com.samsung.docgen.core.PdfOutput;
import com.samsung.docgen.security.PdfSanitizer;
import com.samsung.docgen.template.pptx.PptxFields;
import com.samsung.docgen.core.ProvenanceInfo;
import com.samsung.docgen.template.xlsx.XlsxEditor;
import com.samsung.docgen.core.XlsxSecurityException;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * 평가값이 입력된 파일에서 좌표 기준정보의 "입력 좌표" 값을 꺼냅니다.
 *
 * <pre>
 * DocumentValueReader reader = new DocumentValueReader(converter);   // 변환기와 같이 싱글톤으로
 * Map&lt;String, FieldLocator&gt; items = ...;   // 평가항목 ID → 입력 좌표 (DB의 기준정보)
 * Map&lt;String, String&gt; values = reader.read(uploadedFile, items);   // 평가항목 ID → 값
 * </pre>
 *
 * <ul>
 * <li>입력 파일은 변환과 같은 보안 검사(OoxmlSanitizer)·크기 제한·동시 실행 제한을 거칩니다.</li>
 * <li>값은 표시 형식과 상관없는 기준 문자열입니다 (숫자 1234.5, 날짜 2026-12-09, 논리 TRUE/FALSE: {@link FieldValues}).
 * 빈 칸이거나 위치가 문서에 없으면 결과에 null로 들어갑니다 (키는 항상 있음).</li>
 * <li>엑셀은 셀의 원래 값(수식은 저장된 계산 결과), 워드·파워포인트는 문단·표 칸·도형의 글자
 * (앞뒤 공백 제거, 문단 사이는 줄 바꿈)입니다.</li>
 * <li>좌표의 문서 형식(xlsx 등)은 입력 파일 형식과 같아야 합니다.</li>
 * </ul>
 * 스레드 안전합니다.
 */
public final class DocumentValueReader {

    /** 한 번에 꺼낼 수 있는 항목 수 상한 */
    public static final int MAX_ITEMS = 10000;

    private final XlsxToPdfConverter engine;
    /** 스캔 PDF 영역 글자 인식 (없으면 null: 글자가 없는 영역은 null 값) */
    private volatile PdfOcrProvider ocr;

    /** @param engine 애플리케이션에서 하나만 만들어 쓰는 변환기 (설정·제한·동시 실행 수를 공유) */
    public DocumentValueReader(XlsxToPdfConverter engine) {
        if (engine == null) {
            throw new IllegalArgumentException("변환기가 없습니다.");
        }
        this.engine = engine;
    }

    /**
     * 스캔한 PDF용 글자 인식 연결 (이 모듈은 OCR을 포함하지 않음). PDF 영역에서 글자를 찾지 못하면 영역 그림을 넘깁니다.
     * null이면 끔.
     */
    public DocumentValueReader setOcrProvider(PdfOcrProvider provider) {
        this.ocr = provider;
        return this;
    }

    /**
     * 파일에서 값 꺼내기. 문서 형식은 확장자(.xlsx, .docx, .pptx, .pdf)로 판단합니다.
     *
     * @param items 평가항목 ID → 입력 좌표
     * @return 평가항목 ID → 값 (items 순서 유지, 값이 없으면 null)
     * @throws XlsxSecurityException 보안 검사 불통과, 손상된 파일, 형식이 맞지 않는 좌표 (메시지를 사용자에게 보여 줘도 됨)
     */
    public Map<String, String> read(File input, Map<String, FieldLocator> items) throws IOException {
        FieldLocator.Format f = formatOf(input);
        try (InputStream in = Files.newInputStream(input.toPath())) {
            return read(in, f, items);
        }
    }

    /** 스트림에서 값 꺼내기 (스트림은 호출한 쪽에서 닫음) */
    public Map<String, String> read(InputStream input, FieldLocator.Format format, Map<String, FieldLocator> items)
            throws IOException {
        if (items == null) {
            throw new IllegalArgumentException("항목이 필요합니다.");
        }
        check(format, items.values());
        final Map<String, FieldLocator> todo = new LinkedHashMap<String, FieldLocator>(items);
        final Map<String, String> out = new LinkedHashMap<String, String>();
        switch (format) {
            case XLSX:
                engine.process(input, OoxmlSanitizer.Kind.XLSX, new XlsxToPdfConverter.Job() {
                    @Override
                    public void run(Path clean, ConversionReport report) throws IOException {
                        readXlsx(clean, todo, out);
                    }
                });
                break;
            case DOCX:
                engine.process(input, OoxmlSanitizer.Kind.DOCX, new XlsxToPdfConverter.Job() {
                    @Override
                    public void run(Path clean, ConversionReport report) throws IOException {
                        readDocx(clean, todo, out);
                    }
                });
                break;
            case PPTX:
                engine.process(input, OoxmlSanitizer.Kind.PPTX, new XlsxToPdfConverter.Job() {
                    @Override
                    public void run(Path clean, ConversionReport report) throws IOException {
                        try (XMLSlideShow ppt = openPptx(clean)) {
                            for (Map.Entry<String, FieldLocator> e : todo.entrySet()) {
                                XSLFTextShape s = PptxFields.find(ppt, e.getValue());
                                out.put(e.getKey(), s == null ? null : PptxFields.text(s));
                            }
                        }
                    }
                });
                break;
            case PDF:
                final PdfOcrProvider o = ocr;
                final long maxPx = engine.options().getMaxImagePixels();
                PdfSanitizer.process(engine, input, false, new PdfSanitizer.Job() {
                    @Override
                    public void run(PDDocument doc, ConversionReport report) throws IOException {
                        for (Map.Entry<String, FieldLocator> e : todo.entrySet()) {
                            out.put(e.getKey(), readPdf(doc, e.getValue(), o, maxPx));
                        }
                    }
                });
                break;
            default:
                throw new XlsxSecurityException(format.prefix() + " 파일의 값 추출은 지원하지 않습니다.");
        }
        return Collections.unmodifiableMap(out);
    }

    /**
     * 산출물에 저장된 생성 이력 읽기 ({@link OutputOptions}로 넣은 값). 형식은 확장자로 판단합니다.
     * 이력이 없는 파일이면 값이 모두 null인 객체({@link ProvenanceInfo#isPresent()} false)를 돌려줍니다.
     */
    public ProvenanceInfo readProvenance(File file) throws IOException {
        FieldLocator.Format f = formatOf(file);
        final ProvenanceInfo[] result = new ProvenanceInfo[1];
        try (InputStream in = Files.newInputStream(file.toPath())) {
            switch (f) {
                case XLSX:
                    engine.process(in, OoxmlSanitizer.Kind.XLSX, new XlsxToPdfConverter.Job() {
                        @Override
                        public void run(Path clean, ConversionReport report) throws IOException {
                            try (XSSFWorkbook wb = openXlsx(clean)) {
                                result[0] = OfficeOutput.readProvenance(wb);
                            }
                        }
                    });
                    break;
                case DOCX:
                    engine.process(in, OoxmlSanitizer.Kind.DOCX, new XlsxToPdfConverter.Job() {
                        @Override
                        public void run(Path clean, ConversionReport report) throws IOException {
                            OPCPackage pkg = openPackage(clean, "docx", PackageAccess.READ);
                            try {
                                result[0] = OfficeOutput.readProvenance(new XWPFDocument(pkg));
                            } catch (RuntimeException e) {
                                throw new XlsxSecurityException("docx 파일을 읽을 수 없습니다.", e);
                            } finally {
                                pkg.revert();
                            }
                        }
                    });
                    break;
                case PPTX:
                    engine.process(in, OoxmlSanitizer.Kind.PPTX, new XlsxToPdfConverter.Job() {
                        @Override
                        public void run(Path clean, ConversionReport report) throws IOException {
                            try (XMLSlideShow ppt = openPptx(clean)) {
                                result[0] = OfficeOutput.readProvenance(ppt);
                            }
                        }
                    });
                    break;
                case PDF:
                    PdfSanitizer.process(engine, in, false, new PdfSanitizer.Job() {
                        @Override
                        public void run(PDDocument doc, ConversionReport report) {
                            result[0] = PdfOutput.readProvenance(doc);
                        }
                    });
                    break;
                default:
                    throw new XlsxSecurityException(f.prefix() + " 파일의 생성 이력 읽기는 지원하지 않습니다.");
            }
        }
        return result[0];
    }

    // ================================================================== 형식별

    /** pdf: 양식 필드 값, 또는 영역 글자 (영역에 글자가 없으면 OCR 연결이 있을 때 인식) */
    private static String readPdf(PDDocument doc, FieldLocator l, PdfOcrProvider ocr, long maxPx) throws IOException {
        if (l.getKind() == FieldLocator.Kind.FIELD) {
            return PdfFields.fieldText(doc, l);
        }
        if (l.getIndex() > doc.getNumberOfPages()) {
            return null;
        }
        String t = PdfFields.regionText(doc, l);
        if (t == null && ocr != null) {
            java.awt.image.BufferedImage img = PdfFields.regionImage(doc, l, maxPx);
            if (img != null) {
                t = ocr.recognize(img);
                t = t == null ? null : t.trim();
                if (t != null && (t.isEmpty() || t.length() > PdfFields.MAX_TEXT)) {
                    t = t.isEmpty() ? null : t.substring(0, PdfFields.MAX_TEXT);
                }
            }
        }
        return t;
    }

    /** xlsx: 시트·셀의 원래 값 (수식은 저장된 계산 결과) */
    private static void readXlsx(Path clean, Map<String, FieldLocator> items, Map<String, String> out)
            throws IOException {
        try (XSSFWorkbook wb = openXlsx(clean)) {
            XlsxEditor ed = XlsxEditor.of(wb);
            for (Map.Entry<String, FieldLocator> e : items.entrySet()) {
                FieldLocator l = e.getValue();
                String v = null;
                if (wb.getSheet(l.getSheet()) != null) {
                    v = FieldValues.canonical(ed.selectSheet(l.getSheet()).rawValue(l.getCell()));
                }
                out.put(e.getKey(), v);
            }
        }
    }

    /** docx: 본문 문단·표 칸의 글자 */
    private static void readDocx(Path clean, Map<String, FieldLocator> items, Map<String, String> out)
            throws IOException {
        OPCPackage pkg = openPackage(clean, "docx", PackageAccess.READ);
        try {
            DocxFields fields = new DocxFields(docxMain(pkg));
            for (Map.Entry<String, FieldLocator> e : items.entrySet()) {
                org.w3c.dom.Element el = fields.find(e.getValue());
                out.put(e.getKey(), el == null ? null : DocxFields.text(el));
            }
        } finally {
            pkg.revert();
        }
    }

    /** docx 본문 XML (보안 설정한 파서) */
    static org.w3c.dom.Document docxMain(OPCPackage pkg) throws IOException {
        PackagePart main = DocxReader.mainPart(pkg);
        if (main == null) {
            throw new XlsxSecurityException("문서 본문을 찾을 수 없습니다.");
        }
        return DocxReader.parse(main);
    }

    /** 검사를 마친 패키지 열기 (READ는 원본을 고치지 않음: 닫을 때 revert) */
    static OPCPackage openPackage(Path clean, String ext, PackageAccess access) throws IOException {
        try {
            return OPCPackage.open(clean.toFile(), access);
        } catch (InvalidFormatException | RuntimeException e) {
            throw new XlsxSecurityException(ext + " 파일을 열 수 없습니다.", e);
        }
    }

    /** 검사를 마친 pptx 열기 (메모리로 읽어 원본 파일을 고치지 않음) */
    static XMLSlideShow openPptx(Path clean) throws IOException {
        try (InputStream in = Files.newInputStream(clean)) {
            return new XMLSlideShow(in);
        } catch (RuntimeException e) {
            throw new XlsxSecurityException("pptx 파일을 읽을 수 없습니다.", e);
        }
    }

    /** 검사를 마친 xlsx 열기 */
    static XSSFWorkbook openXlsx(Path clean) throws IOException {
        try (InputStream in = Files.newInputStream(clean)) {
            return new XSSFWorkbook(in);
        } catch (RuntimeException e) {
            throw new XlsxSecurityException("xlsx 파일을 읽을 수 없습니다.", e);
        }
    }

    // ================================================================== 검사

    /** 파일 확장자 → 형식 */
    static FieldLocator.Format formatOf(File f) throws XlsxSecurityException {
        FieldLocator.Format fmt = FieldLocator.Format.ofFileName(f.getName());
        if (fmt == null) {
            throw new XlsxSecurityException("지원하지 않는 파일 형식입니다. (xlsx, docx, pptx, pdf만 가능)");
        }
        return fmt;
    }

    /** 항목 수·좌표 형식 검사 */
    static void check(FieldLocator.Format format, java.util.Collection<FieldLocator> items)
            throws XlsxSecurityException {
        if (format == null || items == null) {
            throw new IllegalArgumentException("형식과 항목이 필요합니다.");
        }
        if (items.size() > MAX_ITEMS) {
            throw new XlsxSecurityException("항목 수가 제한(" + MAX_ITEMS + "개)을 초과합니다.");
        }
        for (FieldLocator l : items) {
            if (l == null) {
                throw new IllegalArgumentException("좌표가 비어 있습니다.");
            }
            if (l.getFormat() != format) {
                throw new XlsxSecurityException("좌표의 문서 형식(" + l.getFormat().prefix() + ")이 파일 형식("
                        + format.prefix() + ")과 다릅니다: " + l);
            }
        }
    }
}
