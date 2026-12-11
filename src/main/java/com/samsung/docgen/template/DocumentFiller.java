package com.samsung.docgen.template;

import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.Date;
import java.util.LinkedHashMap;
import java.util.Locale;
import java.util.Map;

import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackageAccess;
import org.apache.poi.openxml4j.opc.PackagePart;
import org.apache.poi.poifs.crypt.HashAlgorithm;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.font.PDType0Font;
import org.apache.pdfbox.pdmodel.interactive.form.PDAcroForm;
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
import com.samsung.docgen.core.PdfOutput;
import com.samsung.docgen.security.PdfSanitizer;
import com.samsung.docgen.template.pptx.PptxFields;
import com.samsung.docgen.template.xlsx.XlsxEditor;
import com.samsung.docgen.core.XlsxSecurityException;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * 양식 파일의 "출력 좌표"에 값을 넣어 산출물 파일을 만듭니다.
 *
 * <pre>
 * DocumentFiller filler = new DocumentFiller(converter);   // 변환기와 같이 싱글톤으로
 * Map&lt;FieldLocator, String&gt; values = ...;   // 출력 좌표 → 값 (추출 결과 또는 화면 입력값)
 * OutputOptions out = new OutputOptions().setReadOnly(true).setCreator("user01").setCreatorSystem("평가시스템");
 * filler.fill(templateFile, resultFile, values, out);
 * </pre>
 *
 * <ul>
 * <li>양식 파일도 보안 검사(OoxmlSanitizer)를 거칩니다. 결과 파일 형식은 양식 파일과 같습니다
 * (PDF가 필요하면 결과를 각 변환기의 toPdf/convert에 OutputOptions와 함께 넘김).</li>
 * <li>엑셀: 셀 서식은 그대로 두고 값만 바꿉니다. 숫자·날짜 모양의 값은 숫자·날짜로 넣고
 * (셀 표시 형식이 텍스트 "@"이면 글자로), 앞에 0이 붙은 코드 값("007")은 글자로 넣습니다. null이면 값을 지웁니다.</li>
 * <li>워드: 문단·표 칸의 글자를 값으로 바꿉니다. 첫 글자 조각의 서식(글꼴·굵게·색 등)과 문단 서식은 유지하고,
 * 표 칸은 첫 문단만 남깁니다. 값의 줄 바꿈(
)은 줄 나눔, 탭(	)은 탭으로 넣습니다.</li>
 * <li>파워포인트: 도형·표 칸의 글자를 값으로 바꿉니다 (첫 문단·첫 글자 조각의 서식 유지, \n은 새 문단).</li>
 * <li>좌표가 가리키는 시트·문단·표 칸이 양식에 없으면 오류입니다 (양식과 기준정보가 맞지 않음).</li>
 * </ul>
 * 스레드 안전합니다.
 */
public final class DocumentFiller {

    private final XlsxToPdfConverter engine;

    /** @param engine 애플리케이션에서 하나만 만들어 쓰는 변환기 (설정·제한·동시 실행 수를 공유) */
    public DocumentFiller(XlsxToPdfConverter engine) {
        if (engine == null) {
            throw new IllegalArgumentException("변환기가 없습니다.");
        }
        this.engine = engine;
    }

    /**
     * 파일 → 파일. 문서 형식은 양식 파일 확장자로 판단합니다. 실패하면 결과 파일을 만들지 않습니다.
     *
     * @param values 출력 좌표 → 값
     * @param output 보호·생성 이력 (null이면 없음)
     * @throws XlsxSecurityException 보안 검사 불통과, 손상된 파일, 양식과 맞지 않는 좌표 (메시지를 사용자에게 보여 줘도 됨)
     */
    public ConversionReport fill(File template, File result, Map<FieldLocator, String> values, OutputOptions output)
            throws IOException {
        FieldLocator.Format f = DocumentValueReader.formatOf(template);
        Path tmp = Files.createTempFile(result.getAbsoluteFile().getParentFile().toPath(), "fill", ".tmp");
        try {
            ConversionReport report;
            try (InputStream in = Files.newInputStream(template.toPath());
                 OutputStream out = Files.newOutputStream(tmp)) {
                report = fill(in, f, values, out, output);
            }
            Files.move(tmp, result.toPath(), StandardCopyOption.REPLACE_EXISTING);
            return report;
        } finally {
            Files.deleteIfExists(tmp);
        }
    }

    /** 스트림 → 스트림 (스트림은 호출한 쪽에서 닫음) */
    public ConversionReport fill(InputStream template, FieldLocator.Format format, Map<FieldLocator, String> values,
            final OutputStream result, final OutputOptions output) throws IOException {
        if (values == null) {
            throw new IllegalArgumentException("값이 필요합니다.");
        }
        DocumentValueReader.check(format, values.keySet());
        final Map<FieldLocator, String> todo = new LinkedHashMap<FieldLocator, String>(values);
        switch (format) {
            case XLSX:
                return engine.process(template, OoxmlSanitizer.Kind.XLSX, new XlsxToPdfConverter.Job() {
                    @Override
                    public void run(Path clean, ConversionReport report) throws IOException {
                        fillXlsx(clean, todo, result, output);
                    }
                });
            case DOCX:
                return engine.process(template, OoxmlSanitizer.Kind.DOCX, new XlsxToPdfConverter.Job() {
                    @Override
                    public void run(Path clean, ConversionReport report) throws IOException {
                        fillDocx(clean, todo, result, output);
                    }
                });
            case PPTX:
                return engine.process(template, OoxmlSanitizer.Kind.PPTX, new XlsxToPdfConverter.Job() {
                    @Override
                    public void run(Path clean, ConversionReport report) throws IOException {
                        try (XMLSlideShow ppt = DocumentValueReader.openPptx(clean)) {
                            for (Map.Entry<FieldLocator, String> e : todo.entrySet()) {
                                XSLFTextShape s = PptxFields.find(ppt, e.getKey());
                                if (s == null) {
                                    throw new XlsxSecurityException("양식에 없는 위치이거나 글자를 넣을 수 없는 도형입니다: "
                                            + e.getKey());
                                }
                                PptxFields.setText(s, e.getValue());
                            }
                            OfficeOutput.provenance(ppt, output);
                            OfficeOutput.protectPptx(ppt, output);
                            ppt.write(result);
                        }
                    }
                });
            case PDF:
                final XlsxToPdfConverter eng = engine;
                return PdfSanitizer.process(engine, template, true, new PdfSanitizer.Job() {
                    @Override
                    public void run(PDDocument doc, ConversionReport report) throws IOException {
                        fillPdf(doc, todo, eng, output);
                        PdfOutput.apply(doc, output);
                        doc.save(result);
                    }
                });
            default:
                throw new XlsxSecurityException(format.prefix() + " 양식 채우기는 지원하지 않습니다.");
        }
    }

    // ================================================================== 형식별

    /** pdf: 양식 필드에 값 넣기(선택: 평탄화), 영역에는 글자 그리기 */
    private static void fillPdf(PDDocument doc, Map<FieldLocator, String> values, XlsxToPdfConverter engine,
            OutputOptions output) throws IOException {
        PDType0Font font = null;
        boolean anyField = false;
        for (Map.Entry<FieldLocator, String> e : values.entrySet()) {
            FieldLocator l = e.getKey();
            if (l.getKind() == FieldLocator.Kind.FIELD) {
                if (!PdfFields.setField(doc, l, e.getValue(), engine.fontRegistry(), engine.defaultFamily())) {
                    throw new XlsxSecurityException("양식에 없는 필드입니다: " + l.getFieldName());
                }
                anyField = true;
            } else {
                if (font == null) {
                    font = PdfFields.regionFont(doc, engine.fontRegistry(), engine.defaultFamily());
                }
                PdfFields.drawInRect(doc, l, e.getValue(), font);
            }
        }
        PDAcroForm form = doc.getDocumentCatalog().getAcroForm();
        if (form != null && output != null && output.isFlattenForm()) {
            form.flatten();
        } else if (form != null && anyField) {
            form.setNeedAppearances(false);   // 만든 모양 그대로 표시
        }
    }

    /** xlsx: 셀 값 넣기 → 보호·이력 적용해 저장 */
    private static void fillXlsx(Path clean, Map<FieldLocator, String> values, OutputStream out, OutputOptions output)
            throws IOException {
        try (XSSFWorkbook wb = DocumentValueReader.openXlsx(clean)) {
            XlsxEditor ed = XlsxEditor.of(wb);
            for (Map.Entry<FieldLocator, String> e : values.entrySet()) {
                FieldLocator l = e.getKey();
                if (wb.getSheet(l.getSheet()) == null) {
                    throw new XlsxSecurityException("양식에 없는 시트입니다: " + l.getSheet());
                }
                ed.selectSheet(l.getSheet());
                putXlsx(ed, l.getCell(), e.getValue());
            }
            ed.write(out, output);
        }
    }

    /**
     * docx: 본문 XML에서 위치의 글자를 바꾼 뒤(DocxFields), POI로 문서 속성·문서 보호를 넣어 저장.
     * 검사를 마친 임시 파일을 READ_WRITE로 열지만 결과는 스트림에만 쓰고 패키지는 revert (임시 파일도 고치지 않음).
     */
    private static void fillDocx(Path clean, Map<FieldLocator, String> values, OutputStream out, OutputOptions output)
            throws IOException {
        OPCPackage pkg = DocumentValueReader.openPackage(clean, "docx", PackageAccess.READ_WRITE);
        try {
            PackagePart main = DocxReader.mainPart(pkg);
            org.w3c.dom.Document dom = DocumentValueReader.docxMain(pkg);
            DocxFields fields = new DocxFields(dom);
            for (Map.Entry<FieldLocator, String> e : values.entrySet()) {
                org.w3c.dom.Element el = fields.find(e.getKey());
                if (el == null) {
                    throw new XlsxSecurityException("양식에 없는 위치입니다: " + e.getKey());
                }
                DocxFields.setText(el, e.getValue());
            }
            byte[] xml = OoxmlSanitizer.serialize(dom);
            try (OutputStream o = main.getOutputStream()) {
                o.write(xml);
            }
            XWPFDocument doc;
            try {
                doc = new XWPFDocument(pkg);
            } catch (RuntimeException e) {
                throw new XlsxSecurityException("docx 파일을 읽을 수 없습니다.", e);
            }
            OfficeOutput.provenance(doc, output);
            if (output != null && output.isReadOnly()) {
                doc.enforceReadonlyProtection(OfficeOutput.password(output), HashAlgorithm.sha512);
            }
            doc.write(out);
        } finally {
            pkg.revert();
        }
    }

    /** 셀 하나에 값 넣기 (숫자·날짜·논리값 판단, 텍스트 형식 셀은 글자 그대로) */
    static void putXlsx(XlsxEditor ed, String cell, String v) {
        if (v == null) {
            ed.clear(cell);
            return;
        }
        String fmt = ed.formatOf(cell);
        if (!"@".equals(fmt)) {
            Date d = FieldValues.parseDate(v);
            if (d != null) {
                ed.setDate(cell, d);
                return;
            }
            Double n = FieldValues.parseNumber(v);
            if (n != null) {
                ed.setNumber(cell, n);
                return;
            }
            String u = v.trim().toUpperCase(Locale.ROOT);
            if (u.equals("TRUE") || u.equals("FALSE")) {
                ed.setBoolean(cell, u.equals("TRUE"));
                return;
            }
        }
        ed.setText(cell, v);
    }
}
