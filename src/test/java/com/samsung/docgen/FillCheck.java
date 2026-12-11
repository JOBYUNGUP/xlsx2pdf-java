package com.samsung.docgen;

import java.io.File;
import java.io.FileOutputStream;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.Calendar;
import java.util.Date;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.encryption.AccessPermission;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import com.samsung.docgen.template.DocumentFiller;
import com.samsung.docgen.template.DocumentValueReader;
import com.samsung.docgen.convert.docx.DocxConverter;
import com.samsung.docgen.template.FieldLocator;
import com.samsung.docgen.core.OutputOptions;
import com.samsung.docgen.convert.pdf.PdfOcrProvider;
import com.samsung.docgen.convert.pptx.PptxConverter;
import com.samsung.docgen.template.pptx.PptxFields;
import com.samsung.docgen.core.ProvenanceInfo;
import com.samsung.docgen.core.XlsxSecurityException;
import com.samsung.docgen.convert.html.XlsxToHtmlConverter;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;
import com.samsung.docgen.convert.pdf.PdfConverter;

/**
 * 값 추출·양식 채우기·산출물 보호·생성 이력 확인 (SampleRunner에서 호출).
 *
 * <ul>
 * <li>FieldLocator: 문자열 ↔ 객체 왕복, 잘못된 위치 거부</li>
 * <li>xlsx: 입력 파일 → 값 추출(기준 문자열) → 양식 채우기 → 다시 읽어 값·형식 확인</li>
 * <li>보호: xlsx 시트·구조 보호와 읽기 전용 권장, PDF 암호화 권한(인쇄·복사·수정 금지)</li>
 * <li>생성 이력: 산출물에서 다시 읽은 값이 넣은 값과 같은지</li>
 * <li>HTML: 셀마다 data-loc 위치가 들어가고 FieldLocator로 해석되는지</li>
 * </ul>
 */
final class FillCheck {

    private final List<String> failures = new ArrayList<String>();
    private int passed;
    private final XlsxToPdfConverter converter;
    private final File dir;

    private FillCheck(XlsxToPdfConverter converter, File outDir) {
        this.converter = converter;
        this.dir = new File(outDir, "fill");
        dir.mkdirs();
    }

    int passed() {
        return passed;
    }

    List<String> failures() {
        return failures;
    }

    /** 모든 확인 실행 */
    static FillCheck run(XlsxToPdfConverter converter, File outDir) throws Exception {
        FillCheck c = new FillCheck(converter, outDir);
        c.locators();
        c.xlsx();
        c.docx();
        c.pptx();
        c.pdf();
        System.out.println("채우기 확인: 통과 " + c.passed + "건, 실패 " + c.failures.size() + "건");
        return c;
    }

    // ================================================================== FieldLocator

    private void locators() {
        String[] ok = {
            "xlsx:평가!B3", "xlsx:Sheet 1!A1", "xlsx:a!b!C10", "docx:table[1]/row[2]/cell[3]", "docx:para[5]",
            "pptx:slide[1]/shape[4]", "pptx:slide[2]/shape[7]/row[1]/cell[2]", "pdf:page[1]/rect(72,100.5,200,20)",
            "pdf:field(평가.점수)", "pdf:field(a(b))"
        };
        for (String s : ok) {
            try {
                FieldLocator l = FieldLocator.parse(s);
                check(l.toString().equals(s) && FieldLocator.parse(l.toString()).equals(l), "위치 왕복: " + s, l.toString());
            } catch (RuntimeException e) {
                fail("위치 왕복: " + s + " (" + e.getMessage() + ")");
            }
        }
        check(FieldLocator.parse("xlsx:S!$b$3").toString().equals("xlsx:S!B3"), "셀 주소 정규화", "");
        String[] bad = {
            "", "xlsx:B3", "xlsx:S!ZZZZ1", "xlsx:S!A0", "xlsx:S!A1048577", "xlsx:a[b!A1", "docx:table[0]/row[1]/cell[1]",
            "docx:para[x]", "pptx:slide[1]", "pdf:page[1]/rect(0,0,0,10)", "pdf:page[1]/rect(0,0,99999,10)",
            "pdf:field()", "hwp:x", "xlsx:S!A1\u0000"
        };
        for (String s : bad) {
            try {
                FieldLocator.parse(s);
                fail("잘못된 위치가 통과됨: " + s);
            } catch (IllegalArgumentException e) {
                passed++;
            }
        }
    }

    // ================================================================== xlsx

    private void xlsx() throws Exception {
        File input = new File(dir, "input.xlsx");
        File template = new File(dir, "template.xlsx");
        writeInput(input);
        writeTemplate(template);

        // 1. 값 추출
        Map<String, FieldLocator> items = new LinkedHashMap<String, FieldLocator>();
        items.put("score", FieldLocator.parse("xlsx:입력!B1"));
        items.put("date", FieldLocator.parse("xlsx:입력!B2"));
        items.put("name", FieldLocator.parse("xlsx:입력!B3"));
        items.put("pass", FieldLocator.parse("xlsx:입력!B4"));
        items.put("sum", FieldLocator.parse("xlsx:입력!B5"));
        items.put("code", FieldLocator.parse("xlsx:입력!B6"));
        items.put("empty", FieldLocator.parse("xlsx:입력!B9"));
        items.put("nosheet", FieldLocator.parse("xlsx:없는시트!A1"));
        DocumentValueReader reader = new DocumentValueReader(converter);
        Map<String, String> v = reader.read(input, items);
        expect(v, "score", "1234.5");
        expect(v, "date", "2026-12-09");
        expect(v, "name", "홍길동");
        expect(v, "pass", "TRUE");
        expect(v, "sum", "1334.6");
        expect(v, "code", "007");
        expect(v, "empty", null);
        expect(v, "nosheet", null);

        // 2. 양식 채우기 (+ 화면 직접 입력값)
        Map<FieldLocator, String> out = new LinkedHashMap<FieldLocator, String>();
        out.put(FieldLocator.parse("xlsx:결과!C2"), v.get("score"));
        out.put(FieldLocator.parse("xlsx:결과!C3"), v.get("date"));
        out.put(FieldLocator.parse("xlsx:결과!C4"), v.get("name"));
        out.put(FieldLocator.parse("xlsx:결과!C5"), v.get("code"));
        out.put(FieldLocator.parse("xlsx:결과!C6"), "007");          // 텍스트 형식 셀
        out.put(FieldLocator.parse("xlsx:결과!C7"), "85%");          // 화면 입력: 백분율
        out.put(FieldLocator.parse("xlsx:결과!C8"), "2026.2.30");    // 없는 날짜 → 글자
        out.put(FieldLocator.parse("xlsx:결과!C9"), null);           // 지우기
        Calendar cal = Calendar.getInstance();
        cal.set(2026, Calendar.DECEMBER, 9, 10, 30, 0);
        cal.set(Calendar.MILLISECOND, 0);
        Date at = cal.getTime();
        OutputOptions opts = new OutputOptions().setReadOnly(true).setOwnerPassword("owner-pw")
                .setCreator("user01").setCreatorSystem("평가시스템").setTraceId("REQ-0001").setCreatedAt(at);
        File result = new File(dir, "result.xlsx");
        DocumentFiller filler = new DocumentFiller(converter);
        filler.fill(template, result, out, opts);

        try (XSSFWorkbook wb = new XSSFWorkbook(result)) {
            XSSFSheet s = wb.getSheet("결과");
            XSSFCell c2 = s.getRow(1).getCell(2);
            check(c2.getCellType() == CellType.NUMERIC && c2.getNumericCellValue() == 1234.5
                    && "#,##0.0".equals(c2.getCellStyle().getDataFormatString()), "숫자 채우기·서식 유지", c2.toString());
            XSSFCell c3 = s.getRow(2).getCell(2);
            check(c3.getCellType() == CellType.NUMERIC && "yyyy\"년\" m\"월\" d\"일\"".equals(c3.getCellStyle()
                    .getDataFormatString()), "날짜 채우기·서식 유지", c3.getCellStyle().getDataFormatString());
            check("홍길동".equals(s.getRow(3).getCell(2).getStringCellValue()), "글자 채우기", "");
            check(s.getRow(4).getCell(2).getCellType() == CellType.STRING, "앞자리 0 코드는 글자", "");
            check("007".equals(s.getRow(5).getCell(2).getStringCellValue()), "텍스트 형식 셀은 글자", "");
            check(Math.abs(s.getRow(6).getCell(2).getNumericCellValue() - 0.85) < 1e-12, "백분율 → 0.85", "");
            check(s.getRow(7).getCell(2).getCellType() == CellType.STRING, "없는 날짜는 글자", "");
            check(s.getRow(8).getCell(2).getCellType() == CellType.BLANK
                    && s.getRow(8).getCell(2).getCellStyle().getFillForegroundColor() != 64, "null은 값만 지움(서식 유지)", "");
            check(s.getProtect() && wb.getSheet("입력값").getProtect(), "시트 보호", "");
            check(s.validateSheetPassword("owner-pw"), "시트 보호 암호", "");
            check(wb.isStructureLocked() && wb.validateWorkbookPassword("owner-pw"), "통합 문서 구조 보호", "");
        }
        String wbXml = zipEntry(result, "xl/workbook.xml");
        check(wbXml.contains("readOnlyRecommended=\"1\"") && wbXml.indexOf("fileSharing") < wbXml.indexOf("workbookPr"),
                "읽기 전용 권장(fileSharing 순서)", "");
        ProvenanceInfo p = reader.readProvenance(result);
        check("user01".equals(p.getCreator()) && "평가시스템".equals(p.getCreatorSystem())
                && "REQ-0001".equals(p.getTraceId()) && at.equals(p.getCreatedAt()), "xlsx 생성 이력", p.toString());

        // 3. 산출물 → PDF (인쇄·복사 금지 + 이력)
        File pdf = new File(dir, "result.pdf");
        OutputOptions pdfOpts = new OutputOptions().setReadOnly(true).setNoPrint(true).setNoCopy(true)
                .setCreator("user01").setCreatorSystem("평가시스템").setTraceId("REQ-0001").setCreatedAt(at);
        converter.convert(result, pdf, pdfOpts);
        try (PDDocument d = PDDocument.load(pdf)) {
            AccessPermission ap = d.getCurrentAccessPermission();
            check(d.isEncrypted() && !ap.canPrint() && !ap.canExtractContent() && !ap.canModify(), "PDF 권한", "");
            check("REQ-0001".equals(d.getDocumentInformation().getCustomMetadataValue("TraceId"))
                    && "user01".equals(d.getDocumentInformation().getAuthor()), "PDF 생성 이력", "");
            check(d.getDocumentCatalog().getMetadata() != null, "PDF XMP", "");
        }

        // 4. 형식이 맞지 않는 좌표
        try {
            Map<String, FieldLocator> wrong = new LinkedHashMap<String, FieldLocator>();
            wrong.put("x", FieldLocator.parse("docx:para[1]"));
            reader.read(input, wrong);
            fail("형식이 다른 좌표가 통과됨");
        } catch (XlsxSecurityException e) {
            passed++;
        }
        try {
            out.clear();
            out.put(FieldLocator.parse("xlsx:없는시트!A1"), "1");
            filler.fill(template, new File(dir, "bad.xlsx"), out, null);
            fail("양식에 없는 시트가 통과됨");
        } catch (XlsxSecurityException e) {
            check(!new File(dir, "bad.xlsx").exists(), "실패 시 결과 파일 없음", "");
        }

        // 5. HTML 위치 표시
        File html = new File(dir, "template.html");
        new XlsxToHtmlConverter(converter).convert(template, html);
        String h = new String(Files.readAllBytes(html.toPath()), StandardCharsets.UTF_8);
        check(h.contains("data-loc=\"xlsx:결과!C2\"") && h.contains("data-loc=\"xlsx:결과!B2\""), "HTML data-loc", "");
    }

    // ================================================================== docx

    private void docx() throws Exception {
        File input = new File(dir, "input.docx");
        File template = new File(dir, "template.docx");
        writeDocx(input, new String[] {"평가서", "점수: 92"}, new String[][] {{"항목", "값"}, {"점수", "92.5"}, {"의견", "우수\t함"}});
        writeDocx(template, new String[] {"결과 보고서", "(점수 자리)"}, new String[][] {{"항목", "값"}, {"점수", ""}, {"의견", "기존 첫 줄"}});

        Map<String, FieldLocator> items = new LinkedHashMap<String, FieldLocator>();
        items.put("title", FieldLocator.parse("docx:para[1]"));
        items.put("score", FieldLocator.parse("docx:table[1]/row[2]/cell[2]"));
        items.put("note", FieldLocator.parse("docx:table[1]/row[3]/cell[2]"));
        items.put("none", FieldLocator.parse("docx:table[2]/row[1]/cell[1]"));
        DocumentValueReader reader = new DocumentValueReader(converter);
        Map<String, String> v = reader.read(input, items);
        expect(v, "title", "평가서");
        expect(v, "score", "92.5");
        expect(v, "note", "우수\t함\n둘째 줄");
        expect(v, "none", null);

        Map<FieldLocator, String> out = new LinkedHashMap<FieldLocator, String>();
        out.put(FieldLocator.parse("docx:para[2]"), "점수: " + v.get("score"));
        out.put(FieldLocator.parse("docx:table[1]/row[2]/cell[2]"), v.get("score"));
        out.put(FieldLocator.parse("docx:table[1]/row[3]/cell[2]"), "새 의견\n두 줄 <&>");
        OutputOptions opts = new OutputOptions().setReadOnly(true).setOwnerPassword("pw").setCreator("user02")
                .setCreatorSystem("평가시스템").setTraceId("REQ-0002");
        File result = new File(dir, "result.docx");
        new DocumentFiller(converter).fill(template, result, out, opts);

        Map<String, FieldLocator> back = new LinkedHashMap<String, FieldLocator>();
        back.put("p2", FieldLocator.parse("docx:para[2]"));
        back.put("score", FieldLocator.parse("docx:table[1]/row[2]/cell[2]"));
        back.put("note", FieldLocator.parse("docx:table[1]/row[3]/cell[2]"));
        Map<String, String> r = reader.read(result, back);
        expect(r, "p2", "점수: 92.5");
        expect(r, "score", "92.5");
        expect(r, "note", "새 의견\n두 줄 <&>");
        try (org.apache.poi.xwpf.usermodel.XWPFDocument d = new org.apache.poi.xwpf.usermodel.XWPFDocument(
                new java.io.FileInputStream(result))) {
            org.apache.poi.xwpf.usermodel.XWPFRun run = d.getParagraphs().get(1).getRuns().get(0);
            check(run.isBold() && "C00000".equalsIgnoreCase(run.getColor()), "docx 글자 서식 유지", "");
            check(d.getTables().get(0).getRow(2).getCell(1).getParagraphs().size() == 1, "docx 칸 문단 하나로", "");
            check(d.isEnforcedReadonlyProtection() && d.validateProtectionPassword("pw"), "docx 문서 보호", "");
        }
        ProvenanceInfo p = reader.readProvenance(result);
        check("user02".equals(p.getCreator()) && "REQ-0002".equals(p.getTraceId()), "docx 생성 이력", p.toString());

        try {
            out.clear();
            out.put(FieldLocator.parse("docx:para[99]"), "x");
            new DocumentFiller(converter).fill(template, new File(dir, "bad.docx"), out, null);
            fail("양식에 없는 문단이 통과됨");
        } catch (XlsxSecurityException e) {
            passed++;
        }

        File html = new File(dir, "template-docx.html");
        new DocxConverter(converter).toHtml(template, html);
        String h = new String(Files.readAllBytes(html.toPath()), StandardCharsets.UTF_8);
        check(h.contains("data-loc=\"docx:para[1]\"") && h.contains("data-loc=\"docx:table[1]/row[3]/cell[2]\""),
                "docx HTML data-loc", "");
    }

    /** 문단들(둘째 문단은 굵게·빨강) 뒤에 표 하나. 표 마지막 칸은 문단 두 개 */
    private static void writeDocx(File f, String[] paras, String[][] table) throws Exception {
        try (org.apache.poi.xwpf.usermodel.XWPFDocument d = new org.apache.poi.xwpf.usermodel.XWPFDocument()) {
            for (int i = 0; i < paras.length; i++) {
                org.apache.poi.xwpf.usermodel.XWPFRun r = d.createParagraph().createRun();
                r.setText(paras[i]);
                if (i == 1) {
                    r.setBold(true);
                    r.setColor("C00000");
                }
            }
            org.apache.poi.xwpf.usermodel.XWPFTable t = d.createTable(table.length, 2);
            for (int i = 0; i < table.length; i++) {
                for (int j = 0; j < 2; j++) {
                    org.apache.poi.xwpf.usermodel.XWPFTableCell c = t.getRow(i).getCell(j);
                    String[] parts = table[i][j].split("\\t", -1);
                    org.apache.poi.xwpf.usermodel.XWPFRun r = c.getParagraphs().get(0).createRun();
                    r.setText(parts[0]);
                    for (int k = 1; k < parts.length; k++) {
                        r.addTab();
                        r.setText(parts[k]);
                    }
                }
            }
            t.getRow(table.length - 1).getCell(1).addParagraph().createRun().setText("둘째 줄");
            try (OutputStream o = new FileOutputStream(f)) {
                d.write(o);
            }
        }
    }

    // ================================================================== pdf

    private void pdf() throws Exception {
        File input = new File(dir, "input.pdf");
        File template = new File(dir, "template.pdf");
        writePdf(input, "점수 91.5", "홍길동", true);
        writePdf(template, "", "", false);
        Map<String, FieldLocator> items = new LinkedHashMap<String, FieldLocator>();
        items.put("rect", FieldLocator.parse("pdf:page[1]/rect(60,90,200,30)"));
        items.put("name", FieldLocator.parse("pdf:field(name)"));
        items.put("ok", FieldLocator.parse("pdf:field(ok)"));
        items.put("nope", FieldLocator.parse("pdf:field(none)"));
        DocumentValueReader reader = new DocumentValueReader(converter);
        Map<String, String> v = reader.read(input, items);
        expect(v, "rect", "점수 91.5");
        expect(v, "name", "홍길동");
        expect(v, "ok", "TRUE");
        expect(v, "nope", null);

        // OCR 연결: 글자 없는 영역에서만 불림
        final int[] calls = {0};
        reader.setOcrProvider(new PdfOcrProvider() {
            @Override
            public String recognize(java.awt.image.BufferedImage img) {
                calls[0]++;
                return img.getWidth() > 0 ? "인식값" : null;
            }
        });
        Map<String, FieldLocator> blank = new LinkedHashMap<String, FieldLocator>();
        blank.put("r", FieldLocator.parse("pdf:page[1]/rect(300,500,100,40)"));
        blank.put("t", items.get("rect"));
        Map<String, String> ov = reader.read(input, blank);
        expect(ov, "r", "인식값");
        expect(ov, "t", "점수 91.5");
        check(calls[0] == 1, "OCR은 빈 영역에서만", "calls=" + calls[0]);
        reader.setOcrProvider(null);

        Map<FieldLocator, String> out = new LinkedHashMap<FieldLocator, String>();
        out.put(FieldLocator.parse("pdf:page[1]/rect(60,90,200,30)"), "결과 " + v.get("rect"));
        out.put(FieldLocator.parse("pdf:field(name)"), v.get("name"));
        out.put(FieldLocator.parse("pdf:field(ok)"), v.get("ok"));
        File result = new File(dir, "result.pdf");
        OutputOptions opts = new OutputOptions().setReadOnly(true).setNoPrint(true).setOwnerPassword("pw4")
                .setCreator("user04").setTraceId("REQ-0004");
        new DocumentFiller(converter).fill(template, result, out, opts);
        Map<String, String> r = reader.read(result, items);
        expect(r, "rect", "결과 점수 91.5");
        expect(r, "name", "홍길동");
        expect(r, "ok", "TRUE");
        ProvenanceInfo p = reader.readProvenance(result);
        check("user04".equals(p.getCreator()) && "REQ-0004".equals(p.getTraceId()), "pdf 생성 이력", p.toString());
        try (org.apache.pdfbox.pdmodel.PDDocument d = org.apache.pdfbox.pdmodel.PDDocument.load(result)) {
            org.apache.pdfbox.pdmodel.encryption.AccessPermission ap = d.getCurrentAccessPermission();
            check(d.isEncrypted() && !ap.canPrint() && !ap.canModify(), "pdf 인쇄·수정 금지", "");
        }
        // 보호된 산출물은 양식으로 거부
        rejectFill(result, "보호된 PDF 양식");

        // 평탄화
        File flat = new File(dir, "flat.pdf");
        new DocumentFiller(converter).fill(template, flat, out, new OutputOptions().setFlattenForm(true));
        try (org.apache.pdfbox.pdmodel.PDDocument d = org.apache.pdfbox.pdmodel.PDDocument.load(flat)) {
            org.apache.pdfbox.pdmodel.interactive.form.PDAcroForm f = d.getDocumentCatalog().getAcroForm();
            check(f == null || f.getFields().isEmpty(), "pdf 평탄화", "");
            String txt = new org.apache.pdfbox.text.PDFTextStripper().getText(d);
            check(txt.contains("홍길동"), "평탄화 후 값 표시", txt);
        }

        // 거부 샘플: 자바스크립트, 열기 암호, PDF 아님
        File js = new File(dir, "js.pdf");
        try (org.apache.pdfbox.pdmodel.PDDocument d = new org.apache.pdfbox.pdmodel.PDDocument()) {
            d.addPage(new org.apache.pdfbox.pdmodel.PDPage());
            d.getDocumentCatalog().setOpenAction(
                    new org.apache.pdfbox.pdmodel.interactive.action.PDActionJavaScript("app.alert(1)"));
            d.save(js);
        }
        rejectRead(js, "자바스크립트 PDF");
        File uri = new File(dir, "uri.pdf");
        try (org.apache.pdfbox.pdmodel.PDDocument d = new org.apache.pdfbox.pdmodel.PDDocument()) {
            d.addPage(new org.apache.pdfbox.pdmodel.PDPage());
            org.apache.pdfbox.pdmodel.interactive.action.PDActionURI a =
                    new org.apache.pdfbox.pdmodel.interactive.action.PDActionURI();
            a.setURI("http://example.invalid/");
            d.getDocumentCatalog().setOpenAction(a);
            d.save(uri);
        }
        rejectRead(uri, "열 때 URI PDF");
        File enc = new File(dir, "enc.pdf");
        try (org.apache.pdfbox.pdmodel.PDDocument d = new org.apache.pdfbox.pdmodel.PDDocument()) {
            d.addPage(new org.apache.pdfbox.pdmodel.PDPage());
            d.protect(new org.apache.pdfbox.pdmodel.encryption.StandardProtectionPolicy("o", "u",
                    new org.apache.pdfbox.pdmodel.encryption.AccessPermission()));
            d.save(enc);
        }
        rejectRead(enc, "열기 암호 PDF");
        File fake = new File(dir, "fake.pdf");
        Files.write(fake.toPath(), "hello".getBytes(StandardCharsets.UTF_8));
        rejectRead(fake, "PDF 아닌 파일");

        // HTML
        File html = new File(dir, "input-pdf.html");
        new PdfConverter(converter).toHtml(input, html);
        String h = new String(Files.readAllBytes(html.toPath()), StandardCharsets.UTF_8);
        check(h.contains("data-loc=\"pdf:field(name)\"") && h.contains("data-page=\"1\""), "pdf HTML 필드", "");
        java.util.regex.Matcher m = java.util.regex.Pattern
                .compile("data-loc=\"(pdf:page\\[1\\]/rect\\([^\"]*\\))\"[^>]*>점수").matcher(h);
        check(m.find(), "pdf HTML 글자 data-loc", "");
        if (m.find(0)) {
            Map<String, FieldLocator> one = new LinkedHashMap<String, FieldLocator>();
            one.put("x", FieldLocator.parse(m.group(1)));
            String back = reader.read(input, one).get("x");
            check(back != null && back.startsWith("점수"), "HTML 좌표로 다시 읽기", String.valueOf(back));
        }
    }

    private void rejectRead(File f, String what) throws Exception {
        Map<String, FieldLocator> items = new LinkedHashMap<String, FieldLocator>();
        items.put("a", FieldLocator.parse("pdf:page[1]/rect(0,0,10,10)"));
        try {
            new DocumentValueReader(converter).read(f, items);
            fail(what + "가 통과됨");
        } catch (XlsxSecurityException e) {
            passed++;
        }
    }

    private void rejectFill(File f, String what) throws Exception {
        Map<FieldLocator, String> v = new LinkedHashMap<FieldLocator, String>();
        v.put(FieldLocator.parse("pdf:field(name)"), "x");
        try {
            new DocumentFiller(converter).fill(f, new File(dir, "bad.pdf"), v, null);
            fail(what + "가 통과됨");
        } catch (XlsxSecurityException e) {
            passed++;
        }
    }

    /** A4 한 쪽: (60,100) 근처 글자, 글자 필드 name, 확인란 ok */
    private void writePdf(File f, String text, String name, boolean checked) throws Exception {
        try (org.apache.pdfbox.pdmodel.PDDocument d = new org.apache.pdfbox.pdmodel.PDDocument()) {
            org.apache.pdfbox.pdmodel.PDPage page =
                    new org.apache.pdfbox.pdmodel.PDPage(org.apache.pdfbox.pdmodel.common.PDRectangle.A4);
            d.addPage(page);
            org.apache.pdfbox.pdmodel.font.PDType0Font font = org.apache.pdfbox.pdmodel.font.PDType0Font.load(d,
                    new File("C:/Windows/Fonts/malgun.ttf"));
            float H = page.getMediaBox().getHeight();
            if (!text.isEmpty()) {
                try (org.apache.pdfbox.pdmodel.PDPageContentStream cs =
                        new org.apache.pdfbox.pdmodel.PDPageContentStream(d, page)) {
                    cs.beginText();
                    cs.setFont(font, 12);
                    cs.newLineAtOffset(62, H - 108);
                    cs.showText(text);
                    cs.endText();
                }
            }
            org.apache.pdfbox.pdmodel.interactive.form.PDAcroForm form =
                    new org.apache.pdfbox.pdmodel.interactive.form.PDAcroForm(d);
            d.getDocumentCatalog().setAcroForm(form);
            org.apache.pdfbox.pdmodel.PDResources dr = new org.apache.pdfbox.pdmodel.PDResources();
            dr.put(org.apache.pdfbox.cos.COSName.getPDFName("Helv"),
                    org.apache.pdfbox.pdmodel.font.PDType1Font.HELVETICA);
            form.setDefaultResources(dr);
            form.setDefaultAppearance("/Helv 0 Tf 0 g");
            org.apache.pdfbox.pdmodel.interactive.form.PDTextField tf =
                    new org.apache.pdfbox.pdmodel.interactive.form.PDTextField(form);
            tf.setPartialName("name");
            tf.setDefaultAppearance("/Helv 12 Tf 0 g");
            form.getFields().add(tf);
            org.apache.pdfbox.pdmodel.interactive.annotation.PDAnnotationWidget w = tf.getWidgets().get(0);
            w.setRectangle(new org.apache.pdfbox.pdmodel.common.PDRectangle(60, H - 200, 200, 24));
            w.setPage(page);
            page.getAnnotations().add(w);
            org.apache.pdfbox.pdmodel.interactive.form.PDCheckBox cb =
                    new org.apache.pdfbox.pdmodel.interactive.form.PDCheckBox(form);
            cb.setPartialName("ok");
            form.getFields().add(cb);
            org.apache.pdfbox.pdmodel.interactive.annotation.PDAnnotationWidget cw = cb.getWidgets().get(0);
            cw.setRectangle(new org.apache.pdfbox.pdmodel.common.PDRectangle(60, H - 240, 14, 14));
            cw.setPage(page);
            cw.setAppearanceState("Off");
            org.apache.pdfbox.cos.COSDictionary ap = new org.apache.pdfbox.cos.COSDictionary();
            org.apache.pdfbox.cos.COSDictionary n = new org.apache.pdfbox.cos.COSDictionary();
            n.setItem("Yes", new org.apache.pdfbox.pdmodel.common.PDStream(d).getCOSObject());
            n.setItem("Off", new org.apache.pdfbox.pdmodel.common.PDStream(d).getCOSObject());
            ap.setItem(org.apache.pdfbox.cos.COSName.N, n);
            cw.getCOSObject().setItem(org.apache.pdfbox.cos.COSName.AP, ap);
            page.getAnnotations().add(cw);
            if (!name.isEmpty()) {
                tf.setValue("x");   // Helvetica로 모양을 먼저 만든 뒤 한글은 PDFBox 기본 방식 대신 아래처럼
            }
            d.save(f);
        }
        if (!name.isEmpty() || checked) {
            Map<FieldLocator, String> v = new LinkedHashMap<FieldLocator, String>();
            v.put(FieldLocator.parse("pdf:field(name)"), name);
            v.put(FieldLocator.parse("pdf:field(ok)"), checked ? "TRUE" : "FALSE");
            File tmp = new File(dir, "pdf-tmp.pdf");
            new DocumentFiller(converter).fill(f, tmp, v, null);
            Files.move(tmp.toPath(), f.toPath(), java.nio.file.StandardCopyOption.REPLACE_EXISTING);
        }
    }

    // ================================================================== pptx

    private void pptx() throws Exception {
        File input = new File(dir, "input.pptx");
        File template = new File(dir, "template.pptx");
        int[] ids = writePptx(input, "점수 88", "88.5");
        writePptx(template, "점수 자리", "");
        String box = "pptx:slide[2]/shape[" + ids[0] + "]";
        String cell = "pptx:slide[2]/shape[" + ids[1] + "]/row[2]/cell[2]";

        Map<String, FieldLocator> items = new LinkedHashMap<String, FieldLocator>();
        items.put("box", FieldLocator.parse(box));
        items.put("cell", FieldLocator.parse(cell));
        items.put("none", FieldLocator.parse("pptx:slide[9]/shape[2]"));
        DocumentValueReader reader = new DocumentValueReader(converter);
        Map<String, String> v = reader.read(input, items);
        expect(v, "box", "점수 88");
        expect(v, "cell", "88.5");
        expect(v, "none", null);

        Map<FieldLocator, String> out = new LinkedHashMap<FieldLocator, String>();
        out.put(FieldLocator.parse(box), "결과: " + v.get("cell") + "\n둘째 문단");
        out.put(FieldLocator.parse(cell), v.get("cell"));
        File result = new File(dir, "result.pptx");
        OutputOptions opts = new OutputOptions().setReadOnly(true).setOwnerPassword("pw3").setCreator("user03").setTraceId("REQ-0003");
        new DocumentFiller(converter).fill(template, result, out, opts);

        Map<String, String> r = reader.read(result, items);
        expect(r, "box", "결과: 88.5\n둘째 문단");
        expect(r, "cell", "88.5");
        try (org.apache.poi.xslf.usermodel.XMLSlideShow ppt = new org.apache.poi.xslf.usermodel.XMLSlideShow(
                new java.io.FileInputStream(result))) {
            org.apache.poi.xslf.usermodel.XSLFTextShape t = PptxFields.find(ppt, FieldLocator.parse(box));
            org.apache.poi.xslf.usermodel.XSLFTextRun run = t.getTextParagraphs().get(0).getTextRuns().get(0);
            check(run.isBold() && run.getFontSize() != null && run.getFontSize() == 28.0, "pptx 글자 서식 유지", "");
        }
        String pres = zipEntry(result, "ppt/presentation.xml");
        check(pres.contains("modifyVerifier") && pres.contains("algorithmName=\"SHA-512\""), "pptx 쓰기 암호", "");
        ProvenanceInfo p = reader.readProvenance(result);
        check("user03".equals(p.getCreator()) && "REQ-0003".equals(p.getTraceId()), "pptx 생성 이력", p.toString());

        try {
            out.clear();
            out.put(FieldLocator.parse("pptx:slide[2]/shape[999]"), "x");
            new DocumentFiller(converter).fill(template, new File(dir, "bad.pptx"), out, null);
            fail("양식에 없는 도형이 통과됨");
        } catch (XlsxSecurityException e) {
            passed++;
        }

        File html = new File(dir, "template-pptx.html");
        new PptxConverter(converter).toHtml(result, html);
        String h = new String(Files.readAllBytes(html.toPath()), StandardCharsets.UTF_8);
        check(h.contains("data-loc=\"" + box + "\"") && h.contains("data-loc=\"" + cell + "\""), "pptx HTML data-loc", "");
        check(!h.contains("pptx:slide[1]/"), "pptx 숨긴 슬라이드는 출력 안 함", "");
    }

    /** 숨긴 1번 슬라이드 + 2번 슬라이드(굵은 28pt 글상자, 2×2 표). 돌려줌: {글상자 ID, 표 ID} */
    private static int[] writePptx(File f, String boxText, String cellText) throws Exception {
        try (org.apache.poi.xslf.usermodel.XMLSlideShow ppt = new org.apache.poi.xslf.usermodel.XMLSlideShow()) {
            org.apache.poi.xslf.usermodel.XSLFSlide hidden = ppt.createSlide();
            hidden.createTextBox().setText("숨김");
            hidden.setHidden(true);
            org.apache.poi.xslf.usermodel.XSLFSlide s = ppt.createSlide();
            org.apache.poi.xslf.usermodel.XSLFTextBox tb = s.createTextBox();
            tb.setAnchor(new java.awt.geom.Rectangle2D.Double(50, 50, 400, 80));
            org.apache.poi.xslf.usermodel.XSLFTextRun run = tb.addNewTextParagraph().addNewTextRun();
            run.setText(boxText);
            run.setBold(true);
            run.setFontSize(28.0);
            org.apache.poi.xslf.usermodel.XSLFTable t = s.createTable(2, 2);
            t.setAnchor(new java.awt.geom.Rectangle2D.Double(50, 200, 400, 80));
            t.setColumnWidth(0, 200);
            t.setColumnWidth(1, 200);
            t.getCell(0, 0).setText("항목");
            t.getCell(0, 1).setText("값");
            t.getCell(1, 0).setText("점수");
            t.getCell(1, 1).setText(cellText);
            try (OutputStream o = new FileOutputStream(f)) {
                ppt.write(o);
            }
            return new int[] {tb.getShapeId(), t.getShapeId()};
        }
    }

    /** 평가값 입력 파일: 숫자, 날짜, 글자, 논리, 수식, 코드 값 */
    private static void writeInput(File f) throws Exception {
        try (XSSFWorkbook wb = new XSSFWorkbook()) {
            XSSFSheet s = wb.createSheet("입력");
            s.createRow(0).createCell(0).setCellValue("점수");
            XSSFCell score = s.getRow(0).createCell(1);
            score.setCellValue(1234.5);
            XSSFCellStyle money = wb.createCellStyle();
            money.setDataFormat(wb.createDataFormat().getFormat("#,##0"));
            score.setCellStyle(money);   // 화면에는 1,235로 보이지만 값은 1234.5
            Calendar cal = Calendar.getInstance();
            cal.clear();
            cal.set(2026, Calendar.DECEMBER, 9);
            XSSFCell date = s.createRow(1).createCell(1);
            date.setCellValue(cal.getTime());
            XSSFCellStyle ds = wb.createCellStyle();
            ds.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));
            date.setCellStyle(ds);
            s.createRow(2).createCell(1).setCellValue("홍길동");
            s.createRow(3).createCell(1).setCellValue(true);
            XSSFCell sum = s.createRow(4).createCell(1);
            sum.setCellFormula("B1+100.1");
            wb.getCreationHelper().createFormulaEvaluator().evaluateFormulaCell(sum);
            s.createRow(5).createCell(1).setCellValue("007");
            try (OutputStream o = new FileOutputStream(f)) {
                wb.write(o);
            }
        }
    }

    /** 양식: 숫자 서식, 날짜 서식, 텍스트 형식 셀, 채우기 색이 있는 셀 */
    private static void writeTemplate(File f) throws Exception {
        try (XSSFWorkbook wb = new XSSFWorkbook()) {
            XSSFSheet s = wb.createSheet("결과");
            wb.createSheet("입력값");
            String[] labels = {"항목", "점수", "날짜", "이름", "코드", "코드2", "비율", "잘못된 날짜", "지울 칸"};
            for (int r = 0; r < labels.length; r++) {
                s.createRow(r).createCell(1).setCellValue(labels[r]);
            }
            style(wb, s, 1, "#,##0.0");
            style(wb, s, 2, "yyyy\"년\" m\"월\" d\"일\"");
            style(wb, s, 5, "@");
            style(wb, s, 6, "0%");
            XSSFCell old = s.getRow(8).createCell(2);
            old.setCellValue("이전 값");
            XSSFCellStyle fill = wb.createCellStyle();
            fill.setFillForegroundColor(org.apache.poi.ss.usermodel.IndexedColors.LIGHT_YELLOW.getIndex());
            fill.setFillPattern(org.apache.poi.ss.usermodel.FillPatternType.SOLID_FOREGROUND);
            old.setCellStyle(fill);
            try (OutputStream o = new FileOutputStream(f)) {
                wb.write(o);
            }
        }
    }

    private static void style(XSSFWorkbook wb, XSSFSheet s, int row, String fmt) {
        XSSFCellStyle st = wb.createCellStyle();
        st.setDataFormat(wb.createDataFormat().getFormat(fmt));
        s.getRow(row).createCell(2).setCellStyle(st);
    }

    /** zip 항목 글자 */
    private static String zipEntry(File f, String name) throws Exception {
        try (java.util.zip.ZipFile z = new java.util.zip.ZipFile(f)) {
            java.util.zip.ZipEntry e = z.getEntry(name);
            try (java.io.InputStream in = z.getInputStream(e)) {
                java.io.ByteArrayOutputStream b = new java.io.ByteArrayOutputStream();
                byte[] buf = new byte[8192];
                int n;
                while ((n = in.read(buf)) > 0) {
                    b.write(buf, 0, n);
                }
                return new String(b.toByteArray(), StandardCharsets.UTF_8);
            }
        }
    }

    // ================================================================== 결과

    private void expect(Map<String, String> v, String key, String want) {
        String got = v.get(key);
        check(v.containsKey(key) && (want == null ? got == null : want.equals(got)), "추출 " + key, "값=" + got);
    }

    private void check(boolean ok, String what, String detail) {
        if (ok) {
            passed++;
        } else {
            fail(what + (detail.isEmpty() ? "" : " [" + detail + "]"));
        }
    }

    private void fail(String what) {
        failures.add("채우기: " + what);
        System.out.println("[실패] 채우기: " + what);
    }
}
