package com.samsung.docgen;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Enumeration;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;
import java.util.zip.ZipOutputStream;

import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFHyperlink;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.core.XlsxSecurityException;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * 샘플 xlsx를 PDF로 변환해 결과를 확인하는 개발용 실행기입니다. (배포 jar에는 포함되지 않음)
 *
 * <ul>
 * <li>자동 생성 샘플: 기본 서식 샘플(변환 성공해야 함)과 보안 샘플(거부 또는 무력화되어야 함)</li>
 * <li>samples/ 폴더의 xlsx: 변환 성공해야 함</li>
 * <li>samples/security/ 폴더의 xlsx: 거부(XlsxSecurityException) 또는 무력화(제거 항목 기록)되어야 함</li>
 * <li>PowerPoint: 자동 생성 pptx·보안 샘플과 samples/ 폴더의 pptx (PptxCheck)</li>
 * <li>Word: 자동 생성 docx·보안 샘플과 samples/ 폴더의 docx (DocxCheck)</li>
 * <li>값 추출·양식 채우기·산출물 보호·생성 이력 (FillCheck)</li>
 * </ul>
 *
 * 결과 PDF는 target/sample-output/ 에 저장됩니다. 하나라도 기대와 다르면 종료 코드 1을 반환합니다.
 *
 * 사용법: SampleRunner [샘플 폴더(기본 samples)] [출력 폴더(기본 target/sample-output)]
 */
public class SampleRunner {

    private static final String BASIC_FORMULA = "SUM(1,2)";

    /** 글꼴 검색 시 PDFBox가 남기는 경고(지원하지 않는 cmap 등)를 숨김. 참조를 유지해야 설정이 사라지지 않음 */
    private static final java.util.logging.Logger FONTBOX_LOG = java.util.logging.Logger.getLogger("org.apache.fontbox");

    static {
        FONTBOX_LOG.setLevel(java.util.logging.Level.SEVERE);
    }

    private int passed;
    private final List<String> failures = new ArrayList<String>();

    /** 샘플 생성 → 성공해야 할 파일 변환 → 거부되어야 할 파일 확인 → 편집·HTML·pptx·docx 확인 → 실패가 있으면 종료 코드 1 */
    public static void main(String[] args) throws Exception {
        File samplesDir = new File(args.length > 0 ? args[0] : "samples");
        File outDir = new File(args.length > 1 ? args[1] : "target/sample-output");
        File genDir = new File(outDir, "generated");
        mkdirs(genDir);

        System.out.println("글꼴 폴더 검색 중...");
        XlsxToPdfConverter converter = new XlsxToPdfConverter();
        System.out.println("기본 글꼴: " + converter.getDefaultFontFamily());

        SampleRunner runner = new SampleRunner();

        System.out.println();
        System.out.println("== 자동 생성 샘플 ==");
        File basic = new File(genDir, "basic.xlsx");
        writeBasicSample(basic);
        runner.expectSuccess(converter, basic, outDir);
        List<File> securitySamples = writeSecuritySamples(basic, genDir);
        for (File f : securitySamples) {
            runner.expectBlocked(converter, f, outDir);
        }

        System.out.println();
        System.out.println("== 편집기 (XlsxEditor) ==");
        EditorCheck editor = EditorCheck.run(basic, outDir, converter);
        runner.passed += editor.passed();
        runner.failures.addAll(editor.failures());

        System.out.println();
        System.out.println("== " + samplesDir.getPath() + " ==");
        File[] normal = listXlsx(samplesDir);
        File[] security = listXlsx(new File(samplesDir, "security"));
        if (normal.length == 0 && security.length == 0) {
            System.out.println("(샘플 없음)");
        }
        for (File f : normal) {
            runner.expectSuccess(converter, f, outDir);
        }
        for (File f : security) {
            runner.expectBlocked(converter, f, new File(outDir, "security"));
        }

        System.out.println();
        System.out.println("== HTML 변환 (XlsxToHtmlConverter, HtmlToXlsxConverter) ==");
        List<File> roundTrip = new ArrayList<File>();
        roundTrip.add(basic);
        roundTrip.addAll(HtmlCheck.existing(new File(outDir, "edited.xlsx")));
        roundTrip.addAll(Arrays.asList(normal));
        List<File> blocked = new ArrayList<File>(securitySamples);
        blocked.addAll(Arrays.asList(security));
        HtmlCheck html = HtmlCheck.run(roundTrip, blocked, converter, outDir);
        runner.passed += html.passed();
        runner.failures.addAll(html.failures());

        System.out.println();
        System.out.println("== PowerPoint 변환 (PptxConverter) ==");
        PptxCheck ppt = PptxCheck.run(listByExtension(samplesDir, ".pptx"), converter, outDir);
        runner.passed += ppt.passed();
        runner.failures.addAll(ppt.failures());

        System.out.println();
        System.out.println("== Word 문서 변환 (DocxConverter) ==");
        DocxCheck word = DocxCheck.run(listByExtension(samplesDir, ".docx"), converter, outDir);
        runner.passed += word.passed();
        runner.failures.addAll(word.failures());

        System.out.println();
        System.out.println("== 값 추출·양식 채우기 (DocumentValueReader, DocumentFiller) ==");
        FillCheck fill = FillCheck.run(converter, outDir);
        runner.passed += fill.passed();
        runner.failures.addAll(fill.failures());

        System.out.println();
        System.out.println("결과: 통과 " + runner.passed + "건, 실패 " + runner.failures.size() + "건");
        for (String s : runner.failures) {
            System.out.println("  실패: " + s);
        }
        System.out.println("출력 폴더: " + outDir.getAbsolutePath());
        System.exit(runner.failures.isEmpty() ? 0 : 1);
    }

    // ---------------------------------------------------------------- 판정

    /** 변환이 성공해야 하는 파일 */
    private void expectSuccess(XlsxToPdfConverter converter, File xlsx, File outDir) {
        mkdirs(outDir);
        File pdf = new File(outDir, baseName(xlsx) + ".pdf");
        long start = System.currentTimeMillis();
        try {
            ConversionReport report = converter.convert(xlsx, pdf);
            long ms = System.currentTimeMillis() - start;
            System.out.println("[통과] " + xlsx.getName() + " -> " + report.getPageCount() + "쪽, " + ms + "ms");
            printDetails(report);
            passed++;
        } catch (Exception e) {
            System.out.println("[실패] " + xlsx.getName() + " 변환 실패: " + e);
            failures.add(xlsx.getName() + " (" + e.getMessage() + ")");
        }
    }

    /** 보안 검사나 제한으로 거부되어야 하는 파일 */
    private void expectBlocked(XlsxToPdfConverter converter, File xlsx, File outDir) {
        mkdirs(outDir);
        File pdf = new File(outDir, baseName(xlsx) + ".pdf");
        try {
            ConversionReport report = converter.convert(xlsx, pdf);
            if (report.getRemovedItems().isEmpty()) {
                System.out.println("[실패] " + xlsx.getName() + " 거부되지 않았고 제거 항목도 없음");
                failures.add(xlsx.getName() + " (보안 샘플이 그대로 변환됨)");
            } else {
                System.out.println("[통과] " + xlsx.getName() + " 무력화 후 변환: " + report.getRemovedItems());
                passed++;
            }
        } catch (XlsxSecurityException e) {
            System.out.println("[통과] " + xlsx.getName() + " 거부: " + e.getMessage());
            passed++;
        } catch (Exception e) {
            System.out.println("[실패] " + xlsx.getName() + " 보안 예외가 아닌 오류: " + e);
            failures.add(xlsx.getName() + " (예상하지 못한 예외 " + e.getClass().getSimpleName() + ")");
        }
    }

    private static void printDetails(ConversionReport report) {
        for (String s : report.getRemovedItems()) {
            System.out.println("       제거: " + s);
        }
        for (String s : report.getWarnings()) {
            System.out.println("       경고: " + s);
        }
    }

    // ---------------------------------------------------------------- 샘플 생성

    /** 한글·병합·테두리·채우기·숫자 형식·수식·하이퍼링크가 들어간 기본 샘플 */
    private static void writeBasicSample(File target) throws IOException {
        XSSFWorkbook wb = new XSSFWorkbook();
        try {
            XSSFSheet sheet = wb.createSheet("기본");

            Font bold = wb.createFont();
            bold.setFontName("맑은 고딕");
            bold.setBold(true);
            bold.setFontHeightInPoints((short) 14);

            CellStyle title = wb.createCellStyle();
            title.setFont(bold);
            title.setAlignment(HorizontalAlignment.CENTER);

            CellStyle header = wb.createCellStyle();
            header.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
            header.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            setThinBorders(header);

            CellStyle number = wb.createCellStyle();
            number.setDataFormat(wb.createDataFormat().getFormat("#,##0"));
            setThinBorders(number);

            CellStyle text = wb.createCellStyle();
            setThinBorders(text);

            Row r0 = sheet.createRow(0);
            r0.createCell(0).setCellValue("견적서 샘플");
            r0.getCell(0).setCellStyle(title);
            sheet.addMergedRegion(new CellRangeAddress(0, 0, 0, 3));

            String[] heads = { "품목", "수량", "단가", "금액" };
            Row r1 = sheet.createRow(2);
            for (int i = 0; i < heads.length; i++) {
                Cell c = r1.createCell(i);
                c.setCellValue(heads[i]);
                c.setCellStyle(header);
            }
            String[] items = { "사과", "배", "감귤 (제주)", "한자 漢字 · 기호 ★" };
            for (int i = 0; i < items.length; i++) {
                Row r = sheet.createRow(3 + i);
                Cell name = r.createCell(0);
                name.setCellValue(items[i]);
                name.setCellStyle(text);
                Cell qty = r.createCell(1);
                qty.setCellValue((i + 1) * 3);
                qty.setCellStyle(number);
                Cell price = r.createCell(2);
                price.setCellValue(1500 + i * 1250);
                price.setCellStyle(number);
                Cell amount = r.createCell(3);
                amount.setCellFormula("B" + (4 + i) + "*C" + (4 + i));
                amount.setCellStyle(number);
            }
            Row sum = sheet.createRow(3 + items.length);
            sum.createCell(2).setCellValue("합계");
            Cell total = sum.createCell(3);
            total.setCellFormula("SUM(D4:D" + (3 + items.length) + ")");
            total.setCellStyle(number);

            // 보안 샘플에서 위험 함수로 바꿔 쓸 자리
            Row f = sheet.createRow(10);
            f.createCell(0).setCellValue("수식");
            f.createCell(1).setCellFormula(BASIC_FORMULA);

            Row link = sheet.createRow(11);
            Cell lc = link.createCell(0);
            lc.setCellValue("https 링크");
            XSSFHyperlink h = wb.getCreationHelper().createHyperlink(HyperlinkType.URL);
            h.setAddress("https://example.com/");
            lc.setHyperlink(h);

            for (int i = 0; i < 4; i++) {
                sheet.setColumnWidth(i, 18 * 256);
            }
            wb.getCreationHelper().createFormulaEvaluator().evaluateAll();
            writeWorkbook(wb, target);
        } finally {
            wb.close();
        }
    }

    /** 기본 샘플을 변형해 보안 샘플들을 만듭니다. */
    private static List<File> writeSecuritySamples(File basic, File dir) throws IOException {
        List<File> out = new ArrayList<File>();

        File notZip = new File(dir, "sec-not-zip.xlsx");
        Files.write(notZip.toPath(), "이것은 ZIP이 아닙니다".getBytes(StandardCharsets.UTF_8));
        out.add(notZip);

        // XXE: 공유 문자열 XML에 DOCTYPE/외부 개체 선언 삽입
        Map<String, String> xxe = new LinkedHashMap<String, String>();
        xxe.put("xl/sharedStrings.xml", "<!DOCTYPE sst [<!ENTITY xxe SYSTEM \"file:///C:/Windows/win.ini\">]>");
        out.add(rewrite(basic, new File(dir, "sec-xxe.xlsx"), new XmlPrefixer(xxe), null));

        // 외부 접근 함수
        out.add(rewrite(basic, new File(dir, "sec-webservice.xlsx"),
                new Replacer("xl/worksheets/sheet1.xml", BASIC_FORMULA,
                        "_xlfn.WEBSERVICE(\"http://example.com/\")"), null));

        // 외부 통합 문서 참조 수식
        out.add(rewrite(basic, new File(dir, "sec-external-ref.xlsx"),
                new Replacer("xl/worksheets/sheet1.xml", BASIC_FORMULA, "[1]Sheet1!A1"), null));

        // 경로 조작 항목명
        Map<String, byte[]> slip = new LinkedHashMap<String, byte[]>();
        slip.put("../../evil.xml", "<x/>".getBytes(StandardCharsets.UTF_8));
        out.add(rewrite(basic, new File(dir, "sec-zip-slip.xlsx"), null, slip));

        // 매크로 (vbaProject)
        Map<String, byte[]> vba = new LinkedHashMap<String, byte[]>();
        vba.put("xl/vbaProject.bin", new byte[] { 0, 1, 2, 3 });
        out.add(rewrite(basic, new File(dir, "sec-macro.xlsx"),
                new Replacer("[Content_Types].xml", "</Types>",
                        "<Override PartName=\"/xl/vbaProject.bin\""
                                + " ContentType=\"application/vnd.ms-office.vbaProject\"/></Types>"), vba));

        // file:// 하이퍼링크 → 무력화되어야 함
        File fileLink = new File(dir, "sec-file-link.xlsx");
        XSSFWorkbook wb = new XSSFWorkbook();
        try {
            Cell c = wb.createSheet("링크").createRow(0).createCell(0);
            c.setCellValue("로컬 파일 링크");
            XSSFHyperlink h = wb.getCreationHelper().createHyperlink(HyperlinkType.FILE);
            h.setAddress("file:///C:/Windows/win.ini");
            c.setHyperlink(h);
            writeWorkbook(wb, fileLink);
        } finally {
            wb.close();
        }
        out.add(fileLink);

        return out;
    }

    // ---------------------------------------------------------------- ZIP 변형 도우미

    interface EntryTransformer {
        /** null이면 원본 유지 */
        byte[] transform(String name, byte[] data);
    }

    /** zip 항목 하나의 글자를 바꿔 넣음 (보안 샘플 생성용) */
    static final class Replacer implements EntryTransformer {
        private final String entry;
        private final String from;
        private final String to;

        Replacer(String entry, String from, String to) {
            this.entry = entry;
            this.from = from;
            this.to = to;
        }

        @Override
        public byte[] transform(String name, byte[] data) {
            if (!name.equals(entry)) {
                return null;
            }
            String s = new String(data, StandardCharsets.UTF_8);
            if (!s.contains(from)) {
                throw new IllegalStateException(entry + "에서 '" + from + "'을(를) 찾을 수 없습니다.");
            }
            return s.replace(from, to).getBytes(StandardCharsets.UTF_8);
        }
    }

    /** XML 선언 바로 뒤(없으면 맨 앞)에 문자열을 끼워 넣습니다. */
    static final class XmlPrefixer implements EntryTransformer {
        private final Map<String, String> inserts;

        XmlPrefixer(Map<String, String> inserts) {
            this.inserts = inserts;
        }

        @Override
        public byte[] transform(String name, byte[] data) {
            String insert = inserts.get(name);
            if (insert == null) {
                return null;
            }
            String s = new String(data, StandardCharsets.UTF_8);
            int pos = s.startsWith("<?xml") ? s.indexOf("?>") + 2 : 0;
            return (s.substring(0, pos) + insert + s.substring(pos)).getBytes(StandardCharsets.UTF_8);
        }
    }

    /** zip 파일을 항목별로 변형해 새 파일로 씀 (extraEntries는 추가 항목) */
    static File rewrite(File source, File target, EntryTransformer transformer,
            Map<String, byte[]> extraEntries) throws IOException {
        ZipFile zip = new ZipFile(source);
        try {
            OutputStream fos = new FileOutputStream(target);
            try {
                ZipOutputStream zos = new ZipOutputStream(fos);
                Enumeration<? extends ZipEntry> en = zip.entries();
                while (en.hasMoreElements()) {
                    ZipEntry e = en.nextElement();
                    byte[] data = readAll(zip.getInputStream(e));
                    byte[] changed = transformer == null ? null : transformer.transform(e.getName(), data);
                    zos.putNextEntry(new ZipEntry(e.getName()));
                    zos.write(changed != null ? changed : data);
                    zos.closeEntry();
                }
                if (extraEntries != null) {
                    for (Map.Entry<String, byte[]> x : extraEntries.entrySet()) {
                        zos.putNextEntry(new ZipEntry(x.getKey()));
                        zos.write(x.getValue());
                        zos.closeEntry();
                    }
                }
                zos.finish();
            } finally {
                fos.close();
            }
        } finally {
            zip.close();
        }
        return target;
    }

    // ---------------------------------------------------------------- 기타

    private static void setThinBorders(CellStyle s) {
        s.setBorderTop(BorderStyle.THIN);
        s.setBorderBottom(BorderStyle.THIN);
        s.setBorderLeft(BorderStyle.THIN);
        s.setBorderRight(BorderStyle.THIN);
    }

    private static void writeWorkbook(XSSFWorkbook wb, File target) throws IOException {
        OutputStream os = new FileOutputStream(target);
        try {
            wb.write(os);
        } finally {
            os.close();
        }
    }

    /** 스트림 전체 읽기 */
    private static byte[] readAll(InputStream in) throws IOException {
        try {
            ByteArrayOutputStream bos = new ByteArrayOutputStream();
            byte[] buf = new byte[8192];
            int n;
            while ((n = in.read(buf)) > 0) {
                bos.write(buf, 0, n);
            }
            return bos.toByteArray();
        } finally {
            in.close();
        }
    }

    /** 폴더에서 확장자가 맞는 파일들 (이름 순) */
    static File[] listByExtension(File dir, final String ext) {
        File[] files = dir.listFiles(new java.io.FileFilter() {
            @Override
            public boolean accept(File f) {
                return f.isFile() && f.getName().toLowerCase(java.util.Locale.ROOT).endsWith(ext)
                        && !f.getName().startsWith("~$");
            }
        });
        if (files == null) {
            return new File[0];
        }
        Arrays.sort(files);
        return files;
    }

    /** 폴더의 xlsx 파일들 */
    private static File[] listXlsx(File dir) {
        File[] files = dir.listFiles(new java.io.FileFilter() {
            @Override
            public boolean accept(File f) {
                return f.isFile() && f.getName().toLowerCase(java.util.Locale.ROOT).endsWith(".xlsx")
                        && !f.getName().startsWith("~$");
            }
        });
        if (files == null) {
            return new File[0];
        }
        Arrays.sort(files);
        return files;
    }

    private static String baseName(File f) {
        String n = f.getName();
        int dot = n.lastIndexOf('.');
        return dot > 0 ? n.substring(0, dot) : n;
    }

    private static void mkdirs(File dir) {
        if (!dir.isDirectory() && !dir.mkdirs()) {
            throw new IllegalStateException("폴더를 만들 수 없습니다: " + dir);
        }
    }
}
