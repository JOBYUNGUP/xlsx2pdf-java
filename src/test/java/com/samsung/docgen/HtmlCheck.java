package com.samsung.docgen;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.convert.html.HtmlToXlsxConverter;
import com.samsung.docgen.convert.html.XlsxToHtmlConverter;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.core.XlsxSecurityException;

/**
 * HTML 변환 확인 (SampleRunner에서 호출).
 *
 * <ul>
 * <li>xlsx → HTML → xlsx: 보이는 셀의 값·수식·표시 형식·병합·열 너비, PDF 쪽 수가 원본과 같은지</li>
 * <li>일반 HTML 표: 병합·숫자·날짜·줄바꿈·링크·그림</li>
 * <li>위험한 HTML: 깊은 중첩·외부 개체·스크립트 링크·위험 수식·외부 그림</li>
 * <li>보안 샘플은 HTML 변환에서도 거부·무력화</li>
 * </ul>
 */
final class HtmlCheck {

    private final List<String> failures = new ArrayList<String>();
    private int passed;
    private final XlsxToPdfConverter converter;
    private final XlsxToHtmlConverter toHtml;
    private final HtmlToXlsxConverter toXlsx;
    private final File dir;

    private HtmlCheck(XlsxToPdfConverter converter, File outDir) {
        this.converter = converter;
        this.toHtml = new XlsxToHtmlConverter(converter);
        this.toXlsx = new HtmlToXlsxConverter(converter);
        this.dir = new File(outDir, "html");
        dir.mkdirs();
    }

    /** 왕복 확인 대상과 거부되어야 하는 샘플로 HTML 변환 전체 확인 */
    static HtmlCheck run(List<File> roundTrip, List<File> security, XlsxToPdfConverter converter, File outDir)
            throws Exception {
        HtmlCheck c = new HtmlCheck(converter, outDir);
        for (File f : roundTrip) {
            c.roundTrip(f);
        }
        c.generalTable();
        c.hostile();
        for (File f : security) {
            c.blocked(f);
        }
        System.out.println("HTML 확인: 통과 " + c.passed + "건, 실패 " + c.failures.size() + "건");
        return c;
    }

    int passed() {
        return passed;
    }

    List<String> failures() {
        return failures;
    }

    // ---------------------------------------------------------------- xlsx → HTML → xlsx

    /** xlsx → HTML → xlsx 왕복 후 값·형식·쪽 수가 원본과 같은지 */
    private void roundTrip(File xlsx) {
        String name = xlsx.getName().replaceAll("\\.xlsx$", "");
        File html = new File(dir, name + ".html");
        File back = new File(dir, name + ".2.xlsx");
        try {
            toHtml.convert(xlsx, html);
            ConversionReport r = toXlsx.convert(html, back);
            List<String> diffs = compare(xlsx, back);
            int p1 = converter.convert(xlsx, new File(dir, name + ".1.pdf")).getPageCount();
            int p2 = converter.convert(back, new File(dir, name + ".2.pdf")).getPageCount();
            if (p1 != p2) {
                diffs.add("PDF 쪽 수 " + p1 + " vs " + p2);
            }
            check(diffs.isEmpty(), "왕복 변환 " + xlsx.getName() + " (HTML " + html.length() + "바이트, 경고 "
                    + r.getWarnings().size() + "건)", diffs.isEmpty() ? "" : diffs.toString());
        } catch (Exception e) {
            check(false, "왕복 변환 " + xlsx.getName(), e.toString());
        }
    }

    /** 숨기지 않은 시트·행·열의 셀 비교 (숨긴 행·열의 내용은 HTML에 없음) */
    private static List<String> compare(File a, File b) throws Exception {
        List<String> diffs = new ArrayList<String>();
        try (XSSFWorkbook wa = new XSSFWorkbook(a); XSSFWorkbook wb = new XSSFWorkbook(b)) {
            for (int s = 0; s < wa.getNumberOfSheets(); s++) {
                if (wa.isSheetHidden(s) || wa.isSheetVeryHidden(s)) {
                    continue;
                }
                XSSFSheet sa = wa.getSheetAt(s);
                XSSFSheet sb = wb.getSheet(sa.getSheetName());
                if (sb == null) {
                    diffs.add("시트 없음: " + sa.getSheetName());
                    continue;
                }
                for (int r = 0; r <= sa.getLastRowNum(); r++) {
                    XSSFRow ra = sa.getRow(r);
                    if (ra == null || ra.getZeroHeight()) {
                        continue;
                    }
                    for (int c = 0; c < ra.getLastCellNum(); c++) {
                        if (sa.isColumnHidden(c)) {
                            continue;
                        }
                        String x = describe(ra.getCell(c));
                        XSSFRow rb = sb.getRow(r);
                        String y = describe(rb == null ? null : rb.getCell(c));
                        if (!x.equals(y) && diffs.size() < 10) {
                            diffs.add(sa.getSheetName() + "!" + new CellRangeAddress(r, r, c, c).formatAsString()
                                    + " " + x + " vs " + y);
                        }
                    }
                }
                for (int c = 0; c < 30; c++) {
                    if (!sa.isColumnHidden(c) && sa.getColumnWidth(c) != sb.getColumnWidth(c) && diffs.size() < 10) {
                        diffs.add(sa.getSheetName() + " 열 " + c + " 너비 " + sa.getColumnWidth(c) + " vs "
                                + sb.getColumnWidth(c));
                    }
                }
                if (sa.getNumMergedRegions() != sb.getNumMergedRegions()) {
                    diffs.add(sa.getSheetName() + " 병합 수 " + sa.getNumMergedRegions() + " vs "
                            + sb.getNumMergedRegions());
                }
            }
        }
        return diffs;
    }

    /** 비교용 셀 요약 (종류, 값, 표시 형식) */
    private static String describe(XSSFCell c) {
        if (c == null) {
            return "";
        }
        CellType t = c.getCellType();
        String v;
        switch (t) {
            case NUMERIC:
                v = "N" + c.getNumericCellValue();
                break;
            case STRING:
                v = c.getStringCellValue().isEmpty() ? "" : "S" + c.getStringCellValue();
                break;
            case BOOLEAN:
                v = "B" + c.getBooleanCellValue();
                break;
            case FORMULA:
                v = "F" + c.getCellFormula();
                break;
            case ERROR:
                v = "E" + c.getErrorCellString();
                break;
            default:
                v = "";
        }
        String f = c.getCellStyle().getDataFormatString();
        return v.isEmpty() ? "" : v + (f == null || "General".equals(f) ? "" : " fmt=" + f);
    }

    // ---------------------------------------------------------------- 일반 HTML

    /** 일반 HTML 표(병합, 머리글, CSS)를 xlsx로 바꿔 확인 */
    private void generalTable() {
        String html = "<!DOCTYPE html><html><head><meta charset=\"utf-8\"><style>"
                + ".t td,.t th{border:1px solid #333} .n{text-align:right} th{background:#DDEBF7}</style></head><body>"
                + "<table class=\"t\"><caption>제목</caption>"
                + "<tr><th rowspan=\"2\">지역</th><th colspan=\"2\">상반기</th></tr><tr><th>1분기<th>2분기</tr>"
                + "<tr><td>서울</td><td class=\"n\">1,000</td><td>12.5%</td></tr>"
                + "<tr><td>날짜</td><td>2024-03-15</td><td>첫 줄<br>둘째 줄</td></tr>"
                + "<tr><td><a href=\"https://example.com/\">링크</a></td><td>0012</td><td>TRUE</td></tr>"
                + "<tr><td><img src=\"https://example.com/x.png\"></td><td></td><td></td></tr>"
                + "</table></body></html>";
        List<String> warnings = new ArrayList<String>();
        try (XSSFWorkbook wb = convertHtml(html, "general", warnings)) {
            check(wb.getAllPictures().isEmpty() && warnings.toString().contains("외부 그림"), "일반 HTML 외부 그림 주소 무시",
                    warnings.toString());
            XSSFSheet s = wb.getSheetAt(0);
            check(s.getNumMergedRegions() == 3, "일반 HTML 병합 (제목 1 + 머리글 2)", "" + s.getNumMergedRegions());
            XSSFCell n = s.getRow(3).getCell(1);
            check(n.getCellType() == CellType.NUMERIC && n.getNumericCellValue() == 1000, "일반 HTML 숫자 1,000",
                    describe(n));
            XSSFCell p = s.getRow(3).getCell(2);
            check(p.getCellType() == CellType.NUMERIC && Math.abs(p.getNumericCellValue() - 0.125) < 1e-12,
                    "일반 HTML 백분율", describe(p));
            XSSFCell d = s.getRow(4).getCell(1);
            check(d.getCellType() == CellType.NUMERIC && d.getNumericCellValue() == 45366, "일반 HTML 날짜",
                    describe(d));
            XSSFCell br = s.getRow(4).getCell(2);
            check("첫 줄\n둘째 줄".equals(br.getStringCellValue()) && br.getCellStyle().getWrapText(),
                    "일반 HTML 줄바꿈", describe(br));
            XSSFCell link = s.getRow(5).getCell(0);
            check(link.getHyperlink() != null && "https://example.com/".equals(link.getHyperlink().getAddress()),
                    "일반 HTML 링크", describe(link));
            check("0012".equals(s.getRow(5).getCell(1).getStringCellValue()), "일반 HTML 앞자리 0 유지",
                    describe(s.getRow(5).getCell(1)));
            check(s.getRow(5).getCell(2).getBooleanCellValue(), "일반 HTML 논리값", describe(s.getRow(5).getCell(2)));
        } catch (Exception e) {
            check(false, "일반 HTML 변환", e.toString());
        }
    }

    // ---------------------------------------------------------------- 위험한 HTML

    /** 위험한 HTML: 깊은 중첩은 제한, XXE 조각·위험 수식·외부 참조·위험 링크·외부 그림은 무시되는지 */
    private void hostile() {
        StringBuilder deep = new StringBuilder();
        for (int i = 0; i < 3000; i++) {
            deep.append("<div>");
        }
        expectLimit("깊은 중첩", deep.toString());

        String own = "<html><head><meta name=\"generator\" content=\"xlsx2html\">"
                + "<meta name=\"xlsx-font\" content=\"맑은 고딕;11\"></head><body>";
        String html = own + "<section class=\"xb\" data-name=\"S\""
                + " data-ps=\"&lt;!DOCTYPE x [&lt;!ENTITY e SYSTEM &quot;file:///c:/windows/win.ini&quot;&gt;]&gt;"
                + "&lt;xml-fragment&gt;&amp;e;&lt;/xml-fragment&gt;\""
                + " data-pm=\"&lt;xml-fragment left=&quot;abc&quot;/&gt;\" data-pa=\"A1,INDIRECT(1)\">"
                + "<div class=\"xp\"><table><tr data-r=\"0\">"
                + "<td data-f=\"=WEBSERVICE(&quot;http://example.com&quot;)\" data-v=\"1\">1</td>"
                + "<td data-f=\"=[1]Sheet1!A1\" data-v=\"2\">2</td>"
                + "<td data-f=\"=SUM(1,2)\" data-v=\"3\">3</td>"
                + "<td><a href=\"javascript:alert(1)\">a</a></td>"
                + "<td><a href=\"file:///c:/windows/win.ini\">b</a></td>"
                + "<td><img src=\"https://example.com/x.png\"></td>"
                + "</tr></table></div></section></body></html>";
        try {
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            ConversionReport r = toXlsx.convert(new ByteArrayInputStream(html.getBytes(StandardCharsets.UTF_8)), out);
            Files.write(new File(dir, "hostile.xlsx").toPath(), out.toByteArray());
            try (XSSFWorkbook wb = new XSSFWorkbook(new ByteArrayInputStream(out.toByteArray()))) {
                XSSFSheet s = wb.getSheetAt(0);
                XSSFRow row = s.getRow(0);
                check(row.getCell(0).getCellType() == CellType.NUMERIC && row.getCell(1).getCellType() == CellType.NUMERIC,
                        "위험 수식·외부 참조는 값만", describe(row.getCell(0)) + ", " + describe(row.getCell(1)));
                check(row.getCell(2).getCellType() == CellType.FORMULA, "안전한 수식 유지", describe(row.getCell(2)));
                check(row.getCell(3).getHyperlink() == null && row.getCell(4).getHyperlink() == null,
                        "javascript:·file: 링크 제외", "");
                check(!s.getCTWorksheet().isSetPageSetup() && wb.getPrintArea(0) == null,
                        "DOCTYPE·잘못된 인쇄 설정 무시", "");
                check(s.getCTWorksheet().getPageMargins() == null || s.getCTWorksheet().getPageMargins().validate(),
                        "잘못된 여백 무시", "");
                check(wb.getAllPictures().isEmpty(), "셀 안 그림 무시 (이 모듈 HTML)", "");
            }
        } catch (Exception e) {
            check(false, "위험한 HTML 변환", e.toString());
        }
    }

    private void expectLimit(String label, String html) {
        try {
            toXlsx.convert(new ByteArrayInputStream(html.getBytes(StandardCharsets.UTF_8)), new ByteArrayOutputStream());
            check(false, label + " 거부", "거부되지 않음");
        } catch (ConversionLimitException e) {
            check(true, label + " 거부: " + e.getMessage(), "");
        } catch (Exception e) {
            check(false, label + " 거부", "예상하지 못한 예외 " + e);
        }
    }

    // ---------------------------------------------------------------- 보안 샘플 (xlsx → HTML)

    /** 거부되어야 하는 xlsx가 HTML 변환에서도 거부되는지 */
    private void blocked(File xlsx) {
        File html = new File(dir, xlsx.getName() + ".html");
        try {
            ConversionReport r = toHtml.convert(xlsx, html);
            check(!r.getRemovedItems().isEmpty(), "HTML 변환 보안 " + xlsx.getName() + " 무력화 "
                    + r.getRemovedItems(), "거부되지 않았고 제거 항목도 없음");
        } catch (XlsxSecurityException e) {
            check(true, "HTML 변환 보안 " + xlsx.getName() + " 거부", "");
        } catch (Exception e) {
            check(false, "HTML 변환 보안 " + xlsx.getName(), "예상하지 못한 예외 " + e);
        }
    }

    // ---------------------------------------------------------------- 공통

    private XSSFWorkbook convertHtml(String html, String name, List<String> warnings) throws IOException {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        ConversionReport r = toXlsx.convert(new ByteArrayInputStream(html.getBytes(StandardCharsets.UTF_8)), out);
        warnings.addAll(r.getWarnings());
        Files.write(new File(dir, name + ".xlsx").toPath(), out.toByteArray());
        return new XSSFWorkbook(new ByteArrayInputStream(out.toByteArray()));
    }

    private void check(boolean ok, String label, String detail) {
        if (ok) {
            System.out.println("[통과] " + label);
            passed++;
        } else {
            System.out.println("[실패] " + label + (detail.isEmpty() ? "" : ": " + detail));
            failures.add(label + (detail.isEmpty() ? "" : " (" + detail + ")"));
        }
    }

    static List<File> existing(File... files) {
        List<File> out = new ArrayList<File>();
        for (File f : Arrays.asList(files)) {
            if (f.isFile()) {
                out.add(f);
            }
        }
        return out;
    }
}
