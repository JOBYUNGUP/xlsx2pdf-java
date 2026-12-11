package com.samsung.docgen;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import com.samsung.docgen.convert.xlsx.CellValues;
import com.samsung.docgen.render.pdf.Colors;
import com.samsung.docgen.core.ConversionReport;

/**
 * 개발용: 표시 형식 결과를 Excel과 비교합니다.
 *
 * 1) FormatProbe make probe.xlsx          : 형식 × 값 시험 파일 생성
 * 2) format-probe.ps1 probe.xlsx excel.tsv : Excel이 보여 주는 글자(Range.Text) 저장
 * 3) FormatProbe compare probe.xlsx excel.tsv : 우리 결과와 비교 (다르면 종료 코드 1)
 */
public final class FormatProbe {

    /** 사용자 형식 문자열 */
    static final String[] FORMATS = {
        "General", "0", "0.00", "#,##0", "#,##0.00", "0%", "0.00%", "0.00E+00", "##0.0E+0", "# ?/?", "# ??/??",
        "?/?", "0 ?/8", "#,##0;[Red]-#,##0", "#,##0_);(#,##0)", "#,##0_);[Red](#,##0)", "#,##0.0,,", "0.00,\"K\"",
        "[Blue][>100]0;[Red][<0]0;0", "[>=1000000]0.0,,\"M\";[>=1000]0.0,\"K\";0", "000-0000", "0;-0;\"영\"",
        ";;;", "@", "@\"님\"", "\"₩\"#,##0", "[$₩-412]#,##0", "\\#,##0", "_-* #,##0_-;-* #,##0_-;_-* \"-\"_-;_-@_-",
        "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)", "0.0", "0.000", "#,##0.000", "+0;-0;0", "0.00\" kg\"",
        "yyyy-mm-dd", "yy-mm-dd", "yyyy/mm/dd", "yyyy.mm.dd", "m/d/yy", "d-mmm-yy", "d-mmm", "mmm-yy", "mmm", "mmmm",
        "mmmmm", "ddd", "dddd", "aaa", "aaaa", "yyyy\"년\" m\"월\" d\"일\"", "yyyy\"년\" m\"월\" d\"일\" aaaa",
        "h:mm", "h:mm:ss", "hh:mm:ss", "h:mm AM/PM", "h:mm:ss AM/PM", "AM/PM h:mm", "[$-412]AM/PM h:mm",
        "[$-412]h:mm AM/PM", "[$-409]h:mm AM/PM", "[$-412]mmmm", "[$-409]mmmm", "[$-412]dddd", "[$-409]dddd",
        "[h]:mm:ss", "[mm]:ss", "mm:ss", "mm:ss.0", "m/d/yy h:mm", "yyyy-mm-dd h:mm:ss", "yyyy-mm-dd hh:mm",
        "h\"시\" mm\"분\"", "\"오늘은 \"dddd", "[DBNum1]General", "[DBNum2]General", "[DBNum4]General",
        "[DBNum1][$-412]General", "0.00_ ", "#,##0_ ", "#,##0_ ;[Red]-#,##0 ", "0_);[Red](0)", "#,##0.00\" 원\"",
        "General\" 개\"", "0.0%", "# ##0", "00000", "#.##", "#,###", "0.##", "#", "[Red]General", "0.00;[Red]0.00",
        // 2차: 조건 구역, DBNum, am/pm, 텍스트 구역, 기타
        "[<0]0;0", "[<=-1]0;0", "[>5]0;0", "[>5]0;[>0]0;0", "[<5]0;[<0]0;0", "[=1]0;[=-1]0;0", "[<-100]0;[<0]0.0;0",
        "[<0]\"neg\"0;\"pos\"0", "[>=100]\"big \"0;0", "[<100]0;\"x\"0", "[>0]0;[<0]-0;0",
        "[DBNum4][$-412]#,##0", "[DBNum4]0", "[DBNum3]General", "[DBNum1]0", "[DBNum2]#,##0", "[DBNum3]0",
        "[DBNum4][$-412]General\"원\"", "\"일금 \"[DBNum4]General\"원정\"",
        "h:mm am/pm", "h:mm A/P", "h:mm a/p", "h AM/PM", "mmmmm", "[$-412]mmmmm", "[$-412]mmm", "[$-412]ddd",
        "yyy", "y", "e", "ee", "d", "dd", "m", "mm", "h", "hh", "s", "ss", "[s]", "[m]", "[hh]:mm", "ss.00", "s.000",
        "General;General;General;\"[\"@\"]\"", "0;-0;0;@\" 님\"", "@@", "\"텍스트:\"@", "0;-0;0;[Red]@", "0.00;;",
        ";;;@", "0;0", "[$USD] 0", "[$€-2] #,##0.00", "#,##0 \"원\"", "0.0E+0", "0E+0", "##0.00E+00",
        "#?.??", "??.??", "0.0??", "???", "0 ??/??", "# ???/???", "# ?/2", "# ?/10", "# ?/100", "0/4",
        "#,##0,", "0,", "#,", "0.0,,,", "#,##0.00,\"천\"", "0 0 0", "(0)", "0-", "-0", "0.0-", "[Red]-0",
    };

    /** 기본 제공 형식 번호 (numFmt 정의 없이 번호만 사용) */
    static final int[] BUILTIN = new int[59];

    static {
        for (int i = 0; i < BUILTIN.length; i++) {
            BUILTIN[i] = i;
        }
    }

    static final double[] VALUES = {
        0, 1, -1, 0.5, 1234.5678, -1234.5678, 0.004, 123456789012.0, 1500000, 45321.75, 45658.0416666667, 1.25E-7,
        -0.4, 100, 99.999, 1.2345678E-7, 0.000123456789, 12345678901.0, 1234567890.123, -12345678901.0,
        0.30000000000000004, 1.0 / 3, -2.0 / 3, 1E-10, 1.5E-10, 99999999999.0, 123456.123456789, 1E15, 1E100, -1E-20,
        0.999, 59.5, 60, 61, 2958465, 2958466, 0.99999999, 1.0E-11, 12.5, -12.5, 0.5E-4,
    };

    /** 문자열 값 (텍스트 구역 시험) */
    static final String[] TEXTS = {"가나", ""};

    private FormatProbe() {
    }

    /** 명령: make / compare / printgrid (사용법은 클래스 주석) */
    public static void main(String[] args) throws Exception {
        if (args.length >= 2 && args[0].equals("make")) {
            int from = args.length >= 4 ? Integer.parseInt(args[2]) : 0;
            int to = args.length >= 4 ? Integer.parseInt(args[3]) : FORMATS.length;
            make(new File(args[1]), from, to);
        } else if (args.length >= 4 && args[0].equals("printgrid")) {
            // printgrid 폴더 글꼴 크기,크기,...
            String[] ss = args[3].split(",");
            double[] sizes = new double[ss.length];
            for (int i = 0; i < ss.length; i++) {
                sizes[i] = Double.parseDouble(ss[i]);
            }
            printGrid(new File(args[1]), new String[] {args[2]}, sizes);
        } else if (args.length >= 2 && args[0].equals("printgrid")) {
            printGrid(new File(args[1]));
        } else if (args.length >= 3 && args[0].equals("cols")) {
            cols(new File(args[1]), args[2]);
        } else if (args.length >= 2 && args[0].equals("align")) {
            align(new File(args[1]));
        } else if (args.length >= 2 && args[0].equals("visual")) {
            visual(new File(args[1]));
        } else if (args.length >= 3 && args[0].equals("compare")) {
            System.exit(compare(new File(args[1]), new File(args[2])) ? 0 : 1);
        } else {
            System.out.println("사용법: FormatProbe make probe.xlsx | compare probe.xlsx excel.tsv");
            System.exit(2);
        }
    }

    /** 눈으로 비교할 시트: 채움(*), 여백(_), ###, 색, 조건 */
    static void visual(File out) throws Exception {
        String[] f = {
            "_-* #,##0_-;-* #,##0_-;_-* \"-\"_-;_-@_-", "_-\"₩\"* #,##0_-;\\-\"₩\"* #,##0_-;_-\"₩\"* \"-\"_-;_-@_-",
            "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)", "#,##0_);[Red](#,##0)", "0*.", "*-0", "@*.",
            "yyyy-mm-dd", "[Blue][>100]0;[Red][<0]0;0", "0.00E+00", "# ?/?", "[DBNum4][$-412]General",
        };
        Object[] v = {1234567.0, -1234.0, 0.0, "가나", -5.0, 123456789.0, 150.0, 0.5};
        XSSFWorkbook wb = new XSSFWorkbook();
        XSSFSheet sh = wb.createSheet("표시");
        sh.setColumnWidth(0, 34 * 256);
        for (int c = 0; c < v.length; c++) {
            sh.setColumnWidth(c + 1, 14 * 256);
        }
        for (int r = 0; r < f.length; r++) {
            XSSFRow row = sh.createRow(r);
            row.createCell(0).setCellValue(f[r]);
            XSSFCellStyle st = wb.createCellStyle();
            st.setDataFormat(wb.createDataFormat().getFormat(f[r]));
            for (int c = 0; c < v.length; c++) {
                XSSFCell cell = row.createCell(c + 1);
                if (v[c] instanceof String) {
                    cell.setCellValue((String) v[c]);
                } else {
                    cell.setCellValue((Double) v[c]);
                }
                cell.setCellStyle(st);
            }
        }
        try (OutputStream os = new FileOutputStream(out)) {
            wb.write(os);
        }
        wb.close();
    }

    static final String[] PG_FONTS = {"Calibri", "맑은 고딕", "Arial", "굴림", "돋움", "바탕", "Times New Roman", "Tahoma",
        "Verdana", "궁서"};
    static final double[] PG_SIZES = {9, 10, 11, 12, 14, 20};

    /** 글꼴·크기별 인쇄 격자 측정 파일: 열 A~C 너비 1, 10, 30자, 행 높이 15, 30, 60pt, 기본 높이 행 */
    static void printGrid(File dir) throws Exception {
        printGrid(dir, PG_FONTS, PG_SIZES);
    }

    /** 글꼴 × 크기별 테두리 격자 xlsx를 만듦 (Excel 인쇄 결과와 칸 크기 비교용) */
    static void printGrid(File dir, String[] fonts, double[] sizes) throws Exception {
        dir.mkdirs();
        int k = 0;
        for (String font : fonts) {
            for (double size : sizes) {
                XSSFWorkbook wb = new XSSFWorkbook();
                org.apache.poi.xssf.usermodel.XSSFFont f0 = wb.getFontAt(0);
                f0.setFontName(font);
                f0.setFontHeight(size);
                f0.setScheme(org.apache.poi.ss.usermodel.FontScheme.NONE);
                XSSFSheet sh = wb.createSheet("격자");
                XSSFCellStyle st = wb.createCellStyle();
                st.setBorderLeft(org.apache.poi.ss.usermodel.BorderStyle.THIN);
                st.setBorderRight(org.apache.poi.ss.usermodel.BorderStyle.THIN);
                st.setBorderTop(org.apache.poi.ss.usermodel.BorderStyle.THIN);
                st.setBorderBottom(org.apache.poi.ss.usermodel.BorderStyle.THIN);
                double[] w = {1, 10, 30};
                for (int c = 0; c < w.length; c++) {
                    sh.setColumnWidth(c, (int) Math.round(w[c] * 256));
                }
                float[] hs = {15f, 30f, 60f, -1f};
                for (int r = 0; r < hs.length; r++) {
                    XSSFRow row = sh.createRow(r);
                    if (hs[r] > 0) {
                        row.setHeightInPoints(hs[r]);
                    }
                    for (int c = 0; c < w.length; c++) {
                        row.createCell(c).setCellStyle(st);
                    }
                }
                String name = String.format("%02d_%s_%s.xlsx", k++, font.replace(" ", ""), size);
                try (OutputStream os = new FileOutputStream(new File(dir, name))) {
                    wb.write(os);
                }
                wb.close();
            }
        }
    }

    /** 열 너비·행 높이 인쇄 비교용: 테두리 있는 셀 (font: 글꼴 이름, "theme"이면 테마 글꼴) */
    static void cols(File out, String font) throws Exception {
        XSSFWorkbook wb = new XSSFWorkbook();
        org.apache.poi.xssf.usermodel.XSSFFont f0 = wb.getFontAt(0);
        if (!font.equals("theme")) {
            f0.setFontName(font);
            f0.setScheme(org.apache.poi.ss.usermodel.FontScheme.NONE);
        }
        XSSFSheet sh = wb.createSheet("열");
        double[] w = {2, 5, 8.43, 10, 16, 25, 1, 40};
        XSSFCellStyle st = wb.createCellStyle();
        st.setBorderLeft(org.apache.poi.ss.usermodel.BorderStyle.THIN);
        st.setBorderRight(org.apache.poi.ss.usermodel.BorderStyle.THIN);
        st.setBorderTop(org.apache.poi.ss.usermodel.BorderStyle.THIN);
        st.setBorderBottom(org.apache.poi.ss.usermodel.BorderStyle.THIN);
        for (int c = 0; c < w.length; c++) {
            sh.setColumnWidth(c, (int) Math.round(w[c] * 256));
        }
        float[] hs = {15f, 30f, 7.5f, 60f, 16.5f};
        for (int r = 0; r < hs.length; r++) {
            XSSFRow row = sh.createRow(r);
            row.setHeightInPoints(hs[r]);
            for (int c = 0; c < w.length; c++) {
                row.createCell(c).setCellStyle(st);
            }
        }
        try (OutputStream os = new FileOutputStream(out)) {
            wb.write(os);
        }
        wb.close();
    }

    /** 맞춤·회전·줄 간격 비교용 시트 */
    static void align(File out) throws Exception {
        XSSFWorkbook wb = new XSSFWorkbook();
        XSSFSheet sh = wb.createSheet("맞춤");
        for (int c = 0; c < 8; c++) {
            sh.setColumnWidth(c, 16 * 256);
        }
        String[] texts = {"가나다", "ab cd", "가나다라마바사아자차카타파하 가나다라", "Excel 123 wrap text here", "X"};
        // 1행: 균등 분할
        XSSFRow r0 = sh.createRow(0);
        r0.setHeightInPoints(30);
        XSSFRow r1 = sh.createRow(1);
        r1.setHeightInPoints(60);
        for (int i = 0; i < texts.length; i++) {
            XSSFCellStyle st = wb.createCellStyle();
            st.setAlignment(org.apache.poi.ss.usermodel.HorizontalAlignment.DISTRIBUTED);
            r0.createCell(i).setCellValue(texts[i]);
            r0.getCell(i).setCellStyle(st);
            XSSFCellStyle st2 = wb.createCellStyle();
            st2.setWrapText(true);
            st2.setVerticalAlignment(org.apache.poi.ss.usermodel.VerticalAlignment.TOP);
            r1.createCell(i).setCellValue(texts[i]);
            r1.getCell(i).setCellStyle(st2);
        }
        // 3행: 회전 (일반 맞춤), 숫자와 글자
        XSSFRow r2 = sh.createRow(2);
        r2.setHeightInPoints(80);
        int[] rot = {45, 90, 135, 180, 255, 30, 255};
        for (int i = 0; i < rot.length; i++) {
            XSSFCellStyle st = wb.createCellStyle();
            st.setRotation((short) (rot[i] > 90 && rot[i] != 255 ? 90 - rot[i] : rot[i]));
            if (i == 5) {
                r2.createCell(i).setCellValue(12345);
            } else {
                r2.createCell(i).setCellValue(i == 6 ? "AB가" : "회전 Text");
            }
            r2.getCell(i).setCellStyle(st);
        }
        // 4행: 회전 + 가운데/위
        XSSFRow r3 = sh.createRow(3);
        r3.setHeightInPoints(80);
        for (int i = 0; i < 4; i++) {
            XSSFCellStyle st = wb.createCellStyle();
            st.setRotation((short) (i % 2 == 0 ? 45 : -45));
            st.setAlignment(i < 2 ? org.apache.poi.ss.usermodel.HorizontalAlignment.CENTER
                    : org.apache.poi.ss.usermodel.HorizontalAlignment.RIGHT);
            st.setVerticalAlignment(i < 2 ? org.apache.poi.ss.usermodel.VerticalAlignment.CENTER
                    : org.apache.poi.ss.usermodel.VerticalAlignment.TOP);
            r3.createCell(i).setCellValue("각도 45");
            r3.getCell(i).setCellStyle(st);
        }
        // 5행: 줄바꿈 글자가 행보다 높을 때 세로 맞춤별 위치
        XSSFRow r4 = sh.createRow(4);
        r4.setHeightInPoints(30);
        org.apache.poi.ss.usermodel.VerticalAlignment[] va = org.apache.poi.ss.usermodel.VerticalAlignment.values();
        for (int i = 0; i < va.length; i++) {
            XSSFCellStyle st = wb.createCellStyle();
            st.setWrapText(true);
            st.setVerticalAlignment(va[i]);
            r4.createCell(i).setCellValue("1줄 " + va[i] + "\n2줄\n3줄\n4줄");
            r4.getCell(i).setCellStyle(st);
        }
        try (OutputStream os = new FileOutputStream(out)) {
            wb.write(os);
        }
        wb.close();
    }

    /** 형식 × 값 시험 파일 생성 (FORMATS[from..to)) */
    static void make(File out, int from, int to) throws Exception {
        XSSFWorkbook wb = new XSSFWorkbook();
        XSSFSheet sh = wb.createSheet("형식");
        sh.setColumnWidth(0, 40 * 256);
        for (int c = 0; c < VALUES.length + TEXTS.length; c++) {
            sh.setColumnWidth(c + 1, 60 * 256);
        }
        int r = 0;
        XSSFRow head = sh.createRow(r++);
        head.createCell(0).setCellValue("형식");
        for (int c = 0; c < VALUES.length; c++) {
            head.createCell(c + 1).setCellValue(VALUES[c]);
        }
        for (int t = 0; t < TEXTS.length; t++) {
            head.createCell(VALUES.length + 1 + t).setCellValue("text:" + TEXTS[t]);
        }
        for (int fi = from; fi < to && fi < FORMATS.length; fi++) {
            String f = FORMATS[fi];
            XSSFCellStyle st = wb.createCellStyle();
            st.setDataFormat(wb.createDataFormat().getFormat(f));
            row(sh, r++, f, st);
        }
        for (int id : BUILTIN) {
            XSSFCellStyle st = wb.createCellStyle();
            st.setDataFormat((short) id);
            row(sh, r++, "#" + id, st);
        }
        try (OutputStream os = new FileOutputStream(out)) {
            wb.write(os);
        }
        wb.close();
        System.out.println(out + ": " + (r - 1) + "개 형식 × " + VALUES.length + "개 값");
    }

    /** 시험 행 하나 (형식 이름 + 숫자 값 셀들 + 글자 값 셀들) */
    private static void row(XSSFSheet sh, int r, String label, XSSFCellStyle st) {
        XSSFRow row = sh.createRow(r);
        row.createCell(0).setCellValue(label);
        for (int c = 0; c < VALUES.length; c++) {
            XSSFCell cell = row.createCell(c + 1);
            cell.setCellValue(VALUES[c]);
            cell.setCellStyle(st);
        }
        for (int t = 0; t < TEXTS.length; t++) {
            XSSFCell cell = row.createCell(VALUES.length + 1 + t);
            cell.setCellValue(TEXTS[t]);
            cell.setCellStyle(st);
        }
    }

    /** Excel 표시와 같은지: 채움 문자는 Excel이 열 너비만큼 반복, 열보다 긴 값은 Excel이 #으로 표시 */
    static boolean same(String excel, CellValues.Content c) {
        boolean allHash = excel.length() > 0 && excel.replace("#", "").isEmpty();
        if (c.hashes) {
            return allHash;
        }
        String ours = c.text();
        if (allHash && ours.length() > 40) {
            return true; // 열 너비(60자) 초과
        }
        if (c.fillAt >= 0) {
            String left = ours.substring(0, c.fillAt);
            String right = ours.substring(c.fillAt);
            if (!excel.startsWith(left) || !excel.endsWith(right) || excel.length() < left.length() + right.length()) {
                return false;
            }
            String mid = excel.substring(left.length(), excel.length() - right.length());
            return mid.replace(String.valueOf(c.fillChar), "").isEmpty();
        }
        return excel.equals(ours);
    }

    private static String header(XSSFCell c) {
        return c.getCellType() == org.apache.poi.ss.usermodel.CellType.STRING ? c.getStringCellValue()
                : Double.toString(c.getNumericCellValue());
    }

    /** Excel이 보여 준 글자(tsv)와 CellValues 표시 결과를 비교해 다른 것을 출력 (모두 같으면 true) */
    static boolean compare(File xlsx, File tsv) throws Exception {
        List<String> lines = Files.readAllLines(tsv.toPath(), StandardCharsets.UTF_8);
        int fails = 0;
        int total = 0;
        try (InputStream in = new FileInputStream(xlsx); XSSFWorkbook wb = new XSSFWorkbook(in)) {
            CellValues values = new CellValues(wb, Locale.KOREA, new Colors(wb), new ConversionReport(null));
            XSSFSheet sh = wb.getSheetAt(0);
            List<String> report = new ArrayList<String>();
            for (String line : lines) {
                if (line.isEmpty()) {
                    continue;
                }
                String[] p = line.split("\t", -1);
                if (p[0].equals("F")) {
                    continue; // Excel이 알려 준 형식 문자열 (기본 형식 번호 확인용)
                }
                int r = Integer.parseInt(p[0]);
                int c = Integer.parseInt(p[1]);
                String excel = p[2];
                XSSFCell cell = sh.getRow(r).getCell(c);
                CellValues.Content content = values.content(cell);
                String ours = content.text();
                total++;
                if (!same(excel, content)) {
                    fails++;
                    report.add(String.format("%-40s %-14s Excel=[%s] 우리=[%s]%s", sh.getRow(r).getCell(0).getStringCellValue(),
                            header(sh.getRow(0).getCell(c)), excel.replaceAll(" {6,}", " ~ "), ours,
                            content.hashes ? " (###)" : content.fillAt >= 0 ? " (채움@" + content.fillAt + ")" : ""));
                }
            }
            for (String s : report) {
                System.out.println(s);
            }
        }
        System.out.println("표시 형식 비교: " + (total - fails) + "/" + total + " 일치");
        return fails == 0;
    }
}
