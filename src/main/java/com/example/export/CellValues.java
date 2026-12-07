package com.example.export;

import java.awt.Color;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import org.apache.poi.ss.formula.eval.ErrorEval;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.CellValue;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.FormulaError;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFFormulaEvaluator;
import org.apache.poi.xssf.usermodel.XSSFRichTextString;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/**
 * 셀 값 → 표시 문자열.
 * 수식은 Excel이 저장한 계산값을 사용하고, 계산값이 없는 경우(프로그램으로 만든 파일)에만 POI로 계산합니다.
 */
final class CellValues {

    enum Kind { EMPTY, TEXT, NUMBER, BOOLEAN, ERROR }

    /** 표시할 내용 */
    static final class Content {
        Kind kind = Kind.EMPTY;
        /** 글자 묶음 (서식 있는 텍스트는 여러 개) */
        final List<Run> runs = new ArrayList<Run>();
        double number;
        boolean general;
        String format;
        int formatIndex;
        /** 표시 형식의 [빨강] 등 색 */
        Color formatColor;

        String text() {
            StringBuilder sb = new StringBuilder();
            for (Run r : runs) {
                sb.append(r.text);
            }
            return sb.toString();
        }
    }

    static final class Run {
        final String text;
        final TextStyle style; // null이면 셀 글꼴

        Run(String text, TextStyle style) {
            this.text = text;
            this.style = style;
        }
    }

    private static final Pattern COLOR = Pattern.compile(
            "\\[(Black|Blue|Cyan|Green|Magenta|Red|White|Yellow|검정|파랑|녹청|녹색|자홍|빨강|흰색|노랑|Color\\s*(\\d+))\\]",
            Pattern.CASE_INSENSITIVE);

    private final XSSFWorkbook wb;
    private final DataFormatter formatter;
    private final Locale locale;
    private final XSSFFormulaEvaluator evaluator;
    private final Colors colors;
    private final boolean use1904;
    private final boolean korean;
    private final ConversionReport report;

    CellValues(XSSFWorkbook wb, Locale locale, Colors colors, ConversionReport report) {
        this.wb = wb;
        this.formatter = new DataFormatter(locale);
        this.locale = locale;
        this.evaluator = wb.getCreationHelper().createFormulaEvaluator();
        this.evaluator.setIgnoreMissingWorkbooks(true);
        this.colors = colors;
        this.use1904 = wb.isDate1904();
        this.korean = "ko".equals(locale.getLanguage());
        this.report = report;
    }

    XSSFFormulaEvaluator evaluator() {
        return evaluator;
    }

    Content content(XSSFCell cell) {
        Content c = new Content();
        if (cell == null) {
            return c;
        }
        XSSFCellStyle style = cell.getCellStyle();
        c.formatIndex = style.getDataFormat();
        c.format = formatString(style);
        CellType type = cell.getCellType();

        if (type == CellType.FORMULA) {
            if (hasCachedValue(cell)) {
                type = cell.getCachedFormulaResultType();
            } else {
                CellValue v = evaluate(cell);
                return fromEvaluated(c, v, cell);
            }
        }
        switch (type) {
            case NUMERIC:
                return number(c, cell.getNumericCellValue());
            case STRING:
                c.kind = Kind.TEXT;
                if (cell.getCellType() == CellType.FORMULA) {
                    text(c, cell.getStringCellValue());
                } else {
                    richText(c, cell.getRichStringCellValue());
                }
                textFormatColor(c);
                return c;
            case BOOLEAN:
                c.kind = Kind.BOOLEAN;
                c.runs.add(new Run(cell.getBooleanCellValue() ? "TRUE" : "FALSE", null));
                return c;
            case ERROR:
                c.kind = Kind.ERROR;
                c.runs.add(new Run(errorText(cell.getErrorCellValue()), null));
                return c;
            default:
                return c;
        }
    }

    /** 숫자 값 (조건부 서식 계산용). 숫자가 아니면 null */
    Double numericValue(XSSFCell cell) {
        if (cell == null) {
            return null;
        }
        CellType type = cell.getCellType();
        if (type == CellType.FORMULA) {
            if (hasCachedValue(cell)) {
                type = cell.getCachedFormulaResultType();
            } else {
                CellValue v = evaluate(cell);
                return v != null && v.getCellType() == CellType.NUMERIC ? v.getNumberValue() : null;
            }
        }
        return type == CellType.NUMERIC ? cell.getNumericCellValue() : null;
    }

    /** 저장된 계산값이 있는지 (빈 <v/>는 계산값 없음으로 봄. 문자열 결과는 빈 값도 유효) */
    private static boolean hasCachedValue(XSSFCell cell) {
        org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCell ct = cell.getCTCell();
        if (!ct.isSetV()) {
            return false;
        }
        String v = ct.getV();
        return (v != null && !v.isEmpty()) || ct.getT() == org.openxmlformats.schemas.spreadsheetml.x2006.main.STCellType.STR;
    }

    private final java.util.Map<XSSFCell, CellValue> evaluated = new java.util.IdentityHashMap<XSSFCell, CellValue>();

    private CellValue evaluate(XSSFCell cell) {
        if (evaluated.containsKey(cell)) {
            return evaluated.get(cell);
        }
        CellValue v = evaluate0(cell);
        evaluated.put(cell, v);
        return v;
    }

    private CellValue evaluate0(XSSFCell cell) {
        try {
            return evaluator.evaluate(cell);
        } catch (RuntimeException | StackOverflowError e) {
            report.warn("계산할 수 없는 수식: " + cell.getSheet().getSheetName() + "!" + cell.getReference());
            return null;
        }
    }

    private Content fromEvaluated(Content c, CellValue v, XSSFCell cell) {
        if (v == null) {
            return c;
        }
        switch (v.getCellType()) {
            case NUMERIC:
                return number(c, v.getNumberValue());
            case STRING:
                c.kind = Kind.TEXT;
                text(c, v.getStringValue());
                textFormatColor(c);
                return c;
            case BOOLEAN:
                c.kind = Kind.BOOLEAN;
                c.runs.add(new Run(v.getBooleanValue() ? "TRUE" : "FALSE", null));
                return c;
            case ERROR:
                c.kind = Kind.ERROR;
                c.runs.add(new Run(errorText((byte) v.getErrorValue()), null));
                return c;
            default:
                return c;
        }
    }

    private Content number(Content c, double value) {
        c.kind = Kind.NUMBER;
        c.number = value;
        c.general = c.format == null || "General".equalsIgnoreCase(c.format) || c.format.isEmpty();
        c.runs.add(new Run(formatNumber(value, c.formatIndex, c.format), null));
        c.formatColor = sectionColor(c.format, value, false);
        return c;
    }

    String formatNumber(double value, int index, String format) {
        // POI가 날짜로 인식하지 못하는 형식(따옴표 안 한글 등)은 날짜 형식기로 직접 처리
        if (format != null && looksLikeDate(format) && !DateUtil.isADateFormat(index, format)
                && DateUtil.isValidExcelDate(value)) {
            try {
                java.util.Date d = DateUtil.getJavaDate(value, use1904);
                return org.apache.poi.ss.format.CellFormat.getInstance(locale, format).apply(d).text;
            } catch (RuntimeException e) {
                // 아래 일반 처리
            }
        }
        try {
            String s = formatter.formatRawCellContents(value, index, format, use1904);
            return s == null ? "" : s;
        } catch (RuntimeException e) {
            return Double.toString(value);
        }
    }

    /** 표시 형식 문자열 (한국어 환경의 기본 날짜 형식 보정 포함) */
    String formatString(XSSFCellStyle style) {
        int id = style.getDataFormat();
        if (korean) {
            if (id == 14) {
                return "yyyy-mm-dd";
            }
            if (id == 22) {
                return "yyyy-mm-dd h:mm";
            }
        }
        String f = style.getDataFormatString();
        return f == null ? "General" : localize(f);
    }

    /** 따옴표·대괄호·이스케이프를 뺀 뒤 날짜/시간 기호가 있는지 */
    static boolean looksLikeDate(String format) {
        String f = sections(format)[0];
        StringBuilder sb = new StringBuilder();
        boolean quote = false;
        boolean bracket = false;
        for (int i = 0; i < f.length(); i++) {
            char ch = f.charAt(i);
            if (ch == '\\' || ch == '_' || ch == '*') {
                i++;
                continue;
            }
            if (ch == '"') {
                quote = !quote;
                continue;
            }
            if (quote) {
                continue;
            }
            if (ch == '[') {
                bracket = true;
                continue;
            }
            if (ch == ']') {
                bracket = false;
                continue;
            }
            if (!bracket) {
                sb.append(Character.toLowerCase(ch));
            }
        }
        String s = sb.toString();
        if (s.contains("general") || s.contains("e+") || s.contains("e-")) {
            return false;
        }
        return s.matches(".*[ydhs].*") || (s.contains("m") && !s.matches(".*[0#?].*"));
    }

    /** Excel 한국어 요일 형식(aaa=화, aaaa=화요일) → Java 요일 형식 */
    static String localize(String f) {
        if (f.indexOf('a') < 0 && f.indexOf('A') < 0) {
            return f;
        }
        StringBuilder sb = new StringBuilder();
        boolean quote = false;
        for (int i = 0; i < f.length(); i++) {
            char ch = f.charAt(i);
            if (ch == '"') {
                quote = !quote;
            }
            if (!quote && (ch == 'a' || ch == 'A') && f.regionMatches(true, i, "aaa", 0, 3)
                    && !f.regionMatches(true, i, "am/pm", 0, 5)) {
                int n = 0;
                while (i + n < f.length() && Character.toLowerCase(f.charAt(i + n)) == 'a') {
                    n++;
                }
                sb.append(n >= 4 ? "dddd" : "ddd");
                i += n - 1;
                continue;
            }
            sb.append(ch);
        }
        return sb.toString();
    }

    private void text(Content c, String s) {
        c.runs.add(new Run(s == null ? "" : s, null));
    }

    private void richText(Content c, org.apache.poi.ss.usermodel.RichTextString rts) {
        XSSFRichTextString r = (XSSFRichTextString) rts;
        String s = r.getString();
        if (s == null) {
            return;
        }
        int n = r.numFormattingRuns();
        if (n <= 1) {
            XSSFFont f = n == 1 ? r.getFontOfFormattingRun(0) : null;
            c.runs.add(new Run(s, f == null ? null : TextStyle.of(f, colors)));
            return;
        }
        int pos = 0;
        for (int i = 0; i < n; i++) {
            int start = r.getIndexOfFormattingRun(i);
            int len = r.getLengthOfFormattingRun(i);
            if (start > pos) {
                c.runs.add(new Run(s.substring(pos, start), null));
            }
            int end = Math.min(s.length(), start + len);
            XSSFFont f = r.getFontOfFormattingRun(i);
            c.runs.add(new Run(s.substring(start, end), f == null ? null : TextStyle.of(f, colors)));
            pos = end;
        }
        if (pos < s.length()) {
            c.runs.add(new Run(s.substring(pos), null));
        }
    }

    /** 텍스트 구역(@)의 서식: "접두@접미" 처리와 색 */
    private void textFormatColor(Content c) {
        if (c.format == null || "General".equalsIgnoreCase(c.format) || "@".equals(c.format)) {
            return;
        }
        String[] sections = sections(c.format);
        if (sections.length >= 4) {
            String sec = sections[3];
            c.formatColor = color(sec);
            String body = COLOR.matcher(sec).replaceAll("").replaceAll("\\[[^\\]]*\\]", "");
            if (body.contains("@") && c.runs.size() == 1 && c.runs.get(0).style == null) {
                String literal = body.replace("\"", "").replaceAll("_.", " ").replace("\\", "").replaceAll("\\*.", "");
                String v = c.runs.get(0).text;
                c.runs.set(0, new Run(literal.replace("@", v), null));
            }
        }
    }

    Color sectionColor(String format, double value, boolean text) {
        if (format == null) {
            return null;
        }
        String[] sections = sections(format);
        String sec;
        boolean conditional = format.matches("(?s).*\\[[<>=].*");
        if (conditional) {
            sec = sections[0];
            for (String s : sections) {
                Matcher m = Pattern.compile("\\[(<=|>=|<>|<|>|=)\\s*(-?[0-9.]+)\\]").matcher(s);
                if (m.find()) {
                    double t = Double.parseDouble(m.group(2));
                    String op = m.group(1);
                    boolean ok = op.equals("<") ? value < t : op.equals(">") ? value > t : op.equals("<=") ? value <= t
                            : op.equals(">=") ? value >= t : op.equals("=") ? value == t : value != t;
                    if (ok) {
                        sec = s;
                        break;
                    }
                } else {
                    sec = s;
                }
            }
        } else if (value > 0 || sections.length == 1) {
            sec = sections[0];
        } else if (value < 0) {
            sec = sections.length >= 2 ? sections[1] : sections[0];
        } else {
            sec = sections.length >= 3 ? sections[2] : sections[0];
        }
        return color(sec);
    }

    private Color color(String section) {
        Matcher m = COLOR.matcher(section);
        if (!m.find()) {
            return null;
        }
        String n = m.group(1).toLowerCase(Locale.ROOT);
        if (m.group(2) != null) {
            int idx = Integer.parseInt(m.group(2));
            return indexed(idx + 7);
        }
        if (n.equals("black") || n.equals("검정")) {
            return Color.BLACK;
        }
        if (n.equals("blue") || n.equals("파랑")) {
            return new Color(0, 0, 255);
        }
        if (n.equals("cyan") || n.equals("녹청")) {
            return new Color(0, 255, 255);
        }
        if (n.equals("green") || n.equals("녹색")) {
            return new Color(0, 255, 0);
        }
        if (n.equals("magenta") || n.equals("자홍")) {
            return new Color(255, 0, 255);
        }
        if (n.equals("red") || n.equals("빨강")) {
            return new Color(255, 0, 0);
        }
        if (n.equals("white") || n.equals("흰색")) {
            return Color.WHITE;
        }
        if (n.equals("yellow") || n.equals("노랑")) {
            return new Color(255, 255, 0);
        }
        return null;
    }

    private Color indexed(int idx) {
        try {
            org.apache.poi.hssf.util.HSSFColor c = org.apache.poi.hssf.util.HSSFColor.getIndexHash().get(idx);
            if (c != null) {
                short[] t = c.getTriplet();
                return new Color(t[0], t[1], t[2]);
            }
        } catch (RuntimeException ignore) {
            // 무시
        }
        return null;
    }

    /** ';'로 구역 분리 (따옴표/대괄호 안 제외) */
    static String[] sections(String format) {
        List<String> out = new ArrayList<String>();
        StringBuilder sb = new StringBuilder();
        boolean quote = false;
        boolean bracket = false;
        for (int i = 0; i < format.length(); i++) {
            char ch = format.charAt(i);
            if (ch == '\\' && i + 1 < format.length()) {
                sb.append(ch).append(format.charAt(++i));
                continue;
            }
            if (ch == '"') {
                quote = !quote;
            } else if (!quote && ch == '[') {
                bracket = true;
            } else if (!quote && ch == ']') {
                bracket = false;
            } else if (!quote && !bracket && ch == ';') {
                out.add(sb.toString());
                sb.setLength(0);
                continue;
            }
            sb.append(ch);
        }
        out.add(sb.toString());
        return out.toArray(new String[0]);
    }

    /** 일반 형식 숫자를 주어진 글자 수 안에 맞춤 (Excel처럼 자릿수 줄이기 → 지수 표기) */
    static String fitGeneral(double v, int maxChars) {
        if (maxChars <= 0) {
            return null;
        }
        String plain = trimZeros(new java.math.BigDecimal(v).round(new java.math.MathContext(15)).toPlainString());
        if (plain.length() <= maxChars) {
            return plain;
        }
        double abs = Math.abs(v);
        if (abs >= 1e-4 && abs < 1e11) {
            int intLen = (long) abs == 0 ? 1 : Long.toString((long) abs).length();
            int decimals = maxChars - intLen - (v < 0 ? 1 : 0) - 1;
            if (decimals >= 0) {
                String s = trimZeros(String.format(Locale.ROOT, "%." + decimals + "f", v));
                if (s.length() <= maxChars) {
                    return s;
                }
            }
        }
        for (int d = Math.min(5, maxChars - 6); d >= 0; d--) {
            String s = String.format(Locale.ROOT, "%." + d + "E", v);
            s = s.replaceAll("\\.?0+E", "E").replace("E", "E+").replace("E+-", "E-");
            s = s.replaceAll("E([+-])(\\d)$", "E$10$2");
            if (s.length() <= maxChars) {
                return s;
            }
        }
        return null;
    }

    private static String trimZeros(String s) {
        if (s.contains(".") && !s.contains("E")) {
            s = s.replaceAll("0+$", "").replaceAll("\\.$", "");
        }
        return s;
    }

    static String errorText(byte code) {
        try {
            return FormulaError.forInt(code).getString();
        } catch (RuntimeException e) {
            return ErrorEval.getText(code);
        }
    }

    boolean isDateFormatted(Content c) {
        return c.kind == Kind.NUMBER && DateUtil.isADateFormat(c.formatIndex, c.format);
    }

    static boolean hasValue(Cell cell) {
        if (cell == null) {
            return false;
        }
        CellType t = cell.getCellType();
        if (t == CellType.BLANK) {
            return false;
        }
        if (t == CellType.STRING) {
            return !cell.getStringCellValue().isEmpty();
        }
        return true;
    }
}
