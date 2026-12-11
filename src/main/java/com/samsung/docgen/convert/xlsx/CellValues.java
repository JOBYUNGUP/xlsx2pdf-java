package com.samsung.docgen.convert.xlsx;

import java.awt.Color;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

import org.apache.poi.ss.formula.eval.ErrorEval;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.CellValue;
import org.apache.poi.ss.usermodel.FormulaError;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFFormulaEvaluator;
import org.apache.poi.xssf.usermodel.XSSFRichTextString;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import com.samsung.docgen.render.pdf.Colors;
import com.samsung.docgen.core.ConversionReport;

/**
 * 셀 값 → 표시 문자열.
 * 수식은 Excel이 저장한 계산값을 사용하고, 계산값이 없는 경우(프로그램으로 만든 파일)에만 POI로 계산합니다.
  * <p>표시 문자열은 셀의 표시 형식(예: "#,##0", "yyyy-mm-dd", "0.00%")으로 {@link NumFmt}가 만들고,
  * 형식에 들어 있는 색([빨강]), 채움 문자(*x: 남는 폭을 그 글자로 채움), 여백(_x: 글자 x의 폭만큼 빈칸)
  * 정보도 함께 돌려줍니다. 서식 있는 텍스트(셀 안에서 글꼴이 바뀌는 글자)는 조각({@link Run}) 여러 개가 됩니다.
  * <p>수식 계산 결과는 셀마다 한 번만 계산해 캐시합니다. 계산할 수 없는 수식(외부 참조, 지원하지 않는 함수,
  * 너무 깊은 재귀)은 빈 값으로 두고 보고서에 경고합니다.
 */
public final class CellValues {

    /** 값 종류 */
    public enum Kind { EMPTY, TEXT, NUMBER, BOOLEAN, ERROR }

    /** 표시할 내용 */
    public static final class Content {
        public Kind kind = Kind.EMPTY;
        /** 글자 묶음 (서식 있는 텍스트는 여러 개) */
        public final List<Run> runs = new ArrayList<Run>();
        /** 숫자 값 (kind가 NUMBER일 때) */
        public double number;
        /** "일반" 형식으로 표시됨 (일반 형식 숫자는 칸이 좁으면 자릿수를 줄여 표시하므로 그리는 쪽에서 구분) */
        public boolean general;
        /** 표시 형식 문자열 */
        String format;
        /** 표시 형식 번호 (0 = 일반, 1~163 내장 형식) */
        int formatIndex;
        /** 표시 형식의 [빨강] 등 색 */
        public Color formatColor;
        /** 채움 문자(*x) 위치: text() 안의 인덱스, 없으면 -1 */
        public int fillAt = -1;
        public char fillChar;
        /** 여백(_x): {text() 안의 인덱스, 폭 기준 글자} */
        List<int[]> pads = java.util.Collections.emptyList();
        /** 셀 전체를 #으로 표시 (음수 날짜 등) */
        public boolean hashes;

        /** 모든 조각을 이은 문자열 */
        public String text() {
            StringBuilder sb = new StringBuilder();
            for (Run r : runs) {
                sb.append(r.text);
            }
            return sb.toString();
        }

        /** 채움 문자(*x)를 셀 너비만큼 넣어야 하는지 */
        public boolean hasFill() {
            return fillAt >= 0 && fillAt <= text().length();
        }

        /** 표시할 조각: 여백(_x)은 폭만 차지하는 보이지 않는 글자. 채움 문자는 넣지 않음 */
        public List<Run> displayRuns(TextStyle font) {
            if (pads.isEmpty()) {
                return runs;
            }
            String t = text();
            return slice(t, 0, t.length(), font);
        }

        /** 채움 문자 앞 부분 (여백 포함) */
        public List<Run> beforeFill(TextStyle font) {
            String t = text();
            return slice(t, 0, Math.min(fillAt, t.length()), font);
        }

        /** 채움 문자 뒤 부분 (여백 포함) */
        public List<Run> afterFill(TextStyle font) {
            String t = text();
            return slice(t, Math.min(fillAt, t.length()), t.length(), font);
        }

        /** text()의 [from, to) 구간을 조각으로 (여백 _x 자리는 숨김 글자 조각으로 바꿔 폭만 차지하게) */
        private List<Run> slice(String t, int from, int to, TextStyle font) {
            List<Run> out = new ArrayList<Run>();
            int start = from;
            for (int[] p : pads) {
                if (p[0] < from || p[0] >= to) {
                    continue;
                }
                if (p[0] > start) {
                    out.add(new Run(t.substring(start, p[0]), null));
                }
                TextStyle hidden = font.copy();
                hidden.hidden = true;
                out.add(new Run(String.valueOf((char) p[1]), hidden));
                start = p[0] + 1;
            }
            if (start < to) {
                out.add(new Run(t.substring(start, to), null));
            }
            return out;
        }
    }

    /** 같은 서식의 글자 조각 */
    public static final class Run {
        public final String text;
        public final TextStyle style; // null이면 셀 글꼴

        public Run(String text, TextStyle style) {
            this.text = text;
            this.style = style;
        }
    }

    private final XSSFWorkbook wb;
    private final Locale locale;
    private final XSSFFormulaEvaluator evaluator;
    private final Colors colors;
    private final boolean use1904;
    private final boolean korean;
    private final ConversionReport report;

    /** @param locale 표시 형식의 지역 기준 (한국어면 내장 날짜 형식 등이 한국어 Excel과 같게) */
    public CellValues(XSSFWorkbook wb, Locale locale, Colors colors, ConversionReport report) {
        this.wb = wb;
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

    /**
     * 셀의 표시 내용. 수식은 저장된 계산값을 먼저 쓰고, 없을 때만 직접 계산.
     * 숫자는 표시 형식을 적용하고, 문자열은 서식 있는 텍스트 조각과 텍스트 형식("@" 구역)의 색을 반영.
     */
    public Content content(XSSFCell cell) {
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

    /** 수식 계산 (셀마다 한 번만) */
    private CellValue evaluate(XSSFCell cell) {
        if (evaluated.containsKey(cell)) {
            return evaluated.get(cell);
        }
        CellValue v = evaluate0(cell);
        evaluated.put(cell, v);
        return v;
    }

    /** POI로 수식 계산 (실패하거나 재귀가 너무 깊으면 null + 경고) */
    private CellValue evaluate0(XSSFCell cell) {
        try {
            return evaluator.evaluate(cell);
        } catch (RuntimeException | StackOverflowError e) {
            report.warn("계산할 수 없는 수식: " + cell.getSheet().getSheetName() + "!" + cell.getReference());
            return null;
        }
    }

    /** 계산 결과 → 표시 내용 */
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

    /** 숫자 → 표시 형식 적용 */
    private Content number(Content c, double value) {
        c.kind = Kind.NUMBER;
        c.number = value;
        apply(c, NumFmt.format(value, c.format, use1904));
        return c;
    }

    /** 표시 형식 결과(글자, 색, 채움 문자, 여백)를 내용에 반영 */
    private void apply(Content c, NumFmt.Result r) {
        c.runs.clear();
        c.runs.add(new Run(r.text, null));
        c.general = r.general;
        c.formatColor = colorOf(r.color);
        c.fillAt = r.fillAt;
        c.fillChar = r.fill;
        c.pads = r.pads;
        c.hashes = r.hashes;
    }

    /** 다른 표시 형식(조건부 서식 등)으로 숫자를 다시 표시 */
    public Content formatted(double value, String format) {
        Content c = new Content();
        c.kind = Kind.NUMBER;
        c.number = value;
        c.format = format;
        return number(c, value);
    }

    String formatNumber(double value, int index, String format) {
        return NumFmt.format(value, format == null ? "General" : format, use1904).text;
    }

    /** 표시 형식 문자열: 파일에 정의된 형식, 없으면 한국어 Excel의 기본 형식 */
    public String formatString(XSSFCellStyle style) {
        int id = style.getDataFormat();
        String own = null;
        try {
            own = wb.getStylesSource().getNumberFormatAt((short) id);
        } catch (RuntimeException ignore) {
            own = null;
        }
        if (own != null) {
            return own;
        }
        String b = NumFmt.builtin(id);
        if (b != null) {
            return b;
        }
        String f = style.getDataFormatString();
        return f == null ? "General" : f;
    }

    private void text(Content c, String s) {
        c.runs.add(new Run(s == null ? "" : s, null));
    }

    /** 서식 있는 텍스트 → 조각들 (조각마다 글꼴 서식, 서식이 없는 조각은 셀 글꼴) */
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
        String v = c.text();
        NumFmt.Result r = NumFmt.formatText(v, c.format);
        c.formatColor = colorOf(r.color);
        if (!r.text.equals(v) || r.fillAt >= 0 || !r.pads.isEmpty()) {
            c.runs.clear();
            c.runs.add(new Run(r.text, null));
            c.fillAt = r.fillAt;
            c.fillChar = r.fill;
            c.pads = r.pads;
        }
    }

    /** 표시 형식의 색 이름 → 색 */
    private Color colorOf(String name) {
        if (name == null) {
            return null;
        }
        if (name.startsWith("color")) {
            try {
                return indexed(Integer.parseInt(name.substring(5)) + 7);
            } catch (NumberFormatException e) {
                return null;
            }
        }
        switch (name) {
            case "black":
                return Color.BLACK;
            case "blue":
                return new Color(0, 0, 255);
            case "cyan":
                return new Color(0, 255, 255);
            case "green":
                return new Color(0, 255, 0);
            case "magenta":
                return new Color(255, 0, 255);
            case "red":
                return new Color(255, 0, 0);
            case "white":
                return Color.WHITE;
            case "yellow":
                return new Color(255, 255, 0);
            default:
                return null;
        }
    }

    /** 엑셀 색 번호 → 기본 팔레트 색 (표시 형식의 [색n]) */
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

    /** 일반 형식 숫자를 주어진 글자 수 안에 맞춤 (Excel처럼 자릿수 줄이기 → 지수 표기). 맞출 수 없으면 null */
    public static String fitGeneral(double v, int maxChars) {
        int avail = maxChars - (v < 0 ? 1 : 0);
        if (avail <= 0) {
            return null;
        }
        String g = NumFmt.generalText(Math.abs(v), avail);
        if (g == null || g.length() > avail) {
            return null;
        }
        return (v < 0 ? "-" : "") + g;
    }

    /** 오류 코드 → 표시 글자 (#DIV/0!, #N/A …) */
    static String errorText(byte code) {
        try {
            return FormulaError.forInt(code).getString();
        } catch (RuntimeException e) {
            return ErrorEval.getText(code);
        }
    }

    boolean isDateFormatted(Content c) {
        return c.kind == Kind.NUMBER && NumFmt.isDate(c.format);
    }

    /** 출력할 값이 있는 셀인지 (빈 셀·빈 문자열은 false: 사용 범위 계산용) */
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
