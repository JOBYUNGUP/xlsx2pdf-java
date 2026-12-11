package com.samsung.docgen.template;

import java.util.Locale;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * 문서 안의 위치 하나 (좌표 기준정보의 "입력 좌표"·"출력 좌표").
 *
 * <p>문자열로 바꿔({@link #toString()}) 응용 시스템 DB에 저장하고, {@link #parse(String)}로 되살립니다.
 * HTML 변환 결과의 {@code data-loc} 속성 값도 같은 형식이라, 화면에서 고른 위치를 그대로 저장하면 됩니다.
 *
 * <p>형식 (번호는 모두 1부터, 좌표 단위는 pt, 쪽 왼쪽 위 기준):
 * <table border="1">
 * <caption>위치 문자열</caption>
 * <tr><th>문서</th><th>예</th><th>뜻</th></tr>
 * <tr><td>xlsx</td><td>{@code xlsx:Sheet1!B3}</td><td>시트 이름과 셀 주소 (시트 이름에 '!'가 있어도 마지막 '!'로 나눔)</td></tr>
 * <tr><td>docx</td><td>{@code docx:table[1]/row[2]/cell[3]}</td><td>본문 n번째 표(최상위 표만 셈)의 행·칸</td></tr>
 * <tr><td>docx</td><td>{@code docx:para[5]}</td><td>본문 n번째 문단 (표 안 문단은 세지 않음)</td></tr>
 * <tr><td>pptx</td><td>{@code pptx:slide[1]/shape[4]}</td><td>슬라이드 번호와 도형 ID (cNvPr id)</td></tr>
 * <tr><td>pptx</td><td>{@code pptx:slide[1]/shape[4]/row[1]/cell[2]}</td><td>표 도형의 행·칸</td></tr>
 * <tr><td>pdf</td><td>{@code pdf:page[1]/rect(72,100,200,20)}</td><td>쪽 번호와 사각형 (x, y, 폭, 높이)</td></tr>
 * <tr><td>pdf</td><td>{@code pdf:field(이름)}</td><td>PDF 양식 필드 이름 (전체 이름)</td></tr>
 * </table>
 *
 * <p>외부에서 받은 문자열을 해석하므로 길이·번호 범위·글자를 검사하고, 틀리면 한국어 메시지의
 * {@link IllegalArgumentException}을 던집니다. 변경할 수 없는 값 객체이며 equals/hashCode를 지원합니다.
 */
public final class FieldLocator {

    /** 위치가 가리키는 문서 형식 */
    public enum Format {
        XLSX, DOCX, PPTX, PDF;

        /** 문자열 앞부분 (xlsx, docx …) */
        String prefix() {
            return name().toLowerCase(Locale.ROOT);
        }

        /** 파일 이름의 확장자로 형식 판단 (모르는 확장자면 null) */
        public static Format ofFileName(String fileName) {
            if (fileName == null) {
                return null;
            }
            String n = fileName.toLowerCase(Locale.ROOT);
            for (Format f : values()) {
                if (n.endsWith("." + f.prefix())) {
                    return f;
                }
            }
            return null;
        }
    }

    /** 위치 종류 */
    public enum Kind {
        /** 엑셀 셀 */
        CELL,
        /** Word 표 칸 */
        TABLE_CELL,
        /** Word 문단 */
        PARAGRAPH,
        /** PowerPoint 도형 */
        SHAPE,
        /** PowerPoint 표 칸 */
        SHAPE_TABLE_CELL,
        /** PDF 사각형 영역 */
        RECT,
        /** PDF 양식 필드 */
        FIELD
    }

    /** 위치 문자열 최대 길이 */
    public static final int MAX_LENGTH = 600;
    /** 번호(쪽·표·행·칸·슬라이드·도형 ID) 상한 */
    public static final int MAX_INDEX = 10000000;
    /** PDF 좌표 상한 (pt, 약 3.5m: PDF 쪽 크기 상한 14400pt의 여유값) */
    public static final double MAX_COORD = 20000;

    private static final Pattern CELL = Pattern.compile("\\$?([A-Za-z]{1,3})\\$?([0-9]{1,7})");
    private static final Pattern DOCX_TABLE = Pattern.compile("table\\[(\\d{1,8})\\]/row\\[(\\d{1,8})\\]/cell\\[(\\d{1,8})\\]");
    private static final Pattern DOCX_PARA = Pattern.compile("para\\[(\\d{1,8})\\]");
    private static final Pattern PPTX_SHAPE = Pattern.compile(
            "slide\\[(\\d{1,8})\\]/shape\\[(\\d{1,8})\\](?:/row\\[(\\d{1,8})\\]/cell\\[(\\d{1,8})\\])?");
    private static final String NUM = "\\s*(-?\\d{1,6}(?:\\.\\d{1,4})?)\\s*";
    private static final Pattern PDF_RECT = Pattern.compile(
            "page\\[(\\d{1,8})\\]/rect\\(" + NUM + "," + NUM + "," + NUM + "," + NUM + "\\)");
    private static final Pattern PDF_FIELD = Pattern.compile("field\\((.{1,500})\\)");
    /** 시트 이름에 쓸 수 없는 글자 (Excel 규칙) */
    private static final String INVALID_SHEET_CHARS = "[]:*?/\\";

    private final Format format;
    private final Kind kind;
    private final String sheet;
    private final String cell;
    private final String name;
    private final int index1;
    private final int index2;
    private final int row;
    private final int col;
    private final double x;
    private final double y;
    private final double width;
    private final double height;

    private FieldLocator(Format format, Kind kind, String sheet, String cell, String name, int index1, int index2,
            int row, int col, double x, double y, double width, double height) {
        this.format = format;
        this.kind = kind;
        this.sheet = sheet;
        this.cell = cell;
        this.name = name;
        this.index1 = index1;
        this.index2 = index2;
        this.row = row;
        this.col = col;
        this.x = x;
        this.y = y;
        this.width = width;
        this.height = height;
    }

    // ================================================================== 만들기

    /** 엑셀 셀 (예: cell("Sheet1", "B3")). 셀 주소의 $는 지우고 대문자로 바꿈 */
    public static FieldLocator cell(String sheet, String address) {
        checkSheet(sheet);
        Matcher m = CELL.matcher(address == null ? "" : address.trim());
        if (!m.matches()) {
            throw new IllegalArgumentException("셀 주소 형식이 올바르지 않습니다: " + shorten(address));
        }
        String colName = m.group(1).toUpperCase(Locale.ROOT);
        int r = Integer.parseInt(m.group(2));
        int c = columnNumber(colName);
        if (r < 1 || r > 1048576 || c > 16384) {
            throw new IllegalArgumentException("셀 주소가 엑셀 범위를 벗어납니다: " + shorten(address));
        }
        return new FieldLocator(Format.XLSX, Kind.CELL, sheet, colName + r, null, 0, 0, r, c, 0, 0, 0, 0);
    }

    /** Word 본문 n번째 표의 행·칸 (모두 1부터) */
    public static FieldLocator docxTableCell(int table, int row, int col) {
        return new FieldLocator(Format.DOCX, Kind.TABLE_CELL, null, null, null, index(table), 0, index(row),
                index(col), 0, 0, 0, 0);
    }

    /** Word 본문 n번째 문단 (1부터, 표 안 문단은 세지 않음) */
    public static FieldLocator docxParagraph(int paragraph) {
        return new FieldLocator(Format.DOCX, Kind.PARAGRAPH, null, null, null, index(paragraph), 0, 0, 0, 0, 0, 0, 0);
    }

    /** PowerPoint 슬라이드(1부터)의 도형 (도형 ID) */
    public static FieldLocator pptxShape(int slide, int shapeId) {
        return new FieldLocator(Format.PPTX, Kind.SHAPE, null, null, null, index(slide), index(shapeId), 0, 0,
                0, 0, 0, 0);
    }

    /** PowerPoint 표 도형의 행·칸 (1부터) */
    public static FieldLocator pptxTableCell(int slide, int shapeId, int row, int col) {
        return new FieldLocator(Format.PPTX, Kind.SHAPE_TABLE_CELL, null, null, null, index(slide), index(shapeId),
                index(row), index(col), 0, 0, 0, 0);
    }

    /** PDF 쪽(1부터)의 사각형 영역 (pt, 쪽 왼쪽 위 기준, 소수 넷째 자리까지) */
    public static FieldLocator pdfRect(int page, double x, double y, double width, double height) {
        if (!(width > 0) || !(height > 0)) {
            throw new IllegalArgumentException("영역의 폭과 높이는 0보다 커야 합니다.");
        }
        for (double v : new double[] {x, y, width, height}) {
            if (Double.isNaN(v) || Math.abs(v) > MAX_COORD) {
                throw new IllegalArgumentException("영역 좌표가 허용 범위를 벗어납니다.");
            }
        }
        return new FieldLocator(Format.PDF, Kind.RECT, null, null, null, index(page), 0, 0, 0,
                round4(x), round4(y), round4(width), round4(height));
    }

    /** PDF 양식 필드 (전체 이름, 예: "평가.점수") */
    public static FieldLocator pdfField(String fieldName) {
        if (fieldName == null || fieldName.isEmpty() || fieldName.length() > 500) {
            throw new IllegalArgumentException("양식 필드 이름은 1~500자여야 합니다.");
        }
        checkNoControl(fieldName, "양식 필드 이름");
        // 이름에 ')'가 있어도 됨: 해석할 때 마지막 ')'까지를 이름으로 봄
        return new FieldLocator(Format.PDF, Kind.FIELD, null, null, fieldName, 0, 0, 0, 0, 0, 0, 0, 0);
    }

    // ================================================================== 문자열

    /**
     * 위치 문자열을 해석합니다.
     *
     * @throws IllegalArgumentException 형식이 틀리거나 범위를 벗어난 경우 (메시지는 사용자에게 보여 줘도 됨)
     */
    public static FieldLocator parse(String text) {
        if (text == null) {
            throw new IllegalArgumentException("위치가 비어 있습니다.");
        }
        if (text.length() > MAX_LENGTH) {
            throw new IllegalArgumentException("위치 문자열의 길이가 올바르지 않습니다.");
        }
        checkNoControl(text, "위치");   // 앞뒤 제어 문자도 거부 (trim 전에 검사)
        String s = text.trim();
        if (s.isEmpty()) {
            throw new IllegalArgumentException("위치가 비어 있습니다.");
        }
        int colon = s.indexOf(':');
        if (colon <= 0) {
            throw new IllegalArgumentException("위치 형식이 올바르지 않습니다: " + shorten(s));
        }
        String fmt = s.substring(0, colon).toLowerCase(Locale.ROOT);
        String rest = s.substring(colon + 1);
        Matcher m;
        switch (fmt) {
            case "xlsx": {
                int bang = rest.lastIndexOf('!');
                if (bang <= 0) {
                    throw new IllegalArgumentException("엑셀 위치는 '시트!셀' 형식이어야 합니다: " + shorten(s));
                }
                return cell(rest.substring(0, bang), rest.substring(bang + 1));
            }
            case "docx":
                if ((m = DOCX_TABLE.matcher(rest)).matches()) {
                    return docxTableCell(num(m.group(1)), num(m.group(2)), num(m.group(3)));
                }
                if ((m = DOCX_PARA.matcher(rest)).matches()) {
                    return docxParagraph(num(m.group(1)));
                }
                break;
            case "pptx":
                if ((m = PPTX_SHAPE.matcher(rest)).matches()) {
                    if (m.group(3) == null) {
                        return pptxShape(num(m.group(1)), num(m.group(2)));
                    }
                    return pptxTableCell(num(m.group(1)), num(m.group(2)), num(m.group(3)), num(m.group(4)));
                }
                break;
            case "pdf":
                if ((m = PDF_RECT.matcher(rest)).matches()) {
                    return pdfRect(num(m.group(1)), Double.parseDouble(m.group(2)), Double.parseDouble(m.group(3)),
                            Double.parseDouble(m.group(4)), Double.parseDouble(m.group(5)));
                }
                if ((m = PDF_FIELD.matcher(rest)).matches()) {
                    return pdfField(m.group(1));
                }
                break;
            default:
                throw new IllegalArgumentException("지원하지 않는 문서 형식입니다: " + shorten(fmt));
        }
        throw new IllegalArgumentException("위치 형식이 올바르지 않습니다: " + shorten(s));
    }

    /** 위치 문자열 (parse로 되살릴 수 있음) */
    @Override
    public String toString() {
        String p = format.prefix() + ":";
        switch (kind) {
            case CELL:
                return p + sheet + "!" + cell;
            case TABLE_CELL:
                return p + "table[" + index1 + "]/row[" + row + "]/cell[" + col + "]";
            case PARAGRAPH:
                return p + "para[" + index1 + "]";
            case SHAPE:
                return p + "slide[" + index1 + "]/shape[" + index2 + "]";
            case SHAPE_TABLE_CELL:
                return p + "slide[" + index1 + "]/shape[" + index2 + "]/row[" + row + "]/cell[" + col + "]";
            case RECT:
                return p + "page[" + index1 + "]/rect(" + num(x) + "," + num(y) + "," + num(width) + ","
                        + num(height) + ")";
            default:
                return p + "field(" + name + ")";
        }
    }

    // ================================================================== 값

    public Format getFormat() {
        return format;
    }

    public Kind getKind() {
        return kind;
    }

    /** 엑셀 시트 이름 (CELL만) */
    public String getSheet() {
        return sheet;
    }

    /** 엑셀 셀 주소, 예: "B3" (CELL만) */
    public String getCell() {
        return cell;
    }

    /** PDF 양식 필드 이름 (FIELD만) */
    public String getFieldName() {
        return name;
    }

    /** Word 표·문단 번호, PowerPoint 슬라이드 번호, PDF 쪽 번호 (1부터) */
    public int getIndex() {
        return index1;
    }

    /** PowerPoint 도형 ID */
    public int getShapeId() {
        return index2;
    }

    /** 행 번호 (1부터: 엑셀 셀, 표 칸) */
    public int getRow() {
        return row;
    }

    /** 열·칸 번호 (1부터: 엑셀 셀, 표 칸) */
    public int getColumn() {
        return col;
    }

    /** PDF 영역 왼쪽 (pt) */
    public double getX() {
        return x;
    }

    /** PDF 영역 위 (pt, 쪽 위에서부터) */
    public double getY() {
        return y;
    }

    public double getWidth() {
        return width;
    }

    public double getHeight() {
        return height;
    }

    @Override
    public boolean equals(Object o) {
        return o instanceof FieldLocator && toString().equals(o.toString());
    }

    @Override
    public int hashCode() {
        return toString().hashCode();
    }

    // ================================================================== 검사

    /** 시트 이름 검사 (Excel 규칙: 1~31자, []:*?/\ 금지, 앞뒤 ' 금지) */
    private static void checkSheet(String sheet) {
        if (sheet == null || sheet.isEmpty() || sheet.length() > 31) {
            throw new IllegalArgumentException("시트 이름은 1~31자여야 합니다.");
        }
        for (int i = 0; i < sheet.length(); i++) {
            if (INVALID_SHEET_CHARS.indexOf(sheet.charAt(i)) >= 0) {
                throw new IllegalArgumentException("시트 이름에 쓸 수 없는 글자가 있습니다: " + shorten(sheet));
            }
        }
        if (sheet.startsWith("'") || sheet.endsWith("'")) {
            throw new IllegalArgumentException("시트 이름은 작은따옴표로 시작하거나 끝날 수 없습니다.");
        }
        checkNoControl(sheet, "시트 이름");
    }

    /** 제어 문자 거부 */
    private static void checkNoControl(String s, String what) {
        for (int i = 0; i < s.length(); i++) {
            if (Character.isISOControl(s.charAt(i))) {
                throw new IllegalArgumentException(what + "에 제어 문자가 있습니다.");
            }
        }
    }

    /** 번호 범위 검사 (1 ~ MAX_INDEX) */
    private static int index(int n) {
        if (n < 1 || n > MAX_INDEX) {
            throw new IllegalArgumentException("번호는 1부터 " + MAX_INDEX + "까지입니다: " + n);
        }
        return n;
    }

    /** 숫자 문자열 → 번호 (정규식이 자릿수를 제한하므로 넘침 없음) */
    private static int num(String s) {
        return Integer.parseInt(s);
    }

    /** 열 이름 → 열 번호 (A=1) */
    private static int columnNumber(String colName) {
        int n = 0;
        for (int i = 0; i < colName.length(); i++) {
            n = n * 26 + (colName.charAt(i) - 'A' + 1);
        }
        return n;
    }

    /** 소수 넷째 자리 반올림 */
    private static double round4(double v) {
        return Math.round(v * 10000) / 10000.0;
    }

    /** 좌표 → 문자열 (정수면 소수점 없이) */
    private static String num(double v) {
        if (v == Math.rint(v)) {
            return Long.toString((long) v);
        }
        String s = String.format(Locale.ROOT, "%.4f", v);
        int e = s.length();
        while (s.charAt(e - 1) == '0') {
            e--;
        }
        return s.substring(0, e);
    }

    /** 메시지에 넣을 입력 일부 (긴 입력은 자름) */
    private static String shorten(String s) {
        if (s == null) {
            return "";
        }
        return s.length() > 60 ? s.substring(0, 60) + "…" : s;
    }
}
