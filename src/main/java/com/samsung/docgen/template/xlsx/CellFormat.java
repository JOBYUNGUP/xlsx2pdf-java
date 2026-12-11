package com.samsung.docgen.template.xlsx;

import java.util.Locale;
import java.util.regex.Pattern;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.FontUnderline;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.VerticalAlignment;

/**
 * 셀 서식. {@link XlsxEditor#setFormat(String, CellFormat)}로 적용합니다.
 *
 * <p>지정한 항목만 바뀌고, 지정하지 않은 항목은 셀의 기존 서식을 그대로 유지합니다.
 * 예를 들어 {@code new CellFormat().bold(true)}를 적용하면 글꼴·테두리·표시 형식은 그대로이고 굵게만 바뀝니다.
 *
 * <pre>
 * CellFormat header = new CellFormat()
 *         .fontName("맑은 고딕").fontSize(11).bold(true).fontColor("#FFFFFF")
 *         .background("#4472C4")
 *         .align(HorizontalAlignment.CENTER).verticalAlign(VerticalAlignment.CENTER)
 *         .border(BorderStyle.THIN, "#000000");
 * CellFormat money = new CellFormat().numberFormat("#,##0").align(HorizontalAlignment.RIGHT);
 * </pre>
 *
 * 색은 {@code "#RRGGBB"} 또는 {@code "RRGGBB"} 형식입니다. 같은 객체를 여러 번 적용해도 되며, 스레드 안전하지 않습니다.
 */
public class CellFormat {

    /** 허용하는 색 문자열 (#RRGGBB 또는 RRGGBB) */
    private static final Pattern COLOR = Pattern.compile("#?[0-9A-Fa-f]{6}");
    /** 배경색 없음을 나타내는 내부 값 */
    static final String NO_FILL = "none";

    // 아래 값들은 null이면 "지정 안 함" (셀의 기존 값 유지). XlsxEditor가 이 값을 읽어 셀 서식을 만듦
    // 글꼴
    String fontName;
    Double fontSize;
    Boolean bold;
    Boolean italic;
    Boolean strikeout;
    FontUnderline underline;
    String fontColor;
    Boolean superscript;
    Boolean subscript;

    // 정렬
    HorizontalAlignment horizontal;
    VerticalAlignment vertical;
    Boolean wrapText;
    Boolean shrinkToFit;
    Integer indent;
    Integer rotation;

    // 채우기
    String background;

    // 테두리 (위, 아래, 왼쪽, 오른쪽)
    final BorderStyle[] borders = new BorderStyle[4];
    final String[] borderColors = new String[4];

    // 표시 형식
    String numberFormat;

    // 보호
    Boolean locked;
    Boolean hidden;

    // ------------------------------------------------------------------ 글꼴

    /** 글꼴 이름 (예: "맑은 고딕", "Arial") */
    public CellFormat fontName(String name) {
        if (name == null || name.trim().isEmpty() || name.length() > 31) {
            throw new IllegalArgumentException("글꼴 이름은 1~31자여야 합니다: " + name);
        }
        this.fontName = name.trim();
        return this;
    }

    /** 글자 크기 (pt, 1~409) */
    public CellFormat fontSize(double points) {
        if (points < 1 || points > 409) {
            throw new IllegalArgumentException("글자 크기는 1~409pt 사이여야 합니다: " + points);
        }
        this.fontSize = points;
        return this;
    }

    /** 굵게 */
    public CellFormat bold(boolean value) {
        this.bold = value;
        return this;
    }

    /** 기울임 */
    public CellFormat italic(boolean value) {
        this.italic = value;
        return this;
    }

    /** 취소선 */
    public CellFormat strikeout(boolean value) {
        this.strikeout = value;
        return this;
    }

    /** 밑줄 (없음: FontUnderline.NONE, 한 줄: SINGLE, 두 줄: DOUBLE, 회계용: SINGLE_ACCOUNTING 등) */
    public CellFormat underline(FontUnderline value) {
        this.underline = notNull(value, "밑줄");
        return this;
    }

    /** 글자색 (예: "#FF0000") */
    public CellFormat fontColor(String color) {
        this.fontColor = color(color);
        return this;
    }

    /** 위 첨자 (켜면 아래 첨자는 꺼짐) */
    public CellFormat superscript(boolean value) {
        this.superscript = value;
        if (value) {
            this.subscript = false;
        }
        return this;
    }

    /** 아래 첨자 (켜면 위 첨자는 꺼짐) */
    public CellFormat subscript(boolean value) {
        this.subscript = value;
        if (value) {
            this.superscript = false;
        }
        return this;
    }

    // ------------------------------------------------------------------ 정렬

    /** 가로 정렬 (LEFT, CENTER, RIGHT, JUSTIFY, CENTER_SELECTION(선택 영역의 가운데로), DISTRIBUTED 등) */
    public CellFormat align(HorizontalAlignment value) {
        this.horizontal = notNull(value, "가로 정렬");
        return this;
    }

    /** 세로 정렬 (TOP, CENTER, BOTTOM, JUSTIFY, DISTRIBUTED) */
    public CellFormat verticalAlign(VerticalAlignment value) {
        this.vertical = notNull(value, "세로 정렬");
        return this;
    }

    /** 텍스트 줄 바꿈 */
    public CellFormat wrapText(boolean value) {
        this.wrapText = value;
        return this;
    }

    /** 셀에 맞춤 (글자 크기를 줄여 셀 너비에 맞춤) */
    public CellFormat shrinkToFit(boolean value) {
        this.shrinkToFit = value;
        return this;
    }

    /** 들여쓰기 (0~15) */
    public CellFormat indent(int level) {
        if (level < 0 || level > 15) {
            throw new IllegalArgumentException("들여쓰기는 0~15 사이여야 합니다: " + level);
        }
        this.indent = level;
        return this;
    }

    /** 텍스트 회전 각도 (-90~90도) */
    public CellFormat rotation(int degrees) {
        if (degrees < -90 || degrees > 90) {
            throw new IllegalArgumentException("회전 각도는 -90~90도 사이여야 합니다: " + degrees);
        }
        this.rotation = degrees;
        return this;
    }

    /** 세로 쓰기 (글자를 위에서 아래로 쌓음) */
    public CellFormat verticalText() {
        this.rotation = 255;
        return this;
    }

    // ------------------------------------------------------------------ 채우기

    /** 배경색 (예: "#FFFF00") */
    public CellFormat background(String color) {
        this.background = color(color);
        return this;
    }

    /** 배경색 없앰 */
    public CellFormat noBackground() {
        this.background = NO_FILL;
        return this;
    }

    // ------------------------------------------------------------------ 테두리

    /** 네 변 모두 같은 테두리 (색은 기존 값 유지, 없으면 자동) */
    public CellFormat border(BorderStyle style) {
        for (int i = 0; i < 4; i++) {
            borders[i] = notNull(style, "테두리");
        }
        return this;
    }

    /** 네 변 모두 같은 테두리와 색 */
    public CellFormat border(BorderStyle style, String color) {
        border(style);
        String c = color(color);
        for (int i = 0; i < 4; i++) {
            borderColors[i] = c;
        }
        return this;
    }

    /** 위 테두리 (color가 null이면 기존 색 유지) */
    public CellFormat borderTop(BorderStyle style, String color) {
        return side(0, style, color);
    }

    /** 아래 테두리 (color가 null이면 기존 색 유지) */
    public CellFormat borderBottom(BorderStyle style, String color) {
        return side(1, style, color);
    }

    /** 왼쪽 테두리 (color가 null이면 기존 색 유지) */
    public CellFormat borderLeft(BorderStyle style, String color) {
        return side(2, style, color);
    }

    /** 오른쪽 테두리 (color가 null이면 기존 색 유지) */
    public CellFormat borderRight(BorderStyle style, String color) {
        return side(3, style, color);
    }

    /** 테두리 없앰 */
    public CellFormat noBorder() {
        return border(BorderStyle.NONE);
    }

    /** 테두리 한 변 지정 (i: 0 위, 1 아래, 2 왼쪽, 3 오른쪽) */
    private CellFormat side(int i, BorderStyle style, String color) {
        borders[i] = notNull(style, "테두리");
        borderColors[i] = color == null ? null : color(color);
        return this;
    }

    // ------------------------------------------------------------------ 표시 형식

    /**
     * 표시 형식 (Excel의 "사용자 지정" 형식 문자열).
     * 예: "#,##0", "#,##0.00", "0.0%", "yyyy-mm-dd", "yyyy\"년\" m\"월\" d\"일\"", "@"(텍스트), "General"
     */
    public CellFormat numberFormat(String format) {
        if (format == null || format.isEmpty() || format.length() > 255) {
            throw new IllegalArgumentException("표시 형식은 1~255자여야 합니다.");
        }
        this.numberFormat = format;
        return this;
    }

    // ------------------------------------------------------------------ 보호

    /** 셀 잠금 (시트 보호를 켰을 때만 효과가 있음) */
    public CellFormat locked(boolean value) {
        this.locked = value;
        return this;
    }

    /** 수식 숨기기 (시트 보호를 켰을 때만 효과가 있음) */
    public CellFormat hidden(boolean value) {
        this.hidden = value;
        return this;
    }

    // ------------------------------------------------------------------ 기타

    /** 같은 내용의 새 객체 */
    public CellFormat copy() {
        CellFormat c = new CellFormat();
        c.fontName = fontName;
        c.fontSize = fontSize;
        c.bold = bold;
        c.italic = italic;
        c.strikeout = strikeout;
        c.underline = underline;
        c.fontColor = fontColor;
        c.superscript = superscript;
        c.subscript = subscript;
        c.horizontal = horizontal;
        c.vertical = vertical;
        c.wrapText = wrapText;
        c.shrinkToFit = shrinkToFit;
        c.indent = indent;
        c.rotation = rotation;
        c.background = background;
        System.arraycopy(borders, 0, c.borders, 0, 4);
        System.arraycopy(borderColors, 0, c.borderColors, 0, 4);
        c.numberFormat = numberFormat;
        c.locked = locked;
        c.hidden = hidden;
        return c;
    }

    /** 글꼴 항목이 하나라도 지정되었는지 */
    boolean hasFontChange() {
        return fontName != null || fontSize != null || bold != null || italic != null || strikeout != null
                || underline != null || fontColor != null || superscript != null || subscript != null;
    }

    /** 스타일 캐시용 키 (현재 지정 내용 기준) */
    String key() {
        StringBuilder sb = new StringBuilder();
        Object[] parts = { fontName, fontSize, bold, italic, strikeout, underline, fontColor, superscript, subscript,
            horizontal, vertical, wrapText, shrinkToFit, indent, rotation, background, numberFormat, locked, hidden };
        for (Object o : parts) {
            sb.append(o).append('\u0001');
        }
        for (int i = 0; i < 4; i++) {
            sb.append(borders[i]).append('\u0001').append(borderColors[i]).append('\u0001');
        }
        return sb.toString();
    }

    /** 글꼴 캐시용 키 */
    String fontKey() {
        return fontName + "\u0001" + fontSize + "\u0001" + bold + "\u0001" + italic + "\u0001" + strikeout + "\u0001"
                + underline + "\u0001" + fontColor + "\u0001" + superscript + "\u0001" + subscript;
    }

    /** "#RRGGBB" → RGB 바이트 */
    static byte[] rgb(String color) {
        String hex = color.startsWith("#") ? color.substring(1) : color;
        int v = Integer.parseInt(hex, 16);
        return new byte[] { (byte) (v >> 16), (byte) (v >> 8), (byte) v };
    }

    /** 색 문자열 검사·정규화 ("#RRGGBB" 대문자), 틀리면 IllegalArgumentException */
    static String color(String color) {
        if (color == null || !COLOR.matcher(color).matches()) {
            throw new IllegalArgumentException("색은 \"#RRGGBB\" 형식이어야 합니다: " + color);
        }
        return (color.startsWith("#") ? color : "#" + color).toUpperCase(Locale.ROOT);
    }

    /** null 인자 거부 */
    private static <T> T notNull(T value, String what) {
        if (value == null) {
            throw new IllegalArgumentException(what + " 값이 없습니다.");
        }
        return value;
    }
}
