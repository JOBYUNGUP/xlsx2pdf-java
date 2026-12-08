package com.example.export;

import java.awt.Color;

import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.FontFormatting;
import org.apache.poi.xssf.usermodel.XSSFFont;

/** 글자 서식 (변경 가능한 값 객체, 사용 시 copy) */
final class TextStyle {

    String family;
    float size = 11;
    boolean bold;
    boolean italic;
    boolean strike;
    /** 0 없음, 1 밑줄, 2 이중, 3 회계 밑줄, 4 회계 이중 */
    int underline;
    /** 0 보통, 1 위첨자, 2 아래첨자 */
    int offset;
    Color color;
    /** 폭만 차지하고 그리지 않음 (표시 형식의 여백 _x) */
    boolean hidden;

    static TextStyle of(XSSFFont f, Colors colors) {
        TextStyle s = new TextStyle();
        if (f == null) {
            return s;
        }
        s.family = colors == null ? f.getFontName() : colors.fontFamily(f);
        s.size = f.getFontHeight() / 20f;
        if (s.size <= 0) {
            s.size = 11;
        }
        s.bold = f.getBold();
        s.italic = f.getItalic();
        s.strike = f.getStrikeout();
        s.underline = underline(f.getUnderline());
        s.offset = f.getTypeOffset() == Font.SS_SUPER ? 1 : f.getTypeOffset() == Font.SS_SUB ? 2 : 0;
        s.color = colors.rgb(f.getXSSFColor());
        return s;
    }

    static int underline(byte u) {
        switch (u) {
            case Font.U_SINGLE:
                return 1;
            case Font.U_DOUBLE:
                return 2;
            case Font.U_SINGLE_ACCOUNTING:
                return 3;
            case Font.U_DOUBLE_ACCOUNTING:
                return 4;
            default:
                return 0;
        }
    }

    /** 조건부 서식/표 스타일의 글꼴 서식 덮어쓰기 */
    void apply(FontFormatting ff, Colors colors, boolean onlyIfAutoColor) {
        if (ff == null) {
            return;
        }
        Color c = colors.rgb(ff.getFontColor());
        if (c != null && (!onlyIfAutoColor || color == null || isBlack(color))) {
            color = c;
        }
        try {
            if (ff.isBold()) {
                bold = true;
            }
            if (ff.isItalic()) {
                italic = true;
            }
            if (ff.isStruckout()) {
                strike = true;
            }
            short u = ff.getUnderlineType();
            if (u > 0) {
                underline = underline((byte) u);
            }
        } catch (RuntimeException ignore) {
            // 지정되지 않은 속성
        }
    }

    private static boolean isBlack(Color c) {
        return c.getRed() == 0 && c.getGreen() == 0 && c.getBlue() == 0;
    }

    TextStyle copy() {
        TextStyle s = new TextStyle();
        s.family = family;
        s.size = size;
        s.bold = bold;
        s.italic = italic;
        s.strike = strike;
        s.underline = underline;
        s.offset = offset;
        s.color = color;
        s.hidden = hidden;
        return s;
    }
}
