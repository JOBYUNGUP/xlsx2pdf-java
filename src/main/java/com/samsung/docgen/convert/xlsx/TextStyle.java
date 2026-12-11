package com.samsung.docgen.convert.xlsx;

import java.awt.Color;

import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.FontFormatting;
import org.apache.poi.xssf.usermodel.XSSFFont;
import com.samsung.docgen.render.pdf.Colors;

/**
 * 셀 글자 서식 (엑셀 글꼴 정보를 그리기에 필요한 값만 추려 담은 객체).
 * <p>값을 바꿀 수 있는 객체이므로, 조건부 서식·표 스타일·서식 있는 텍스트처럼 일부만 덮어쓸 때는
 * 먼저 {@link #copy()}로 복사한 뒤 바꿉니다 (원본 스타일이 다른 셀과 공유되기 때문).
 * <p>크기 단위는 pt, 색은 테마·색조가 적용된 최종 RGB입니다.
 */
public final class TextStyle {

    /** 글꼴 이름 (테마 글꼴 "+mn-lt" 등은 실제 이름으로 바꾼 값) */
    public String family;
    /** 글꼴 크기 (pt, 엑셀 기본 11) */
    public float size = 11;
    public boolean bold;
    public boolean italic;
    public boolean strike;
    /** 0 없음, 1 밑줄, 2 이중, 3 회계 밑줄, 4 회계 이중 */
    public int underline;
    /** 0 보통, 1 위첨자, 2 아래첨자 */
    public int offset;
    /** 글자 색 (null이면 자동 = 검정) */
    public Color color;
    /** 폭만 차지하고 그리지 않음 (표시 형식의 여백 _x) */
    public boolean hidden;

    /**
     * 엑셀 글꼴에서 서식 만들기.
     *
     * @param f      엑셀 글꼴 (null이면 기본값)
     * @param colors 테마 색·글꼴 해석기 (null이면 글꼴 이름을 그대로 사용)
     */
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

    /** POI 밑줄 상수를 이 클래스의 밑줄 번호(0~4)로 바꿈 */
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

    /**
     * 조건부 서식/표 스타일의 글꼴 서식 덮어쓰기.
     * 서식에 지정된 항목만 덮어씀 (지정하지 않은 항목은 원래 값 유지).
     * onlyIfAutoColor: 표 스타일처럼 "셀에 색이 직접 지정되지 않았을 때만" 글자 색을 바꾸는 경우 true
     * (셀 색이 검정 = 자동 색으로 보고 바꿈)
     */
    void apply(FontFormatting ff, Colors colors, boolean onlyIfAutoColor) {
        if (ff == null) {
            return;
        }
        Color c = colors.rgb(ff.getFontColor());
        if (c != null && (!onlyIfAutoColor || color == null || isBlack(color))) {
            color = c;
        }
        // POI는 서식에 없는 속성을 읽을 때 예외를 던지는 경우가 있어 한꺼번에 무시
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

    /** 모든 값을 복사한 새 객체 (덮어쓰기 전에 사용) */
    public TextStyle copy() {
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
