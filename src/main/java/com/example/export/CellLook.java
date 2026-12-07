package com.example.export;

import java.awt.Color;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.VerticalAlignment;

/** 셀 하나를 그리는 데 필요한 최종 서식 (셀 서식 + 표 스타일 + 조건부 서식) */
final class CellLook {

    /** 테두리 선 하나 */
    static final class Line {
        final BorderStyle style;
        final Color color;

        Line(BorderStyle style, Color color) {
            this.style = style;
            this.color = color == null ? Color.BLACK : color;
        }

        boolean visible() {
            return style != null && style != BorderStyle.NONE;
        }

        /** 겹치는 테두리 중 우선할 선 (굵기 순) */
        int weight() {
            if (!visible()) {
                return 0;
            }
            switch (style) {
                case THICK:
                    return 60;
                case DOUBLE:
                    return 55;
                case MEDIUM:
                    return 50;
                case MEDIUM_DASHED:
                case MEDIUM_DASH_DOT:
                case MEDIUM_DASH_DOT_DOT:
                case SLANTED_DASH_DOT:
                    return 45;
                case THIN:
                    return 30;
                case DASHED:
                    return 25;
                case DOTTED:
                case DASH_DOT:
                case DASH_DOT_DOT:
                    return 20;
                case HAIR:
                    return 10;
                default:
                    return 15;
            }
        }
    }

    static final Line NONE = new Line(BorderStyle.NONE, null);

    // 채우기
    Color fill;
    FillPatternType pattern = FillPatternType.NO_FILL;
    Color patternColor;
    Color gradientEnd;
    double gradientAngle;

    // 테두리
    Line top = NONE;
    Line bottom = NONE;
    Line left = NONE;
    Line right = NONE;
    Line diagonal = NONE;
    boolean diagonalUp;
    boolean diagonalDown;

    // 글자
    TextStyle font = new TextStyle();
    HorizontalAlignment h = HorizontalAlignment.GENERAL;
    VerticalAlignment v = VerticalAlignment.BOTTOM;
    boolean wrap;
    boolean shrink;
    int indent;
    int rotation;

    // 조건부 서식
    DataBar dataBar;
    Icon icon;
    boolean hideValue;
    boolean cfFontColor; // 조건부 서식이 글자 색을 지정함 (표시 형식 색보다 우선)
    String numberFormat; // 조건부 서식의 표시 형식
    int numberFormatIndex = -1;

    static final class DataBar {
        Color color;
        Color border;
        boolean gradient = true;
        float start; // 0~1 (막대 시작 비율)
        float length; // 0~1
        boolean negative;
        Color negativeColor;
        float axis = -1; // 축 위치 0~1, -1이면 없음
    }

    static final class Icon {
        String set;
        int index;
        int count;
    }

    boolean hasFill() {
        return fill != null || gradientEnd != null || (pattern != FillPatternType.NO_FILL && patternColor != null);
    }

    CellLook copy() {
        CellLook c = new CellLook();
        c.fill = fill;
        c.pattern = pattern;
        c.patternColor = patternColor;
        c.gradientEnd = gradientEnd;
        c.gradientAngle = gradientAngle;
        c.top = top;
        c.bottom = bottom;
        c.left = left;
        c.right = right;
        c.diagonal = diagonal;
        c.diagonalUp = diagonalUp;
        c.diagonalDown = diagonalDown;
        c.font = font.copy();
        c.h = h;
        c.v = v;
        c.wrap = wrap;
        c.shrink = shrink;
        c.indent = indent;
        c.rotation = rotation;
        c.dataBar = dataBar;
        c.icon = icon;
        c.hideValue = hideValue;
        c.cfFontColor = cfFontColor;
        c.numberFormat = numberFormat;
        c.numberFormatIndex = numberFormatIndex;
        return c;
    }
}
