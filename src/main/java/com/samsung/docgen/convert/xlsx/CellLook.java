package com.samsung.docgen.convert.xlsx;

import java.awt.Color;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.VerticalAlignment;

/**
 * 셀 하나를 그리는 데 필요한 최종 서식.
 * <p>엑셀은 셀 서식 위에 표 스타일, 그 위에 조건부 서식을 겹쳐 최종 모양을 정합니다.
 * {@link Styles}가 셀 서식으로 기본 값을 만들고, {@link TableStyles}·{@link CondFormats}가 복사본({@link #copy()})에
 * 덮어써 이 객체를 완성합니다. {@link Page}는 이 값만 보고 채우기 → 테두리 → 글자 순으로 그립니다.
 */
public final class CellLook {

    /**
     * 테두리 선 하나 (모양 + 색).
     * 굵기·모양이 다른 테두리가 이웃 셀과 겹칠 때 엑셀은 "더 굵은 선"을 그림.
     * {@link #weight()}가 그 우선순위 (값이 클수록 우선, Excel 화면으로 확인한 순서).
     */
    public static final class Line {
        /** 선 모양 (POI 상수) */
        public final BorderStyle style;
        /** 선 색 (null을 받으면 검정) */
        public final Color color;

        Line(BorderStyle style, Color color) {
            this.style = style;
            this.color = color == null ? Color.BLACK : color;
        }

        /** 그릴 선인지 (없음이 아닌지) */
        public boolean visible() {
            return style != null && style != BorderStyle.NONE;
        }

        /** 겹치는 테두리 중 우선할 선 (굵기 순) */
        public int weight() {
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

    /** 테두리 없음 (공유 상수) */
    public static final Line NONE = new Line(BorderStyle.NONE, null);

    // 채우기
    /** 배경색 (단색 채우기 또는 무늬의 바탕색) */
    public Color fill;
    /** 무늬 종류 (SOLID_FOREGROUND면 fill 한 색으로 칠함) */
    public FillPatternType pattern = FillPatternType.NO_FILL;
    /** 무늬 선 색 */
    public Color patternColor;
    /** 그라데이션 끝 색 (null이면 그라데이션 아님) */
    public Color gradientEnd;
    /** 그라데이션 각도 (도, 0 = 왼쪽→오른쪽) */
    public double gradientAngle;

    // 테두리
    public Line top = NONE;
    public Line bottom = NONE;
    public Line left = NONE;
    public Line right = NONE;
    /** 대각선 (diagonalUp: 왼쪽 아래→오른쪽 위, diagonalDown: 왼쪽 위→오른쪽 아래) */
    public Line diagonal = NONE;
    public boolean diagonalUp;
    public boolean diagonalDown;

    // 글자
    public TextStyle font = new TextStyle();
    /** 가로 맞춤 (GENERAL: 숫자는 오른쪽, 글자는 왼쪽) */
    public HorizontalAlignment h = HorizontalAlignment.GENERAL;
    public VerticalAlignment v = VerticalAlignment.BOTTOM;
    public boolean wrap;
    public boolean shrink;
    /** 들여쓰기 단계 (1단계 = 기본 글꼴 숫자 폭의 3배) */
    public int indent;
    /** 글자 회전 (엑셀 값: 0~90 시계 반대, 91~180 시계 방향, 255 세로 쓰기) */
    public int rotation;

    // 조건부 서식
    /** 데이터 막대 (조건부 서식, 없으면 null) */
    public DataBar dataBar;
    /** 아이콘 (조건부 서식, 없으면 null) */
    public Icon icon;
    /** 아이콘·막대만 표시하고 값은 숨김 (showValue="0") */
    public boolean hideValue;
    public boolean cfFontColor; // 조건부 서식이 글자 색을 지정함 (표시 형식 색보다 우선)
    public String numberFormat; // 조건부 서식의 표시 형식
    int numberFormatIndex = -1;

    /** 데이터 막대 하나의 계산 결과 (셀 너비에 대한 비율) */
    public static final class DataBar {
        public Color color;
        Color border;
        public boolean gradient = true;
        public float start; // 0~1 (막대 시작 비율)
        public float length; // 0~1
        public boolean negative;
        Color negativeColor;
        float axis = -1; // 축 위치 0~1, -1이면 없음
    }

    /** 아이콘 집합 이름(예: 3TrafficLights1)과 그 안의 번호 */
    public static final class Icon {
        public String set;
        public int index;
        public int count;
    }

    /** 채울 배경이 있는지 (없으면 눈금선이 보임) */
    public boolean hasFill() {
        return fill != null || gradientEnd != null || (pattern != FillPatternType.NO_FILL && patternColor != null);
    }

    /** 덮어쓰기 전 복사 (글꼴도 깊은 복사, 테두리 선 객체는 바뀌지 않으므로 공유) */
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
