package com.samsung.docgen.convert.docx;

import java.awt.Color;
import java.util.ArrayList;
import java.util.Collections;
import java.util.Comparator;
import java.util.List;
import java.util.Locale;

import org.w3c.dom.Element;

/**
 * Word 글자·문단·표·셀 속성. 스타일 상속 순서대로 apply 를 여러 번 불러 덮어씁니다.
 * 길이 단위는 pt.
 */
final class DocxProps {

    private DocxProps() {
    }

    /** 테마 색 계산기 (w:themeColor) */
    interface Theme {
        Color color(String themeColor);
    }

    // ------------------------------------------------------------------ 테두리

    /** 테두리 선 (모양, 굵기 pt, 색, 글자와의 간격 pt) */
    static final class Border {
        final String style;   // single, double, dotted, dashed, thick ...
        final float width;    // pt
        final float space;    // pt
        final Color color;

        Border(String style, float width, float space, Color color) {
            this.style = style;
            this.width = width;
            this.space = space;
            this.color = color;
        }

        /** 실제로 그리는 전체 두께 (이중선 포함) */
        float total() {
            if ("double".equals(style)) {
                return width * 3;
            }
            if (style.startsWith("triple")) {
                return width * 5;
            }
            return width;
        }

        /** w:top 등 → 테두리 (nil/none 이면 NONE) */
        static Border parse(Element e, Theme theme) {
            if (e == null) {
                return null;
            }
            String v = DocxXml.attr(e, "val");
            if (v == null || v.equals("nil") || v.equals("none")) {
                return NONE;
            }
            float sz = DocxXml.integer(DocxXml.attr(e, "sz"), 4) / 8f;
            if (v.equals("thick")) {
                sz = Math.max(sz, 1.5f);
            }
            sz = Math.max(0.25f, Math.min(12f, sz));
            float space = DocxXml.integer(DocxXml.attr(e, "space"), 0);
            Color c = DocxXml.hex(DocxXml.attr(e, "color"));
            String tc = DocxXml.attr(e, "themeColor");
            if (c == null && tc != null && theme != null) {
                c = theme.color(tc);
            }
            return new Border(v, sz, Math.max(0, Math.min(31, space)), c == null ? Color.BLACK : c);
        }
    }

    /** 테두리 없음 표시 (상속을 끊음) */
    static final Border NONE = new Border("none", 0, 0, Color.BLACK);

    static boolean visible(Border b) {
        return b != null && b != NONE && b.width > 0;
    }

    // ------------------------------------------------------------------ 음영

    /** w:shd → 채우기 색 (없거나 투명이면 null) */
    static Color shading(Element shd, Theme theme) {
        if (shd == null) {
            return null;
        }
        String val = DocxXml.attr(shd, "val");
        Color fill = DocxXml.hex(DocxXml.attr(shd, "fill"));
        if (fill == null && theme != null && DocxXml.attr(shd, "themeFill") != null) {
            fill = tint(theme.color(DocxXml.attr(shd, "themeFill")), DocxXml.attr(shd, "themeFillTint"),
                    DocxXml.attr(shd, "themeFillShade"));
        }
        Color fg = DocxXml.hex(DocxXml.attr(shd, "color"));
        if (val == null || val.equals("clear") || val.equals("nil")) {
            return fill;
        }
        if (val.equals("solid")) {
            return fg == null ? Color.BLACK : fg;
        }
        if (val.startsWith("pct")) {
            int pct = DocxXml.integer(val.substring(3), 0);
            Color b = fill == null ? Color.WHITE : fill;
            Color f = fg == null ? Color.BLACK : fg;
            return mix(f, b, pct / 100f);
        }
        return fill;
    }

    static Color mix(Color f, Color b, float t) {
        t = Math.max(0, Math.min(1, t));
        return new Color(Math.round(f.getRed() * t + b.getRed() * (1 - t)),
                Math.round(f.getGreen() * t + b.getGreen() * (1 - t)),
                Math.round(f.getBlue() * t + b.getBlue() * (1 - t)));
    }

    /** themeTint / themeShade (16진수 00~FF) 적용 */
    static Color tint(Color c, String tint, String shade) {
        if (c == null) {
            return null;
        }
        try {
            if (tint != null) {
                float t = Integer.parseInt(tint.trim(), 16) / 255f;
                return mix(c, Color.WHITE, t);
            }
            if (shade != null) {
                float s = Integer.parseInt(shade.trim(), 16) / 255f;
                return mix(c, Color.BLACK, s);
            }
        } catch (NumberFormatException e) {
            return c;
        }
        return c;
    }

    // ------------------------------------------------------------------ 글자 속성

    /** 글자 속성 (글꼴 4종: ascii·hAnsi·eastAsia·cs, 크기, 굵게·기울임, 밑줄, 색, 강조, 자간, 위·아래 첨자 …) */
    static final class RunProps {
        String ascii;
        String hAnsi;
        String eastAsia;
        String cs;
        String asciiTheme;
        String hAnsiTheme;
        String eastAsiaTheme;
        String csTheme;
        String hint;
        float size = 10f;
        boolean bold;
        boolean italic;
        boolean caps;
        boolean smallCaps;
        boolean strike;
        boolean dstrike;
        boolean vanish;
        String underline;          // null 이면 없음
        Color underlineColor;
        Color color;               // null 이면 자동(검정)
        Color highlight;
        Color shading;
        int vertAlign;             // 0 보통, 1 위 첨자, 2 아래 첨자
        float spacing;             // 글자 간격 (pt)
        float position;            // 기준선 올림 (pt)
        float scale = 100f;        // 장평 (%)
        float kern;                // 이 크기(pt) 이상이면 글자 쌍 간격 조정, 0 이면 안 함
        String eastAsiaLang;
        String href;               // 하이퍼링크 (실행 중 설정)

        /** 복사본 (스타일 상속 단계마다 덮어쓰기 전에 사용) */
        RunProps copy() {
            RunProps r = new RunProps();
            r.ascii = ascii;
            r.hAnsi = hAnsi;
            r.eastAsia = eastAsia;
            r.cs = cs;
            r.asciiTheme = asciiTheme;
            r.hAnsiTheme = hAnsiTheme;
            r.eastAsiaTheme = eastAsiaTheme;
            r.csTheme = csTheme;
            r.hint = hint;
            r.size = size;
            r.bold = bold;
            r.italic = italic;
            r.caps = caps;
            r.smallCaps = smallCaps;
            r.strike = strike;
            r.dstrike = dstrike;
            r.vanish = vanish;
            r.underline = underline;
            r.underlineColor = underlineColor;
            r.color = color;
            r.highlight = highlight;
            r.shading = shading;
            r.vertAlign = vertAlign;
            r.spacing = spacing;
            r.position = position;
            r.scale = scale;
            r.kern = kern;
            r.eastAsiaLang = eastAsiaLang;
            r.href = href;
            return r;
        }

        /** w:rPr 적용 */
        void apply(Element rPr, Theme theme) {
            if (rPr == null) {
                return;
            }
            for (Element e : DocxXml.children(rPr)) {
                if (!"w".equals(DocxXml.px(e))) {
                    continue;
                }
                String n = DocxXml.name(e);
                switch (n) {
                    case "rFonts":
                        fonts(e);
                        break;
                    case "sz": {
                        int v = DocxXml.integer(DocxXml.attr(e, "val"), -1);
                        if (v > 0) {
                            size = Math.max(1f, Math.min(1638f, v / 2f));
                        }
                        break;
                    }
                    case "b":
                        bold = DocxXml.onOff(e);
                        break;
                    case "i":
                        italic = DocxXml.onOff(e);
                        break;
                    case "caps":
                        caps = DocxXml.onOff(e);
                        break;
                    case "smallCaps":
                        smallCaps = DocxXml.onOff(e);
                        break;
                    case "strike":
                        strike = DocxXml.onOff(e);
                        break;
                    case "dstrike":
                        dstrike = DocxXml.onOff(e);
                        break;
                    case "vanish":
                        vanish = DocxXml.onOff(e);
                        break;
                    case "u": {
                        String v = DocxXml.attr(e, "val");
                        underline = v == null || v.equals("none") ? null : v;
                        Color uc = DocxXml.hex(DocxXml.attr(e, "color"));
                        underlineColor = uc;
                        break;
                    }
                    case "color": {
                        Color c = DocxXml.hex(DocxXml.attr(e, "val"));
                        String tc = DocxXml.attr(e, "themeColor");
                        if (c == null && tc != null && theme != null) {
                            c = tint(theme.color(tc), DocxXml.attr(e, "themeTint"), DocxXml.attr(e, "themeShade"));
                        }
                        color = c;
                        break;
                    }
                    case "highlight":
                        highlight = highlightColor(DocxXml.attr(e, "val"));
                        break;
                    case "shd":
                        shading = shading(e, theme);
                        break;
                    case "vertAlign": {
                        String v = DocxXml.attr(e, "val");
                        vertAlign = "superscript".equals(v) ? 1 : "subscript".equals(v) ? 2 : 0;
                        break;
                    }
                    case "spacing":
                        spacing = Math.max(-100f, Math.min(100f, DocxXml.twipsPt(DocxXml.attr(e, "val"), 0)));
                        break;
                    case "position":
                        position = Math.max(-500f, Math.min(500f, DocxXml.integer(DocxXml.attr(e, "val"), 0) / 2f));
                        break;
                    case "kern":
                        kern = Math.max(0f, Math.min(1638f, DocxXml.integer(DocxXml.attr(e, "val"), 0) / 2f));
                        break;
                    case "w": {
                        String v = DocxXml.attr(e, "val");
                        if (v != null) {
                            scale = Math.max(1f, Math.min(600f, DocxXml.integer(v.replace("%", ""), 100)));
                        }
                        break;
                    }
                    case "lang":
                        if (DocxXml.attr(e, "eastAsia") != null) {
                            eastAsiaLang = DocxXml.attr(e, "eastAsia");
                        }
                        break;
                    default:
                        break;
                }
            }
        }

        /** w:rFonts: 문자 범위별 글꼴 (테마 글꼴 지정이면 테마에서 이름을 찾음) */
        private void fonts(Element e) {
            String v;
            if ((v = DocxXml.attr(e, "ascii")) != null) {
                ascii = v;
                asciiTheme = null;
            }
            if ((v = DocxXml.attr(e, "hAnsi")) != null) {
                hAnsi = v;
                hAnsiTheme = null;
            }
            if ((v = DocxXml.attr(e, "eastAsia")) != null) {
                eastAsia = v;
                eastAsiaTheme = null;
            }
            if ((v = DocxXml.attr(e, "cs")) != null) {
                cs = v;
                csTheme = null;
            }
            // 테마 글꼴이 있으면 이름보다 우선
            if ((v = DocxXml.attr(e, "asciiTheme")) != null) {
                asciiTheme = v;
            }
            if ((v = DocxXml.attr(e, "hAnsiTheme")) != null) {
                hAnsiTheme = v;
            }
            if ((v = DocxXml.attr(e, "eastAsiaTheme")) != null) {
                eastAsiaTheme = v;
            }
            if ((v = DocxXml.attr(e, "cstheme")) != null) {
                csTheme = v;
            }
            if ((v = DocxXml.attr(e, "hint")) != null) {
                hint = v;
            }
        }
    }

    /** 강조 표시 색 이름(yellow, green …) → 색 */
    static Color highlightColor(String v) {
        if (v == null) {
            return null;
        }
        switch (v) {
            case "yellow":
                return new Color(0xFFFF00);
            case "green":
                return new Color(0x00FF00);
            case "cyan":
                return new Color(0x00FFFF);
            case "magenta":
                return new Color(0xFF00FF);
            case "blue":
                return new Color(0x0000FF);
            case "red":
                return new Color(0xFF0000);
            case "darkBlue":
                return new Color(0x000080);
            case "darkCyan":
                return new Color(0x008080);
            case "darkGreen":
                return new Color(0x008000);
            case "darkMagenta":
                return new Color(0x800080);
            case "darkRed":
                return new Color(0x800000);
            case "darkYellow":
                return new Color(0x808000);
            case "darkGray":
                return new Color(0x808080);
            case "lightGray":
                return new Color(0xC0C0C0);
            case "black":
                return Color.BLACK;
            case "white":
                return Color.WHITE;
            default:
                return null;
        }
    }

    // ------------------------------------------------------------------ 탭

    /** 탭 위치 (위치 pt, 맞춤 종류, 채움 글자) */
    static final class Tab {
        final float pos;      // 왼쪽 여백 기준 pt
        final String type;    // left, center, right, decimal, bar, clear
        final char leader;    // 0 없음

        Tab(float pos, String type, char leader) {
            this.pos = pos;
            this.type = type;
            this.leader = leader;
        }
    }

    // ------------------------------------------------------------------ 문단 속성

    /** 문단 속성 (스타일, 맞춤, 들여쓰기, 간격·줄 간격, 탭, 테두리, 음영, 번호, 쪽 나누기 관련) */
    static final class ParaProps {
        String styleId;
        String jc = "left";
        float indLeft;
        float indRight;
        float firstLine;            // 음수면 내어쓰기
        float firstLineChars = Float.NaN;   // 글자 단위 (1/100 글자) 값이 있으면 글자 크기로 환산
        float leftChars = Float.NaN;
        float rightChars = Float.NaN;
        float before;
        float after;
        float beforeLines = Float.NaN;
        float afterLines = Float.NaN;
        boolean beforeAuto;
        boolean afterAuto;
        float line = 240f;          // auto 이면 1/240 줄, 아니면 pt
        String lineRule = "auto";   // auto, exact, atLeast
        boolean contextualSpacing;
        boolean keepNext;
        boolean keepLines;
        boolean pageBreakBefore;
        boolean widowControl = true;
        boolean snapToGrid = true;
        boolean wordWrap = true;
        List<Tab> tabs = new ArrayList<Tab>();
        String numId;
        int ilvl;
        Border top;
        Border bottom;
        Border left;
        Border right;
        Border between;
        Color shading;
        boolean suppressLineNumbers;
        int outlineLvl = 9;

        /** 복사본 */
        ParaProps copy() {
            ParaProps p = new ParaProps();
            p.styleId = styleId;
            p.jc = jc;
            p.indLeft = indLeft;
            p.indRight = indRight;
            p.firstLine = firstLine;
            p.firstLineChars = firstLineChars;
            p.leftChars = leftChars;
            p.rightChars = rightChars;
            p.before = before;
            p.after = after;
            p.beforeLines = beforeLines;
            p.afterLines = afterLines;
            p.beforeAuto = beforeAuto;
            p.afterAuto = afterAuto;
            p.line = line;
            p.lineRule = lineRule;
            p.contextualSpacing = contextualSpacing;
            p.keepNext = keepNext;
            p.keepLines = keepLines;
            p.pageBreakBefore = pageBreakBefore;
            p.widowControl = widowControl;
            p.snapToGrid = snapToGrid;
            p.wordWrap = wordWrap;
            p.tabs = new ArrayList<Tab>(tabs);
            p.numId = numId;
            p.ilvl = ilvl;
            p.top = top;
            p.bottom = bottom;
            p.left = left;
            p.right = right;
            p.between = between;
            p.shading = shading;
            p.suppressLineNumbers = suppressLineNumbers;
            p.outlineLvl = outlineLvl;
            return p;
        }

        /** w:pPr 적용 (rPr, sectPr, numPr 의 처리는 호출한 쪽에서) */
        void apply(Element pPr, Theme theme) {
            if (pPr == null) {
                return;
            }
            for (Element e : DocxXml.children(pPr)) {
                if (!"w".equals(DocxXml.px(e))) {
                    continue;
                }
                String n = DocxXml.name(e);
                switch (n) {
                    case "jc": {
                        String v = DocxXml.attr(e, "val");
                        if (v != null) {
                            jc = v.equals("start") ? "left" : v.equals("end") ? "right"
                                    : v.equals("lowKashida") || v.equals("mediumKashida") || v.equals("highKashida")
                                    || v.equals("thaiDistribute") ? "both" : v;
                        }
                        break;
                    }
                    case "ind":
                        indent(e);
                        break;
                    case "spacing":
                        spacing(e);
                        break;
                    case "contextualSpacing":
                        contextualSpacing = DocxXml.onOff(e);
                        break;
                    case "keepNext":
                        keepNext = DocxXml.onOff(e);
                        break;
                    case "keepLines":
                        keepLines = DocxXml.onOff(e);
                        break;
                    case "pageBreakBefore":
                        pageBreakBefore = DocxXml.onOff(e);
                        break;
                    case "widowControl":
                        widowControl = DocxXml.onOff(e);
                        break;
                    case "snapToGrid":
                        snapToGrid = DocxXml.onOff(e);
                        break;
                    case "wordWrap":
                        wordWrap = DocxXml.onOff(e);
                        break;
                    case "tabs":
                        tabs(e);
                        break;
                    case "numPr": {
                        String id = DocxXml.val(e, "numId");
                        if (id != null) {
                            numId = id;
                        }
                        String lvl = DocxXml.val(e, "ilvl");
                        if (lvl != null) {
                            ilvl = Math.max(0, Math.min(8, DocxXml.integer(lvl, 0)));
                        }
                        break;
                    }
                    case "pBdr":
                        for (Element b : DocxXml.children(e)) {
                            Border br = Border.parse(b, theme);
                            String bn = DocxXml.name(b);
                            if (bn.equals("top")) {
                                top = br;
                            } else if (bn.equals("bottom")) {
                                bottom = br;
                            } else if (bn.equals("left") || bn.equals("start")) {
                                left = br;
                            } else if (bn.equals("right") || bn.equals("end")) {
                                right = br;
                            } else if (bn.equals("between")) {
                                between = br;
                            }
                        }
                        break;
                    case "shd":
                        shading = shading(e, theme);
                        break;
                    case "suppressLineNumbers":
                        suppressLineNumbers = DocxXml.onOff(e);
                        break;
                    case "outlineLvl":
                        outlineLvl = DocxXml.integer(DocxXml.attr(e, "val"), 9);
                        break;
                    default:
                        break;
                }
            }
        }

        /** w:ind: 왼쪽·오른쪽·첫 줄·내어쓰기 (글자 단위 값 chars도 처리) */
        private void indent(Element e) {
            String v;
            if ((v = first(e, "left", "start")) != null) {
                indLeft = DocxXml.twipsPt(v, indLeft);
                leftChars = Float.NaN;
            }
            if ((v = first(e, "right", "end")) != null) {
                indRight = DocxXml.twipsPt(v, indRight);
                rightChars = Float.NaN;
            }
            if ((v = DocxXml.attr(e, "firstLine")) != null) {
                firstLine = DocxXml.twipsPt(v, 0);
                firstLineChars = Float.NaN;
            }
            if ((v = DocxXml.attr(e, "hanging")) != null) {
                firstLine = -DocxXml.twipsPt(v, 0);
                firstLineChars = Float.NaN;
            }
            if ((v = first(e, "leftChars", "startChars")) != null) {
                int c = DocxXml.integer(v, 0);
                leftChars = c == 0 ? Float.NaN : c / 100f;
            }
            if ((v = first(e, "rightChars", "endChars")) != null) {
                int c = DocxXml.integer(v, 0);
                rightChars = c == 0 ? Float.NaN : c / 100f;
            }
            if ((v = DocxXml.attr(e, "firstLineChars")) != null) {
                int c = DocxXml.integer(v, 0);
                firstLineChars = c == 0 ? Float.NaN : c / 100f;
            }
            if ((v = DocxXml.attr(e, "hangingChars")) != null) {
                int c = DocxXml.integer(v, 0);
                firstLineChars = c == 0 ? Float.NaN : -c / 100f;
            }
        }

        private static String first(Element e, String a, String b) {
            String v = DocxXml.attr(e, a);
            return v != null ? v : DocxXml.attr(e, b);
        }

        /** w:spacing: 단락 앞뒤 간격, 줄 간격 규칙(auto 배수 / atLeast 최소 / exact 고정), 자동 간격 */
        private void spacing(Element e) {
            String v;
            if ((v = DocxXml.attr(e, "before")) != null) {
                before = Math.max(0, DocxXml.twipsPt(v, 0));
            }
            if ((v = DocxXml.attr(e, "after")) != null) {
                after = Math.max(0, DocxXml.twipsPt(v, 0));
            }
            if ((v = DocxXml.attr(e, "beforeLines")) != null) {
                int c = DocxXml.integer(v, 0);
                beforeLines = c == 0 ? Float.NaN : c / 100f;
            }
            if ((v = DocxXml.attr(e, "afterLines")) != null) {
                int c = DocxXml.integer(v, 0);
                afterLines = c == 0 ? Float.NaN : c / 100f;
            }
            if ((v = DocxXml.attr(e, "beforeAutospacing")) != null) {
                beforeAuto = !("0".equals(v) || "false".equals(v) || "off".equals(v));
            }
            if ((v = DocxXml.attr(e, "afterAutospacing")) != null) {
                afterAuto = !("0".equals(v) || "false".equals(v) || "off".equals(v));
            }
            if ((v = DocxXml.attr(e, "lineRule")) != null) {
                lineRule = v.equals("exact") || v.equals("atLeast") ? v : "auto";
            }
            if ((v = DocxXml.attr(e, "line")) != null) {
                if ("auto".equals(lineRule)) {
                    int l = DocxXml.integer(v, 240);
                    line = Math.max(6, Math.min(240 * 132, l));
                } else {
                    line = Math.max(0, Math.min(1584f, DocxXml.twipsPt(v, 12)));
                }
            }
        }

        /** w:tabs: 탭 위치 추가·지우기(clear), 위치 순 정렬 */
        private void tabs(Element e) {
            List<Tab> list = new ArrayList<Tab>(tabs);
            for (Element t : DocxXml.children(e, "w", "tab")) {
                String type = DocxXml.attr(t, "val");
                float pos = DocxXml.twipsPt(DocxXml.attr(t, "pos"), Float.NaN);
                if (type == null || Float.isNaN(pos)) {
                    continue;
                }
                type = type.equals("start") ? "left" : type.equals("end") ? "right" : type;
                // 같은 위치의 탭은 바꿈 (clear 는 지움)
                for (int i = list.size() - 1; i >= 0; i--) {
                    if (Math.abs(list.get(i).pos - pos) < 0.05f) {
                        list.remove(i);
                    }
                }
                if (!type.equals("clear") && !type.equals("num")) {
                    list.add(new Tab(pos, type, leader(DocxXml.attr(t, "leader"))));
                }
            }
            Collections.sort(list, new Comparator<Tab>() {
                @Override
                public int compare(Tab a, Tab b) {
                    return Float.compare(a.pos, b.pos);
                }
            });
            if (list.size() > 64) {
                list = new ArrayList<Tab>(list.subList(0, 64));
            }
            tabs = list;
        }

        /** 탭 채움 글자 (dot → '.', hyphen → '-', underscore → '_' …) */
        private static char leader(String v) {
            if (v == null) {
                return 0;
            }
            switch (v) {
                case "dot":
                    return '.';
                case "hyphen":
                    return '-';
                case "underscore":
                case "heavy":
                    return '_';
                case "middleDot":
                    return '·';
                default:
                    return 0;
            }
        }
    }

    // ------------------------------------------------------------------ 표·셀 속성

    /** 표 속성 (맞춤, 들여쓰기, 너비, 고정 배치, 테두리, 셀 여백·간격, 음영, 줄무늬 행·열 수) */
    static final class TableProps {
        String jc = "left";
        float ind;
        float width = Float.NaN;          // pt (dxa)
        float widthPct = Float.NaN;       // 0~1 (pct)
        boolean fixed;
        Border top;
        Border bottom;
        Border left;
        Border right;
        Border insideH;
        Border insideV;
        float marTop = Float.NaN;
        float marBottom = Float.NaN;
        float marLeft = Float.NaN;
        float marRight = Float.NaN;
        float cellSpacing;
        Color shading;
        int rowBand = 1;
        int colBand = 1;

        /** w:tblPr 덮어쓰기 */
        void apply(Element tblPr, Theme theme) {
            if (tblPr == null) {
                return;
            }
            for (Element e : DocxXml.children(tblPr)) {
                if (!"w".equals(DocxXml.px(e))) {
                    continue;
                }
                switch (DocxXml.name(e)) {
                    case "jc": {
                        String v = DocxXml.attr(e, "val");
                        if (v != null) {
                            jc = v.equals("start") ? "left" : v.equals("end") ? "right" : v;
                        }
                        break;
                    }
                    case "tblInd":
                        if ("dxa".equals(type(e))) {
                            ind = DocxXml.twipsPt(DocxXml.attr(e, "w"), 0);
                        }
                        break;
                    case "tblW": {
                        String t = type(e);
                        String w = DocxXml.attr(e, "w");
                        if ("pct".equals(t) && w != null) {
                            widthPct = w.endsWith("%") ? DocxXml.integer(w.replace("%", ""), 100) / 100f
                                    : DocxXml.integer(w, 5000) / 5000f;
                            width = Float.NaN;
                        } else if ("dxa".equals(t)) {
                            float v = DocxXml.twipsPt(w, Float.NaN);
                            if (v > 0) {
                                width = v;
                                widthPct = Float.NaN;
                            }
                        }
                        break;
                    }
                    case "tblLayout":
                        fixed = "fixed".equals(DocxXml.attr(e, "type"));
                        break;
                    case "tblBorders":
                        for (Element b : DocxXml.children(e)) {
                            Border br = Border.parse(b, theme);
                            switch (DocxXml.name(b)) {
                                case "top":
                                    top = br;
                                    break;
                                case "bottom":
                                    bottom = br;
                                    break;
                                case "left":
                                case "start":
                                    left = br;
                                    break;
                                case "right":
                                case "end":
                                    right = br;
                                    break;
                                case "insideH":
                                    insideH = br;
                                    break;
                                case "insideV":
                                    insideV = br;
                                    break;
                                default:
                                    break;
                            }
                        }
                        break;
                    case "tblCellMar":
                        for (Element m : DocxXml.children(e)) {
                            if (!"dxa".equals(type(m)) && type(m) != null) {
                                continue;
                            }
                            float v = DocxXml.twipsPt(DocxXml.attr(m, "w"), Float.NaN);
                            switch (DocxXml.name(m)) {
                                case "top":
                                    marTop = v;
                                    break;
                                case "bottom":
                                    marBottom = v;
                                    break;
                                case "left":
                                case "start":
                                    marLeft = v;
                                    break;
                                case "right":
                                case "end":
                                    marRight = v;
                                    break;
                                default:
                                    break;
                            }
                        }
                        break;
                    case "tblCellSpacing":
                        cellSpacing = Math.max(0, Math.min(50, DocxXml.twipsPt(DocxXml.attr(e, "w"), 0)));
                        break;
                    case "shd":
                        shading = shading(e, theme);
                        break;
                    case "tblStyleRowBandSize":
                        rowBand = Math.max(1, Math.min(50, DocxXml.integer(DocxXml.attr(e, "val"), 1)));
                        break;
                    case "tblStyleColBandSize":
                        colBand = Math.max(1, Math.min(50, DocxXml.integer(DocxXml.attr(e, "val"), 1)));
                        break;
                    default:
                        break;
                }
            }
        }
    }

    static String type(Element e) {
        String t = DocxXml.attr(e, "type");
        return t == null ? null : t.toLowerCase(Locale.ROOT);
    }

    /** 셀 속성 (네 변·대각선 테두리, 음영, 여백, 세로 맞춤, 줄 바꿈 안 함) */
    static final class CellProps {
        Border top;
        Border bottom;
        Border left;
        Border right;
        Border tl2br;
        Border tr2bl;
        Color shading;
        float marTop = Float.NaN;
        float marBottom = Float.NaN;
        float marLeft = Float.NaN;
        float marRight = Float.NaN;
        String vAlign = "top";
        boolean noWrap;

        /** w:tcPr 덮어쓰기 */
        void apply(Element tcPr, Theme theme) {
            if (tcPr == null) {
                return;
            }
            for (Element e : DocxXml.children(tcPr)) {
                if (!"w".equals(DocxXml.px(e))) {
                    continue;
                }
                switch (DocxXml.name(e)) {
                    case "tcBorders":
                        for (Element b : DocxXml.children(e)) {
                            Border br = Border.parse(b, theme);
                            switch (DocxXml.name(b)) {
                                case "top":
                                    top = br;
                                    break;
                                case "bottom":
                                    bottom = br;
                                    break;
                                case "left":
                                case "start":
                                    left = br;
                                    break;
                                case "right":
                                case "end":
                                    right = br;
                                    break;
                                case "tl2br":
                                    tl2br = br;
                                    break;
                                case "tr2bl":
                                    tr2bl = br;
                                    break;
                                default:
                                    break;
                            }
                        }
                        break;
                    case "shd": {
                        Color c = shading(e, theme);
                        // fill="auto" 등 투명 음영은 표 스타일의 음영을 지우지 않음
                        if (c != null) {
                            shading = c;
                        }
                        break;
                    }
                    case "tcMar":
                        for (Element m : DocxXml.children(e)) {
                            if (!"dxa".equals(type(m)) && type(m) != null) {
                                continue;
                            }
                            float v = DocxXml.twipsPt(DocxXml.attr(m, "w"), Float.NaN);
                            switch (DocxXml.name(m)) {
                                case "top":
                                    marTop = v;
                                    break;
                                case "bottom":
                                    marBottom = v;
                                    break;
                                case "left":
                                case "start":
                                    marLeft = v;
                                    break;
                                case "right":
                                case "end":
                                    marRight = v;
                                    break;
                                default:
                                    break;
                            }
                        }
                        break;
                    case "vAlign": {
                        String v = DocxXml.attr(e, "val");
                        if (v != null) {
                            vAlign = v;
                        }
                        break;
                    }
                    case "noWrap":
                        noWrap = DocxXml.onOff(e);
                        break;
                    default:
                        break;
                }
            }
        }
    }
}
