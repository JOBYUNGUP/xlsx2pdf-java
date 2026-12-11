package com.samsung.docgen.convert.docx;

import java.awt.Color;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;

import org.w3c.dom.Document;
import org.w3c.dom.Element;

/**
 * Word 스타일(styles.xml)·테마(theme1.xml) 해석.
 * 상속 순서: 문서 기본값 → (표 스타일) → 문단 스타일 → (번호 수준) → 직접 서식,
 * 글자: 문단 쪽 결과 → 글자 스타일 → 직접 서식.
 */
final class DocxStyles implements DocxProps.Theme {

    private final Map<String, Element> styles = new HashMap<String, Element>();
    private String defaultPara;
    private String defaultTable;
    private Element docRPr;
    private Element docPPr;
    private final Map<String, Color> themeColors = new HashMap<String, Color>();
    private final Map<String, String> fontScheme = new HashMap<String, String>();
    private final Map<String, Color> clrMap = new HashMap<String, Color>();
    private String eastAsiaLang = "ko-KR";

    /**
     * @param stylesXml styles.xml (없으면 null)
     * @param theme     테마 (색·글꼴, 없으면 null)
     * @param settings  settings.xml 뿌리 요소 (색 대응표 clrSchemeMapping 등)
     */
    DocxStyles(Document stylesXml, Document theme, Element settings) {
        if (theme != null) {
            readTheme(theme.getDocumentElement());
        }
        if (stylesXml != null) {
            Element root = stylesXml.getDocumentElement();
            Element dd = DocxXml.child(root, "w", "docDefaults");
            docRPr = DocxXml.path(dd, "w:rPrDefault", "w:rPr");
            docPPr = DocxXml.path(dd, "w:pPrDefault", "w:pPr");
            for (Element s : DocxXml.children(root, "w", "style")) {
                String id = DocxXml.attr(s, "styleId");
                if (id == null) {
                    continue;
                }
                styles.put(id, s);
                boolean def = Boolean.TRUE.equals(onAttr(DocxXml.attr(s, "default")));
                String type = DocxXml.attr(s, "type");
                if (def && "paragraph".equals(type) && defaultPara == null) {
                    defaultPara = id;
                } else if (def && "table".equals(type) && defaultTable == null) {
                    defaultTable = id;
                }
            }
            String lang = DocxXml.attr(DocxXml.child(docRPr, "w", "lang"), "eastAsia");
            if (lang != null) {
                eastAsiaLang = lang;
            }
        }
        if (settings != null) {
            String lang = DocxXml.attr(DocxXml.child(settings, "w", "themeFontLang"), "eastAsia");
            if (lang != null) {
                eastAsiaLang = lang;
            }
            Element map = DocxXml.child(settings, "w", "clrSchemeMapping");
            if (map != null) {
                String[][] pairs = {{"bg1", "background1"}, {"t1", "text1"}, {"bg2", "background2"},
                    {"t2", "text2"}};
                for (String[] p : pairs) {
                    String to = DocxXml.attr(map, p[0]);
                    if (to != null) {
                        Color c = themeColors.get(scheme(to));
                        if (c != null) {
                            clrMap.put(p[1], c);
                        }
                    }
                }
            }
        }
    }

    private static Boolean onAttr(String v) {
        if (v == null) {
            return null;
        }
        return v.equals("1") || v.equalsIgnoreCase("true") || v.equalsIgnoreCase("on");
    }

    String defaultParagraphStyle() {
        return defaultPara;
    }

    String defaultTableStyle() {
        return defaultTable;
    }

    Element style(String id) {
        return id == null ? null : styles.get(id);
    }

    /** 스타일 이름 → 스타일 id (머리글/바닥글·각주 스타일 등을 찾을 때) */
    String idByName(String name) {
        for (Map.Entry<String, Element> e : styles.entrySet()) {
            String n = DocxXml.val(e.getValue(), "name");
            if (n != null && n.equalsIgnoreCase(name)) {
                return e.getKey();
            }
        }
        return null;
    }

    /** basedOn 사슬 (뿌리 → 잎), 순환 방지 */
    List<Element> chain(String id) {
        List<Element> out = new ArrayList<Element>();
        String cur = id;
        int guard = 0;
        while (cur != null && guard++ < 20) {
            Element s = styles.get(cur);
            if (s == null || out.contains(s)) {
                break;
            }
            out.add(0, s);
            cur = DocxXml.val(s, "basedOn");
        }
        return out;
    }

    // ------------------------------------------------------------------ 테마

    /** 테마의 색 구성과 글꼴 구성(본문/제목, 문자 체계별) 읽기 */
    private void readTheme(Element root) {
        Element te = DocxXml.child(root, "a", "themeElements");
        Element cs = DocxXml.child(te, "a", "clrScheme");
        for (Element c : DocxXml.children(cs)) {
            Element srgb = DocxXml.child(c, "a", "srgbClr");
            Element sys = DocxXml.child(c, "a", "sysClr");
            Color col = null;
            if (srgb != null) {
                col = DocxXml.hex(srgb.getAttribute("val"));
            } else if (sys != null) {
                col = DocxXml.hex(sys.getAttribute("lastClr"));
                if (col == null) {
                    col = "window".equals(sys.getAttribute("val")) ? Color.WHITE : Color.BLACK;
                }
            }
            if (col != null) {
                themeColors.put(DocxXml.name(c), col);
            }
        }
        Element fs = DocxXml.child(te, "a", "fontScheme");
        for (String which : new String[] {"major", "minor"}) {
            Element f = DocxXml.child(fs, "a", which + "Font");
            if (f == null) {
                continue;
            }
            put(which + "|latin", DocxXml.child(f, "a", "latin"));
            put(which + "|ea", DocxXml.child(f, "a", "ea"));
            put(which + "|cs", DocxXml.child(f, "a", "cs"));
            for (Element s : DocxXml.children(f, "a", "font")) {
                String script = s.getAttribute("script");
                String face = s.getAttribute("typeface");
                if (script != null && face != null && !face.isEmpty()) {
                    fontScheme.put(which + "|" + script, face);
                }
            }
        }
    }

    /** 글꼴 구성 항목 등록 (typeface가 있을 때만) */
    private void put(String key, Element e) {
        if (e != null) {
            String t = e.getAttribute("typeface");
            if (t != null && !t.isEmpty()) {
                fontScheme.put(key, t);
            }
        }
    }

    /** Word 테마 색 이름(dark1 등) → 테마 XML 이름(dk1 등) */
    private static String scheme(String wordName) {
        switch (wordName) {
            case "dark1":
            case "text1":
                return "dk1";
            case "light1":
            case "background1":
                return "lt1";
            case "dark2":
            case "text2":
                return "dk2";
            case "light2":
            case "background2":
                return "lt2";
            case "hyperlink":
                return "hlink";
            case "followedHyperlink":
                return "folHlink";
            default:
                return wordName;   // accent1..6
        }
    }

    /** 테마 색 이름 → 색 */
    @Override
    public Color color(String themeColor) {
        if (themeColor == null) {
            return null;
        }
        Color m = clrMap.get(themeColor);
        if (m != null) {
            return m;
        }
        return themeColors.get(scheme(themeColor));
    }

    /** 차트용 테마 색 (lt1, dk1, lt2, dk2, accent1~6, hlink, folHlink 순) */
    Color[] chartColors() {
        String[] names = {"lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5",
            "accent6", "hlink", "folHlink"};
        Color[] out = new Color[names.length];
        for (int i = 0; i < names.length; i++) {
            out[i] = themeColors.get(names[i]);
        }
        return out;
    }

    /** 테마 글꼴 이름 (minorHAnsi 등) → 글꼴 */
    String themeFont(String theme) {
        if (theme == null) {
            return null;
        }
        String which = theme.startsWith("major") ? "major" : "minor";
        String rest = theme.substring(5);
        if (rest.equals("EastAsia")) {
            String ea = fontScheme.get(which + "|ea");
            if (ea != null) {
                return ea;
            }
            String script = scriptOf(eastAsiaLang);
            String s = script == null ? null : fontScheme.get(which + "|" + script);
            return s != null ? s : fontScheme.get(which + "|latin");
        }
        if (rest.equals("Bidi")) {
            String c = fontScheme.get(which + "|cs");
            return c != null ? c : fontScheme.get(which + "|Arab");
        }
        return fontScheme.get(which + "|latin");
    }

    /** 본문 글꼴 (차트 등): 한국어면 한글 글꼴 */
    String minorFont(boolean korean) {
        if (korean) {
            String h = themeFont("minorEastAsia");
            if (h != null) {
                return h;
            }
        }
        return fontScheme.get("minor|latin");
    }

    /** 제목 글꼴 (한국어면 테마의 한글 제목 글꼴 우선) */
    String majorFont(boolean korean) {
        if (korean) {
            String h = themeFont("majorEastAsia");
            if (h != null) {
                return h;
            }
        }
        return fontScheme.get("major|latin");
    }

    /** 언어 태그 → 테마 글꼴 문자 체계 (ko → Hang, ja → Jpan …, 없으면 Hang) */
    private static String scriptOf(String lang) {
        if (lang == null) {
            return "Hang";
        }
        String l = lang.toLowerCase(Locale.ROOT);
        if (l.startsWith("ko")) {
            return "Hang";
        }
        if (l.startsWith("ja")) {
            return "Jpan";
        }
        if (l.equals("zh-tw") || l.equals("zh-hk") || l.equals("zh-mo")) {
            return "Hant";
        }
        if (l.startsWith("zh")) {
            return "Hans";
        }
        return "Hang";
    }

    /** 테마 글꼴을 실제 이름으로 바꾸고 빈 값을 채움 */
    void finishFonts(DocxProps.RunProps r) {
        String a = r.asciiTheme != null ? themeFont(r.asciiTheme) : null;
        if (a != null) {
            r.ascii = a;
        }
        String h = r.hAnsiTheme != null ? themeFont(r.hAnsiTheme) : null;
        if (h != null) {
            r.hAnsi = h;
        }
        String e = r.eastAsiaTheme != null ? themeFont(r.eastAsiaTheme) : null;
        if (e != null) {
            r.eastAsia = e;
        }
        String c = r.csTheme != null ? themeFont(r.csTheme) : null;
        if (c != null) {
            r.cs = c;
        }
        r.asciiTheme = null;
        r.hAnsiTheme = null;
        r.eastAsiaTheme = null;
        r.csTheme = null;
        if (r.ascii == null) {
            r.ascii = r.hAnsi != null ? r.hAnsi : "Times New Roman";
        }
        if (r.hAnsi == null) {
            r.hAnsi = r.ascii;
        }
        if (r.eastAsia == null) {
            r.eastAsia = r.ascii;
        }
        if (r.cs == null) {
            r.cs = r.ascii;
        }
    }

    // ------------------------------------------------------------------ 해석

    /** 표 스타일에서 이 셀에 적용되는 문단·글자 속성 (적용 순서대로) */
    static final class TableText {
        final List<Element> pPr = new ArrayList<Element>();
        final List<Element> rPr = new ArrayList<Element>();
    }

    /** 문단 속성: 기본값 → (표 스타일) → 문단 스타일 → 직접 서식 (번호 수준 들여쓰기는 호출한 쪽에서 끼워 넣음) */
    DocxProps.ParaProps paragraph(String styleId, TableText table) {
        DocxProps.ParaProps p = new DocxProps.ParaProps();
        p.apply(docPPr, this);
        String id = styleId != null && styles.containsKey(styleId) ? styleId : defaultPara;
        boolean isDefault = id == null || id.equals(defaultPara);
        if (table != null && !isDefault) {
            for (Element e : table.pPr) {
                p.apply(e, this);
            }
        }
        for (Element s : chain(id)) {
            if ("paragraph".equals(DocxXml.attr(s, "type"))) {
                p.apply(DocxXml.child(s, "w", "pPr"), this);
            }
        }
        if (table != null && isDefault) {
            for (Element e : table.pPr) {
                p.apply(e, this);
            }
        }
        p.styleId = id;
        return p;
    }

    /** 문단 안 글자의 바탕 속성 (기본값 → 표 스타일 → 문단 스타일) */
    DocxProps.RunProps paragraphRun(String styleId, TableText table) {
        DocxProps.RunProps r = new DocxProps.RunProps();
        r.apply(docRPr, this);
        String id = styleId != null && styles.containsKey(styleId) ? styleId : defaultPara;
        boolean isDefault = id == null || id.equals(defaultPara);
        if (table != null && !isDefault) {
            for (Element e : table.rPr) {
                r.apply(e, this);
            }
        }
        for (Element s : chain(id)) {
            if ("paragraph".equals(DocxXml.attr(s, "type"))) {
                r.apply(DocxXml.child(s, "w", "rPr"), this);
            }
        }
        if (table != null && isDefault) {
            for (Element e : table.rPr) {
                r.apply(e, this);
            }
        }
        return r;
    }

    /** 글자 스타일·직접 서식 적용 (base 는 바꾸지 않음) */
    DocxProps.RunProps run(DocxProps.RunProps base, String charStyle, Element rPr) {
        DocxProps.RunProps r = base.copy();
        if (charStyle != null) {
            for (Element s : chain(charStyle)) {
                String t = DocxXml.attr(s, "type");
                if ("character".equals(t) || "paragraph".equals(t)) {
                    r.apply(DocxXml.child(s, "w", "rPr"), this);
                }
            }
        }
        r.apply(rPr, this);
        return r;
    }

    // ------------------------------------------------------------------ 표 스타일

    /** 표 스타일 사슬에서 모은 요소 */
    static final class TableStyle {
        final List<Element> tblPr = new ArrayList<Element>();
        final List<Element> trPr = new ArrayList<Element>();
        final List<Element> tcPr = new ArrayList<Element>();
        final List<Element> pPr = new ArrayList<Element>();
        final List<Element> rPr = new ArrayList<Element>();
        final Map<String, List<Element>> conditional = new HashMap<String, List<Element>>();
    }

    /** 표 스타일 (없으면 기본 표 스타일), 기반 스타일을 따라가며 속성을 합침 */
    TableStyle tableStyle(String id) {
        TableStyle ts = new TableStyle();
        String sid = id != null && styles.containsKey(id) ? id : defaultTable;
        for (Element s : chain(sid)) {
            if (!"table".equals(DocxXml.attr(s, "type"))) {
                continue;
            }
            add(ts.tblPr, DocxXml.child(s, "w", "tblPr"));
            add(ts.trPr, DocxXml.child(s, "w", "trPr"));
            add(ts.tcPr, DocxXml.child(s, "w", "tcPr"));
            add(ts.pPr, DocxXml.child(s, "w", "pPr"));
            add(ts.rPr, DocxXml.child(s, "w", "rPr"));
            for (Element c : DocxXml.children(s, "w", "tblStylePr")) {
                String type = DocxXml.attr(c, "type");
                if (type == null) {
                    continue;
                }
                List<Element> l = ts.conditional.get(type);
                if (l == null) {
                    l = new ArrayList<Element>();
                    ts.conditional.put(type, l);
                }
                l.add(c);
            }
        }
        return ts;
    }

    private static void add(List<Element> l, Element e) {
        if (e != null) {
            l.add(e);
        }
    }
}
