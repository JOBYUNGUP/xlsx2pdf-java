package com.samsung.docgen.convert.docx;

import java.awt.Color;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;

import org.w3c.dom.Element;
import org.w3c.dom.Node;

/**
 * Word XML(DOM) 읽기 도우미.
 * 접두어는 파일마다 다를 수 있으므로 이름공간 주소로 판단합니다 (전환형·엄격형 모두).
 */
public final class DocxXml {

    private static final Map<String, String> PREFIX = new HashMap<String, String>();

    static {
        PREFIX.put("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "w");
        PREFIX.put("http://purl.oclc.org/ooxml/wordprocessingml/main", "w");
        PREFIX.put("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "r");
        PREFIX.put("http://purl.oclc.org/ooxml/officeDocument/relationships", "r");
        PREFIX.put("http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing", "wp");
        PREFIX.put("http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing", "wp");
        PREFIX.put("http://schemas.openxmlformats.org/drawingml/2006/main", "a");
        PREFIX.put("http://purl.oclc.org/ooxml/drawingml/main", "a");
        PREFIX.put("http://schemas.openxmlformats.org/drawingml/2006/picture", "pic");
        PREFIX.put("http://purl.oclc.org/ooxml/drawingml/picture", "pic");
        PREFIX.put("http://schemas.openxmlformats.org/drawingml/2006/chart", "c");
        PREFIX.put("http://purl.oclc.org/ooxml/drawingml/chart", "c");
        PREFIX.put("http://schemas.microsoft.com/office/word/2010/wordprocessingShape", "wps");
        PREFIX.put("http://schemas.microsoft.com/office/word/2010/wordprocessingGroup", "wpg");
        PREFIX.put("http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas", "wpc");
        PREFIX.put("http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing", "wp14");
        PREFIX.put("http://schemas.openxmlformats.org/markup-compatibility/2006", "mc");
        PREFIX.put("urn:schemas-microsoft-com:vml", "v");
        PREFIX.put("urn:schemas-microsoft-com:office:office", "o");
        PREFIX.put("urn:schemas-microsoft-com:office:word", "w10");
        PREFIX.put("http://schemas.openxmlformats.org/officeDocument/2006/math", "m");
        PREFIX.put("http://schemas.microsoft.com/office/word/2010/wordml", "w14");
        PREFIX.put("http://schemas.microsoft.com/office/word/2012/wordml", "w15");
        PREFIX.put("http://schemas.openxmlformats.org/drawingml/2006/diagram", "dgm");
        PREFIX.put("http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas", "lc");
    }

    /** mc:Choice Requires 에서 이해하는 접두어 */
    static boolean understood(String prefix) {
        return "wps".equals(prefix) || "wpg".equals(prefix) || "wp14".equals(prefix) || "w14".equals(prefix)
                || "w15".equals(prefix) || "a14".equals(prefix) || "v".equals(prefix) || "wpc".equals(prefix);
    }

    private DocxXml() {
    }

    /** 요소의 통일 접두어 (모르는 이름공간이면 "?") */
    public static String px(Node n) {
        String ns = n.getNamespaceURI();
        if (ns == null) {
            return "";
        }
        String p = PREFIX.get(ns);
        return p == null ? "?" : p;
    }

    public static String name(Node n) {
        String l = n.getLocalName();
        return l == null ? n.getNodeName() : l;
    }

    public static boolean is(Node n, String prefix, String local) {
        return n != null && n.getNodeType() == Node.ELEMENT_NODE && local.equals(name(n)) && prefix.equals(px(n));
    }

    /** 자식 요소 목록 (null이면 빈 목록) */
    public static List<Element> children(Element e) {
        List<Element> out = new ArrayList<Element>();
        if (e == null) {
            return out;
        }
        for (Node n = e.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (n.getNodeType() == Node.ELEMENT_NODE) {
                out.add((Element) n);
            }
        }
        return out;
    }

    /** 이름이 같은 자식 요소들 (접두어는 DocxXml이 통일한 것) */
    public static List<Element> children(Element e, String prefix, String local) {
        List<Element> out = new ArrayList<Element>();
        if (e == null) {
            return out;
        }
        for (Node n = e.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (is(n, prefix, local)) {
                out.add((Element) n);
            }
        }
        return out;
    }

    /** 이름이 같은 첫 자식 요소 */
    public static Element child(Element e, String prefix, String local) {
        if (e == null) {
            return null;
        }
        for (Node n = e.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (is(n, prefix, local)) {
                return (Element) n;
            }
        }
        return null;
    }

    /** 경로로 자식 찾기: path("w:pPr","w:rPr") */
    static Element path(Element e, String... steps) {
        Element cur = e;
        for (String s : steps) {
            int c = s.indexOf(':');
            cur = child(cur, s.substring(0, c), s.substring(c + 1));
            if (cur == null) {
                return null;
            }
        }
        return cur;
    }

    /** 자손 중 첫 요소 (깊이 우선, 깊이 제한) */
    static Element descendant(Element e, String prefix, String local) {
        return descendant(e, prefix, local, 0);
    }

    /** 재귀 검색 (깊이 40 제한: 비정상적으로 깊은 XML로 스택이 넘치지 않게) */
    private static Element descendant(Element e, String prefix, String local, int depth) {
        if (e == null || depth > 40) {
            return null;
        }
        for (Node n = e.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (n.getNodeType() != Node.ELEMENT_NODE) {
                continue;
            }
            if (is(n, prefix, local)) {
                return (Element) n;
            }
            Element d = descendant((Element) n, prefix, local, depth + 1);
            if (d != null) {
                return d;
            }
        }
        return null;
    }

    /** w: 속성 (w:val 등). 이름공간 없는 속성도 허용 */
    static String attr(Element e, String local) {
        if (e == null) {
            return null;
        }
        org.w3c.dom.NamedNodeMap m = e.getAttributes();
        for (int i = 0; i < m.getLength(); i++) {
            Node a = m.item(i);
            String l = a.getLocalName() == null ? a.getNodeName() : a.getLocalName();
            if (local.equals(l)) {
                String p = px(a);
                if (p.equals("w") || p.equals("") || p.equals("r") || p.equals("m")) {
                    return a.getNodeValue();
                }
            }
        }
        return null;
    }

    /** 특정 이름공간 접두어의 속성 */
    static String attr(Element e, String prefix, String local) {
        if (e == null) {
            return null;
        }
        org.w3c.dom.NamedNodeMap m = e.getAttributes();
        for (int i = 0; i < m.getLength(); i++) {
            Node a = m.item(i);
            String l = a.getLocalName() == null ? a.getNodeName() : a.getLocalName();
            if (local.equals(l) && prefix.equals(px(a))) {
                return a.getNodeValue();
            }
        }
        return null;
    }

    /** 자식의 w:val */
    public static String val(Element e, String local) {
        return attr(child(e, "w", local), "val");
    }

    /** 켜기/끄기 값 (요소가 있고 val 이 없거나 true/1/on 이면 켜짐) */
    static Boolean onOff(Element e) {
        if (e == null) {
            return null;
        }
        String v = attr(e, "val");
        if (v == null) {
            return Boolean.TRUE;
        }
        v = v.trim().toLowerCase(Locale.ROOT);
        return !(v.equals("0") || v.equals("false") || v.equals("off") || v.equals("none"));
    }

    static Boolean onOff(Element parent, String local) {
        return onOff(child(parent, "w", local));
    }

    /** 정수 (실패 시 def) */
    static int integer(String s, int def) {
        if (s == null) {
            return def;
        }
        try {
            return (int) Math.round(Double.parseDouble(s.trim()));
        } catch (NumberFormatException e) {
            return def;
        }
    }

    /** 정수 문자열 (틀리면 기본값) */
    static long longValue(String s, long def) {
        if (s == null) {
            return def;
        }
        try {
            return Math.round(Double.parseDouble(s.trim()));
        } catch (NumberFormatException e) {
            return def;
        }
    }

    /** twip 값 → pt (단위 붙은 값 12pt, 1in, 2.5cm, 10mm 도 허용). 실패 시 def(pt) */
    static float twipsPt(String s, float def) {
        if (s == null) {
            return def;
        }
        String t = s.trim().toLowerCase(Locale.ROOT);
        try {
            if (t.endsWith("pt")) {
                return Float.parseFloat(t.substring(0, t.length() - 2));
            }
            if (t.endsWith("in")) {
                return Float.parseFloat(t.substring(0, t.length() - 2)) * 72f;
            }
            if (t.endsWith("cm")) {
                return Float.parseFloat(t.substring(0, t.length() - 2)) * 72f / 2.54f;
            }
            if (t.endsWith("mm")) {
                return Float.parseFloat(t.substring(0, t.length() - 2)) * 72f / 25.4f;
            }
            if (t.endsWith("pc") || t.endsWith("pi")) {
                return Float.parseFloat(t.substring(0, t.length() - 2)) * 12f;
            }
            float v = Float.parseFloat(t) / 20f;
            return Float.isNaN(v) || Float.isInfinite(v) ? def : v;
        } catch (NumberFormatException e) {
            return def;
        }
    }

    /** EMU → pt */
    static float emuPt(String s, float def) {
        if (s == null) {
            return def;
        }
        try {
            float v = (float) (Double.parseDouble(s.trim()) / 12700.0);
            return Float.isNaN(v) || Float.isInfinite(v) ? def : v;
        } catch (NumberFormatException e) {
            return def;
        }
    }

    /** RRGGBB → 색 (auto 나 잘못된 값은 null) */
    static Color hex(String s) {
        if (s == null) {
            return null;
        }
        String t = s.trim();
        if (t.length() != 6 || t.equalsIgnoreCase("auto")) {
            return null;
        }
        try {
            return new Color(Integer.parseInt(t, 16));
        } catch (NumberFormatException e) {
            return null;
        }
    }

    /** 요소 안 글자 (깊이 제한) */
    static String text(Element e) {
        StringBuilder sb = new StringBuilder();
        text(e, sb, 0);
        return sb.toString();
    }

    /** 글자 모으기 (깊이 40, 10만 자 제한) */
    private static void text(Node n, StringBuilder sb, int depth) {
        if (depth > 40 || sb.length() > 100000) {
            return;
        }
        for (Node c = n.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (c.getNodeType() == Node.TEXT_NODE || c.getNodeType() == Node.CDATA_SECTION_NODE) {
                sb.append(c.getNodeValue());
            } else if (c.getNodeType() == Node.ELEMENT_NODE) {
                text(c, sb, depth + 1);
            }
        }
    }

    /** VML 길이 (pt, in, cm, mm, px, 단위 없음=px) → pt */
    static float cssLength(String s, float def) {
        if (s == null) {
            return def;
        }
        String t = s.trim().toLowerCase(Locale.ROOT);
        try {
            if (t.endsWith("pt")) {
                return Float.parseFloat(t.substring(0, t.length() - 2));
            }
            if (t.endsWith("in")) {
                return Float.parseFloat(t.substring(0, t.length() - 2)) * 72f;
            }
            if (t.endsWith("cm")) {
                return Float.parseFloat(t.substring(0, t.length() - 2)) * 72f / 2.54f;
            }
            if (t.endsWith("mm")) {
                return Float.parseFloat(t.substring(0, t.length() - 2)) * 72f / 25.4f;
            }
            if (t.endsWith("px")) {
                return Float.parseFloat(t.substring(0, t.length() - 2)) * 0.75f;
            }
            if (t.endsWith("emu")) {
                return Float.parseFloat(t.substring(0, t.length() - 3)) / 12700f;
            }
            return Float.parseFloat(t) * 0.75f;
        } catch (NumberFormatException e) {
            return def;
        }
    }

    /** VML style="a:b;c:d" */
    static Map<String, String> css(String style) {
        Map<String, String> m = new HashMap<String, String>();
        if (style == null) {
            return m;
        }
        for (String part : style.split(";")) {
            int c = part.indexOf(':');
            if (c > 0) {
                m.put(part.substring(0, c).trim().toLowerCase(Locale.ROOT), part.substring(c + 1).trim());
            }
        }
        return m;
    }
}
