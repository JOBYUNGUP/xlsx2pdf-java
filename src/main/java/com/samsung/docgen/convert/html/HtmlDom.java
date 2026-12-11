package com.samsung.docgen.convert.html;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import com.samsung.docgen.core.ConversionLimitException;

/**
 * 간단한 HTML 구문 분석기 (외부 라이브러리 없음).
 *
 * <ul>
 * <li>브라우저처럼 관대하게 읽음: 닫지 않은 td/tr/p/li, 대소문자, 따옴표 없는 속성 값</li>
 * <li>DOCTYPE·처리 명령은 무시하고, 개체(entity)는 내장 표와 숫자 참조만 해석 (외부 개체·DTD 없음)</li>
 * <li>script 내용은 버림. 노드 수·중첩 깊이 제한을 넘으면 ConversionLimitException</li>
 * </ul>
 */
final class HtmlDom {

    /** 요소 또는 글자 노드 */
    static final class Node {
        /** 요소 이름 (소문자). 글자 노드면 null */
        final String tag;
        /** 속성 (이름은 소문자, 값은 개체 해석 후). 글자 노드면 빈 맵 */
        final Map<String, String> attrs;
        /** 자식 노드 (글자 노드면 빈 목록) */
        final List<Node> children;
        /** 글자 노드의 내용 (개체 해석 후) */
        final String text;
        Node parent;

        /** 요소 노드 */
        Node(String tag, Map<String, String> attrs) {
            this.tag = tag;
            this.attrs = attrs;
            this.children = new ArrayList<Node>();
            this.text = null;
        }

        /** 글자 노드 */
        Node(String text) {
            this.tag = null;
            this.attrs = Collections.emptyMap();
            this.children = Collections.emptyList();
            this.text = text;
        }

        boolean isText() {
            return tag == null;
        }

        String attr(String name) {
            return attrs.get(name);
        }

        boolean is(String name) {
            return name.equals(tag);
        }

        /** class 속성에 그 이름이 있는지 (공백으로 나눈 낱말 단위) */
        boolean hasClass(String c) {
            String v = attrs.get("class");
            if (v == null) {
                return false;
            }
            for (String s : v.split("[ \t\r\n\f]+")) {
                if (s.equals(c)) {
                    return true;
                }
            }
            return false;
        }

        /** 자식 추가 */
        void add(Node n) {
            n.parent = this;
            children.add(n);
        }

        /** 자손 중 첫 요소 (깊이 우선). 없으면 null */
        Node find(String name) {
            for (Node c : children) {
                if (name.equals(c.tag)) {
                    return c;
                }
                Node f = c.isText() ? null : c.find(name);
                if (f != null) {
                    return f;
                }
            }
            return null;
        }

        /** 자손 중 이름이 같은 모든 요소 (문서 순서) */
        void findAll(String name, List<Node> out) {
            for (Node c : children) {
                if (name.equals(c.tag)) {
                    out.add(c);
                }
                if (!c.isText()) {
                    c.findAll(name, out);
                }
            }
        }

        /** 모든 글자를 이어 붙임 (공백 정리 없음) */
        String textContent() {
            StringBuilder sb = new StringBuilder();
            appendText(sb);
            return sb.toString();
        }

        /** 자손 글자를 모두 이어 붙임 */
        private void appendText(StringBuilder sb) {
            if (isText()) {
                sb.append(text);
                return;
            }
            for (Node c : children) {
                c.appendText(sb);
            }
        }
    }

    static final Set<String> VOID = new HashSet<String>(Arrays.asList(
            "area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track",
            "wbr", "basefont", "frame", "keygen"));
    /** 내용을 그대로 읽는 요소 (태그 해석 안 함) */
    private static final Set<String> RAW = new HashSet<String>(Arrays.asList(
            "script", "style", "xmp", "iframe", "noembed", "noframes", "plaintext"));
    /** 내용을 글자로 읽는 요소 (개체만 해석) */
    private static final Set<String> RCDATA = new HashSet<String>(Arrays.asList("title", "textarea"));
    /** 표 구조 요소 */
    private static final Set<String> TABLE_SECTIONS = new HashSet<String>(Arrays.asList("tbody", "thead", "tfoot"));
    /** 열린 p를 닫는 블록 요소 */
    private static final Set<String> CLOSES_P = new HashSet<String>(Arrays.asList(
            "address", "article", "aside", "blockquote", "div", "dl", "fieldset", "footer", "form", "h1", "h2",
            "h3", "h4", "h5", "h6", "header", "hr", "main", "nav", "ol", "p", "pre", "section", "table", "ul",
            "figure", "figcaption", "details", "summary", "menu"));

    /** 해석할 HTML 전체 */
    private final String s;
    private final int maxNodes;
    private final int maxDepth;
    /** 읽는 위치 */
    private int pos;
    private int nodes;
    private final Node root = new Node("#document", new LinkedHashMap<String, String>());
    /** 열린 요소 스택 (맨 아래는 문서 뿌리) */
    private final List<Node> stack = new ArrayList<Node>();

    /** 해석기 (parse로만 만듦) */
    private HtmlDom(String s, int maxNodes, int maxDepth) {
        this.s = s;
        this.maxNodes = maxNodes;
        this.maxDepth = maxDepth;
        stack.add(root);
    }

    /**
     * HTML 문자열 → 문서 노드 (#document).
     *
     * @throws ConversionLimitException 노드 수·중첩 깊이 제한 초과
     */
    static Node parse(String html, int maxNodes, int maxDepth) throws ConversionLimitException {
        HtmlDom p = new HtmlDom(html, maxNodes, maxDepth);
        p.run();
        return p.root;
    }

    /** 조각(셀 내용 등) → 임시 부모 노드 */
    static Node parseFragment(String html) {
        try {
            return parse(html, Integer.MAX_VALUE, 10000);
        } catch (ConversionLimitException e) {
            throw new IllegalStateException(e);
        }
    }

    private Node current() {
        return stack.get(stack.size() - 1);
    }

    /** 처음부터 끝까지 읽으며 글자와 태그를 처리 */
    private void run() throws ConversionLimitException {
        int n = s.length();
        StringBuilder text = new StringBuilder();
        while (pos < n) {
            char c = s.charAt(pos);
            if (c == '<' && pos + 1 < n) {
                char d = s.charAt(pos + 1);
                if (d == '!' || d == '?' || d == '/' || isAlpha(d)) {
                    flushText(text);
                    if (d == '!') {
                        markup();
                    } else if (d == '?') {
                        skipTo('>');
                    } else if (d == '/') {
                        endTag();
                    } else {
                        startTag();
                    }
                    continue;
                }
            }
            if (c == '&') {
                pos = entity(s, pos, text, false);
                continue;
            }
            text.append(c);
            pos++;
        }
        flushText(text);
    }

    /** 모아 둔 글자를 개체 해석 후 글자 노드로 추가 */
    private void flushText(StringBuilder text) throws ConversionLimitException {
        if (text.length() == 0) {
            return;
        }
        String t = text.toString();
        text.setLength(0);
        Node cur = current();
        // 표 구조 안(셀 밖)의 글자는 공백이면 버림 (브라우저는 표 앞으로 옮기지만 보이는 모양에 영향 적음)
        if (cur.tag != null && (cur.is("table") || cur.is("tr") || TABLE_SECTIONS.contains(cur.tag)
                || cur.is("colgroup")) && t.trim().isEmpty()) {
            return;
        }
        count();
        cur.add(new Node(t));
    }

    /** 노드 수 제한 검사 (거대한 HTML로 메모리를 고갈시키는 공격 방지) */
    private void count() throws ConversionLimitException {
        if (++nodes > maxNodes) {
            throw new ConversionLimitException("HTML 요소 수가 제한(" + maxNodes + "개)을 넘었습니다.");
        }
    }

    /** 주석(&lt;!-- --&gt;), DOCTYPE, 처리 명령(&lt;? ?&gt;) 건너뛰기 */
    private void markup() {
        if (s.startsWith("<!--", pos)) {
            int e = s.indexOf("-->", pos + 4);
            pos = e < 0 ? s.length() : e + 3;
            return;
        }
        if (s.regionMatches(true, pos, "<![CDATA[", 0, 9)) {
            int e = s.indexOf("]]>", pos + 9);
            pos = e < 0 ? s.length() : e + 3;
            return;
        }
        skipTo('>');   // <!DOCTYPE ...> 등은 무시 (DTD·개체 정의를 해석하지 않음)
    }

    /** ch 다음 위치로 이동 (없으면 끝으로) */
    private void skipTo(char ch) {
        int e = s.indexOf(ch, pos);
        pos = e < 0 ? s.length() : e + 1;
    }

    /** 닫는 태그: 스택에서 같은 이름 요소를 찾아 닫음 (표·셀 경계는 넘지 않음, 짝이 없으면 무시) */
    private void endTag() {
        int p = pos + 2;
        int st = p;
        while (p < s.length() && isNameChar(s.charAt(p))) {
            p++;
        }
        String name = s.substring(st, p).toLowerCase(Locale.ROOT);
        int e = s.indexOf('>', p);
        pos = e < 0 ? s.length() : e + 1;
        if (name.isEmpty()) {
            return;
        }
        close(name);
    }

    /** 닫는 태그: 가장 가까운 같은 요소까지 닫음. 표·셀 경계는 넘지 않음 */
    private void close(String name) {
        for (int i = stack.size() - 1; i > 0; i--) {
            Node n = stack.get(i);
            if (n.is(name)) {
                while (stack.size() > i) {
                    stack.remove(stack.size() - 1);
                }
                return;
            }
            if (isBoundary(n.tag, name)) {
                return;
            }
        }
    }

    /** closing 태그를 찾을 때 넘으면 안 되는 열린 요소인지 (셀 안의 &lt;/div&gt;가 표 밖을 닫지 않게) */
    private static boolean isBoundary(String open, String closing) {
        if (closing.equals("table")) {
            return false;
        }
        if (closing.equals("tr") || TABLE_SECTIONS.contains(closing) || closing.equals("td") || closing.equals("th")) {
            return open.equals("table");
        }
        return open.equals("td") || open.equals("th") || open.equals("table") || open.equals("caption");
    }

    /** 여는 태그: 이름·속성 읽기, 빈 요소(br, img …) 처리, script·style 등 원문 요소의 내용 처리 */
    private void startTag() throws ConversionLimitException {
        int p = pos + 1;
        int st = p;
        while (p < s.length() && isNameChar(s.charAt(p))) {
            p++;
        }
        String name = s.substring(st, p).toLowerCase(Locale.ROOT);
        Map<String, String> attrs = new LinkedHashMap<String, String>();
        boolean selfClose = false;
        int n = s.length();
        while (p < n) {
            char c = s.charAt(p);
            if (c == '>') {
                p++;
                break;
            }
            if (c == '/' ) {
                selfClose = p + 1 < n && s.charAt(p + 1) == '>';
                p++;
                continue;
            }
            if (isSpace(c)) {
                p++;
                continue;
            }
            int a = p;
            while (p < n && !isSpace(s.charAt(p)) && s.charAt(p) != '=' && s.charAt(p) != '>'
                    && !(s.charAt(p) == '/' && p + 1 < n && s.charAt(p + 1) == '>')) {
                p++;
            }
            String an = s.substring(a, p).toLowerCase(Locale.ROOT);
            if (p == a) {
                p++;   // '=' 등 이름 없는 문자는 건너뜀
                continue;
            }
            while (p < n && isSpace(s.charAt(p))) {
                p++;
            }
            String value = "";
            if (p < n && s.charAt(p) == '=') {
                p++;
                while (p < n && isSpace(s.charAt(p))) {
                    p++;
                }
                if (p < n && (s.charAt(p) == '"' || s.charAt(p) == '\'')) {
                    char q = s.charAt(p);
                    int e = s.indexOf(q, p + 1);
                    if (e < 0) {
                        e = n;
                    }
                    value = decode(s.substring(p + 1, e), true);
                    p = Math.min(n, e + 1);
                } else {
                    int v = p;
                    while (p < n && !isSpace(s.charAt(p)) && s.charAt(p) != '>') {
                        p++;
                    }
                    value = decode(s.substring(v, p), true);
                }
            }
            if (!attrs.containsKey(an) && attrs.size() < 256) {
                attrs.put(an, value);
            }
        }
        pos = p;
        open(name, attrs, selfClose);
    }

    /** 요소 열기 (표 구조가 빠졌으면 tr을 만들어 줌) */
    private void open(String name, Map<String, String> attrs, boolean selfClose) throws ConversionLimitException {
        implicitClose(name);
        Node cur = current();
        // 행 없이 셀이 오면 행을 만듦
        if ((name.equals("td") || name.equals("th")) && cur.tag != null
                && (cur.is("table") || TABLE_SECTIONS.contains(cur.tag))) {
            count();
            Node tr = new Node("tr", new LinkedHashMap<String, String>());
            cur.add(tr);
            push(tr);
            cur = tr;
        }
        count();
        Node el = new Node(name, attrs);
        cur.add(el);
        if (RAW.contains(name) || RCDATA.contains(name)) {
            String endTag = "</" + name;
            int e = indexOfIgnoreCase(s, endTag, pos);
            int stop = e < 0 ? s.length() : e;
            String body = s.substring(pos, stop);
            if (!name.equals("script") && !body.isEmpty()) {
                count();
                el.add(new Node(RCDATA.contains(name) ? decode(body, false) : body));
            }
            if (e < 0) {
                pos = s.length();
            } else {
                int gt = s.indexOf('>', e);
                pos = gt < 0 ? s.length() : gt + 1;
            }
            return;
        }
        if (VOID.contains(name) || selfClose) {
            return;
        }
        push(el);
    }

    /** 스택에 넣기 (중첩 깊이 제한 검사: 깊은 재귀로 스택이 넘치는 것 방지) */
    private void push(Node el) throws ConversionLimitException {
        if (stack.size() > maxDepth) {
            throw new ConversionLimitException("HTML 중첩 깊이가 제한(" + maxDepth + "단계)을 넘었습니다.");
        }
        stack.add(el);
    }

    /** 브라우저처럼 생략된 닫는 태그 보충 */
    private void implicitClose(String name) {
        if (name.equals("td") || name.equals("th")) {
            closeUpTo(new String[] {"td", "th"}, new String[] {"tr", "table"});
        } else if (name.equals("tr")) {
            closeUpTo(new String[] {"tr"}, new String[] {"table", "tbody", "thead", "tfoot"});
            // 셀 안에서 tr이 나오면 셀을 닫음
            closeCellBeforeRow();
        } else if (TABLE_SECTIONS.contains(name) || name.equals("colgroup") || name.equals("caption")) {
            closeToTable();
        } else if (name.equals("li")) {
            closeUpTo(new String[] {"li"}, new String[] {"ul", "ol", "td", "th", "table"});
        } else if (name.equals("dt") || name.equals("dd")) {
            closeUpTo(new String[] {"dt", "dd"}, new String[] {"dl", "td", "th", "table"});
        } else if (name.equals("option")) {
            closeUpTo(new String[] {"option"}, new String[] {"select", "td", "th", "table"});
        }
        if (CLOSES_P.contains(name)) {
            closeUpTo(new String[] {"p"}, new String[] {"td", "th", "table", "div", "li", "button"});
        }
    }

    /** 새 행 앞에서 아직 열린 셀을 닫음 */
    private void closeCellBeforeRow() {
        for (int i = stack.size() - 1; i > 0; i--) {
            Node n = stack.get(i);
            if (n.is("table")) {
                return;
            }
            if (n.is("td") || n.is("th") || n.is("tr")) {
                while (stack.size() > i) {
                    stack.remove(stack.size() - 1);
                }
                return;
            }
        }
    }

    /** 표 안의 tbody/thead/tfoot/tr/td를 모두 닫고 table을 현재 요소로 */
    private void closeToTable() {
        for (int i = stack.size() - 1; i > 0; i--) {
            Node n = stack.get(i);
            if (n.is("table")) {
                while (stack.size() > i + 1) {
                    stack.remove(stack.size() - 1);
                }
                return;
            }
        }
    }

    /** targets 요소를 찾아 그 위까지 닫음 (stops 요소를 만나면 멈춤) */
    private void closeUpTo(String[] targets, String[] stops) {
        for (int i = stack.size() - 1; i > 0; i--) {
            Node n = stack.get(i);
            for (String t : targets) {
                if (n.is(t)) {
                    while (stack.size() > i) {
                        stack.remove(stack.size() - 1);
                    }
                    return;
                }
            }
            for (String t : stops) {
                if (n.is(t)) {
                    return;
                }
            }
        }
    }

    /** 대소문자 무시 검색 */
    private static int indexOfIgnoreCase(String s, String what, int from) {
        int n = what.length();
        for (int i = from; i + n <= s.length(); i++) {
            if (s.regionMatches(true, i, what, 0, n)) {
                return i;
            }
        }
        return -1;
    }

    private static boolean isAlpha(char c) {
        return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');
    }

    private static boolean isNameChar(char c) {
        return isAlpha(c) || (c >= '0' && c <= '9') || c == '-' || c == ':' || c == '_';
    }

    static boolean isSpace(char c) {
        return c == ' ' || c == '\t' || c == '\n' || c == '\r' || c == '\f';
    }

    // ================================================================== 개체

    /** 개체 참조 해석 */
    static String decode(String v, boolean attribute) {
        if (v.indexOf('&') < 0) {
            return v;
        }
        StringBuilder sb = new StringBuilder(v.length());
        int i = 0;
        while (i < v.length()) {
            char c = v.charAt(i);
            if (c == '&') {
                i = entity(v, i, sb, attribute);
            } else {
                sb.append(c);
                i++;
            }
        }
        return sb.toString();
    }

    /** s[i]=='&' 위치의 개체를 해석해 sb에 붙이고 다음 위치를 돌려줌 */
    private static int entity(String s, int i, StringBuilder sb, boolean attribute) {
        int n = s.length();
        if (i + 1 < n && s.charAt(i + 1) == '#') {
            int p = i + 2;
            boolean hex = p < n && (s.charAt(p) == 'x' || s.charAt(p) == 'X');
            if (hex) {
                p++;
            }
            int st = p;
            long cp = 0;
            while (p < n && p - st < 8) {
                int d = Character.digit(s.charAt(p), hex ? 16 : 10);
                if (d < 0) {
                    break;
                }
                cp = cp * (hex ? 16 : 10) + d;
                p++;
            }
            if (p == st) {
                sb.append('&');
                return i + 1;
            }
            while (p < n && Character.digit(s.charAt(p), hex ? 16 : 10) >= 0) {
                p++;   // 너무 긴 숫자
                cp = 0x110000;
            }
            if (p < n && s.charAt(p) == ';') {
                p++;
            }
            sb.appendCodePoint(validCodePoint(cp));
            return p;
        }
        int p = i + 1;
        while (p < n && p - i <= 32 && (isAlpha(s.charAt(p)) || Character.isDigit(s.charAt(p)))) {
            p++;
        }
        String name = s.substring(i + 1, p);
        boolean semi = p < n && s.charAt(p) == ';';
        Integer cp = ENTITIES.get(name);
        if (cp != null && (semi || !attribute || p >= n || !(s.charAt(p) == '=' || isNameChar(s.charAt(p))))) {
            sb.appendCodePoint(cp);
            return semi ? p + 1 : p;
        }
        sb.append('&');
        return i + 1;
    }

    /** 숫자 문자 참조 값 → 유효한 코드 포인트 (잘못된 값은 U+FFFD, 0x80~0x9F는 Windows-1252로) */
    private static int validCodePoint(long cp) {
        if (cp == 0 || cp > 0x10FFFF || (cp >= 0xD800 && cp <= 0xDFFF)) {
            return 0xFFFD;
        }
        if (cp >= 0x80 && cp <= 0x9F) {
            // Windows-1252로 해석하는 브라우저 규칙
            int[] map = {0x20AC, 0x81, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x0160, 0x2039,
                0x0152, 0x8D, 0x017D, 0x8F, 0x90, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x02DC,
                0x2122, 0x0161, 0x203A, 0x0153, 0x9D, 0x017E, 0x0178};
            return map[(int) cp - 0x80];
        }
        return (int) cp;
    }

    /** 이름 문자 참조 표 (자주 쓰는 것만, 외부 DTD 없이 내장) */
    private static final Map<String, Integer> ENTITIES = new HashMap<String, Integer>();

    static {
        Object[] e = {
            "amp", 38, "lt", 60, "gt", 62, "quot", 34, "apos", 39, "nbsp", 160, "iexcl", 161, "cent", 162,
            "pound", 163, "curren", 164, "yen", 165, "brvbar", 166, "sect", 167, "uml", 168, "copy", 169, "ordf", 170,
            "laquo", 171, "not", 172, "shy", 173, "reg", 174, "macr", 175, "deg", 176, "plusmn", 177, "sup2", 178,
            "sup3", 179, "acute", 180, "micro", 181, "para", 182, "middot", 183, "cedil", 184, "sup1", 185,
            "ordm", 186, "raquo", 187, "frac14", 188, "frac12", 189, "frac34", 190, "iquest", 191, "times", 215,
            "divide", 247, "Agrave", 192, "Aacute", 193, "Acirc", 194, "Atilde", 195, "Auml", 196, "Aring", 197,
            "AElig", 198, "Ccedil", 199, "Egrave", 200, "Eacute", 201, "Ecirc", 202, "Euml", 203, "Igrave", 204,
            "Iacute", 205, "Icirc", 206, "Iuml", 207, "ETH", 208, "Ntilde", 209, "Ograve", 210, "Oacute", 211,
            "Ocirc", 212, "Otilde", 213, "Ouml", 214, "Oslash", 216, "Ugrave", 217, "Uacute", 218, "Ucirc", 219,
            "Uuml", 220, "Yacute", 221, "THORN", 222, "szlig", 223, "agrave", 224, "aacute", 225, "acirc", 226,
            "atilde", 227, "auml", 228, "aring", 229, "aelig", 230, "ccedil", 231, "egrave", 232, "eacute", 233,
            "ecirc", 234, "euml", 235, "igrave", 236, "iacute", 237, "icirc", 238, "iuml", 239, "eth", 240,
            "ntilde", 241, "ograve", 242, "oacute", 243, "ocirc", 244, "otilde", 245, "ouml", 246, "oslash", 248,
            "ugrave", 249, "uacute", 250, "ucirc", 251, "uuml", 252, "yacute", 253, "thorn", 254, "yuml", 255,
            "OElig", 338, "oelig", 339, "Scaron", 352, "scaron", 353, "Yuml", 376, "fnof", 402, "circ", 710,
            "tilde", 732, "Alpha", 913, "Beta", 914, "Gamma", 915, "Delta", 916, "Omega", 937, "alpha", 945,
            "beta", 946, "gamma", 947, "delta", 948, "pi", 960, "sigma", 963, "omega", 969, "mu", 956,
            "ensp", 8194, "emsp", 8195, "thinsp", 8201, "zwnj", 8204, "zwj", 8205, "lrm", 8206, "rlm", 8207,
            "ndash", 8211, "mdash", 8212, "lsquo", 8216, "rsquo", 8217, "sbquo", 8218, "ldquo", 8220,
            "rdquo", 8221, "bdquo", 8222, "dagger", 8224, "Dagger", 8225, "bull", 8226, "hellip", 8230,
            "permil", 8240, "prime", 8242, "Prime", 8243, "lsaquo", 8249, "rsaquo", 8250, "oline", 8254,
            "euro", 8364, "trade", 8482, "larr", 8592, "uarr", 8593, "rarr", 8594, "darr", 8595, "harr", 8596,
            "rArr", 8658, "hArr", 8660, "forall", 8704, "part", 8706, "exist", 8707, "empty", 8709, "nabla", 8711,
            "isin", 8712, "notin", 8713, "sum", 8721, "minus", 8722, "radic", 8730, "infin", 8734, "and", 8743,
            "or", 8744, "cap", 8745, "cup", 8746, "int", 8747, "there4", 8756, "sim", 8764, "asymp", 8776,
            "ne", 8800, "equiv", 8801, "le", 8804, "ge", 8805, "sub", 8834, "sup", 8835, "loz", 9674,
            "spades", 9824, "clubs", 9827, "hearts", 9829, "diams", 9830, "Tab", 9, "NewLine", 10,
        };
        for (int i = 0; i < e.length; i += 2) {
            ENTITIES.put((String) e[i], (Integer) e[i + 1]);
        }
    }
}
