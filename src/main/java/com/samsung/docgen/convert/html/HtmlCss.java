package com.samsung.docgen.convert.html;

import java.awt.Color;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.Comparator;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;

/**
 * HTML → 엑셀 변환용 간단한 CSS 엔진.
 *
 * <ul>
 * <li>선택자: 태그, *, .클래스, #아이디와 그 조합, 자손( ) / 자식(&gt;) 결합자. 그 밖(가상 클래스·속성 선택자 등)은 무시</li>
 * <li>우선순위: !important, 명시도, 순서. style 속성이 가장 우선</li>
 * <li>상속: 글꼴·색·맞춤·공백 처리 등 상속되는 속성만 부모에서 물려받음</li>
 * <li>계산 결과는 (부모 계산 결과, 태그, 클래스, 아이디, style, 표현 속성) 단위로 재사용</li>
 * </ul>
 */
final class HtmlCss {

    /** 상속되는 속성 */
    private static final Set<String> INHERITED = new HashSet<String>(Arrays.asList(
            "color", "font-family", "font-size", "font-weight", "font-style", "text-align", "white-space",
            "line-height", "visibility", "text-decoration", "text-indent", "writing-mode"));

    /** 선택자 하나: 오른쪽부터 [조합, 결합자] */
    private static final class Compound {
        String tag;          // null이면 아무 태그
        String id;
        String[] classes = new String[0];
        /** 이 조합 왼쪽의 결합자: ' ' 자손, '>' 자식, 0 없음 */
        char combinator;
    }

    /** 규칙 하나 (선택자 하나 + 선언). 쉼표로 나열한 선택자는 규칙 여러 개로 나눔 */
    private static final class Rule {
        Compound[] parts;    // 왼쪽 → 오른쪽
        int specificity;
        int order;
        Map<String, String> decl;
        boolean important;
    }

    /** 계산된 스타일 (상속 반영). 같은 조건이면 같은 객체 */
    static final class Style {
        /** 속성 이름(소문자) → 값 */
        final Map<String, String> props;
        /** 글자 크기 (pt) */
        final float fontPt;
        /** 캐시 키에 쓰는 번호 (같은 스타일 객체면 같은 번호) */
        final int id;

        Style(Map<String, String> props, float fontPt, int id) {
            this.props = props;
            this.fontPt = fontPt;
            this.id = id;
        }

        /** 속성 값 (없으면 null) */
        String get(String name) {
            return props.get(name);
        }
    }

    /** 읽은 모든 규칙 (읽은 순서 = 우선순위 순서) */
    private final List<Rule> rules = new ArrayList<Rule>();
    /** 맨 오른쪽 조합의 아이디·클래스·태그별 규칙 색인 (요소마다 후보만 검사해 빠르게) */
    private final Map<String, List<Rule>> byId = new HashMap<String, List<Rule>>();
    private final Map<String, List<Rule>> byClass = new HashMap<String, List<Rule>>();
    private final Map<String, List<Rule>> byTag = new HashMap<String, List<Rule>>();
    private final List<Rule> universal = new ArrayList<Rule>();
    /** 계산 조건 → 스타일 (같은 모양의 셀이 많아 대부분 재사용됨) */
    private final Map<String, Style> cache = new HashMap<String, Style>();
    /** 요소 → 계산된 스타일 */
    private final Map<HtmlDom.Node, Style> computed = new HashMap<HtmlDom.Node, Style>();
    private final float rootPt;
    /** 규칙 수 상한 (거대한 스타일시트로 시간을 끄는 공격 방지) */
    private final int maxRules;
    private int nextId;

    /** @param rootPt 문서 기본 글자 크기 (pt) */
    HtmlCss(float rootPt, int maxRules) {
        this.rootPt = rootPt;
        this.maxRules = maxRules;
    }

    // ================================================================== 스타일시트 읽기

    /** &lt;style&gt; 내용 추가 (외부 스타일시트는 읽지 않음) */
    void addStylesheet(String css) {
        String t = stripComments(css);
        parseBlock(t, 0, t.length());
    }

    /** 규칙 목록 해석 (@media는 screen·all만 안쪽을 읽고, 그 밖의 @규칙은 건너뜀) */
    private void parseBlock(String t, int from, int to) {
        int i = from;
        while (i < to && rules.size() < maxRules) {
            int brace = indexOutsideQuotes(t, '{', i, to);
            if (brace < 0) {
                return;
            }
            String prelude = t.substring(i, brace).trim();
            int end = matchingBrace(t, brace, to);
            if (prelude.startsWith("@")) {
                String at = prelude.toLowerCase(Locale.ROOT);
                if (at.startsWith("@media") && (at.contains("screen") || at.contains("all"))
                        && !at.contains("not ")) {
                    parseBlock(t, brace + 1, end);
                }
            } else {
                int semi = prelude.lastIndexOf(';');   // 앞의 @import 등 블록 없는 규칙
                if (semi >= 0) {
                    prelude = prelude.substring(semi + 1).trim();
                }
                Map<String, String> decl = new LinkedHashMap<String, String>();
                Map<String, String> imp = new LinkedHashMap<String, String>();
                parseDeclarations(t.substring(brace + 1, end), decl, imp);
                for (String sel : splitTop(prelude, ',')) {
                    Compound[] parts = selector(sel.trim());
                    if (parts == null) {
                        continue;
                    }
                    if (!decl.isEmpty()) {
                        add(parts, decl, false);
                    }
                    if (!imp.isEmpty()) {
                        add(parts, imp, true);
                    }
                }
            }
            i = end + 1;
        }
    }

    /** 규칙 등록 (명시도 계산, 색인에 추가) */
    private void add(Compound[] parts, Map<String, String> decl, boolean important) {
        Rule r = new Rule();
        r.parts = parts;
        r.decl = decl;
        r.important = important;
        r.order = rules.size();
        int a = 0;
        int b = 0;
        int c = 0;
        for (Compound p : parts) {
            a += p.id != null ? 1 : 0;
            b += p.classes.length;
            c += p.tag != null ? 1 : 0;
        }
        r.specificity = a * 10000 + b * 100 + c;
        rules.add(r);
        Compound last = parts[parts.length - 1];
        if (last.id != null) {
            index(byId, last.id, r);
        } else if (last.classes.length > 0) {
            index(byClass, last.classes[0], r);
        } else if (last.tag != null) {
            index(byTag, last.tag, r);
        } else {
            universal.add(r);
        }
    }

    /** 색인에 규칙 추가 */
    private static void index(Map<String, List<Rule>> map, String key, Rule r) {
        List<Rule> l = map.get(key);
        if (l == null) {
            l = new ArrayList<Rule>();
            map.put(key, l);
        }
        l.add(r);
    }

    /** 선택자 문자열 → 조합 배열. 지원하지 않는 선택자면 null */
    private static Compound[] selector(String sel) {
        if (sel.isEmpty() || sel.indexOf(':') >= 0 || sel.indexOf('[') >= 0 || sel.indexOf('+') >= 0
                || sel.indexOf('~') >= 0 || sel.indexOf('\\') >= 0) {
            return null;
        }
        List<Compound> out = new ArrayList<Compound>();
        int i = 0;
        int n = sel.length();
        char comb = 0;
        while (i < n) {
            char c = sel.charAt(i);
            if (HtmlDom.isSpace(c)) {
                if (comb == 0 && !out.isEmpty()) {
                    comb = ' ';
                }
                i++;
                continue;
            }
            if (c == '>') {
                if (out.isEmpty()) {
                    return null;
                }
                comb = '>';
                i++;
                continue;
            }
            Compound cp = new Compound();
            cp.combinator = out.isEmpty() ? 0 : comb;
            List<String> classes = new ArrayList<String>();
            boolean any = false;
            while (i < n && !HtmlDom.isSpace(sel.charAt(i)) && sel.charAt(i) != '>') {
                char d = sel.charAt(i);
                int st;
                if (d == '.' || d == '#') {
                    st = ++i;
                    while (i < n && isIdent(sel.charAt(i))) {
                        i++;
                    }
                    if (i == st) {
                        return null;
                    }
                    String name = sel.substring(st, i);
                    if (d == '.') {
                        classes.add(name);
                    } else {
                        cp.id = name;
                    }
                    any = true;
                } else if (d == '*') {
                    i++;
                    any = true;
                } else if (isIdent(d)) {
                    st = i;
                    while (i < n && isIdent(sel.charAt(i))) {
                        i++;
                    }
                    cp.tag = sel.substring(st, i).toLowerCase(Locale.ROOT);
                    any = true;
                } else {
                    return null;
                }
            }
            if (!any) {
                return null;
            }
            cp.classes = classes.toArray(new String[0]);
            out.add(cp);
            comb = 0;
        }
        return out.isEmpty() || comb != 0 ? null : out.toArray(new Compound[0]);
    }

    private static boolean isIdent(char c) {
        return Character.isLetterOrDigit(c) || c == '-' || c == '_' || c > 0x7F;
    }

    /** 선언 목록 → 일반/중요 선언 (이름은 소문자, 값은 앞뒤 공백 제거) */
    static void parseDeclarations(String body, Map<String, String> normal, Map<String, String> important) {
        for (String d : splitTop(body, ';')) {
            int colon = d.indexOf(':');
            if (colon <= 0) {
                continue;
            }
            String name = d.substring(0, colon).trim();
            if (!name.startsWith("--")) {
                name = name.toLowerCase(Locale.ROOT);
            }
            String value = d.substring(colon + 1).trim();
            boolean imp = false;
            String lower = value.toLowerCase(Locale.ROOT);
            int bang = lower.lastIndexOf("!important");
            if (bang >= 0 && lower.substring(bang + 10).trim().isEmpty()) {
                value = value.substring(0, bang).trim();
                imp = true;
            }
            if (name.isEmpty() || value.isEmpty() || value.length() > 100000) {
                continue;
            }
            expand(name, value, imp && important != null ? important : normal);
        }
    }

    /** 선언 모두 넣기 (축약 속성은 put에서 풀어 씀) */
    private static void putAll(Map<String, String> to, Map<String, String> from) {
        for (Map.Entry<String, String> e : from.entrySet()) {
            put(to, e.getKey(), e.getValue());
        }
    }

    /** 선언 하나 적용: 줄임 속성은 앞서 정한 세부 속성을 지움 (CSS 순서 규칙) */
    private static void put(Map<String, String> to, String name, String value) {
        if (name.startsWith("border-") && name.indexOf('-', 7) < 0) {
            to.remove(name + "-color");
            to.remove(name + "-style");
            to.remove(name + "-width");
        } else if (name.equals("background")) {
            to.remove("background-color");
            to.remove("background-image");
        }
        to.put(name, value);
    }

    /** 줄임 속성 펼치기 (border, background, font 일부) */
    private static void expand(String name, String value, Map<String, String> out) {
        if (name.equals("border") || name.equals("border-top") || name.equals("border-right")
                || name.equals("border-bottom") || name.equals("border-left")) {
            String[] sides = name.equals("border") ? new String[] {"top", "right", "bottom", "left"}
                    : new String[] {name.substring(7)};
            for (String s : sides) {
                put(out, "border-" + s, value);
            }
            return;
        }
        if (name.startsWith("border-") && (name.endsWith("-color") || name.endsWith("-style") || name.endsWith("-width"))) {
            String what = name.substring(name.lastIndexOf('-') + 1);
            String side = name.substring(7, name.length() - what.length() - 1);
            if (side.isEmpty()) {
                // border-color: 1~4개 값
                List<String> v = splitSpaces(value);
                if (v.isEmpty()) {
                    return;
                }
                String[] four = {v.get(0), v.size() > 1 ? v.get(1) : v.get(0), v.size() > 2 ? v.get(2) : v.get(0),
                    v.size() > 3 ? v.get(3) : v.size() > 1 ? v.get(1) : v.get(0)};
                String[] sides = {"top", "right", "bottom", "left"};
                for (int i = 0; i < 4; i++) {
                    out.put("border-" + sides[i] + "-" + what, four[i]);
                }
            } else {
                put(out, name, value);
            }
            return;
        }
        if (name.equals("background")) {
            put(out, "background", value);
            return;
        }
        if (name.equals("font")) {
            font(value, out);
            return;
        }
        if (name.equals("text-decoration-line")) {
            out.put("text-decoration", value);
            return;
        }
        put(out, name, value);
    }

    /** font 줄임 속성: [style] [weight] size[/line-height] family */
    private static void font(String value, Map<String, String> out) {
        List<String> parts = splitSpaces(value);
        for (int i = 0; i < parts.size(); i++) {
            String p = parts.get(i);
            String l = p.toLowerCase(Locale.ROOT);
            if (l.equals("italic") || l.equals("oblique")) {
                out.put("font-style", "italic");
            } else if (l.equals("bold") || l.equals("bolder") || l.matches("[6-9]00")) {
                out.put("font-weight", "bold");
            } else if (Character.isDigit(l.charAt(0)) || l.charAt(0) == '.' || SIZE_WORDS.containsKey(l)) {
                int slash = p.indexOf('/');
                out.put("font-size", slash < 0 ? p : p.substring(0, slash));
                if (slash >= 0) {
                    out.put("line-height", p.substring(slash + 1));
                }
                StringBuilder fam = new StringBuilder();
                for (int j = i + 1; j < parts.size(); j++) {
                    fam.append(j > i + 1 ? " " : "").append(parts.get(j));
                }
                if (fam.length() > 0) {
                    out.put("font-family", fam.toString());
                }
                return;
            }
        }
    }

    // ================================================================== 계산

    /** 요소의 계산된 스타일 (부모부터 계산) */
    Style style(HtmlDom.Node el) {
        if (el == null || el.isText()) {
            return el == null ? null : style(el.parent);
        }
        Style s = computed.get(el);
        if (s != null) {
            return s;
        }
        // 조상부터 차례로 (재귀 깊이를 피하려고 위에서 아래로)
        List<HtmlDom.Node> chain = new ArrayList<HtmlDom.Node>();
        for (HtmlDom.Node n = el; n != null && !computed.containsKey(n); n = n.parent) {
            chain.add(n);
        }
        Collections.reverse(chain);
        for (HtmlDom.Node n : chain) {
            Style parent = n.parent == null ? null : computed.get(n.parent);
            computed.put(n, compute(n, parent));
        }
        return computed.get(el);
    }

    /** 다 쓴 하위 트리의 계산 결과를 버림 (메모리) */
    void forget(HtmlDom.Node subtreeRoot) {
        computed.remove(subtreeRoot);
        for (HtmlDom.Node c : subtreeRoot.children) {
            if (!c.isText()) {
                forget(c);
            }
        }
    }

    /**
     * 요소의 스타일 계산 (뒤가 앞을 덮어씀): 상속 속성 → 표현 속성(bgcolor, align …) → 맞는 규칙(우선순위 순) →
     * style 속성 → !important 규칙.
     * em·% 글자 크기는 부모 크기 기준으로 pt로 바꿈. 같은 조건이면 캐시한 객체를 돌려줌.
     */
    private Style compute(HtmlDom.Node el, Style parent) {
        String styleAttr = el.attr("style");
        String key = (parent == null ? -1 : parent.id) + "\u0001" + el.tag + "\u0001" + nz(el.attr("class")) + "\u0001"
                + nz(el.attr("id")) + "\u0001" + nz(styleAttr) + "\u0001" + presentational(el);
        // 부모 계산 결과의 id가 키에 있으므로 같은 키 = 조상들의 태그·클래스·아이디·style이 모두 같음 → 선택자 결과도 같음
        Style hit = cache.get(key);
        if (hit != null) {
            return hit;
        }
        Map<String, String> props = new HashMap<String, String>();
        if (parent != null) {
            for (Map.Entry<String, String> e : parent.props.entrySet()) {
                if (INHERITED.contains(e.getKey())) {
                    props.put(e.getKey(), e.getValue());
                }
            }
        }
        Map<String, String> own = new LinkedHashMap<String, String>();
        userAgent(el, own);
        presentationalStyle(el, own);
        List<Rule> matched = match(el);
        for (Rule r : matched) {
            if (!r.important) {
                putAll(own, r.decl);
            }
        }
        if (styleAttr != null && styleAttr.length() < 100000) {
            parseDeclarations(styleAttr, own, null);
        }
        for (Rule r : matched) {
            if (r.important) {
                putAll(own, r.decl);
            }
        }
        // inherit / initial / unset
        for (java.util.Iterator<Map.Entry<String, String>> it = own.entrySet().iterator(); it.hasNext(); ) {
            Map.Entry<String, String> e = it.next();
            String v = e.getValue().trim().toLowerCase(Locale.ROOT);
            if (v.equals("inherit") || (v.equals("unset") && INHERITED.contains(e.getKey()))) {
                String pv = parent == null ? null : parent.get(e.getKey());
                if (pv == null) {
                    it.remove();
                } else {
                    e.setValue(pv);
                }
            } else if (v.equals("initial") || v.equals("unset") || v.equals("revert")) {
                it.remove();
                props.remove(e.getKey());
            }
        }
        // 글자 꾸밈은 부모 것에 더함 (밑줄 안의 취소선)
        String pd = parent == null ? null : parent.get("text-decoration");
        String od = own.get("text-decoration");
        if (od != null && od.equals(pd)) {
            od = null;
        }
        if (pd != null && od != null && !od.toLowerCase(Locale.ROOT).contains("none")) {
            own.put("text-decoration", pd + " " + od);
        }
        float parentPt = parent == null ? rootPt : parent.fontPt;
        float pt = parentPt;
        String fs = own.get("font-size");
        if (fs != null) {
            float v = fontSize(fs, parentPt);
            if (v > 0) {
                pt = v;
            }
        }
        // 위·아래 첨자는 em 크기 축소를 쓰지 않음 (엑셀은 첨자 속성으로 표현)
        String va = own.get("vertical-align");
        if (va != null && (va.equals("super") || va.equals("sub")) && fs != null && fs.trim().endsWith("em")) {
            pt = parentPt;
            own.remove("font-size");
        }
        props.putAll(own);
        Style s = new Style(Collections.unmodifiableMap(props), pt, nextId++);
        cache.put(key, s);
        return s;
    }

    /** null → 빈 문자열 */
    private static String nz(String s) {
        return s == null ? "" : s;
    }

    /** 표현 속성 값들을 이은 문자열 (캐시 키용) */
    private static String presentational(HtmlDom.Node el) {
        StringBuilder sb = new StringBuilder();
        for (String a : PRESENTATIONAL) {
            String v = el.attr(a);
            if (v != null) {
                sb.append(a).append('=').append(v).append('\u0002');
            }
        }
        return sb.toString();
    }

    private static final String[] PRESENTATIONAL = {"align", "valign", "bgcolor", "color", "face", "size", "nowrap",
        "width", "height", "border"};

    /** 브라우저 기본 스타일 (필요한 것만) */
    private static void userAgent(HtmlDom.Node el, Map<String, String> own) {
        String t = el.tag;
        if (t.equals("th")) {
            own.put("font-weight", "bold");
            own.put("text-align", "center");
        } else if (t.equals("b") || t.equals("strong")) {
            own.put("font-weight", "bold");
        } else if (t.equals("i") || t.equals("em") || t.equals("cite") || t.equals("var") || t.equals("dfn")) {
            own.put("font-style", "italic");
        } else if (t.equals("u") || t.equals("ins")) {
            own.put("text-decoration", "underline");
        } else if (t.equals("s") || t.equals("strike") || t.equals("del")) {
            own.put("text-decoration", "line-through");
        } else if (t.equals("sup")) {
            own.put("vertical-align", "super");
        } else if (t.equals("sub")) {
            own.put("vertical-align", "sub");
        } else if (t.equals("pre") || t.equals("textarea")) {
            own.put("white-space", "pre");
        } else if (t.equals("a")) {
            own.put("color", "#0000ee");
            own.put("text-decoration", "underline");
        } else if (t.length() == 2 && t.charAt(0) == 'h' && t.charAt(1) >= '1' && t.charAt(1) <= '6') {
            own.put("font-weight", "bold");
            String[] sizes = {"2em", "1.5em", "1.17em", "1em", ".83em", ".67em"};
            own.put("font-size", sizes[t.charAt(1) - '1']);
        } else if (t.equals("small")) {
            own.put("font-size", "smaller");
        } else if (t.equals("big")) {
            own.put("font-size", "larger");
        } else if (t.equals("caption")) {
            own.put("text-align", "center");
        } else if (t.equals("center")) {
            own.put("text-align", "center");
        }
    }

    /** HTML 표현 속성 (bgcolor, align 등) → CSS. 같은 의미의 CSS 규칙이 있으면 CSS가 이김 */
    private static void presentationalStyle(HtmlDom.Node el, Map<String, String> own) {
        String v;
        if ((v = el.attr("bgcolor")) != null) {
            own.put("background-color", v);
        }
        if ((v = el.attr("align")) != null && !el.is("table") && !el.is("img")) {
            own.put("text-align", v.toLowerCase(Locale.ROOT));
        }
        if ((v = el.attr("valign")) != null) {
            own.put("vertical-align", v.toLowerCase(Locale.ROOT));
        }
        if (el.attr("nowrap") != null) {
            own.put("white-space", "nowrap");
        }
        if ((v = el.attr("width")) != null && !el.is("img")) {
            own.put("width", v.matches("\\s*[0-9.]+\\s*") ? v.trim() + "px" : v);
        }
        if ((v = el.attr("height")) != null && !el.is("img")) {
            own.put("height", v.matches("\\s*[0-9.]+\\s*") ? v.trim() + "px" : v);
        }
        if (el.is("font")) {
            if ((v = el.attr("color")) != null) {
                own.put("color", v);
            }
            if ((v = el.attr("face")) != null) {
                own.put("font-family", v);
            }
            if ((v = el.attr("size")) != null) {
                String[] k = {"x-small", "small", "medium", "large", "x-large", "xx-large", "48px"};
                try {
                    String t = v.trim();
                    int n = Integer.parseInt(t.startsWith("+") ? t.substring(1) : t);
                    if (t.startsWith("+") || t.startsWith("-")) {
                        n += 3;
                    }
                    own.put("font-size", k[Math.max(1, Math.min(7, n)) - 1]);
                } catch (NumberFormatException ignore) {
                    // 잘못된 크기는 무시
                }
            }
        }
        if (el.is("table") && (v = el.attr("border")) != null) {
            own.put("--table-border", v);
        }
    }

    /** 요소에 맞는 규칙 (색인으로 후보를 고른 뒤 선택자 검사, 우선순위 순으로 정렬) */
    private List<Rule> match(HtmlDom.Node el) {
        List<Rule> cand = new ArrayList<Rule>();
        String id = el.attr("id");
        if (id != null) {
            addAll(cand, byId.get(id.trim()));
        }
        String cls = el.attr("class");
        if (cls != null) {
            Set<String> seen = new HashSet<String>();
            for (String c : cls.trim().split("[ \t\r\n\f]+")) {
                if (!c.isEmpty() && seen.add(c)) {
                    addAll(cand, byClass.get(c));
                }
            }
        }
        addAll(cand, byTag.get(el.tag));
        cand.addAll(universal);
        List<Rule> out = new ArrayList<Rule>();
        Set<Rule> dedupe = new HashSet<Rule>();
        for (Rule r : cand) {
            if (dedupe.add(r) && matches(r.parts, r.parts.length - 1, el)) {
                out.add(r);
            }
        }
        Collections.sort(out, new Comparator<Rule>() {
            @Override
            public int compare(Rule a, Rule b) {
                return a.specificity != b.specificity ? Integer.compare(a.specificity, b.specificity)
                        : Integer.compare(a.order, b.order);
            }
        });
        return out;
    }

    /** null이 아니면 모두 추가 */
    private static void addAll(List<Rule> to, List<Rule> from) {
        if (from != null) {
            to.addAll(from);
        }
    }

    /** 선택자의 i번째 조합부터 왼쪽으로 결합자를 따라 조상과 맞춰 봄 */
    private static boolean matches(Compound[] parts, int i, HtmlDom.Node el) {
        if (!matchesOne(parts[i], el)) {
            return false;
        }
        if (i == 0) {
            return true;
        }
        char comb = parts[i].combinator;
        HtmlDom.Node p = el.parent;
        if (comb == '>') {
            return p != null && p.tag != null && !p.is("#document") && matches(parts, i - 1, p);
        }
        for (; p != null && p.tag != null && !p.is("#document"); p = p.parent) {
            if (matches(parts, i - 1, p)) {
                return true;
            }
        }
        return false;
    }

    /** 조합 하나(태그·아이디·클래스)가 요소에 맞는지 */
    private static boolean matchesOne(Compound c, HtmlDom.Node el) {
        if (c.tag != null && !c.tag.equals(el.tag)) {
            return false;
        }
        if (c.id != null && !c.id.equals(el.attr("id") == null ? null : el.attr("id").trim())) {
            return false;
        }
        for (String k : c.classes) {
            if (!el.hasClass(k)) {
                return false;
            }
        }
        return true;
    }

    // ================================================================== 값 해석

    private static final Map<String, Float> SIZE_WORDS = new HashMap<String, Float>();

    static {
        SIZE_WORDS.put("xx-small", 7f);
        SIZE_WORDS.put("x-small", 7.5f);
        SIZE_WORDS.put("small", 9.75f);
        SIZE_WORDS.put("medium", 12f);
        SIZE_WORDS.put("large", 13.5f);
        SIZE_WORDS.put("x-large", 18f);
        SIZE_WORDS.put("xx-large", 24f);
        SIZE_WORDS.put("xxx-large", 36f);
    }

    /** 글자 크기 → pt (알 수 없으면 -1) */
    static float fontSize(String v, float parentPt) {
        String l = v.trim().toLowerCase(Locale.ROOT);
        Float w = SIZE_WORDS.get(l);
        if (w != null) {
            return w;
        }
        if (l.equals("smaller")) {
            return parentPt / 1.2f;
        }
        if (l.equals("larger")) {
            return parentPt * 1.2f;
        }
        if (l.endsWith("%")) {
            float p = number(l.substring(0, l.length() - 1));
            return p > 0 ? parentPt * p / 100f : -1;
        }
        if (l.endsWith("rem")) {
            float p = number(l.substring(0, l.length() - 3));
            return p > 0 ? 12f * p : -1;
        }
        if (l.endsWith("em")) {
            float p = number(l.substring(0, l.length() - 2));
            return p > 0 ? parentPt * p : -1;
        }
        float len = length(l, parentPt);
        return len > 0 ? len : -1;
    }

    /** 길이 → pt (px, pt, in, cm, mm, pc, em; 단위 없는 수는 px). 알 수 없으면 NaN */
    static float length(String v, float fontPt) {
        String l = v.trim().toLowerCase(Locale.ROOT);
        try {
            if (l.endsWith("px")) {
                return number(l.substring(0, l.length() - 2)) * 0.75f;
            }
            if (l.endsWith("pt")) {
                return number(l.substring(0, l.length() - 2));
            }
            if (l.endsWith("in")) {
                return number(l.substring(0, l.length() - 2)) * 72f;
            }
            if (l.endsWith("cm")) {
                return number(l.substring(0, l.length() - 2)) * 72f / 2.54f;
            }
            if (l.endsWith("mm")) {
                return number(l.substring(0, l.length() - 2)) * 72f / 25.4f;
            }
            if (l.endsWith("pc")) {
                return number(l.substring(0, l.length() - 2)) * 12f;
            }
            if (l.endsWith("rem")) {
                return number(l.substring(0, l.length() - 3)) * 12f;
            }
            if (l.endsWith("em")) {
                return number(l.substring(0, l.length() - 2)) * fontPt;
            }
            if (l.equals("0")) {
                return 0;
            }
            if (l.matches("[0-9.]+")) {
                return number(l) * 0.75f;
            }
        } catch (NumberFormatException e) {
            return Float.NaN;
        }
        return Float.NaN;
    }

    /** CSS 숫자 (너무 길거나 틀리면 NumberFormatException) */
    private static float number(String s) {
        String t = s.trim();
        if (t.isEmpty() || t.length() > 20) {
            throw new NumberFormatException();
        }
        float f = Float.parseFloat(t);
        if (Float.isNaN(f) || Float.isInfinite(f)) {
            throw new NumberFormatException();
        }
        return f;
    }

    /** 색 → Color (투명·알 수 없으면 null) */
    static Color color(String v) {
        if (v == null) {
            return null;
        }
        String l = v.trim().toLowerCase(Locale.ROOT);
        if (l.isEmpty() || l.equals("transparent") || l.startsWith("var(") || l.equals("inherit")
                || l.equals("initial") || l.equals("currentcolor") || l.equals("none")) {
            return null;
        }
        try {
            if (l.startsWith("#")) {
                String h = l.substring(1);
                if (h.length() == 3 || h.length() == 4) {
                    if (h.length() == 4 && h.charAt(3) == '0') {
                        return null;
                    }
                    int r = Integer.parseInt(h.substring(0, 1), 16);
                    int g = Integer.parseInt(h.substring(1, 2), 16);
                    int b = Integer.parseInt(h.substring(2, 3), 16);
                    return new Color(r * 17, g * 17, b * 17);
                }
                if (h.length() == 6 || h.length() == 8) {
                    if (h.length() == 8 && h.endsWith("00")) {
                        return null;
                    }
                    return new Color(Integer.parseInt(h.substring(0, 6), 16));
                }
                return null;
            }
            if (l.startsWith("rgb")) {
                int a = l.indexOf('(');
                int b = l.lastIndexOf(')');
                if (a < 0 || b < a) {
                    return null;
                }
                String[] p = l.substring(a + 1, b).split("[,/ ]+");
                if (p.length < 3) {
                    return null;
                }
                if (p.length >= 4) {
                    float alpha = p[3].endsWith("%") ? number(p[3].substring(0, p[3].length() - 1)) / 100f : number(p[3]);
                    if (alpha <= 0) {
                        return null;
                    }
                }
                return new Color(channel(p[0]), channel(p[1]), channel(p[2]));
            }
            if (l.startsWith("hsl")) {
                int a = l.indexOf('(');
                int b = l.lastIndexOf(')');
                if (a < 0 || b < a) {
                    return null;
                }
                String[] p = l.substring(a + 1, b).replace("deg", "").split("[,/ ]+");
                if (p.length < 3) {
                    return null;
                }
                if (p.length >= 4) {
                    float alpha = p[3].endsWith("%") ? number(p[3].substring(0, p[3].length() - 1)) / 100f : number(p[3]);
                    if (alpha <= 0) {
                        return null;
                    }
                }
                float hue = number(p[0]) / 360f;
                float sat = number(p[1].replace("%", "")) / 100f;
                float lig = number(p[2].replace("%", "")) / 100f;
                return hsl(hue - (float) Math.floor(hue), clamp01(sat), clamp01(lig));
            }
        } catch (NumberFormatException e) {
            return null;
        }
        Integer named = NAMED.get(l);
        return named == null ? null : new Color(named);
    }

    private static float clamp01(float v) {
        return Math.max(0, Math.min(1, v));
    }

    /** hsl() 색 → RGB (각 0~1) */
    private static Color hsl(float h, float s, float l) {
        float q = l < 0.5f ? l * (1 + s) : l + s - l * s;
        float p = 2 * l - q;
        return new Color(clamp01(hue(p, q, h + 1f / 3)), clamp01(hue(p, q, h)), clamp01(hue(p, q, h - 1f / 3)));
    }

    /** HSL → RGB 보조 계산 */
    private static float hue(float p, float q, float t) {
        if (t < 0) {
            t += 1;
        }
        if (t > 1) {
            t -= 1;
        }
        if (t < 1f / 6) {
            return p + (q - p) * 6 * t;
        }
        if (t < 0.5f) {
            return q;
        }
        if (t < 2f / 3) {
            return p + (q - p) * (2f / 3 - t) * 6;
        }
        return p;
    }

    /** rgb() 성분 하나 (0~255 또는 백분율) */
    private static int channel(String s) {
        float v = s.endsWith("%") ? number(s.substring(0, s.length() - 1)) * 2.55f : number(s);
        return Math.max(0, Math.min(255, Math.round(v)));
    }

    private static final Map<String, Integer> NAMED = new HashMap<String, Integer>();

    static {
        Object[] c = {
            "black", 0x000000, "white", 0xffffff, "red", 0xff0000, "lime", 0x00ff00, "blue", 0x0000ff,
            "yellow", 0xffff00, "cyan", 0x00ffff, "aqua", 0x00ffff, "magenta", 0xff00ff, "fuchsia", 0xff00ff,
            "silver", 0xc0c0c0, "gray", 0x808080, "grey", 0x808080, "maroon", 0x800000, "olive", 0x808000,
            "green", 0x008000, "purple", 0x800080, "teal", 0x008080, "navy", 0x000080, "orange", 0xffa500,
            "pink", 0xffc0cb, "brown", 0xa52a2a, "gold", 0xffd700, "lightgray", 0xd3d3d3, "lightgrey", 0xd3d3d3,
            "darkgray", 0xa9a9a9, "darkgrey", 0xa9a9a9, "dimgray", 0x696969, "gainsboro", 0xdcdcdc,
            "whitesmoke", 0xf5f5f5, "lightblue", 0xadd8e6, "lightgreen", 0x90ee90, "lightyellow", 0xffffe0,
            "lightpink", 0xffb6c1, "darkblue", 0x00008b, "darkgreen", 0x006400, "darkred", 0x8b0000,
            "skyblue", 0x87ceeb, "steelblue", 0x4682b4, "royalblue", 0x4169e1, "dodgerblue", 0x1e90ff,
            "cornflowerblue", 0x6495ed, "orangered", 0xff4500, "tomato", 0xff6347, "coral", 0xff7f50,
            "salmon", 0xfa8072, "crimson", 0xdc143c, "violet", 0xee82ee, "indigo", 0x4b0082, "beige", 0xf5f5dc,
            "ivory", 0xfffff0, "khaki", 0xf0e68c, "lavender", 0xe6e6fa, "linen", 0xfaf0e6, "tan", 0xd2b48c,
            "chocolate", 0xd2691e, "firebrick", 0xb22222, "forestgreen", 0x228b22, "seagreen", 0x2e8b57,
            "limegreen", 0x32cd32, "turquoise", 0x40e0d0, "aliceblue", 0xf0f8ff, "honeydew", 0xf0fff0,
            "mintcream", 0xf5fffa, "azure", 0xf0ffff, "snow", 0xfffafa, "seashell", 0xfff5ee,
            "oldlace", 0xfdf5e6, "lemonchiffon", 0xfffacd, "lightcyan", 0xe0ffff, "palegreen", 0x98fb98,
            "darkorange", 0xff8c00, "slategray", 0x708090, "lightslategray", 0x778899, "darkslategray", 0x2f4f4f,
            "midnightblue", 0x191970, "darkviolet", 0x9400d3, "orchid", 0xda70d6, "plum", 0xdda0dd,
            "wheat", 0xf5deb3, "peru", 0xcd853f, "sienna", 0xa0522d, "goldenrod", 0xdaa520,
            "darkkhaki", 0xbdb76b, "yellowgreen", 0x9acd32, "olivedrab", 0x6b8e23, "cadetblue", 0x5f9ea0,
            "powderblue", 0xb0e0e6, "lightsteelblue", 0xb0c4de, "mistyrose", 0xffe4e1, "papayawhip", 0xffefd5,
            "bisque", 0xffe4c4, "peachpuff", 0xffdab9, "moccasin", 0xffe4b5, "navajowhite", 0xffdead,
            "cornsilk", 0xfff8dc, "floralwhite", 0xfffaf0, "ghostwhite", 0xf8f8ff, "lightsalmon", 0xffa07a,
            "darksalmon", 0xe9967a, "indianred", 0xcd5c5c, "hotpink", 0xff69b4, "deeppink", 0xff1493,
            "mediumpurple", 0x9370db, "slateblue", 0x6a5acd, "darkcyan", 0x008b8b, "lightseagreen", 0x20b2aa,
            "mediumseagreen", 0x3cb371, "darkseagreen", 0x8fbc8f, "springgreen", 0x00ff7f, "lawngreen", 0x7cfc00,
            "chartreuse", 0x7fff00, "greenyellow", 0xadff2f, "darkolivegreen", 0x556b2f, "rosybrown", 0xbc8f8f,
            "sandybrown", 0xf4a460, "burlywood", 0xdeb887, "antiquewhite", 0xfaebd7, "blanchedalmond", 0xffebcd,
            "rebeccapurple", 0x663399, "darkmagenta", 0x8b008b, "mediumorchid", 0xba55d3, "thistle", 0xd8bfd8,
            "palevioletred", 0xdb7093, "mediumvioletred", 0xc71585, "darkturquoise", 0x00ced1,
            "mediumturquoise", 0x48d1cc, "paleturquoise", 0xafeeee, "aquamarine", 0x7fffd4,
            "mediumaquamarine", 0x66cdaa, "deepskyblue", 0x00bfff, "lightskyblue", 0x87cefa,
            "mediumblue", 0x0000cd, "darkslateblue", 0x483d8b, "mediumslateblue", 0x7b68ee,
            "blueviolet", 0x8a2be2, "darkorchid", 0x9932cc, "saddlebrown", 0x8b4513, "palegoldenrod", 0xeee8aa,
            "lightgoldenrodyellow", 0xfafad2, "darkgoldenrod", 0xb8860b, "mediumspringgreen", 0x00fa9a,
            "lavenderblush", 0xfff0f5,
        };
        for (int i = 0; i < c.length; i += 2) {
            NAMED.put((String) c[i], (Integer) c[i + 1]);
        }
    }

    // ================================================================== 문자열 도구

    /** CSS 주석 제거 (문자열 안의 /* 는 그대로) */
    static String stripComments(String css) {
        StringBuilder sb = new StringBuilder(css.length());
        int i = 0;
        int n = css.length();
        char q = 0;
        while (i < n) {
            char c = css.charAt(i);
            if (q != 0) {
                sb.append(c);
                if (c == '\\' && i + 1 < n) {
                    sb.append(css.charAt(++i));
                } else if (c == q) {
                    q = 0;
                }
                i++;
                continue;
            }
            if (c == '"' || c == '\'') {
                q = c;
                sb.append(c);
                i++;
                continue;
            }
            if (c == '/' && i + 1 < n && css.charAt(i + 1) == '*') {
                int e = css.indexOf("*/", i + 2);
                i = e < 0 ? n : e + 2;
                sb.append(' ');
                continue;
            }
            if (c == '<' && css.startsWith("<!--", i)) {
                i += 4;
                continue;
            }
            if (c == '-' && css.startsWith("-->", i)) {
                i += 3;
                continue;
            }
            sb.append(c);
            i++;
        }
        return sb.toString();
    }

    /** 따옴표 밖에서 글자 찾기 */
    private static int indexOutsideQuotes(String t, char ch, int from, int to) {
        char q = 0;
        for (int i = from; i < to; i++) {
            char c = t.charAt(i);
            if (q != 0) {
                if (c == '\\') {
                    i++;
                } else if (c == q) {
                    q = 0;
                }
            } else if (c == '"' || c == '\'') {
                q = c;
            } else if (c == ch) {
                return i;
            }
        }
        return -1;
    }

    /** 짝이 맞는 닫는 중괄호 위치 (없으면 끝) */
    private static int matchingBrace(String t, int open, int to) {
        int depth = 0;
        char q = 0;
        for (int i = open; i < to; i++) {
            char c = t.charAt(i);
            if (q != 0) {
                if (c == '\\') {
                    i++;
                } else if (c == q) {
                    q = 0;
                }
            } else if (c == '"' || c == '\'') {
                q = c;
            } else if (c == '{') {
                depth++;
            } else if (c == '}') {
                if (--depth == 0) {
                    return i;
                }
            }
        }
        return to;
    }

    /** 따옴표·괄호 밖의 구분자로 나눔 */
    static List<String> splitTop(String s, char sep) {
        List<String> out = new ArrayList<String>();
        int depth = 0;
        char q = 0;
        int st = 0;
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (q != 0) {
                if (c == '\\') {
                    i++;
                } else if (c == q) {
                    q = 0;
                }
            } else if (c == '"' || c == '\'') {
                q = c;
            } else if (c == '(') {
                depth++;
            } else if (c == ')') {
                depth = Math.max(0, depth - 1);
            } else if (c == sep && depth == 0) {
                out.add(s.substring(st, i));
                st = i + 1;
            }
        }
        out.add(s.substring(st));
        return out;
    }

    /** 공백으로 나눔 (따옴표·괄호 안 제외) */
    static List<String> splitSpaces(String s) {
        List<String> out = new ArrayList<String>();
        int depth = 0;
        char q = 0;
        StringBuilder cur = new StringBuilder();
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (q != 0) {
                cur.append(c);
                if (c == '\\' && i + 1 < s.length()) {
                    cur.append(s.charAt(++i));
                } else if (c == q) {
                    q = 0;
                }
                continue;
            }
            if (c == '"' || c == '\'') {
                q = c;
                cur.append(c);
            } else if (c == '(') {
                depth++;
                cur.append(c);
            } else if (c == ')') {
                depth = Math.max(0, depth - 1);
                cur.append(c);
            } else if (HtmlDom.isSpace(c) && depth == 0) {
                if (cur.length() > 0) {
                    out.add(cur.toString());
                    cur.setLength(0);
                }
            } else {
                cur.append(c);
            }
        }
        if (cur.length() > 0) {
            out.add(cur.toString());
        }
        return out;
    }

    /** CSS 문자열("..."/'...') 또는 식별자 값 → 원래 글자 (\ 이스케이프 해석) */
    static String unquote(String v) {
        String t = v.trim();
        if (t.length() >= 2 && (t.charAt(0) == '"' || t.charAt(0) == '\'') && t.charAt(t.length() - 1) == t.charAt(0)) {
            t = t.substring(1, t.length() - 1);
        }
        if (t.indexOf('\\') < 0) {
            return t;
        }
        StringBuilder sb = new StringBuilder(t.length());
        for (int i = 0; i < t.length(); i++) {
            char c = t.charAt(i);
            if (c != '\\' || i + 1 >= t.length()) {
                sb.append(c);
                continue;
            }
            int j = i + 1;
            int st = j;
            while (j < t.length() && j - st < 6 && Character.digit(t.charAt(j), 16) >= 0) {
                j++;
            }
            if (j > st) {
                int cp = Integer.parseInt(t.substring(st, j), 16);
                sb.appendCodePoint(cp == 0 || cp > 0x10FFFF || (cp >= 0xD800 && cp <= 0xDFFF) ? 0xFFFD : cp);
                if (j < t.length() && HtmlDom.isSpace(t.charAt(j))) {
                    j++;
                }
                i = j - 1;
            } else if (t.charAt(j) == '\n') {
                i = j;   // 줄 이음
            } else {
                sb.append(t.charAt(j));
                i = j;
            }
        }
        return sb.toString();
    }
}
