package com.samsung.docgen.convert.html;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashSet;
import java.util.List;
import java.util.Locale;
import java.util.Set;

/**
 * 표 셀(td) 안의 보이는 글자를 꺼냅니다. HTML 출력기(값 저장 여부 판단)와 HTML → 엑셀 변환기가 같은 규칙을 씁니다.
 *
 * <ul>
 * <li>br은 줄바꿈, 블록 요소(div, p 등) 사이도 줄바꿈 (앞뒤 끝에는 붙이지 않음)</li>
 * <li>공백 처리: white-space가 pre 계열이면 그대로, 아니면 연속 공백을 하나로 줄이고 앞뒤를 자름</li>
 * <li>script·style·display:none 요소의 글자는 제외</li>
 * </ul>
 */
final class HtmlCellText {

    /** 같은 요소에서 나온 글자 조각 (서식 있는 텍스트용) */
    static final class Segment {
        String text;
        final HtmlDom.Node element;

        Segment(String text, HtmlDom.Node element) {
            this.text = text;
            this.element = element;
        }
    }

    /** 요소별 공백 처리 방식 (null이면 모두 보존) */
    interface Css {
        /** 공백을 그대로 둘지 (white-space: pre, pre-wrap, break-spaces) */
        boolean preserve(HtmlDom.Node el);

        /** 줄바꿈 문자를 줄바꿈으로 볼지 (pre, pre-wrap, pre-line, break-spaces) */
        boolean keepNewlines(HtmlDom.Node el);

        /** display:none */
        boolean hidden(HtmlDom.Node el);
    }

    static final Set<String> BLOCK = new HashSet<String>(Arrays.asList(
            "address", "article", "aside", "blockquote", "div", "dl", "dt", "dd", "fieldset", "figure", "figcaption",
            "footer", "form", "h1", "h2", "h3", "h4", "h5", "h6", "header", "hr", "li", "main", "nav", "ol", "p", "pre",
            "section", "table", "tr", "ul", "caption", "details", "summary", "center", "tbody", "thead", "tfoot"));
    private static final Set<String> SKIP = new HashSet<String>(Arrays.asList(
            "script", "style", "title", "template", "noscript", "head", "select", "option", "button", "input",
            "textarea"));

    private HtmlCellText() {
    }

    /** HTML 조각의 글자 (모든 공백 보존: 이 모듈이 만든 HTML의 셀) */
    static String ofFragment(String html) {
        return text(segments(HtmlDom.parseFragment(html), null));
    }

    /** 조각들을 이은 글자 */
    static String text(List<Segment> segs) {
        StringBuilder sb = new StringBuilder();
        for (Segment s : segs) {
            sb.append(s.text);
        }
        return sb.toString();
    }

    /** 셀 요소 → 글자 조각 목록 (앞뒤 정리 끝난 상태) */
    static List<Segment> segments(HtmlDom.Node cell, Css css) {
        State st = new State();
        walk(cell, cell, css, st, css == null || css.preserve(cell), css == null || css.keepNewlines(cell));
        List<Segment> out = st.out;
        if (css != null && !css.preserve(cell)) {
            trim(out);   // pre·pre-wrap 셀은 브라우저처럼 앞뒤 공백 유지
        }
        for (Segment s : out) {
            if (css != null) {
                s.text = s.text.replace(' ', ' ');
            }
        }
        List<Segment> nonEmpty = new ArrayList<Segment>();
        for (Segment s : out) {
            if (!s.text.isEmpty()) {
                nonEmpty.add(s);
            }
        }
        return nonEmpty;
    }

    /** 글자 꺼내기 진행 상태 */
    private static final class State {
        final List<Segment> out = new ArrayList<Segment>();
        boolean pendingBreak;
        /** 마지막으로 낸 글자가 줄인 공백인지 (공백 줄이기용) */
        boolean lastSpace = true;
        boolean any;
    }

    /** 요소 트리를 순서대로 돌며 글자·줄바꿈을 모음 (숨긴 요소·script·style은 건너뜀) */
    private static void walk(HtmlDom.Node n, HtmlDom.Node cell, Css css, State st, boolean preserve,
            boolean newlines) {
        for (HtmlDom.Node c : n.children) {
            if (c.isText()) {
                emit(st, n, c.text, preserve, newlines);
                continue;
            }
            if (SKIP.contains(c.tag) || (css != null && css.hidden(c))) {
                continue;
            }
            if (c.is("br")) {
                emitBreak(st, n);
                continue;
            }
            if (c.is("img")) {
                continue;
            }
            boolean block = BLOCK.contains(c.tag);
            if (block && st.any) {
                st.pendingBreak = true;
            }
            boolean p = css == null || css.preserve(c);
            boolean nl = css == null || css.keepNewlines(c);
            walk(c, cell, css, st, p, nl);
            if (c.is("td") || c.is("th")) {
                // 셀 안의 표: 칸 사이는 탭
                if (st.any) {
                    add(st, n, "\t");
                    st.lastSpace = true;
                }
            } else if (block && st.any) {
                st.pendingBreak = true;
            }
        }
    }

    /** 글자 노드 내보내기 (preserve면 공백 그대로, 아니면 연속 공백을 하나로) */
    private static void emit(State st, HtmlDom.Node el, String text, boolean preserve, boolean newlines) {
        if (text.isEmpty()) {
            return;
        }
        if (preserve) {
            flushBreak(st, el);
            add(st, el, text.replace("\r\n", "\n").replace('\r', '\n'));
            st.lastSpace = text.endsWith(" ") || text.endsWith("\n");
            return;
        }
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < text.length(); i++) {
            char ch = text.charAt(i);
            if (ch == '\n' && newlines) {
                // pre-line: 줄바꿈은 살리고 앞뒤 공백은 줄임
                int e = sb.length();
                while (e > 0 && sb.charAt(e - 1) == ' ') {
                    e--;
                }
                sb.setLength(e);
                sb.append('\n');
                st.lastSpace = true;
                continue;
            }
            if (ch == ' ' || ch == '\t' || ch == '\n' || ch == '\r' || ch == '\f') {
                if (!st.lastSpace) {
                    sb.append(' ');
                    st.lastSpace = true;
                }
                continue;
            }
            sb.append(ch);
            st.lastSpace = false;
        }
        if (sb.length() == 0) {
            return;
        }
        String s = sb.toString();
        if (st.pendingBreak) {
            s = trimLeadingSpaces(s);
            if (s.isEmpty()) {
                return;
            }
            flushBreak(st, el);
        }
        add(st, el, s);
    }

    /** 앞쪽 공백 제거 */
    private static String trimLeadingSpaces(String s) {
        int i = 0;
        while (i < s.length() && s.charAt(i) == ' ') {
            i++;
        }
        return s.substring(i);
    }

    /** br: 줄바꿈 내보내기 (줄 끝 공백 제거) */
    private static void emitBreak(State st, HtmlDom.Node el) {
        flushBreak(st, el);
        trimTrailingSpace(st);
        add(st, el, "\n");
        st.lastSpace = true;
        st.any = true;
    }

    /** 미뤄 둔 블록 줄바꿈을 내보냄 (앞에 글자가 있을 때만: 셀 맨 앞에는 줄바꿈을 붙이지 않음) */
    private static void flushBreak(State st, HtmlDom.Node el) {
        if (st.pendingBreak) {
            st.pendingBreak = false;
            if (st.any) {
                trimTrailingSpace(st);
                add(st, el, "\n");
                st.lastSpace = true;
            }
        }
    }

    /** 지금까지 낸 글자의 끝 공백·탭 제거 */
    private static void trimTrailingSpace(State st) {
        for (int i = st.out.size() - 1; i >= 0; i--) {
            Segment s = st.out.get(i);
            int e = s.text.length();
            while (e > 0 && (s.text.charAt(e - 1) == ' ' || s.text.charAt(e - 1) == '	')) {
                e--;
            }
            if (e < s.text.length()) {
                s.text = s.text.substring(0, e);
            }
            if (!s.text.isEmpty()) {
                return;
            }
        }
    }

    /** 조각 추가 (같은 요소의 글자면 앞 조각에 이어 붙임) */
    private static void add(State st, HtmlDom.Node el, String text) {
        if (text.isEmpty()) {
            return;
        }
        st.any = true;
        if (!st.out.isEmpty()) {
            Segment last = st.out.get(st.out.size() - 1);
            if (last.element == el) {
                last.text += text;
                return;
            }
        }
        st.out.add(new Segment(text, el));
    }

    /** 앞뒤 공백(줄인 공백)과 끝 줄바꿈 정리 */
    private static void trim(List<Segment> out) {
        for (Segment s : out) {
            String t = trimStart(s.text);
            s.text = t;
            if (!t.isEmpty()) {
                break;
            }
        }
        for (int i = out.size() - 1; i >= 0; i--) {
            Segment s = out.get(i);
            String t = trimEnd(s.text);
            s.text = t;
            if (!t.isEmpty()) {
                break;
            }
        }
    }

    /** 앞쪽 공백·탭 제거 */
    private static String trimStart(String s) {
        int i = 0;
        while (i < s.length() && (s.charAt(i) == ' ' || s.charAt(i) == '\t')) {
            i++;
        }
        return s.substring(i);
    }

    /** 끝 공백·탭·줄바꿈 제거 */
    private static String trimEnd(String s) {
        int e = s.length();
        while (e > 0 && (s.charAt(e - 1) == ' ' || s.charAt(e - 1) == '\t' || s.charAt(e - 1) == '\n')) {
            e--;
        }
        return s.substring(0, e);
    }

    /** white-space 값 해석 */
    static boolean preserves(String whiteSpace) {
        if (whiteSpace == null) {
            return false;
        }
        String w = whiteSpace.trim().toLowerCase(Locale.ROOT);
        return w.equals("pre") || w.equals("pre-wrap") || w.equals("break-spaces");
    }

    /** white-space 값이 줄바꿈을 유지하는지 (pre 계열, pre-line) */
    static boolean keepsNewlines(String whiteSpace) {
        if (whiteSpace == null) {
            return false;
        }
        String w = whiteSpace.trim().toLowerCase(Locale.ROOT);
        return preserves(w) || w.equals("pre-line");
    }

    /** white-space 값이 자동 줄 바꿈을 허용하는지 (nowrap·pre가 아니면 허용) */
    static boolean wraps(String whiteSpace) {
        if (whiteSpace == null) {
            return true;
        }
        String w = whiteSpace.trim().toLowerCase(Locale.ROOT);
        return !(w.equals("nowrap") || w.equals("pre"));
    }
}
