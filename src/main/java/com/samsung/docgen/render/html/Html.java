package com.samsung.docgen.render.html;

import java.awt.Color;
import java.io.IOException;
import java.io.Writer;
import java.math.BigDecimal;
import java.util.LinkedHashMap;
import java.util.Locale;
import java.util.Map;

/**
 * HTML 출력 공통 도구.
 * <ul>
 * <li>이스케이프: 글자 내용({@link #text}), 속성 값({@link #attr}), CSS 문자열({@link #cssString}).
 * 사용자 파일의 글자를 HTML에 넣을 때는 반드시 이 메서드를 거쳐야 스크립트 삽입(XSS)을 막을 수 있음</li>
 * <li>단위 변환: pt → px(96dpi), 숫자를 짧은 문자열로</li>
 * <li>글꼴 이름 → CSS font-family (한글 글꼴은 영문 이름·대체 글꼴을 함께 적어 브라우저마다 비슷하게 보이게)</li>
 * <li>{@link Classes}: 같은 CSS 선언을 하나의 짧은 클래스로 묶어 HTML 용량을 줄임</li>
 * </ul>
 */
public final class Html {

    private Html() {
    }

    /** 글자 내용 이스케이프 (&lt; &gt; &amp;) 및 제어 문자 제거 */
    public static void text(StringBuilder sb, String s) {
        for (int i = 0; i < s.length(); i++) {
            char ch = s.charAt(i);
            switch (ch) {
                case '&':
                    sb.append("&amp;");
                    break;
                case '<':
                    sb.append("&lt;");
                    break;
                case '>':
                    sb.append("&gt;");
                    break;
                default:
                    // 제어 문자(줄바꿈·탭 제외)는 HTML에서 의미가 없고 XML 파서를 깨뜨리므로 버림
                    if (ch >= 0x20 || ch == '\n' || ch == '\t') {
                        sb.append(ch);
                    }
            }
        }
    }

    /** 속성 값 이스케이프 (큰따옴표로 감싸는 값) */
    public static void attr(StringBuilder sb, String s) {
        for (int i = 0; i < s.length(); i++) {
            char ch = s.charAt(i);
            switch (ch) {
                case '&':
                    sb.append("&amp;");
                    break;
                case '<':
                    sb.append("&lt;");
                    break;
                case '>':
                    sb.append("&gt;");
                    break;
                case '"':
                    sb.append("&quot;");
                    break;
                // 속성 값 안 줄바꿈·탭은 문자 참조로 (그대로 두면 브라우저가 공백으로 바꿔 값이 달라짐)
                case '\n':
                    sb.append("&#10;");
                    break;
                case '\r':
                    sb.append("&#13;");
                    break;
                case '\t':
                    sb.append("&#9;");
                    break;
                default:
                    if (ch >= 0x20) {
                        sb.append(ch);
                    }
            }
        }
    }

    /** 속성 값 이스케이프 결과를 문자열로 */
    public static String attr(String s) {
        StringBuilder sb = new StringBuilder(s.length() + 8);
        attr(sb, s);
        return sb.toString();
    }

    /** 글자 내용 이스케이프 결과를 문자열로 */
    public static String text(String s) {
        StringBuilder sb = new StringBuilder(s.length() + 8);
        text(sb, s);
        return sb.toString();
    }

    /** CSS 문자열 값 ("...") 이스케이프 */
    public static String cssString(String s) {
        StringBuilder sb = new StringBuilder(s.length() + 2).append('"');
        for (int i = 0; i < s.length(); i++) {
            char ch = s.charAt(i);
            if (ch == '"' || ch == '\\') {
                sb.append('\\').append(ch);
            } else if (ch == '<') {
                sb.append("\\3c ");   // </style> 조기 종료 방지
            } else if (ch < 0x20) {
                sb.append('\\').append(Integer.toHexString(ch)).append(' ');
            } else {
                sb.append(ch);
            }
        }
        return sb.append('"').toString();
    }

    /** pt → px 문자열 (96dpi, 소수 둘째 자리) */
    public static String px(float pt) {
        return num(pt / 0.75f) + "px";
    }

    /** 소수 둘째 자리까지, 불필요한 0 제거 */
    public static String num(double v) {
        if (Math.abs(v) < 0.005) {
            return "0";
        }
        String s = BigDecimal.valueOf(Math.round(v * 100) / 100.0).stripTrailingZeros().toPlainString();
        return s.equals("-0") ? "0" : s;
    }

    /** 색 → CSS 색 (#rrggbb) */
    public static String color(Color c) {
        return String.format(Locale.ROOT, "#%02x%02x%02x", c.getRed(), c.getGreen(), c.getBlue());
    }

    /** 숫자 원래 값을 정확히 되살릴 수 있는 문자열 */
    public static String raw(double v) {
        // 정수는 소수점 없이 (Double.toString은 1.0E10처럼 쓰므로), 그 밖은 Java가 보장하는 최단 왕복 표기
        if (v == Math.rint(v) && Math.abs(v) < 1e15) {
            return Long.toString((long) v);
        }
        return Double.toString(v);
    }

    /** CSS font-family 값 (한글 글꼴은 영문 이름도 함께, 끝에 일반 글꼴) */
    public static String fontFamily(String family) {
        if (family == null || family.trim().isEmpty()) {
            return "sans-serif";
        }
        String f = family.trim();
        String alias = ALIASES.get(f.toLowerCase(Locale.ROOT));
        StringBuilder sb = new StringBuilder(cssName(f));
        if (alias != null) {
            sb.append(',').append(cssName(alias));
        }
        sb.append(',').append(generic(f));
        return sb.toString();
    }

    /** CSS 글꼴 이름: 영문 식별자는 그대로, 공백·한글이 있으면 따옴표로 */
    private static String cssName(String f) {
        return f.matches("[A-Za-z][A-Za-z0-9-]*") ? f : cssString(f);
    }

    /** 글꼴 이름으로 추정한 CSS 일반 글꼴 (글꼴이 없을 때 브라우저가 고르는 종류) */
    private static String generic(String f) {
        String l = f.toLowerCase(Locale.ROOT);
        if (l.contains("courier") || l.contains("mono") || l.contains("consolas") || l.contains("코딩")) {
            return "monospace";
        }
        if (l.contains("times") || l.contains("cambria") || l.contains("georgia") || l.contains("바탕") || l.contains("batang")
                || l.contains("궁서") || l.contains("gungsuh") || l.contains("명조") || l.contains("serif") && !l.contains("sans")) {
            return "serif";
        }
        return "sans-serif";
    }

    /**
     * 같은 글꼴의 다른 이름 (한글 ↔ 영문) 및 치수가 같은 무료 대체 글꼴 (Calibri ↔ Carlito 등).
     * CSS에 함께 적어 Windows·Linux·macOS 어디서나 가능한 한 원래 모양에 가깝게 보이게 함.
     */
    private static final Map<String, String> ALIASES = new LinkedHashMap<String, String>();

    static {
        String[][] pairs = {
            {"맑은 고딕", "Malgun Gothic"}, {"굴림", "Gulim"}, {"굴림체", "GulimChe"}, {"돋움", "Dotum"},
            {"돋움체", "DotumChe"}, {"바탕", "Batang"}, {"바탕체", "BatangChe"}, {"궁서", "Gungsuh"},
            {"궁서체", "GungsuhChe"}, {"나눔고딕", "NanumGothic"}, {"나눔명조", "NanumMyeongjo"},
            {"나눔바른고딕", "NanumBarunGothic"}, {"Calibri", "Carlito"}, {"Cambria", "Caladea"},
            {"Arial", "Liberation Sans"}, {"Times New Roman", "Liberation Serif"}, {"Courier New", "Liberation Mono"},
        };
        for (String[] p : pairs) {
            ALIASES.put(p[0].toLowerCase(Locale.ROOT), p[1]);
        }
        for (String[] p : pairs) {
            if (!p[0].matches("[A-Za-z ]+")) {
                ALIASES.put(p[1].toLowerCase(Locale.ROOT), p[0]);
            }
        }
    }

    /** 선언 문자열 → 짧은 클래스 이름 (같은 선언은 같은 클래스) */
    public static final class Classes {
        // 이름은 접두어 + 등록 순번(36진수): "c0", "c1", ... "ca" 처럼 짧게
        private final String prefix;
        private final Map<String, String> byDecl = new LinkedHashMap<String, String>();

        /** @param prefix 클래스 이름 접두어 (용도별로 달리 해 충돌 방지) */
        public Classes(String prefix) {
            this.prefix = prefix;
        }

        /** 선언이 비어 있으면 null */
        public String of(String decl) {
            if (decl == null || decl.isEmpty()) {
                return null;
            }
            String name = byDecl.get(decl);
            if (name == null) {
                name = prefix + Integer.toString(byDecl.size(), 36);
                byDecl.put(decl, name);
            }
            return name;
        }

        /** 등록된 선언이 없는지 */
        boolean isEmpty() {
            return byDecl.isEmpty();
        }

        /** 등록 순서대로 (선언 → 클래스 이름) */
        Iterable<Map.Entry<String, String>> entries() {
            return byDecl.entrySet();
        }

        /** CSS 규칙 출력: "scope .클래스{선언}" (scope는 다른 문서와 섞여도 충돌하지 않게 붙이는 선택자) */
        public void write(Writer w, String scope) throws IOException {
            for (Map.Entry<String, String> e : byDecl.entrySet()) {
                w.write(scope);
                w.write('.');
                w.write(e.getValue());
                w.write('{');
                w.write(e.getKey());
                w.write("}\n");
            }
        }
    }
}
