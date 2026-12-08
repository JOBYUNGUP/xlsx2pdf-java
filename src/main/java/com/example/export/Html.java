package com.example.export;

import java.awt.Color;
import java.io.IOException;
import java.io.Writer;
import java.math.BigDecimal;
import java.util.LinkedHashMap;
import java.util.Locale;
import java.util.Map;

/** HTML 출력 도구: 이스케이프, 단위 변환, CSS 클래스 등록 */
final class Html {

    private Html() {
    }

    /** 글자 내용 이스케이프 (&lt; &gt; &amp;) 및 제어 문자 제거 */
    static void text(StringBuilder sb, String s) {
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
                    if (ch >= 0x20 || ch == '\n' || ch == '\t') {
                        sb.append(ch);
                    }
            }
        }
    }

    /** 속성 값 이스케이프 (큰따옴표로 감싸는 값) */
    static void attr(StringBuilder sb, String s) {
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

    static String attr(String s) {
        StringBuilder sb = new StringBuilder(s.length() + 8);
        attr(sb, s);
        return sb.toString();
    }

    static String text(String s) {
        StringBuilder sb = new StringBuilder(s.length() + 8);
        text(sb, s);
        return sb.toString();
    }

    /** CSS 문자열 값 ("...") 이스케이프 */
    static String cssString(String s) {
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
    static String px(float pt) {
        return num(pt / 0.75f) + "px";
    }

    /** 소수 둘째 자리까지, 불필요한 0 제거 */
    static String num(double v) {
        if (Math.abs(v) < 0.005) {
            return "0";
        }
        String s = BigDecimal.valueOf(Math.round(v * 100) / 100.0).stripTrailingZeros().toPlainString();
        return s.equals("-0") ? "0" : s;
    }

    static String color(Color c) {
        return String.format(Locale.ROOT, "#%02x%02x%02x", c.getRed(), c.getGreen(), c.getBlue());
    }

    /** 숫자 원래 값을 정확히 되살릴 수 있는 문자열 */
    static String raw(double v) {
        if (v == Math.rint(v) && Math.abs(v) < 1e15) {
            return Long.toString((long) v);
        }
        return Double.toString(v);
    }

    /** CSS font-family 값 (한글 글꼴은 영문 이름도 함께, 끝에 일반 글꼴) */
    static String fontFamily(String family) {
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

    private static String cssName(String f) {
        return f.matches("[A-Za-z][A-Za-z0-9-]*") ? f : cssString(f);
    }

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
    static final class Classes {
        private final String prefix;
        private final Map<String, String> byDecl = new LinkedHashMap<String, String>();

        Classes(String prefix) {
            this.prefix = prefix;
        }

        /** 선언이 비어 있으면 null */
        String of(String decl) {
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

        boolean isEmpty() {
            return byDecl.isEmpty();
        }

        /** 등록 순서대로 (선언 → 클래스 이름) */
        Iterable<Map.Entry<String, String>> entries() {
            return byDecl.entrySet();
        }

        void write(Writer w, String scope) throws IOException {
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
