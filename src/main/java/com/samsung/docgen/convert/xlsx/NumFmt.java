package com.samsung.docgen.convert.xlsx;

import java.math.BigDecimal;
import java.math.BigInteger;
import java.math.MathContext;
import java.math.RoundingMode;
import java.util.ArrayList;
import java.util.Collections;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;

/**
 * Excel 표시 형식 엔진 (한국어 Windows의 Excel과 같은 결과를 목표로 함).
 *
 * 규칙은 Excel에서 직접 확인한 결과를 따릅니다 (개발용 FormatProbe로 비교).
 * 표시 문자열 외에 채움 문자(*x) 위치, 여백(_x) 위치, ### 표시 여부를 함께 돌려줍니다.
  * <p>형식 문자열 구조: 세미콜론으로 최대 4구역 "양수;음수;0;텍스트". 구역마다 [색], [조건](예: [&gt;=100]),
  * [$-로캘], [DBNum1~4](한자·한글 숫자)를 붙일 수 있습니다. 처리 순서:
  * <ol>
  * <li>{@link #parse}: 형식 문자열을 구역·토큰으로 해석 (최근 2000개 캐시, 여러 스레드 공유)</li>
  * <li>{@link Format#number}/{@link Format#text}: 값에 맞는 구역을 골라 숫자·날짜·텍스트 규칙으로 출력</li>
  * </ol>
  * 숫자는 Excel처럼 유효 숫자 15자리로 반올림한 BigDecimal로 계산해 이진 소수 오차(0.1+0.2 등)가 드러나지 않게 합니다.
 */
public final class NumFmt {

    /** 서식 적용 결과 */
    static final class Result {
        /** 표시 문자열 (여백 _x는 공백, 채움 *x는 빠짐) */
        String text = "";
        /** 표시 형식의 색 이름 (Red, 빨강, Color10 등). 없으면 null */
        String color;
        /** 채움 문자를 넣을 위치 (text 안의 인덱스). 없으면 -1 */
        int fillAt = -1;
        char fill;
        /** 여백: {text 안의 인덱스, 폭 기준 글자} */
        List<int[]> pads = Collections.emptyList();
        /** 셀을 #으로 채워야 함 (음수 날짜, 범위를 벗어난 날짜 등) */
        boolean hashes;
        /** General 숫자 (칸이 좁으면 자릿수를 줄일 수 있음) */
        boolean general;
    }

    // ------------------------------------------------------------------ 한국어 Excel 기본 형식 번호

    /** 내장 형식 번호(0~58) → 한국어 Excel에서 보이는 형식 문자열 (번호만 저장된 파일을 위해) */
    private static final String[] BUILTIN = new String[59];

    static {
        String[] b = {
            "General", "0", "0.00", "#,##0", "#,##0.00", "\"₩\"#,##0;\\-\"₩\"#,##0", "\"₩\"#,##0;[Red]\\-\"₩\"#,##0",
            "\"₩\"#,##0.00;\\-\"₩\"#,##0.00", "\"₩\"#,##0.00;[Red]\\-\"₩\"#,##0.00", "0%", "0.00%", "0.00E+00", "# ?/?",
            "# ??/??", "yyyy-mm-dd", "dd-mmm-yy", "dd-mmm", "mmm-yy", "h:mm AM/PM", "h:mm:ss AM/PM", "h:mm", "h:mm:ss",
            "yyyy-mm-dd h:mm", "\"$\"#,##0_);\\(\"$\"#,##0\\)", "\"$\"#,##0_);[Red]\\(\"$\"#,##0\\)",
            "\"$\"#,##0.00_);\\(\"$\"#,##0.00\\)", "\"$\"#,##0.00_);[Red]\\(\"$\"#,##0.00\\)",
            "yyyy\"年\" mm\"月\" dd\"日\"", "mm-dd", "mm-dd", "mm-dd-yy", "yyyy\"년\" mm\"월\" dd\"일\"", "h\"시\" mm\"분\"",
            "h\"시\" mm\"분\" ss\"초\"", "yyyy\\/mm\\/dd", "yyyy-mm-dd", "yyyy\"年\" mm\"月\" dd\"日\"", "#,##0;\\-#,##0",
            "#,##0;[Red]\\-#,##0", "#,##0.00;\\-#,##0.00", "#,##0.00;[Red]\\-#,##0.00",
            "_-* #,##0_-;\\-* #,##0_-;_-* \"-\"_-;_-@_-", "_-\"₩\"* #,##0_-;\\-\"₩\"* #,##0_-;_-\"₩\"* \"-\"_-;_-@_-",
            "_-* #,##0.00_-;\\-* #,##0.00_-;_-* \"-\"??_-;_-@_-",
            "_-\"₩\"* #,##0.00_-;\\-\"₩\"* #,##0.00_-;_-\"₩\"* \"-\"??_-;_-@_-", "mm:ss", "[h]:mm:ss", "mm:ss.0", "##0.0E+0",
            "@", "yyyy\"年\" mm\"月\" dd\"日\"", "mm-dd", "yyyy\\/mm\\/dd", "yyyy-mm-dd", "mm-dd", "yyyy\\/mm\\/dd", "yyyy-mm-dd",
            "yyyy\"年\" mm\"月\" dd\"日\"", "mm-dd",
        };
        System.arraycopy(b, 0, BUILTIN, 0, b.length);
    }

    /** 기본 형식 번호 → 한국어 Excel의 형식 문자열. 번호가 아니면 null */
    public static String builtin(int id) {
        return id >= 0 && id < BUILTIN.length ? BUILTIN[id] : null;
    }

    // ------------------------------------------------------------------ 해석 결과 (캐시)

    /** 해석 결과 캐시 크기 (오래 안 쓴 것부터 버림) */
    private static final int CACHE_MAX = 2000;
    private static final Map<String, Format> CACHE = new LinkedHashMap<String, Format>(64, 0.75f, true) {
        private static final long serialVersionUID = 1L;

        @Override
        protected boolean removeEldestEntry(Map.Entry<String, Format> e) {
            return size() > CACHE_MAX;
        }
    };

    /** 형식 문자열 해석 (캐시, null이면 General) */
    public static Format parse(String code) {
        String key = code == null ? "General" : code;
        synchronized (CACHE) {
            Format f = CACHE.get(key);
            if (f == null) {
                f = new Format(key);
                CACHE.put(key, f);
            }
            return f;
        }
    }

    /** 날짜·시간 형식인지 (첫 구역 기준) */
    public static boolean isDate(String code) {
        Format f = parse(code);
        return f.sections.size() > 0 && f.sections.get(0).kind == Kind.DATE;
    }

    /** 숫자 서식 적용 */
    static Result format(double value, String code, boolean date1904) {
        return parse(code).number(value, date1904);
    }

    /** 문자열 서식 적용 (텍스트 구역) */
    static Result formatText(String text, String code) {
        return parse(code).text(text);
    }

    // ------------------------------------------------------------------ 토큰

    /**
     * 토큰 종류: LIT 글자, PAD 여백(_x), FILL 채움(*x), D0/DH/DQ 숫자 자리(0 # ?), DOT 소수점, COMMA 쉼표,
     * PERCENT %, EXP 지수(E+), SLASH 분수, AT 텍스트(@), GENERAL 일반, 날짜·시간 요소, ELAPSED_* 경과 시간([h] 등)
     */
    enum T { LIT, PAD, FILL, D0, DH, DQ, DOT, COMMA, PERCENT, EXP, SLASH, AT, GENERAL,
        YEAR, MONTH, DAY, HOUR, MINUTE, SECOND, SUBSEC, AMPM, AAA, ELAPSED_H, ELAPSED_M, ELAPSED_S }

    /** 구역 종류 (숫자, 날짜, 일반, 텍스트, 글자만) */
    enum Kind { NUMBER, DATE, GENERAL, TEXT, LITERAL }

    /** 토큰 하나 */
    static final class Tok {
        final T t;
        String s;     // 글자(LIT), 오전/오후 표기(AMPM)
        int n;        // 반복 수 (yyyy=4 등)
        boolean plus; // EXP: E+ 이면 true

        Tok(T t, String s, int n) {
            this.t = t;
            this.s = s;
            this.n = n;
        }
    }

    /** 형식의 한 구역 (토큰 목록과 색·조건·로캘·숫자 해석 정보) */
    static final class Section {
        final List<Tok> toks = new ArrayList<Tok>();
        String color;
        String condOp;
        double condValue;
        int lcid = -1;
        int dbnum;
        Kind kind = Kind.LITERAL;
        boolean ampm;
        boolean hasAt;
        // 숫자 구역 해석
        boolean grouping;
        int scale;    // 1000의 거듭제곱 (쉼표 배율)
        int percent;
        int decimals;
        int expIndex = -1;
        int slashIndex = -1;
        int subsec;   // 날짜: 소수 초 자릿수
        boolean elapsedOnly;

        boolean negativeCondition() {
            if (condOp == null) {
                return false;
            }
            return ((condOp.equals("<") || condOp.equals("<=")) && condValue <= 0) || (condOp.equals("=") && condValue < 0);
        }

        /** 조건 구역이 값에 맞는지 ([&lt;0] 등) */
        boolean matches(double v) {
            switch (condOp) {
                case "<":
                    return v < condValue;
                case "<=":
                    return v <= condValue;
                case ">":
                    return v > condValue;
                case ">=":
                    return v >= condValue;
                case "=":
                    return v == condValue;
                default:
                    return v != condValue;
            }
        }
    }

    // ------------------------------------------------------------------ 형식

    /** 해석한 형식 (구역 목록, 조건 구역이 있는지) */
    static final class Format {
        final List<Section> sections = new ArrayList<Section>();
        final boolean conditional;

        /** 형식 코드 한 구역을 해석 (조건·색·숫자 자리·날짜 부분) */
        Format(String code) {
            for (String s : split(code)) {
                sections.add(compile(s));
                if (sections.size() == 4) {
                    break;
                }
            }
            if (sections.isEmpty()) {
                sections.add(compile("General"));
            }
            boolean c = false;
            for (int i = 0; i < Math.min(2, sections.size()); i++) {
                c |= sections.get(i).condOp != null;
            }
            conditional = c;
            // 로캘이 첫 구역에만 있으면 다른 구역도 같은 로캘
            int lcid = sections.get(0).lcid;
            for (Section s : sections) {
                if (s.lcid < 0) {
                    s.lcid = lcid;
                }
            }
        }

        /**
         * 숫자에 형식 적용. 구역 선택: 조건이 있으면 조건으로, 없으면 양수/음수/0 순서 (음수 구역에서는 부호를 빼고 출력).
         * 날짜 구역에서 범위를 벗어난 값(음수 등)은 ### 표시.
         *
         * @param date1904 1904 날짜 체계 (Mac Excel에서 만든 파일)
         */
        Result number(double v, boolean date1904) {
            if (Double.isNaN(v) || Double.isInfinite(v)) {
                Result r = new Result();
                r.hashes = true;
                return r;
            }
            Section sec;
            boolean minus;
            int n = sections.size();
            if (conditional) {
                Section s0 = sections.get(0);
                Section s1 = n > 1 ? sections.get(1) : null;
                if (s0.condOp != null && s0.matches(v)) {
                    sec = s0;
                } else if (s1 != null && s1.condOp != null && s1.matches(v)) {
                    sec = s1;
                } else if (s0.condOp != null && s1 != null && s1.condOp == null) {
                    sec = s1;
                } else if (n > 2) {
                    sec = sections.get(2);
                } else if (s1 != null && s1.condOp != null) {
                    // 두 조건 모두 맞지 않음: Excel은 ### 표시
                    Result r = new Result();
                    r.hashes = true;
                    return r;
                } else {
                    sec = s0;
                }
                // 맞은 구역이나 첫 구역의 조건이 음수용이면 부호 없이 표시 (Excel 동작)
                minus = v < 0 && !sec.negativeCondition() && !s0.negativeCondition();
            } else if (n == 1 || v > 0 || (v == 0 && n == 2)) {
                sec = sections.get(0);
                minus = v < 0;
            } else if (v < 0) {
                sec = sections.get(1);
                minus = false;
            } else {
                sec = n >= 3 ? sections.get(2) : sections.get(0);
                minus = false;
            }
            // 숫자에는 텍스트 전용 구역을 쓰지 않음 (General로 표시)
            if (sec.kind == Kind.TEXT) {
                Result r = general(v, 11, 0);
                r.color = sec.color;
                return r;
            }
            Result r = new Result();
            r.color = sec.color;
            Out out = new Out();
            switch (sec.kind) {
                case DATE:
                    if (!date(sec, v, minus, date1904, out)) {
                        r.hashes = true;
                        return r;
                    }
                    break;
                case GENERAL:
                    generalSection(sec, Math.abs(v), minus, out);
                    break;
                case NUMBER:
                    if (!numberSection(sec, Math.abs(v), minus, out)) {
                        r.hashes = true;
                        return r;
                    }
                    break;
                default:
                    literals(sec, out, null);
                    break;
            }
            out.into(r);
            if (sec.kind == Kind.GENERAL && sec.toks.size() == 1 && sec.dbnum == 0) {
                r.general = true;
            }
            return r;
        }

        /** 문자열에 형식 적용 (텍스트 구역이 있으면 @ 자리에 문자열을 넣고, 없으면 문자열 그대로) */
        Result text(String s) {
            Section sec = null;
            if (sections.size() >= 4) {
                sec = sections.get(3);
            } else if (sections.size() == 1 && sections.get(0).hasAt) {
                sec = sections.get(0);
            }
            Result r = new Result();
            if (sec == null) {
                r.text = s;
                return r;
            }
            r.color = sec.color;
            Out out = new Out();
            literals(sec, out, s);
            out.into(r);
            return r;
        }
    }

    // ------------------------------------------------------------------ 해석

    /** ';'로 구역 분리 (따옴표·대괄호·이스케이프 안 제외) */
    static List<String> split(String code) {
        List<String> out = new ArrayList<String>();
        StringBuilder sb = new StringBuilder();
        boolean quote = false;
        boolean bracket = false;
        for (int i = 0; i < code.length(); i++) {
            char ch = code.charAt(i);
            if (!quote && (ch == '\\' || ch == '_' || ch == '*') && i + 1 < code.length()) {
                sb.append(ch).append(code.charAt(++i));
                continue;
            }
            if (ch == '"') {
                quote = !quote;
            } else if (!quote && ch == '[') {
                bracket = true;
            } else if (!quote && ch == ']') {
                bracket = false;
            } else if (!quote && !bracket && ch == ';') {
                out.add(sb.toString());
                sb.setLength(0);
                continue;
            }
            sb.append(ch);
        }
        out.add(sb.toString());
        return out;
    }

    /** 구역 문자열 하나 → 토큰 목록 (따옴표 글자, \ 이스케이프, [ ] 괄호, 날짜·숫자 기호 구분) */
    private static Section compile(String src) {
        Section s = new Section();
        List<Tok> t = s.toks;
        int i = 0;
        int len = src.length();
        while (i < len) {
            char ch = src.charAt(i);
            char lo = Character.toLowerCase(ch);
            if (ch == '"') {
                int e = src.indexOf('"', i + 1);
                if (e < 0) {
                    e = len;
                }
                lit(t, src.substring(i + 1, e));
                i = e + 1;
            } else if (ch == '\\') {
                if (i + 1 < len) {
                    lit(t, String.valueOf(src.charAt(i + 1)));
                }
                i += 2;
            } else if (ch == '_') {
                if (i + 1 < len) {
                    t.add(new Tok(T.PAD, String.valueOf(src.charAt(i + 1)), 1));
                }
                i += 2;
            } else if (ch == '*') {
                if (i + 1 < len) {
                    t.add(new Tok(T.FILL, String.valueOf(src.charAt(i + 1)), 1));
                }
                i += 2;
            } else if (ch == '[') {
                int e = src.indexOf(']', i + 1);
                if (e < 0) {
                    e = len;
                }
                bracket(s, src.substring(i + 1, e));
                i = e + 1;
            } else if (src.regionMatches(true, i, "General", 0, 7)) {
                t.add(new Tok(T.GENERAL, null, 1));
                i += 7;
            } else if (src.startsWith("G/표준", i)) {
                t.add(new Tok(T.GENERAL, null, 1));
                i += 4;
            } else if (ch == '0') {
                t.add(new Tok(T.D0, "0", 1));
                i++;
            } else if (ch == '#') {
                t.add(new Tok(T.DH, "#", 1));
                i++;
            } else if (ch == '?') {
                t.add(new Tok(T.DQ, "?", 1));
                i++;
            } else if (ch == '.') {
                t.add(new Tok(T.DOT, ".", 1));
                i++;
            } else if (ch == ',') {
                t.add(new Tok(T.COMMA, ",", 1));
                i++;
            } else if (ch == '%') {
                t.add(new Tok(T.PERCENT, "%", 1));
                i++;
            } else if (lo == 'e' && i + 1 < len && (src.charAt(i + 1) == '+' || src.charAt(i + 1) == '-')) {
                Tok k = new Tok(T.EXP, src.substring(i, i + 2), 1);
                k.plus = src.charAt(i + 1) == '+';
                t.add(k);
                i += 2;
            } else if (ch == '/') {
                t.add(new Tok(T.SLASH, "/", 1));
                i++;
            } else if (ch == '@') {
                t.add(new Tok(T.AT, "@", 1));
                s.hasAt = true;
                i++;
            } else if (src.regionMatches(true, i, "AM/PM", 0, 5)) {
                t.add(new Tok(T.AMPM, src.substring(i, i + 5), 5));
                s.ampm = true;
                i += 5;
            } else if (src.regionMatches(true, i, "A/P", 0, 3)) {
                t.add(new Tok(T.AMPM, src.substring(i, i + 3), 3));
                s.ampm = true;
                i += 3;
            } else if (src.startsWith("上午/下午", i)) {
                t.add(new Tok(T.AMPM, "上午/下午", 6));
                s.ampm = true;
                i += 5;
            } else if (lo == 'y' || lo == 'e' || lo == 'm' || lo == 'd' || lo == 'h' || lo == 's'
                    || (lo == 'a' && i + 2 < len && Character.toLowerCase(src.charAt(i + 1)) == 'a'
                    && Character.toLowerCase(src.charAt(i + 2)) == 'a')) {
                int n = 1;
                while (i + n < len && Character.toLowerCase(src.charAt(i + n)) == lo) {
                    n++;
                }
                T type = lo == 'y' || lo == 'e' ? T.YEAR : lo == 'm' ? T.MONTH : lo == 'd' ? T.DAY
                        : lo == 'h' ? T.HOUR : lo == 's' ? T.SECOND : T.AAA;
                Tok k = new Tok(type, src.substring(i, i + n), n);
                if (lo == 'e') {
                    k.n = 4; // e, ee: 연도 4자리 (한국어 Excel 확인)
                }
                t.add(k);
                i += n;
            } else {
                lit(t, String.valueOf(ch));
                i++;
            }
        }
        classify(s);
        return s;
    }

    /** 글자 토큰 추가 (앞 토큰도 글자면 이어 붙임) */
    private static void lit(List<Tok> t, String s) {
        if (s.isEmpty()) {
            return;
        }
        if (!t.isEmpty() && t.get(t.size() - 1).t == T.LIT) {
            Tok last = t.get(t.size() - 1);
            last.s = last.s + s;
            return;
        }
        t.add(new Tok(T.LIT, s, 1));
    }

    private static final String[][] COLOR_NAMES = {
        {"black", "검정"}, {"blue", "파랑"}, {"cyan", "녹청"}, {"green", "녹색"}, {"magenta", "자홍"}, {"red", "빨강"},
        {"white", "흰색"}, {"yellow", "노랑"},
    };

    /** [ ] 안의 내용 해석: 색, 조건, 로캘·DBNum, 경과 시간 */
    private static void bracket(Section s, String b) {
        String lb = b.trim().toLowerCase(Locale.ROOT);
        for (String[] c : COLOR_NAMES) {
            if (lb.equals(c[0]) || lb.equals(c[1])) {
                s.color = c[0];
                return;
            }
        }
        if (lb.matches("color\\s*\\d{1,2}") || lb.matches("색\\s*\\d{1,2}")) {
            s.color = "color" + lb.replaceAll("\\D", "");
            return;
        }
        java.util.regex.Matcher m = java.util.regex.Pattern
                .compile("^(<=|>=|<>|<|>|=)\\s*(-?\\d+(?:\\.\\d+)?(?:[eE][+-]?\\d+)?)$").matcher(lb);
        if (m.find()) {
            s.condOp = m.group(1);
            s.condValue = Double.parseDouble(m.group(2));
            return;
        }
        if (lb.startsWith("$")) {
            int dash = b.indexOf('-');
            String cur = dash < 0 ? b.substring(1) : b.substring(1, dash);
            if (!cur.isEmpty()) {
                s.toks.add(new Tok(T.LIT, cur, 1));
            }
            if (dash >= 0) {
                String id = b.substring(dash + 1).trim();
                try {
                    s.lcid = Integer.parseInt(id, 16) & 0xFFFF;
                } catch (NumberFormatException e) {
                    s.lcid = -1;
                }
                if (id.equalsIgnoreCase("x-sysdate")) {
                    s.lcid = 0xF800;
                } else if (id.equalsIgnoreCase("x-systime")) {
                    s.lcid = 0xF400;
                }
            }
            return;
        }
        if (lb.matches("h+")) {
            s.toks.add(new Tok(T.ELAPSED_H, b, lb.length()));
            return;
        }
        if (lb.matches("m+")) {
            s.toks.add(new Tok(T.ELAPSED_M, b, lb.length()));
            return;
        }
        if (lb.matches("s+")) {
            s.toks.add(new Tok(T.ELAPSED_S, b, lb.length()));
            return;
        }
        if (lb.matches("dbnum[1-4]")) {
            s.dbnum = lb.charAt(5) - '0';
        }
        // 그 밖의 대괄호는 무시
    }

    private static boolean isDigit(T t) {
        return t == T.D0 || t == T.DH || t == T.DQ;
    }

    private static boolean isDatePart(T t) {
        return t == T.YEAR || t == T.MONTH || t == T.DAY || t == T.HOUR || t == T.MINUTE || t == T.SECOND
                || t == T.AMPM || t == T.AAA || t == T.ELAPSED_H || t == T.ELAPSED_M || t == T.ELAPSED_S;
    }

    /** 토큰을 보고 구역 종류(숫자/날짜/텍스트…)를 정하고 숫자 해석 정보(자릿수, 배율 등)를 계산 */
    private static void classify(Section s) {
        List<Tok> t = s.toks;
        // 시스템 날짜/시간 로캘: 한국어 Windows 기본 긴 날짜·시간 형식
        if (s.lcid == 0xF800 || s.lcid == 0xF400) {
            boolean dateSys = s.lcid == 0xF800;
            t.clear();
            Section sys = compile(dateSys ? "yyyy\"년\" m\"월\" d\"일\" dddd" : "AM/PM h:mm:ss");
            t.addAll(sys.toks);
            s.ampm = sys.ampm;
            s.lcid = 0x412;
        }
        boolean date = false;
        boolean digits = false;
        boolean general = false;
        for (Tok k : t) {
            date |= isDatePart(k.t);
            digits |= isDigit(k.t);
            general |= k.t == T.GENERAL;
        }
        if (date) {
            s.kind = Kind.DATE;
            dateTokens(s);
        } else if (general) {
            s.kind = Kind.GENERAL;
        } else if (digits) {
            s.kind = Kind.NUMBER;
            numberTokens(s);
        } else if (s.hasAt) {
            s.kind = Kind.TEXT;
        } else {
            s.kind = Kind.LITERAL;
        }
    }

    /** 날짜 구역: 분(m) 구분, 소수 초, 숫자 자리표시자는 글자로 */
    private static void dateTokens(Section s) {
        List<Tok> t = s.toks;
        for (int i = 0; i < t.size(); i++) {
            Tok k = t.get(i);
            if (k.t == T.MONTH && k.n <= 2) {
                // 앞의 날짜 요소가 시(h)이거나 뒤의 날짜 요소가 초(s)이면 분
                T prev = null;
                for (int j = i - 1; j >= 0; j--) {
                    if (isDatePart(t.get(j).t)) {
                        prev = t.get(j).t;
                        break;
                    }
                }
                T next = null;
                for (int j = i + 1; j < t.size(); j++) {
                    if (isDatePart(t.get(j).t)) {
                        next = t.get(j).t;
                        break;
                    }
                }
                if (prev == T.HOUR || prev == T.ELAPSED_H || next == T.SECOND || next == T.ELAPSED_S) {
                    t.set(i, new Tok(T.MINUTE, k.s, k.n));
                }
            }
        }
        // 초 뒤의 .0, .00, .000 → 소수 초
        List<Tok> out = new ArrayList<Tok>();
        boolean afterSecond = false;
        for (int i = 0; i < t.size(); i++) {
            Tok k = t.get(i);
            if (k.t == T.SECOND || k.t == T.ELAPSED_S) {
                afterSecond = true;
                out.add(k);
                continue;
            }
            if (afterSecond && k.t == T.DOT && i + 1 < t.size() && t.get(i + 1).t == T.D0) {
                int n = 0;
                int j = i + 1;
                while (j < t.size() && t.get(j).t == T.D0 && n < 3) {
                    n++;
                    j++;
                }
                out.add(new Tok(T.SUBSEC, null, n));
                s.subsec = Math.max(s.subsec, n);
                i = j - 1;
                continue;
            }
            if (k.t != T.LIT && k.t != T.PAD && k.t != T.FILL) {
                afterSecond = afterSecond && !isDatePart(k.t);
            }
            if (k.t == T.SLASH) {
                // 날짜 구분 기호 '/'는 Windows 지역 설정의 구분 기호 (한국어: '-')
                out.add(new Tok(T.LIT, "-", 1));
                continue;
            }
            if (isDigit(k.t) || k.t == T.DOT || k.t == T.COMMA || k.t == T.PERCENT || k.t == T.EXP
                    || k.t == T.GENERAL) {
                Tok l = new Tok(T.LIT, k.s, 1);
                out.add(l);
                continue;
            }
            out.add(k);
        }
        t.clear();
        t.addAll(out);
        boolean onlyElapsed = true;
        int elapsed = 0;
        for (Tok k : t) {
            if (k.t == T.ELAPSED_H || k.t == T.ELAPSED_M || k.t == T.ELAPSED_S) {
                elapsed++;
            } else if (isDatePart(k.t) || k.t == T.SUBSEC) {
                onlyElapsed = false;
            }
        }
        s.elapsedOnly = onlyElapsed && elapsed == 1;
    }

    /** 숫자 구역: 쉼표(천 단위/배율), 백분율, 소수 자릿수, 지수, 분수 위치 */
    private static void numberTokens(Section s) {
        List<Tok> t = s.toks;
        // 지수: E+/E- 뒤에 자리표시자가 있어야 함
        int exp = -1;
        for (int i = 0; i < t.size(); i++) {
            if (t.get(i).t != T.EXP) {
                continue;
            }
            boolean digitsAfter = false;
            for (int j = i + 1; j < t.size(); j++) {
                digitsAfter |= isDigit(t.get(j).t);
            }
            if (exp < 0 && digitsAfter) {
                exp = i;
            } else {
                t.set(i, new Tok(T.LIT, t.get(i).s, 1));
            }
        }
        // 분수: '/' 바로 앞이 자리표시자이고 뒤가 자리표시자 또는 숫자
        int slash = -1;
        for (int i = 0; i < t.size(); i++) {
            if (t.get(i).t != T.SLASH) {
                continue;
            }
            boolean before = i > 0 && isDigit(t.get(i - 1).t);
            boolean after = i + 1 < t.size() && (isDigit(t.get(i + 1).t)
                    || (t.get(i + 1).t == T.LIT && Character.isDigit(t.get(i + 1).s.charAt(0))));
            if (exp < 0 && slash < 0 && before && after) {
                slash = i;
                // 고정 분모 숫자와 뒤 글자를 분리
                if (t.get(i + 1).t == T.LIT) {
                    String ls = t.get(i + 1).s;
                    int q = 0;
                    while (q < ls.length() && Character.isDigit(ls.charAt(q))) {
                        q++;
                    }
                    t.set(i + 1, new Tok(T.LIT, ls.substring(0, q), 1));
                    if (q < ls.length()) {
                        t.add(i + 2, new Tok(T.LIT, ls.substring(q), 1));
                    }
                }
            } else {
                t.set(i, new Tok(T.LIT, "/", 1));
            }
        }
        int end = exp >= 0 ? exp : t.size();
        // 소수점: 첫 번째만 (분수에서는 글자)
        int dot = -1;
        for (int i = 0; i < t.size(); i++) {
            if (t.get(i).t != T.DOT) {
                continue;
            }
            if (dot < 0 && slash < 0 && i < end) {
                dot = i;
            } else {
                t.set(i, new Tok(T.LIT, ".", 1));
            }
        }
        // 백분율
        for (int i = 0; i < t.size(); i++) {
            if (t.get(i).t == T.PERCENT) {
                s.percent++;
                t.set(i, new Tok(T.LIT, "%", 1));
            }
        }
        // 쉼표: 자리표시자 사이 → 천 단위, 자리표시자 뒤(같은 부분에 자리표시자가 더 없음) → 1000 배율, 그 밖 → 글자
        int intEnd = dot >= 0 ? dot : end;
        for (int i = 0; i < end; i++) {
            if (t.get(i).t != T.COMMA) {
                continue;
            }
            int j = i - 1;
            while (j >= 0 && (t.get(j).t == T.COMMA || (t.get(j).t == T.LIT && t.get(j).s.isEmpty()))) {
                j--;
            }
            boolean afterDigit = j >= 0 && isDigit(t.get(j).t);
            if (!afterDigit) {
                t.set(i, new Tok(T.LIT, ",", 1));
                continue;
            }
            int partEnd = i < intEnd ? intEnd : end;
            boolean digitLater = false;
            for (int q = i + 1; q < partEnd; q++) {
                if (isDigit(t.get(q).t)) {
                    digitLater = true;
                    break;
                }
            }
            if (digitLater && i < intEnd) {
                s.grouping = true;
            } else if (!digitLater) {
                s.scale++;
            }
            t.set(i, new Tok(T.LIT, "", 0));
        }
        // 빈 글자 토큰 제거 후 위치 다시 계산
        List<Tok> clean = new ArrayList<Tok>();
        for (Tok k : t) {
            if (!(k.t == T.LIT && k.s.isEmpty())) {
                clean.add(k);
            }
        }
        t.clear();
        t.addAll(clean);
        s.expIndex = -1;
        s.slashIndex = -1;
        int d2 = -1;
        for (int i = 0; i < t.size(); i++) {
            T k = t.get(i).t;
            if (k == T.EXP && s.expIndex < 0) {
                s.expIndex = i;
            } else if (k == T.SLASH && s.slashIndex < 0) {
                s.slashIndex = i;
            } else if (k == T.DOT && d2 < 0) {
                d2 = i;
            }
        }
        if (d2 >= 0) {
            int e2 = s.expIndex >= 0 ? s.expIndex : t.size();
            for (int i = d2 + 1; i < e2; i++) {
                if (isDigit(t.get(i).t)) {
                    s.decimals++;
                }
            }
        }
    }

    // ------------------------------------------------------------------ 출력

    /** 결과 문자열 조립 (여백·채움 위치 기록) */
    static final class Out {
        final StringBuilder sb = new StringBuilder();
        List<int[]> pads;
        int fillAt = -1;
        char fill;

        void add(String s) {
            sb.append(s);
        }

        /** 여백 _x: 그 글자 폭만큼 빈칸 (위치만 기록하고 그리는 쪽에서 폭 계산) */
        void pad(char c) {
            if (pads == null) {
                pads = new ArrayList<int[]>();
            }
            pads.add(new int[] {sb.length(), c});
            sb.append(' ');
        }

        void fill(char c) {
            if (fillAt < 0) {
                fillAt = sb.length();
                fill = c;
            }
        }

        /** 조립한 결과를 Result로 옮김 */
        void into(Result r) {
            r.text = sb.toString();
            r.fillAt = fillAt;
            r.fill = fill;
            if (pads != null) {
                r.pads = pads;
            }
        }
    }

    /** 숫자·날짜 구역에 공통인 토큰 출력 (글자, 여백, 채움) */
    private static void common(Tok k, Out out) {
        if (k.t == T.LIT) {
            out.add(k.s);
        } else if (k.t == T.PAD) {
            out.pad(k.s.charAt(0));
        } else if (k.t == T.FILL) {
            out.fill(k.s.charAt(0));
        }
    }

    /** 글자만 있는 구역 / 텍스트 구역 (@ 자리에 text) */
    private static void literals(Section s, Out out, String text) {
        for (Tok k : s.toks) {
            if (k.t == T.AT) {
                if (text != null) {
                    out.add(text);
                }
            } else if (k.t == T.LIT || k.t == T.PAD || k.t == T.FILL) {
                common(k, out);
            } else if (k.t == T.D0 || k.t == T.DH || k.t == T.DQ || k.t == T.DOT || k.t == T.COMMA
                    || k.t == T.PERCENT) {
                // 텍스트 구역의 숫자 기호는 그대로 표시
                out.add(k.s);
            }
        }
    }

    // ------------------------------------------------------------------ 숫자

    private static final MathContext MC15 = new MathContext(15, RoundingMode.HALF_UP);

    /** Excel 정밀도(유효 숫자 15자리)로 맞춘 값 */
    static BigDecimal excel(double v) {
        if (v == 0) {
            return BigDecimal.ZERO;
        }
        return new BigDecimal(v).round(MC15);
    }

    /** 숫자 구역 출력 (백분율·쉼표 배율·지수·분수 처리). 출력할 수 없으면 false */
    private static boolean numberSection(Section s, double a, boolean minus, Out out) {
        BigDecimal x = excel(a);
        if (s.percent > 0) {
            x = x.movePointRight(2 * s.percent);
        }
        if (s.scale > 0) {
            x = x.movePointLeft(3 * s.scale);
        }
        Out body = new Out();
        boolean nonZero;
        if (s.expIndex >= 0) {
            nonZero = exponent(s, x, body);
        } else if (s.slashIndex >= 0) {
            int[] nz = new int[1];
            if (!fraction(s, x, body, nz, minus)) {
                return false;
            }
            nonZero = nz[0] != 0;
        } else {
            nonZero = plain(s, x, body);
        }
        if (minus && nonZero) {
            out.add("-");
            shift(body, 1);
        }
        out.sb.append(body.sb);
        if (body.pads != null) {
            if (out.pads == null) {
                out.pads = new ArrayList<int[]>();
            }
            out.pads.addAll(body.pads);
        }
        if (body.fillAt >= 0 && out.fillAt < 0) {
            out.fillAt = body.fillAt;
            out.fill = body.fill;
        }
        if (s.dbnum > 0) {
            String m = dbDigits(out.sb.toString(), s.dbnum);
            out.sb.setLength(0);
            out.sb.append(m);
        }
        return true;
    }

    /** 앞에 n글자를 넣었을 때 기록한 위치들을 뒤로 밂 */
    private static void shift(Out o, int n) {
        if (o.pads != null) {
            for (int[] p : o.pads) {
                p[0] += n;
            }
        }
        if (o.fillAt >= 0) {
            o.fillAt += n;
        }
    }

    /** 일반 숫자: 정수부·소수부 자리표시자 */
    private static boolean plain(Section s, BigDecimal x, Out out) {
        BigDecimal r = x.setScale(s.decimals, RoundingMode.HALF_UP);
        String plain = r.toPlainString();
        int p = plain.indexOf('.');
        String ip = p < 0 ? plain : plain.substring(0, p);
        String fp = p < 0 ? "" : plain.substring(p + 1);
        if (ip.equals("0")) {
            ip = "";
        }
        boolean nonZero = r.signum() != 0;
        List<Tok> t = s.toks;
        int dot = -1;
        for (int i = 0; i < t.size(); i++) {
            if (t.get(i).t == T.DOT) {
                dot = i;
                break;
            }
        }
        int intEnd = dot < 0 ? t.size() : dot;
        String[] slots = intSlots(t, 0, intEnd, ip, s.grouping);
        for (int i = 0; i < t.size(); i++) {
            Tok k = t.get(i);
            if (i < intEnd) {
                if (isDigit(k.t)) {
                    out.add(slots[i]);
                } else {
                    common(k, out);
                }
            } else if (i == dot) {
                out.add(".");
            } else {
                if (isDigit(k.t)) {
                    int idx = decimalIndex(t, dot, i);
                    char d = idx < fp.length() ? fp.charAt(idx) : '0';
                    boolean restZero = true;
                    for (int q = idx; q < fp.length(); q++) {
                        restZero &= fp.charAt(q) == '0';
                    }
                    if (k.t == T.D0 || !restZero) {
                        out.add(String.valueOf(d));
                    } else if (k.t == T.DQ) {
                        out.add(" ");
                    }
                } else {
                    common(k, out);
                }
            }
        }
        return nonZero;
    }

    /** 소수점 뒤 몇 번째 자리 토큰인지 */
    private static int decimalIndex(List<Tok> t, int dot, int i) {
        int n = 0;
        for (int j = dot + 1; j < i; j++) {
            if (isDigit(t.get(j).t)) {
                n++;
            }
        }
        return n;
    }

    /**
     * 정수부 자리표시자마다 출력할 글자. 오른쪽부터 한 자리씩, 가장 왼쪽 자리표시자는 남은 자리 전부.
     */
    private static String[] intSlots(List<Tok> t, int from, int to, String digits, boolean grouping) {
        String[] slots = new String[t.size()];
        List<Integer> ph = new ArrayList<Integer>();
        for (int i = from; i < to; i++) {
            if (isDigit(t.get(i).t)) {
                ph.add(i);
            }
        }
        int di = digits.length();
        int count = 0; // 지금까지 출력한 숫자 수 (천 단위 구분용)
        for (int q = ph.size() - 1; q >= 0; q--) {
            int i = ph.get(q);
            T type = t.get(i).t;
            StringBuilder sb = new StringBuilder();
            if (q == 0) {
                while (di > 0) {
                    char d = digits.charAt(--di);
                    if (grouping && count > 0 && count % 3 == 0) {
                        sb.insert(0, ',');
                    }
                    sb.insert(0, d);
                    count++;
                }
                if (sb.length() == 0) {
                    padDigit(sb, type, grouping, count);
                }
            } else if (di > 0) {
                char d = digits.charAt(--di);
                if (grouping && count > 0 && count % 3 == 0) {
                    sb.append(d).append(',');
                } else {
                    sb.append(d);
                }
                count++;
            } else {
                padDigit(sb, type, grouping, count);
                if (type == T.D0) {
                    count++;
                }
            }
            slots[i] = sb.toString();
        }
        return slots;
    }

    /** 남는 숫자 자리 채우기: 0은 '0', ?는 공백, #은 없음 */
    private static void padDigit(StringBuilder sb, T type, boolean grouping, int count) {
        if (type == T.D0) {
            sb.append('0');
            if (grouping && count > 0 && count % 3 == 0) {
                sb.append(',');
            }
        } else if (type == T.DQ) {
            sb.append(' ');
        }
    }

    /** 지수 표기 */
    private static boolean exponent(Section s, BigDecimal x, Out out) {
        List<Tok> t = s.toks;
        int ei = s.expIndex;
        Tok et = t.get(ei);
        int dot = -1;
        int nInt = 0;
        boolean hash = false;
        for (int i = 0; i < ei; i++) {
            if (t.get(i).t == T.DOT && dot < 0) {
                dot = i;
            } else if (isDigit(t.get(i).t) && dot < 0) {
                nInt++;
                hash |= t.get(i).t == T.DH;
            }
        }
        int decimals = 0;
        if (dot >= 0) {
            for (int i = dot + 1; i < ei; i++) {
                if (isDigit(t.get(i).t)) {
                    decimals++;
                }
            }
        }
        int step = hash && nInt > 1 ? nInt : 1;
        int minInt = Math.max(1, hash ? 1 : nInt);
        boolean zero = x.signum() == 0;
        int e = 0;
        BigDecimal m = BigDecimal.ZERO;
        if (!zero) {
            int mag = x.precision() - x.scale() - 1; // floor(log10)
            for (int attempt = 0; attempt < 3; attempt++) {
                if (step > 1) {
                    e = Math.floorDiv(mag, step) * step;
                } else {
                    e = mag - (minInt - 1);
                }
                m = x.movePointLeft(e).setScale(decimals, RoundingMode.HALF_UP);
                int limitDigits = step > 1 ? step : minInt;
                if (m.compareTo(BigDecimal.TEN.pow(limitDigits)) >= 0) {
                    mag++;
                    continue;
                }
                break;
            }
        } else {
            m = BigDecimal.ZERO.setScale(decimals);
        }
        String plain = m.toPlainString();
        int p = plain.indexOf('.');
        String ip = p < 0 ? plain : plain.substring(0, p);
        String fp = p < 0 ? "" : plain.substring(p + 1);
        if (ip.equals("0") && !zero) {
            ip = "";
        }
        // 0은 정수부 자리표시자를 모두 0으로 (Excel 동작)
        List<Tok> intToks = new ArrayList<Tok>();
        for (int i = 0; i < ei; i++) {
            Tok k = t.get(i);
            intToks.add(zero && isDigit(k.t) && (dot < 0 || i < dot) ? new Tok(T.D0, "0", 1) : k);
        }
        int intEnd = dot < 0 ? ei : dot;
        String[] slots = intSlots(intToks, 0, intEnd, zero ? "" : ip, false);
        for (int i = 0; i < ei; i++) {
            Tok k = intToks.get(i);
            if (i < intEnd) {
                if (isDigit(k.t)) {
                    out.add(slots[i]);
                } else {
                    common(k, out);
                }
            } else if (i == dot) {
                out.add(".");
            } else if (isDigit(k.t)) {
                int idx = decimalIndex(intToks, dot, i);
                char d = idx < fp.length() ? fp.charAt(idx) : '0';
                boolean restZero = true;
                for (int q = idx; q < fp.length(); q++) {
                    restZero &= fp.charAt(q) == '0';
                }
                if (k.t == T.D0 || !restZero) {
                    out.add(String.valueOf(d));
                } else if (k.t == T.DQ) {
                    out.add(" ");
                }
            } else {
                common(k, out);
            }
        }
        out.add(et.s.substring(0, 1));
        out.add(e < 0 ? "-" : et.plus ? "+" : "");
        String ed = Integer.toString(Math.abs(e));
        int expDigits = 0;
        for (int i = ei + 1; i < t.size(); i++) {
            if (isDigit(t.get(i).t)) {
                expDigits++;
            }
        }
        StringBuilder es = new StringBuilder();
        for (int i = ed.length(); i < expDigits; i++) {
            es.append('0');
        }
        es.append(ed);
        boolean written = false;
        for (int i = ei + 1; i < t.size(); i++) {
            Tok k = t.get(i);
            if (isDigit(k.t)) {
                if (!written) {
                    out.add(es.toString());
                    written = true;
                }
            } else {
                common(k, out);
            }
        }
        return !zero && m.signum() != 0;
    }

    /** 분수 */
    private static boolean fraction(Section s, BigDecimal x, Out out, int[] nonZero, boolean minus) {
        List<Tok> t = s.toks;
        int sl = s.slashIndex;
        // 분자: '/' 바로 앞의 연속된 자리표시자
        int numStart = sl;
        while (numStart - 1 >= 0 && isDigit(t.get(numStart - 1).t)) {
            numStart--;
        }
        // 분모: 자리표시자 또는 고정 숫자 (고정 숫자는 해석할 때 따로 분리해 둠)
        int denEnd = sl + 1;
        StringBuilder fixed = new StringBuilder();
        int denPh = 0;
        if (denEnd < t.size() && t.get(denEnd).t == T.LIT) {
            fixed.append(t.get(denEnd).s);
            denEnd++;
            while (denEnd < t.size() && t.get(denEnd).t == T.D0) {
                fixed.append('0');
                denEnd++;
            }
        } else {
            while (denEnd < t.size() && isDigit(t.get(denEnd).t)) {
                denPh++;
                denEnd++;
            }
        }
        // 정수부: 분자 앞에 자리표시자가 있으면 대분수
        int intLast = -1;
        for (int i = numStart - 1; i >= 0; i--) {
            if (isDigit(t.get(i).t)) {
                intLast = i;
                break;
            }
        }
        boolean mixed = intLast >= 0;
        // 분수 부분 시작 (정수부 뒤 글자부터)
        int fracStart = mixed ? intLast + 1 : numStart;

        BigDecimal ipart = mixed ? new BigDecimal(x.toBigInteger()) : BigDecimal.ZERO;
        BigDecimal frac = x.subtract(ipart);
        long num;
        long den;
        if (fixed.length() > 0) {
            den = Math.max(1, Long.parseLong(fixed.toString().length() > 9 ? "999999999" : fixed.toString()));
            BigDecimal nb = frac.multiply(BigDecimal.valueOf(den)).setScale(0, RoundingMode.HALF_UP);
            if (!mixed && nb.compareTo(BigDecimal.valueOf(32767)) > 0) {
                return false;
            }
            if (nb.compareTo(BigDecimal.valueOf(Long.MAX_VALUE / 4)) > 0) {
                return false;
            }
            num = nb.longValue();
        } else {
            long maxDen = 1;
            for (int i = 0; i < Math.min(denPh, 6); i++) {
                maxDen *= 10;
            }
            maxDen = Math.max(1, maxDen - 1);
            long[] best = approximate(frac.doubleValue(), maxDen);
            if (best == null) {
                return false;
            }
            num = best[0];
            den = best[1];
        }
        if (mixed && num >= den && den > 0) {
            ipart = ipart.add(BigDecimal.valueOf(num / den));
            num = num % den;
        }
        boolean fracZero = num == 0;
        nonZero[0] = (ipart.signum() != 0 || !fracZero) ? 1 : 0;
        if (mixed && minus) {
            nonZero[0] = 1; // 대분수는 음수면 항상 부호 (Excel 동작)
        }
        String ip = ipart.signum() == 0 ? "" : ipart.toPlainString();
        if (mixed && fracZero && ip.isEmpty()) {
            ip = "0";
        }
        String[] slots = intSlots(t, 0, fracStart, ip, s.grouping);
        String ns = Long.toString(num);
        String ds = Long.toString(den);
        for (int i = 0; i < t.size(); i++) {
            Tok k = t.get(i);
            if (i < fracStart) {
                if (isDigit(k.t)) {
                    out.add(slots[i]);
                } else {
                    common(k, out);
                }
            } else if (mixed && fracZero && i < denEnd) {
                // 분수가 0이면 분수 자리를 공백으로
                if (isDigit(k.t) || k.t == T.SLASH) {
                    out.add(" ");
                } else if (k.t == T.LIT) {
                    for (int q = 0; q < k.s.length(); q++) {
                        out.add(" ");
                    }
                } else {
                    common(k, out);
                }
            } else if (i >= numStart && i < sl) {
                // 분자: 오른쪽 정렬
                int idx = i - numStart;
                int cnt = sl - numStart;
                out.add(digitSlot(ns, idx, cnt, t.get(i).t, true));
            } else if (i == sl) {
                out.add("/");
            } else if (i > sl && i < denEnd) {
                if (fixed.length() > 0) {
                    if (i == sl + 1) {
                        out.add(fixed.toString().replaceFirst("^0+(?=\\d)", ""));
                    }
                } else {
                    int idx = i - sl - 1;
                    out.add(digitSlot(ds, idx, denPh, t.get(i).t, false));
                }
            } else {
                common(k, out);
            }
        }
        return true;
    }

    /** 분자(오른쪽 정렬)·분모(왼쪽 정렬) 자리표시자 한 칸 */
    private static String digitSlot(String digits, int idx, int cnt, T type, boolean right) {
        int len = digits.length();
        if (right) {
            if (len >= cnt) {
                // 자리보다 숫자가 많으면 첫 칸에 넘치는 숫자를 모두
                return idx == 0 ? digits.substring(0, len - cnt + 1) : String.valueOf(digits.charAt(len - cnt + idx));
            }
            int pad = cnt - len;
            if (idx < pad) {
                return type == T.D0 ? "0" : type == T.DQ ? " " : "";
            }
            return String.valueOf(digits.charAt(idx - pad));
        }
        if (len > cnt) {
            return idx < cnt - 1 ? String.valueOf(digits.charAt(idx)) : digits.substring(cnt - 1);
        }
        if (idx < len) {
            return String.valueOf(digits.charAt(idx));
        }
        return type == T.D0 ? "0" : type == T.DQ ? " " : "";
    }

    /**
     * Excel 방식의 분수 근사: 분모 d(1~maxDen) 중 |f·d − round(f·d)|가 가장 작은 것 (같으면 작은 분모).
     * 분자가 int 범위를 넘는 분모는 쓰지 않음. 쓸 수 있는 분모가 없으면 null.
     */
    static long[] approximate(double f, long maxDen) {
        long bestP = -1;
        long bestQ = -1;
        double bestErr = Double.MAX_VALUE;
        for (long q = 1; q <= maxDen; q++) {
            double xq = f * q;
            if (xq > Integer.MAX_VALUE) {
                break;
            }
            long p = Math.round(xq);
            double err = Math.abs(xq - p);
            if (err < bestErr) {
                bestErr = err;
                bestP = p;
                bestQ = q;
                if (err == 0) {
                    break;
                }
            }
        }
        return bestQ < 0 ? null : new long[] {bestP, bestQ};
    }

    // ------------------------------------------------------------------ General

    /** 구역 안의 General 토큰 출력 (DBNum이면 한자·한글 수사) */
    private static void generalSection(Section s, double a, boolean minus, Out out) {
        String g;
        if (s.dbnum > 0) {
            g = dbGeneral(a, s.dbnum);
        } else {
            g = generalText(a, 11);
        }
        boolean nonZero = a != 0;
        if (minus && nonZero) {
            out.add("-");
        }
        for (Tok k : s.toks) {
            if (k.t == T.GENERAL) {
                out.add(g);
            } else if (k.t == T.LIT || k.t == T.PAD || k.t == T.FILL) {
                common(k, out);
            } else if (k.t != T.AT) {
                out.add(k.s == null ? "" : k.s);
            }
        }
    }

    /** General 형식 (maxChars: 칸에 들어갈 글자 수, 넘으면 자릿수를 줄이거나 지수 표기) */
    static Result general(double v, int maxChars, int dbnum) {
        Result r = new Result();
        String g = dbnum > 0 ? dbGeneral(Math.abs(v), dbnum) : generalText(Math.abs(v), maxChars);
        r.text = (v < 0 ? "-" : "") + g;
        r.general = dbnum == 0;
        return r;
    }

    /**
     * General 숫자 문자열 (부호 제외, maxChars 글자 이내).
     * 고정 소수와 지수 표기 중 유효 숫자를 더 많이 보여 주는 쪽 (같으면 고정 소수).
     */
    static String generalText(double a, int maxChars) {
        if (a == 0) {
            return "0";
        }
        BigDecimal x = excel(a);
        int mag = x.precision() - x.scale() - 1;
        String fixed = null;
        int fixedSig = -1;
        if (mag + 1 <= maxChars) {
            int intLen = Math.max(1, mag + 1);
            int decimals = Math.max(0, maxChars - intLen - 1);
            BigDecimal r = x.setScale(decimals, RoundingMode.HALF_UP);
            String p = trimZeros(r.toPlainString());
            if (p.length() > maxChars) {
                r = x.setScale(Math.max(0, decimals - (p.length() - maxChars)), RoundingMode.HALF_UP);
                p = trimZeros(r.toPlainString());
            }
            if (p.length() <= maxChars && r.signum() != 0) {
                fixed = p;
                fixedSig = r.stripTrailingZeros().precision();
            }
        }
        String sci = null;
        int sciSig = -1;
        for (int d = Math.min(5, maxChars); d >= 0; d--) {
            BigDecimal m = x.movePointLeft(mag).setScale(d, RoundingMode.HALF_UP);
            int e = mag;
            if (m.compareTo(BigDecimal.TEN) >= 0) {
                m = m.movePointLeft(1).setScale(d, RoundingMode.HALF_UP);
                e++;
            }
            String ms = trimZeros(m.toPlainString());
            String es = (e < 0 ? "E-" : "E+") + (Math.abs(e) < 10 ? "0" : "") + Math.abs(e);
            if (ms.length() + es.length() <= maxChars) {
                sci = ms + es;
                sciSig = m.stripTrailingZeros().precision();
                break;
            }
        }
        if (fixed != null && (sci == null || fixedSig >= sciSig)) {
            return fixed;
        }
        if (sci != null) {
            return sci;
        }
        return fixed;
    }

    /** 소수 끝 0과 소수점 제거 */
    private static String trimZeros(String s) {
        if (s.indexOf('.') >= 0) {
            int e = s.length();
            while (e > 0 && s.charAt(e - 1) == '0') {
                e--;
            }
            if (e > 0 && s.charAt(e - 1) == '.') {
                e--;
            }
            return s.substring(0, e);
        }
        return s;
    }

    // ------------------------------------------------------------------ DBNum (한자·한글 숫자)

    private static final String[][] DB_DIGITS = {
        null,
        {"０", "一", "二", "三", "四", "五", "\uF9D1", "七", "八", "九"},
        {"\uF9B2", "\u58F9", "\u8CB3", "\uF96B", "\u56DB", "\u4F0D", "\uF9D1", "\u4E03", "\u516B", "\u4E5D"},
        {"０", "１", "２", "３", "４", "５", "６", "７", "８", "９"},
        {"영", "일", "이", "삼", "사", "오", "육", "칠", "팔", "구"},
    };
    private static final String[][] DB_UNITS = {
        null, {"\u5341", "\u767E", "\u5343"}, {"\uF973", "\u767E", "\u9621"}, {"\u5341", "\u767E", "\u5343"}, {"\uC2ED", "\uBC31", "\uCC9C"},
    };
    private static final String[][] DB_GROUPS = {
        null, {"万", "億", "兆", "京"}, {"萬", "億", "兆", "京"}, {"万", "億", "兆", "京"}, {"만", "억", "조", "경"},
    };

    /** 숫자 글자만 바꿈 ([DBNum1]0 등) */
    static String dbDigits(String s, int db) {
        StringBuilder sb = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (c >= '0' && c <= '9') {
                sb.append(DB_DIGITS[db][c - '0']);
            } else {
                sb.append(c);
            }
        }
        return sb.toString();
    }

    /** General을 한자·한글 수사로 (일천이백삼십사.오육칠팔) */
    static String dbGeneral(double a, int db) {
        BigDecimal x = excel(a);
        if (x.signum() == 0) {
            return DB_DIGITS[db][0];
        }
        String plain = trimZeros(x.toPlainString());
        int p = plain.indexOf('.');
        String ip = p < 0 ? plain : plain.substring(0, p);
        String fp = p < 0 ? "" : plain.substring(p + 1);
        StringBuilder sb = new StringBuilder();
        BigInteger iv = new BigInteger(ip);
        if (iv.signum() == 0) {
            sb.append(DB_DIGITS[db][0]);
        } else {
            String d = iv.toString();
            int groups = (d.length() + 3) / 4;
            if (groups > DB_GROUPS[db].length + 1) {
                sb.append(dbDigits(d, db));
            } else {
                for (int g = groups - 1; g >= 0; g--) {
                    int end = d.length() - g * 4;
                    int start = Math.max(0, end - 4);
                    String part = d.substring(start, end);
                    String spelled = dbGroup(part, db);
                    if (!spelled.isEmpty()) {
                        sb.append(spelled);
                        if (g > 0) {
                            sb.append(DB_GROUPS[db][g - 1]);
                        }
                    }
                }
            }
        }
        if (!fp.isEmpty()) {
            sb.append('.');
            for (int i = 0; i < fp.length(); i++) {
                sb.append(DB_DIGITS[db][fp.charAt(i) - '0']);
            }
        }
        return sb.toString();
    }

    /** 네 자리 묶음 (천·백·십·일) */
    private static String dbGroup(String part, int db) {
        StringBuilder sb = new StringBuilder();
        int n = part.length();
        for (int i = 0; i < n; i++) {
            int d = part.charAt(i) - '0';
            int pos = n - 1 - i; // 3=천, 2=백, 1=십, 0=일
            if (d == 0) {
                continue;
            }
            if (pos == 0) {
                sb.append(DB_DIGITS[db][d]);
            } else {
                if (!(db == 3 && d == 1)) {
                    sb.append(DB_DIGITS[db][d]);
                }
                sb.append(DB_UNITS[db][pos - 1]);
            }
        }
        return sb.toString();
    }

    // ------------------------------------------------------------------ 날짜·시간

    private static final String[] MONTHS = {"January", "February", "March", "April", "May", "June", "July", "August",
        "September", "October", "November", "December"};
    private static final String[] DAYS = {"Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"};
    private static final String[] DAYS_KO = {"일", "월", "화", "수", "목", "금", "토"};

    /** 날짜·시간 구역 출력 (일련번호 → 날짜, 1900년 2월 29일 버그 재현, 범위 밖이면 false) */
    private static boolean date(Section s, double v, boolean minus, boolean date1904, Out out) {
        if (s.elapsedOnly) {
            return elapsedOnly(s, v, out);
        }
        double max = date1904 ? 2957003 : 2958466;
        if (v < 0 || v >= max) {
            return false;
        }
        long unit = 1;
        for (int i = 0; i < s.subsec; i++) {
            unit *= 10;
        }
        long days = (long) Math.floor(v);
        BigDecimal frac = excel(v).subtract(BigDecimal.valueOf(days));
        long ticks = frac.multiply(BigDecimal.valueOf(86400L * unit)).setScale(0, RoundingMode.HALF_UP).longValue();
        if (ticks >= 86400L * unit) {
            days += ticks / (86400L * unit);
            ticks %= 86400L * unit;
        }
        if (days >= max) {
            return false;
        }
        long secs = ticks / unit;
        long sub = ticks % unit;
        int hour = (int) (secs / 3600);
        int minute = (int) (secs / 60 % 60);
        int second = (int) (secs % 60);
        int[] ymd = ymd(days, date1904);
        int weekday = date1904 ? (int) ((days + 5) % 7) : (int) ((days + 6) % 7);
        boolean korean = s.lcid == 0x412;
        long totalSecs = days * 86400L + secs;
        for (int i = 0; i < s.toks.size(); i++) {
            Tok k = s.toks.get(i);
            switch (k.t) {
                case YEAR:
                    out.add(k.n <= 2 ? two(ymd[0] % 100) : Integer.toString(ymd[0]));
                    break;
                case MONTH:
                    if (k.n == 1) {
                        out.add(Integer.toString(ymd[1]));
                    } else if (k.n == 2) {
                        out.add(two(ymd[1]));
                    } else if (k.n == 3) {
                        out.add(korean ? Integer.toString(ymd[1]) : MONTHS[ymd[1] - 1].substring(0, 3));
                    } else if (k.n == 5) {
                        out.add(korean ? Integer.toString(ymd[1]).substring(0, 1) : MONTHS[ymd[1] - 1].substring(0, 1));
                    } else {
                        out.add(korean ? ymd[1] + "월" : MONTHS[ymd[1] - 1]);
                    }
                    break;
                case DAY:
                    if (k.n == 1) {
                        out.add(Integer.toString(ymd[2]));
                    } else if (k.n == 2) {
                        out.add(two(ymd[2]));
                    } else if (k.n == 3) {
                        out.add(korean ? DAYS_KO[weekday] : DAYS[weekday].substring(0, 3));
                    } else {
                        out.add(korean ? DAYS_KO[weekday] + "요일" : DAYS[weekday]);
                    }
                    break;
                case AAA:
                    out.add(k.n == 3 ? DAYS_KO[weekday] : DAYS_KO[weekday] + "요일");
                    break;
                case HOUR: {
                    int h = hour;
                    if (s.ampm) {
                        h = h % 12;
                        if (h == 0) {
                            h = 12;
                        }
                    }
                    out.add(k.n >= 2 ? two(h) : Integer.toString(h));
                    break;
                }
                case MINUTE:
                    out.add(k.n >= 2 ? two(minute) : Integer.toString(minute));
                    break;
                case SECOND:
                    out.add(k.n >= 2 ? two(second) : Integer.toString(second));
                    break;
                case SUBSEC: {
                    String d = Long.toString(sub);
                    while (d.length() < s.subsec) {
                        d = "0" + d;
                    }
                    out.add("." + d.substring(0, Math.min(k.n, d.length())));
                    break;
                }
                case AMPM:
                    out.add(ampm(k.s, hour >= 12, korean));
                    break;
                case ELAPSED_H:
                    out.add(padTo(Long.toString(totalSecs / 3600), k.n));
                    break;
                case ELAPSED_M:
                    out.add(padTo(Long.toString(totalSecs / 60), k.n));
                    break;
                case ELAPSED_S:
                    out.add(padTo(Long.toString(totalSecs), k.n));
                    break;
                default:
                    common(k, out);
            }
        }
        if (s.dbnum > 0) {
            String m = dbDigits(out.sb.toString(), s.dbnum);
            out.sb.setLength(0);
            out.sb.append(m);
        }
        return true;
    }

    /** [h], [m], [s] 하나만 있는 형식: 숫자처럼 음수도 표시 */
    private static boolean elapsedOnly(Section s, double v, Out out) {
        BigDecimal x = excel(Math.abs(v));
        BigInteger secs = x.multiply(BigDecimal.valueOf(86400)).setScale(0, RoundingMode.HALF_UP).toBigInteger();
        if (secs.bitLength() > 400) {
            return false;
        }
        boolean neg = v < 0;
        if (neg) {
            out.add("-");
        }
        for (Tok k : s.toks) {
            if (k.t == T.ELAPSED_H) {
                out.add(padTo(secs.divide(BigInteger.valueOf(3600)).toString(), k.n));
            } else if (k.t == T.ELAPSED_M) {
                out.add(padTo(secs.divide(BigInteger.valueOf(60)).toString(), k.n));
            } else if (k.t == T.ELAPSED_S) {
                out.add(padTo(secs.toString(), k.n));
            } else {
                common(k, out);
            }
        }
        return true;
    }

    /** 오전/오후 표기 (AM/PM, A/P, 上午/下午, 한국어 Excel은 "오전/오후") */
    private static String ampm(String token, boolean pm, boolean korean) {
        if (token.equals("上午/下午")) {
            return pm ? "下午" : "上午";
        }
        if (korean && token.length() == 5) {
            return pm ? "오후" : "오전";
        }
        if (token.length() == 3) {
            // A/P: 쓴 글자의 대소문자 유지
            return pm ? token.substring(2, 3) : token.substring(0, 1);
        }
        String am = token.substring(0, 2);
        String pmS = token.substring(3, 5);
        return pm ? pmS : am;
    }

    private static String two(int v) {
        return v < 10 ? "0" + v : Integer.toString(v);
    }

    private static String padTo(String s, int n) {
        StringBuilder sb = new StringBuilder();
        for (int i = s.length(); i < n; i++) {
            sb.append('0');
        }
        return sb.append(s).toString();
    }

    /** 일련번호 → {년, 월, 일}. 1900 체계는 Excel처럼 0=1900-01-00, 60=1900-02-29 */
    static int[] ymd(long days, boolean date1904) {
        if (!date1904) {
            if (days == 0) {
                return new int[] {1900, 1, 0};
            }
            if (days == 60) {
                return new int[] {1900, 2, 29};
            }
            java.time.LocalDate d = days < 60 ? java.time.LocalDate.of(1899, 12, 31).plusDays(days)
                    : java.time.LocalDate.of(1899, 12, 30).plusDays(days);
            return new int[] {d.getYear(), d.getMonthValue(), d.getDayOfMonth()};
        }
        java.time.LocalDate d = java.time.LocalDate.of(1904, 1, 1).plusDays(days);
        return new int[] {d.getYear(), d.getMonthValue(), d.getDayOfMonth()};
    }

    private NumFmt() {
    }
}
