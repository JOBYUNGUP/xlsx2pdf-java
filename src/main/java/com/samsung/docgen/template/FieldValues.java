package com.samsung.docgen.template;

import java.math.BigDecimal;
import java.math.MathContext;
import java.text.ParsePosition;
import java.text.SimpleDateFormat;
import java.util.Calendar;
import java.util.Date;
import java.util.Locale;
import java.util.regex.Pattern;

/**
 * 추출한 값 ↔ 문자열 규칙 (값 추출 {@link DocumentValueReader}와 채우기 {@link DocumentFiller}가 함께 씀).
 *
 * <p>추출 결과는 표시 형식과 상관없는 "기준 문자열"입니다. 그래야 다른 형식(예: 엑셀 → 워드)으로 옮겨도 같은 값이 됩니다.
 * <ul>
 * <li>숫자: 15자리 유효 숫자(Excel 정밀도)로 반올림한 일반 표기 (예: 1234.5, 0.1, -3)</li>
 * <li>날짜: yyyy-MM-dd, 시각이 있으면 yyyy-MM-dd HH:mm:ss</li>
 * <li>논리값: TRUE / FALSE</li>
 * <li>글자: 그대로</li>
 * </ul>
 * 채울 때는 반대로, 엑셀 셀에 숫자·날짜로 넣을 수 있는 문자열인지 판단합니다.
 */
final class FieldValues {

    /** 숫자: 부호, 천 단위 쉼표(선택), 소수, 백분율(선택) */
    private static final Pattern NUMBER = Pattern.compile("[+-]?(?:\\d{1,3}(?:,\\d{3})+|\\d+)(?:\\.\\d+)?%?");
    /** 날짜 모양 (yyyy-MM-dd / yyyy.MM.dd / yyyy/MM/dd, 시각 선택) */
    private static final Pattern DATE = Pattern.compile(
            "\\d{4}[-./]\\d{1,2}[-./]\\d{1,2}(?: \\d{1,2}:\\d{2}(?::\\d{2})?)?");

    private FieldValues() {
    }

    /** 셀 값(Double·Date·Boolean·String) → 기준 문자열 (null이면 null) */
    static String canonical(Object v) {
        if (v == null) {
            return null;
        }
        if (v instanceof Double) {
            return number((Double) v);
        }
        if (v instanceof Date) {
            Calendar c = Calendar.getInstance();
            c.setTime((Date) v);
            boolean midnight = c.get(Calendar.HOUR_OF_DAY) == 0 && c.get(Calendar.MINUTE) == 0
                    && c.get(Calendar.SECOND) == 0;
            return new SimpleDateFormat(midnight ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm:ss", Locale.ROOT).format((Date) v);
        }
        if (v instanceof Boolean) {
            return ((Boolean) v) ? "TRUE" : "FALSE";
        }
        return v.toString();
    }

    /** 숫자 → 기준 문자열 (15자리 유효 숫자, 지수 표기 없음) */
    static String number(double d) {
        if (Double.isNaN(d) || Double.isInfinite(d)) {
            return null;
        }
        if (d == 0) {
            return "0";
        }
        return new BigDecimal(d).round(new MathContext(15)).stripTrailingZeros().toPlainString();
    }

    /**
     * 숫자로 넣을 수 있는 문자열이면 값, 아니면 null.
     * 앞에 0이 붙은 정수("007" 등 코드 값)는 숫자로 바꾸면 0이 사라지므로 글자로 둠. "%"는 100으로 나눔.
     */
    static Double parseNumber(String s) {
        String t = s.trim();
        if (t.isEmpty() || t.length() > 40 || !NUMBER.matcher(t).matches()) {
            return null;
        }
        boolean pct = t.endsWith("%");
        String body = (pct ? t.substring(0, t.length() - 1) : t).replace(",", "");
        String digits = body.startsWith("+") || body.startsWith("-") ? body.substring(1) : body;
        if (digits.length() > 1 && digits.charAt(0) == '0' && digits.charAt(1) != '.') {
            return null;
        }
        double d = Double.parseDouble(body);
        return pct ? d / 100 : d;
    }

    /** 날짜로 넣을 수 있는 문자열이면 값, 아니면 null (없는 날짜는 거부: 2월 30일 등) */
    static Date parseDate(String s) {
        String t = s.trim();
        if (!DATE.matcher(t).matches()) {
            return null;
        }
        String norm = t.replace('.', '-').replace('/', '-');
        String[] patterns = {"yyyy-M-d H:mm:ss", "yyyy-M-d H:mm", "yyyy-M-d"};
        for (String p : patterns) {
            SimpleDateFormat f = new SimpleDateFormat(p, Locale.ROOT);
            f.setLenient(false);
            ParsePosition pos = new ParsePosition(0);
            Date d = f.parse(norm, pos);
            if (d != null && pos.getIndex() == norm.length()) {
                return d;
            }
        }
        return null;
    }
}
