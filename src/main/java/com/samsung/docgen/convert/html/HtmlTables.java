package com.samsung.docgen.convert.html;

import java.math.BigDecimal;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import com.samsung.docgen.render.html.Html;

/**
 * HTML 표 ↔ 엑셀 값 변환 규칙.
 * <p>엑셀 → HTML({@link HtmlSheetWriter})과 HTML → 엑셀({@link HtmlXlsxBuilder})이 같은 규칙을 써야
 * 왕복 변환에서 값이 바뀌지 않으므로 한곳에 모았습니다.
 * <ul>
 * <li>일반 HTML 표: 화면에 보이는 글자가 숫자처럼 생겼으면 숫자로 읽고, 보이는 모양(천 단위 구분, 백분율, 끝자리 0)을
 * 표시 형식으로 남김 ({@link #parse(String)})</li>
 * <li>이 모듈이 만든 HTML: 원래 값이 data 속성에 그대로 있으므로 그 문자열을 정확히 읽음 ({@link #rawNumber(String)})</li>
 * </ul>
 */
final class HtmlTables {

    private HtmlTables() {
    }

    /** 숫자로 볼 문자열: 부호, 천 단위 구분(정확히 3자리씩), 소수, 백분율. 앞자리 0(예: 007)은 텍스트 */
    private static final Pattern NUMBER = Pattern.compile(
            "(-)?((?:0|[1-9][0-9]{0,2}(?:,[0-9]{3})+|[1-9][0-9]*))(?:\\.([0-9]+))?(%)?");

    /** 숫자 해석 결과 */
    static final class Num {
        final double value;
        /** 표시 형식 (null이면 일반) */
        final String format;

        Num(double value, String format) {
            this.value = value;
            this.format = format;
        }
    }

    /** 숫자로 읽힐 문자열인지 */
    static boolean looksNumeric(String s) {
        return parse(s) != null;
    }

    /** 화면에 보이는 숫자 문자열 → 값과 표시 형식. 숫자가 아니면 null */
    static Num parse(String text) {
        if (text == null) {
            return null;
        }
        String s = text.replace(' ', ' ').trim();
        if (s.isEmpty() || s.length() > 40) {
            return null;
        }
        Matcher m = NUMBER.matcher(s);
        if (!m.matches()) {
            return null;
        }
        String intPart = m.group(2);
        String frac = m.group(3);
        boolean grouped = intPart.indexOf(',') >= 0;
        boolean percent = m.group(4) != null;
        String digits = intPart.replace(",", "") + (frac == null ? "" : frac);
        String significant = digits.replaceFirst("^0+", "");
        if (significant.length() > 15) {
            return null;   // 15자리를 넘으면 Excel이 정확히 저장할 수 없음 → 텍스트로 유지
        }
        BigDecimal v = new BigDecimal((m.group(1) == null ? "" : "-") + intPart.replace(",", "")
                + (frac == null ? "" : "." + frac));
        if (percent) {
            v = v.movePointLeft(2);
        }
        double d = v.doubleValue();
        int decimals = frac == null ? 0 : frac.length();
        String format;
        if (percent) {
            format = decimals == 0 ? "0%" : "0." + zeros(decimals) + "%";
        } else if (grouped) {
            format = decimals == 0 ? "#,##0" : "#,##0." + zeros(decimals);
        } else if (frac != null && frac.endsWith("0")) {
            format = "0." + zeros(decimals);   // 끝자리 0을 보이려면 형식 필요 (예: 1.50)
        } else {
            format = null;
        }
        if (m.group(1) != null && d == 0) {
            return null;   // "-0"은 텍스트로
        }
        return new Num(d, format);
    }

    /**
     * 이 모듈이 만든 HTML에서 숫자로 읽을 글자: 원래 값 문자열(Html.raw)과 정확히 같은 경우만.
     * 아니면 null
     */
    static Double rawNumber(String text) {
        // 숫자 → 문자열 → 숫자가 정확히 같은 값으로 돌아오는지(Html.raw로 다시 써서 비교)까지 확인해 정밀도 손실을 막음
        if (text == null || text.isEmpty() || text.length() > 30 || !RAW.matcher(text).matches()) {
            return null;
        }
        double d;
        try {
            d = Double.parseDouble(text);
        } catch (NumberFormatException e) {
            return null;
        }
        if (Double.isNaN(d) || Double.isInfinite(d) || !Html.raw(d).equals(text)) {
            return null;
        }
        return d;
    }

    /** Html.raw가 만드는 숫자 문자열 모양 (지수 표기 포함) */
    private static final Pattern RAW = Pattern.compile("-?[0-9]+(?:\\.[0-9]+)?(?:E-?[0-9]+)?");

    /** '0'을 n개 이어 붙인 문자열 (표시 형식 소수 자리) */
    private static String zeros(int n) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < n; i++) {
            sb.append('0');
        }
        return sb.toString();
    }
}
