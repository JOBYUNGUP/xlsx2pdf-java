package com.example.export;

import java.awt.Color;
import java.io.IOException;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Date;
import java.util.List;
import java.util.Locale;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTHeaderFooter;

/** 머리글/바닥글: &P &N &D &T &F &A, 글꼴(&"이름,스타일"), 크기(&nn), &B &I &U &E &S &X &Y &K */
final class HeaderFooter {

    private final Context ctx;
    private final String odd;
    private final String even;
    private final String first;
    private final String oddF;
    private final String evenF;
    private final String firstF;
    private final boolean differentFirst;
    private final boolean differentOddEven;
    private final boolean scaleWithDoc;
    private final boolean alignWithMargins;
    private final String sheetName;

    HeaderFooter(Context ctx, XSSFSheet sheet) {
        this.ctx = ctx;
        this.sheetName = sheet.getSheetName();
        CTHeaderFooter hf = sheet.getCTWorksheet().isSetHeaderFooter() ? sheet.getCTWorksheet().getHeaderFooter() : null;
        if (hf == null) {
            odd = even = first = oddF = evenF = firstF = null;
            differentFirst = differentOddEven = false;
            scaleWithDoc = alignWithMargins = true;
            return;
        }
        odd = hf.isSetOddHeader() ? hf.getOddHeader() : null;
        even = hf.isSetEvenHeader() ? hf.getEvenHeader() : null;
        first = hf.isSetFirstHeader() ? hf.getFirstHeader() : null;
        oddF = hf.isSetOddFooter() ? hf.getOddFooter() : null;
        evenF = hf.isSetEvenFooter() ? hf.getEvenFooter() : null;
        firstF = hf.isSetFirstFooter() ? hf.getFirstFooter() : null;
        differentFirst = hf.isSetDifferentFirst() && hf.getDifferentFirst();
        differentOddEven = hf.isSetDifferentOddEven() && hf.getDifferentOddEven();
        scaleWithDoc = !hf.isSetScaleWithDoc() || hf.getScaleWithDoc();
        alignWithMargins = !hf.isSetAlignWithMargins() || hf.getAlignWithMargins();
    }

    void draw(Canvas g, PrintLayout pl, int pageInSheet, int pageNumber, int totalPages) throws IOException {
        String h = odd;
        String f = oddF;
        if (differentFirst && pageInSheet == 0) {
            h = first;
            f = firstF;
        } else if (differentOddEven && pageNumber % 2 == 0) {
            h = even;
            f = evenF;
        }
        float scale = scaleWithDoc ? pl.scale : 1f;
        float left = alignWithMargins ? pl.marginLeft : 0.3f * 72;
        float right = pl.paper.getWidth() - (alignWithMargins ? pl.marginRight : 0.3f * 72);
        if (h != null && !h.isEmpty()) {
            section(g, h, left, right, pl.headerMargin, true, scale, pageNumber, totalPages);
        }
        if (f != null && !f.isEmpty()) {
            section(g, f, left, right, pl.paper.getHeight() - pl.footerMargin, false, scale, pageNumber, totalPages);
        }
    }

    private void section(Canvas g, String text, float left, float right, float y, boolean header, float scale,
            int page, int total) throws IOException {
        String[] parts = {"", "", ""};
        int cur = 1;
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < text.length(); i++) {
            char c = text.charAt(i);
            if (c == '&' && i + 1 < text.length()) {
                char n = Character.toUpperCase(text.charAt(i + 1));
                if (n == 'L' || n == 'C' || n == 'R') {
                    parts[cur] += sb.toString();
                    sb.setLength(0);
                    cur = n == 'L' ? 0 : n == 'C' ? 1 : 2;
                    i++;
                    continue;
                }
            }
            sb.append(c);
        }
        parts[cur] += sb.toString();
        for (int k = 0; k < 3; k++) {
            if (parts[k].isEmpty()) {
                continue;
            }
            List<List<CellValues.Run>> lines = runs(parts[k], page, total);
            float lineH = 0;
            List<Float> heights = new ArrayList<Float>();
            List<Float> widths = new ArrayList<Float>();
            for (List<CellValues.Run> line : lines) {
                float hgt = 0;
                float w = 0;
                for (CellValues.Run r : line) {
                    hgt = Math.max(hgt, ctx.layout.lineHeight(r.style) * scale);
                    w += ctx.layout.width(r.text, r.style, scale);
                }
                if (hgt == 0) {
                    hgt = ctx.layout.lineHeight(ctx.defaultFont) * scale;
                }
                heights.add(hgt);
                widths.add(w);
                lineH += hgt;
            }
            float top = header ? y : y - lineH;
            for (int li = 0; li < lines.size(); li++) {
                float w = widths.get(li);
                float x = k == 0 ? left : k == 1 ? (left + right - w) / 2 : right - w;
                float hgt = heights.get(li);
                float ascent = 0;
                for (CellValues.Run r : lines.get(li)) {
                    DocFonts.Font[] ch = ctx.layout.chain(r.style);
                    if (ch.length > 0) {
                        ascent = Math.max(ascent, ch[0].ascent * r.style.size * scale);
                    }
                }
                float base = top + ascent;
                for (CellValues.Run r : lines.get(li)) {
                    DocFonts.Font[] ch = ctx.layout.chain(r.style);
                    x += g.text(DocFonts.segments(ch, r.text), x, base, r.style, r.style.size * scale);
                }
                top += hgt;
            }
        }
    }

    /** 코드를 해석해 줄별 글자 묶음으로 */
    private List<List<CellValues.Run>> runs(String s, int page, int total) {
        List<List<CellValues.Run>> lines = new ArrayList<List<CellValues.Run>>();
        List<CellValues.Run> line = new ArrayList<CellValues.Run>();
        lines.add(line);
        TextStyle st = ctx.defaultFont.copy();
        st.color = Color.BLACK;
        StringBuilder sb = new StringBuilder();
        int i = 0;
        while (i < s.length()) {
            char c = s.charAt(i);
            if (c == '\n' || c == '\r') {
                flush(line, sb, st);
                line = new ArrayList<CellValues.Run>();
                lines.add(line);
                i++;
                if (c == '\r' && i < s.length() && s.charAt(i) == '\n') {
                    i++;
                }
                continue;
            }
            if (c != '&' || i + 1 >= s.length()) {
                sb.append(c);
                i++;
                continue;
            }
            char n = s.charAt(i + 1);
            i += 2;
            switch (Character.toUpperCase(n)) {
                case '&':
                    sb.append('&');
                    break;
                case 'P':
                    sb.append(page + offset(s, i));
                    i = skipOffset(s, i);
                    break;
                case 'N':
                    sb.append(total);
                    break;
                case 'D':
                    sb.append(new SimpleDateFormat(dateFormat(), ctx.options.getLocale()).format(new Date()));
                    break;
                case 'T':
                    sb.append(new SimpleDateFormat(ctx.options.getLocale().getLanguage().equals("ko") ? "a h:mm"
                            : "h:mm a", ctx.options.getLocale()).format(new Date()));
                    break;
                case 'F':
                    sb.append(ctx.options.getDocumentTitle() == null ? "" : ctx.options.getDocumentTitle());
                    break;
                case 'Z':
                    break;
                case 'A':
                    sb.append(sheetName);
                    break;
                case 'G':
                    ctx.report.warn("머리글/바닥글 그림은 지원하지 않음");
                    break;
                case '"': {
                    flush(line, sb, st);
                    int end = s.indexOf('"', i);
                    if (end < 0) {
                        end = s.length();
                    }
                    String[] spec = s.substring(i, end).split(",");
                    st = st.copy();
                    if (!spec[0].trim().isEmpty() && !spec[0].trim().equals("-")) {
                        st.family = spec[0].trim();
                    }
                    if (spec.length > 1) {
                        String style = spec[1].toLowerCase(Locale.ROOT);
                        st.bold = style.contains("bold") || style.contains("굵게");
                        st.italic = style.contains("italic") || style.contains("기울임");
                    }
                    i = Math.min(s.length(), end + 1);
                    break;
                }
                case 'B':
                    flush(line, sb, st);
                    st = st.copy();
                    st.bold = !st.bold;
                    break;
                case 'I':
                    flush(line, sb, st);
                    st = st.copy();
                    st.italic = !st.italic;
                    break;
                case 'U':
                    flush(line, sb, st);
                    st = st.copy();
                    st.underline = st.underline == 1 ? 0 : 1;
                    break;
                case 'E':
                    flush(line, sb, st);
                    st = st.copy();
                    st.underline = st.underline == 2 ? 0 : 2;
                    break;
                case 'S':
                    flush(line, sb, st);
                    st = st.copy();
                    st.strike = !st.strike;
                    break;
                case 'X':
                    flush(line, sb, st);
                    st = st.copy();
                    st.offset = st.offset == 1 ? 0 : 1;
                    break;
                case 'Y':
                    flush(line, sb, st);
                    st = st.copy();
                    st.offset = st.offset == 2 ? 0 : 2;
                    break;
                case 'K': {
                    flush(line, sb, st);
                    st = st.copy();
                    String hex = s.substring(i, Math.min(s.length(), i + 6));
                    Color col = hex.matches("[0-9A-Fa-f]{6}") ? Colors.parseHex(hex) : null;
                    if (col == null && hex.matches("\\d\\d[+-]\\d{3}")) {
                        col = ctx.colors.themeColor(Integer.parseInt(hex.substring(0, 2)),
                                Integer.parseInt(hex.substring(2)) / 100.0);
                    }
                    if (col != null) {
                        st.color = col;
                    }
                    i = Math.min(s.length(), i + 6);
                    break;
                }
                default:
                    if (Character.isDigit(n)) {
                        flush(line, sb, st);
                        int j = i - 1;
                        while (j < s.length() && Character.isDigit(s.charAt(j)) && j < i + 2) {
                            j++;
                        }
                        st = st.copy();
                        st.size = Integer.parseInt(s.substring(i - 1, j));
                        i = j;
                    }
            }
        }
        flush(line, sb, st);
        return lines;
    }

    private String dateFormat() {
        return ctx.options.getLocale().getLanguage().equals("ko") ? "yyyy-MM-dd" : "M/d/yyyy";
    }

    private static int offset(String s, int i) {
        if (i < s.length() && (s.charAt(i) == '+' || s.charAt(i) == '-')) {
            int j = i + 1;
            while (j < s.length() && Character.isDigit(s.charAt(j))) {
                j++;
            }
            if (j > i + 1) {
                int v = Integer.parseInt(s.substring(i + 1, j));
                return s.charAt(i) == '+' ? v : -v;
            }
        }
        return 0;
    }

    private static int skipOffset(String s, int i) {
        if (i < s.length() && (s.charAt(i) == '+' || s.charAt(i) == '-')) {
            int j = i + 1;
            while (j < s.length() && Character.isDigit(s.charAt(j))) {
                j++;
            }
            if (j > i + 1) {
                return j;
            }
        }
        return i;
    }

    private static void flush(List<CellValues.Run> line, StringBuilder sb, TextStyle st) {
        if (sb.length() > 0) {
            line.add(new CellValues.Run(sb.toString(), st));
            sb.setLength(0);
        }
    }
}
