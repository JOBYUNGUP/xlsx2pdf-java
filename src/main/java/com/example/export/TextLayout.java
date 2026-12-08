package com.example.export;

import java.util.ArrayList;
import java.util.List;

/** 셀 글자 배치: 서식 있는 텍스트, 줄바꿈(단어/한글 글자 단위), 글꼴 대체 */
final class TextLayout {

    /** 한 줄 안에서 같은 서식인 조각 */
    static final class Piece {
        final String text;
        final TextStyle style;
        final DocFonts.Font[] chain;
        final float width;

        Piece(String text, TextStyle style, DocFonts.Font[] chain, float width) {
            this.text = text;
            this.style = style;
            this.chain = chain;
            this.width = width;
        }
    }

    static final class Line {
        final List<Piece> pieces = new ArrayList<Piece>();
        float width;
        float ascent;
        float descent;
        /** Excel 셀의 줄 간격 (pt). 0이면 글꼴 높이 사용 */
        float pitch;

        /** 글꼴 기준 높이 (도형 글자, 머리글/바닥글) */
        float height() {
            return ascent + descent;
        }

        /** 셀 안에서 한 줄이 차지하는 높이 (Excel 줄 간격) */
        float cellHeight() {
            return pitch > 0 ? pitch : height();
        }

        /** 셀 줄 윗변에서 기준선까지 (글자 상자를 줄 간격 가운데에 둠) */
        float cellAscent() {
            return ascent + (cellHeight() - height()) / 2;
        }
    }

    private final DocFonts fonts;

    TextLayout(DocFonts fonts) {
        this.fonts = fonts;
    }

    DocFonts.Font[] chain(TextStyle s) {
        return fonts.chain(s.family, s.bold, s.italic);
    }

    float width(String text, TextStyle s, float scale) {
        return DocFonts.width(chain(s), text) * s.size * scale;
    }

    /**
     * 셀 1줄 높이 (pt): Excel에서 측정한 줄 간격. 측정하지 않은 글꼴은 글꼴 높이를 픽셀로 올림 + 2px
     * (측정한 글꼴 대부분과 같은 규칙)
     */
    float cellLineHeight(TextStyle s, boolean hasHangul) {
        if (s.family == null || ExcelLineMetrics.known(s.family)) {
            return ExcelLineMetrics.pitchPt(s.family, s.size, s.bold, hasHangul);
        }
        float h = SheetModel.rowPx(lineHeight(s));
        if (hasHangul && !ExcelLineMetrics.hangulFont(s.family)) {
            h = Math.max(h, ExcelLineMetrics.pitchPt(ExcelLineMetrics.HANGUL_FALLBACK, s.size, s.bold, true));
        }
        return h;
    }

    /** 글자에 한글·한자·가나가 있는지 (한글 없는 글꼴은 맑은 고딕 줄 간격 적용) */
    static boolean hasCjk(List<CellValues.Run> runs) {
        for (CellValues.Run r : runs) {
            String t = r.text;
            for (int i = 0; i < t.length(); i++) {
                if (isCjk(t.charAt(i))) {
                    return true;
                }
            }
        }
        return false;
    }

    /** 1줄 높이 (pt): Windows 글꼴 높이(winAscent+winDescent) 기준 */
    float lineHeight(TextStyle s) {
        DocFonts.Font[] c = chain(s);
        if (c.length == 0) {
            return s.size * 1.2f;
        }
        return (c[0].ascent + c[0].descent) * s.size;
    }

    /**
     * @param maxWidth 줄바꿈 폭 (pt). 0 이하이면 줄바꿈 없음 (줄바꿈 문자만 처리)
     * @param scale    글자 크기 배율 (축소 맞춤 등)
     */
    List<Line> layout(List<CellValues.Run> runs, TextStyle base, float maxWidth, float scale) {
        List<Line> lines = new ArrayList<Line>();
        Line line = new Line();
        lines.add(line);
        boolean cjk = hasCjk(runs);
        // 빈 줄과 줄바꿈만 있는 줄도 기본 글꼴 줄 간격
        float basePitch = cellLineHeight(base, cjk) * scale;

        for (CellValues.Run run : runs) {
            TextStyle st = run.style == null ? base : merge(base, run.style);
            DocFonts.Font[] ch = chain(st);
            float size = st.size * scale;
            String text = run.text.replace("\r\n", "\n").replace('\r', '\n');
            int i = 0;
            while (i < text.length()) {
                char c = text.charAt(i);
                if (c == '\n') {
                    touch(line, ch, size);
                    line = new Line();
                    lines.add(line);
                    i++;
                    continue;
                }
                int end = nextBreak(text, i);
                String word = text.substring(i, end);
                float w = DocFonts.width(ch, word) * size;
                if (maxWidth > 0 && line.width + w > maxWidth + 0.01f && !line.pieces.isEmpty()
                        && !word.trim().isEmpty()) {
                    trimTrailingSpace(line);
                    line = new Line();
                    lines.add(line);
                }
                if (maxWidth > 0 && w > maxWidth && line.pieces.isEmpty()) {
                    // 한 단어가 칸보다 넓으면 글자 단위로 나눔
                    int j = i;
                    StringBuilder sb = new StringBuilder();
                    float acc = 0;
                    while (j < end) {
                        int cp = text.codePointAt(j);
                        float cw = DocFonts.width(ch, new String(Character.toChars(cp))) * size;
                        if (acc + cw > maxWidth && sb.length() > 0) {
                            add(line, sb.toString(), st, ch, acc, size);
                            line = new Line();
                            lines.add(line);
                            sb.setLength(0);
                            acc = 0;
                        }
                        sb.appendCodePoint(cp);
                        acc += cw;
                        j += Character.charCount(cp);
                    }
                    if (sb.length() > 0) {
                        add(line, sb.toString(), st, ch, acc, size);
                    }
                } else {
                    if (!(line.pieces.isEmpty() && word.trim().isEmpty() && lines.size() > 1 && maxWidth > 0)) {
                        add(line, word, st, ch, w, size);
                    }
                }
                i = end;
            }
            touch(line, ch, size);
        }
        if (maxWidth > 0) {
            for (Line l : lines) {
                trimTrailingSpace(l);
            }
        }
        // 줄 간격: 셀 글꼴과 줄 안 조각 글꼴 중 큰 값
        for (Line l : lines) {
            float p = basePitch;
            for (Piece pc : l.pieces) {
                p = Math.max(p, cellLineHeight(pc.style, cjk));
            }
            l.pitch = p;
        }
        return lines;
    }

    private static void add(Line line, String text, TextStyle st, DocFonts.Font[] ch, float w, float size) {
        TextStyle sized = st;
        if (Math.abs(size - st.size) > 0.001f) {
            sized = st.copy();
            sized.size = size;
        }
        if (!line.pieces.isEmpty()) {
            Piece last = line.pieces.get(line.pieces.size() - 1);
            if (last.style == sized || sameStyle(last.style, sized)) {
                line.pieces.set(line.pieces.size() - 1, new Piece(last.text + text, last.style, ch, last.width + w));
                line.width += w;
                touch(line, ch, size);
                return;
            }
        }
        line.pieces.add(new Piece(text, sized, ch, w));
        line.width += w;
        touch(line, ch, size);
    }

    private static boolean sameStyle(TextStyle a, TextStyle b) {
        return eq(a.family, b.family) && a.size == b.size && a.bold == b.bold && a.italic == b.italic
                && a.strike == b.strike && a.underline == b.underline && a.offset == b.offset && eq(a.color, b.color)
                && a.hidden == b.hidden;
    }

    private static boolean eq(Object a, Object b) {
        return a == null ? b == null : a.equals(b);
    }

    private static void touch(Line line, DocFonts.Font[] ch, float size) {
        if (ch.length == 0) {
            return;
        }
        line.ascent = Math.max(line.ascent, ch[0].ascent * size);
        line.descent = Math.max(line.descent, ch[0].descent * size);
    }

    private static void trimTrailingSpace(Line line) {
        if (line.pieces.isEmpty()) {
            return;
        }
        Piece last = line.pieces.get(line.pieces.size() - 1);
        String t = last.text;
        int e = t.length();
        while (e > 0 && t.charAt(e - 1) == ' ') {
            e--;
        }
        if (e == t.length()) {
            return;
        }
        String nt = t.substring(0, e);
        float nw = DocFonts.width(last.chain, nt) * last.style.size;
        line.width -= last.width - nw;
        line.pieces.set(line.pieces.size() - 1, new Piece(nt, last.style, last.chain, nw));
    }

    /** 균등 분할의 단위: 한중일 글자는 한 글자씩, 그 밖은 공백으로 나눈 낱말 */
    static final class Unit {
        final String text;
        final Piece piece;

        Unit(String text, Piece piece) {
            this.text = text;
            this.piece = piece;
        }
    }

    static List<Unit> units(Line line) {
        List<Unit> out = new ArrayList<Unit>();
        for (Piece p : line.pieces) {
            String t = p.text;
            int i = 0;
            while (i < t.length()) {
                int cp = t.codePointAt(i);
                if (cp == ' ' || cp == '　') {
                    i += Character.charCount(cp);
                    continue;
                }
                if (isCjk(cp)) {
                    int e = i + Character.charCount(cp);
                    while (e < t.length() && isClosing(t.charAt(e))) {
                        e++;
                    }
                    out.add(new Unit(t.substring(i, e), p));
                    i = e;
                    continue;
                }
                int e = i;
                while (e < t.length()) {
                    int c2 = t.codePointAt(e);
                    if (c2 == ' ' || c2 == '　' || isCjk(c2)) {
                        break;
                    }
                    e += Character.charCount(c2);
                }
                out.add(new Unit(t.substring(i, e), p));
                i = e;
            }
        }
        return out;
    }

    /** 다음 줄바꿈 가능 위치: 공백 뒤, 한중일 글자 앞뒤, 하이픈 뒤 */
    private static int nextBreak(String s, int start) {
        int i = start;
        int cp = s.codePointAt(i);
        if (isCjk(cp)) {
            i += Character.charCount(cp);
            // 닫는 문장부호는 앞 글자에 붙임
            while (i < s.length() && isClosing(s.charAt(i))) {
                i++;
            }
            return i;
        }
        while (i < s.length()) {
            cp = s.codePointAt(i);
            if (cp == '\n' || isCjk(cp)) {
                return i;
            }
            i += Character.charCount(cp);
            if (cp == ' ' || cp == '-' || cp == '/') {
                while (i < s.length() && s.charAt(i) == ' ') {
                    i++;
                }
                return i;
            }
        }
        return i;
    }

    private static boolean isCjk(int cp) {
        return (cp >= 0xAC00 && cp <= 0xD7A3) || (cp >= 0x1100 && cp <= 0x11FF) || (cp >= 0x3130 && cp <= 0x318F)
                || (cp >= 0x4E00 && cp <= 0x9FFF) || (cp >= 0x3040 && cp <= 0x30FF) || (cp >= 0xFF00 && cp <= 0xFFEF)
                || (cp >= 0x3000 && cp <= 0x303F);
    }

    private static boolean isClosing(char c) {
        return ".,!?)]}:;、。」』），．".indexOf(c) >= 0;
    }

    static TextStyle merge(TextStyle base, TextStyle run) {
        TextStyle s = run.copy();
        if (s.family == null) {
            s.family = base.family;
        }
        if (s.color == null) {
            s.color = base.color;
        }
        return s;
    }
}
