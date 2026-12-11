package com.samsung.docgen.render.pdf;

import java.util.ArrayList;
import java.util.List;
import com.samsung.docgen.convert.xlsx.CellValues;
import com.samsung.docgen.convert.xlsx.ExcelLineMetrics;
import com.samsung.docgen.convert.xlsx.SheetModel;
import com.samsung.docgen.convert.xlsx.TextStyle;

/**
 * 셀 글자 배치: 서식 있는 텍스트, 줄 바꿈(단어/한글 글자 단위), 글꼴 대체.
 * <p>입력은 서식이 붙은 글자 조각({@link CellValues.Run}) 목록이고, 출력은 줄({@link Line}) 목록입니다.
 * 줄마다 같은 서식·같은 글꼴 묶음끼리 합친 조각({@link Piece})과 폭·높이를 담습니다.
 * <ul>
 * <li>글자 폭은 {@link DocFonts}의 실제 글꼴 글자 폭으로 계산하므로 PDF에 그려지는 폭과 같습니다.</li>
 * <li>줄 바꿈: 영문은 공백·하이픈 뒤에서, 한중일 글자는 글자마다 나눌 수 있고, 닫는 문장 부호는 줄 첫머리에 오지 않게 함.
 * 한 단어가 줄보다 길면 글자 단위로 자름.</li>
 * <li>셀 줄 높이는 Excel 측정값({@link ExcelLineMetrics})을 씀 (글꼴 수치로 계산하면 1~2px씩 어긋남).</li>
 * </ul>
 */
/** 셀 글자 배치: 서식 있는 텍스트, 줄바꿈(단어/한글 글자 단위), 글꼴 대체 */
public final class TextLayout {

    /** 한 줄 안에서 같은 서식인 조각 */
    public static final class Piece {
        public final String text;
        public final TextStyle style;
        public final DocFonts.Font[] chain;
        public final float width;

        Piece(String text, TextStyle style, DocFonts.Font[] chain, float width) {
            this.text = text;
            this.style = style;
            this.chain = chain;
            this.width = width;
        }
    }

    /** 배치된 한 줄 (폭·윗부분·아랫부분은 pt) */
    public static final class Line {
        public final List<Piece> pieces = new ArrayList<Piece>();
        public float width;
        public float ascent;
        float descent;
        /** Excel 셀의 줄 간격 (pt). 0이면 글꼴 높이 사용 */
        float pitch;

        /** 글꼴 기준 높이 (도형 글자, 머리글/바닥글) */
        public float height() {
            return ascent + descent;
        }

        /** 셀 안에서 한 줄이 차지하는 높이 (Excel 줄 간격) */
        public float cellHeight() {
            return pitch > 0 ? pitch : height();
        }

        /** 셀 줄 윗변에서 기준선까지 (글자 상자를 줄 간격 가운데에 둠) */
        public float cellAscent() {
            return ascent + (cellHeight() - height()) / 2;
        }
    }

    /** 변환 1건의 PDF 글꼴 모음 */
    private final DocFonts fonts;

    public TextLayout(DocFonts fonts) {
        this.fonts = fonts;
    }

    /** 서식에 맞는 글꼴 목록 (첫 글꼴에 없는 글자는 다음 글꼴로 대체) */
    public DocFonts.Font[] chain(TextStyle s) {
        return fonts.chain(s.family, s.bold, s.italic);
    }

    /** 글자 폭 (pt) */
    public float width(String text, TextStyle s, float scale) {
        return DocFonts.width(chain(s), text) * s.size * scale;
    }

    /**
     * 셀 1줄 높이 (pt): Excel에서 측정한 줄 간격. 측정하지 않은 글꼴은 글꼴 높이를 픽셀로 올림 + 2px
     * (측정한 글꼴 대부분과 같은 규칙)
     */
    public float cellLineHeight(TextStyle s, boolean hasHangul) {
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
    public static boolean hasCjk(List<CellValues.Run> runs) {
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
    public float lineHeight(TextStyle s) {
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
    public List<Line> layout(List<CellValues.Run> runs, TextStyle base, float maxWidth, float scale) {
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

    /** 줄에 조각 추가 (바로 앞 조각과 서식이 같으면 합쳐서 PDF 글자 명령 수를 줄임) */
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

    /** 서식 값이 모두 같은지 */
    private static boolean sameStyle(TextStyle a, TextStyle b) {
        return eq(a.family, b.family) && a.size == b.size && a.bold == b.bold && a.italic == b.italic
                && a.strike == b.strike && a.underline == b.underline && a.offset == b.offset && eq(a.color, b.color)
                && a.hidden == b.hidden;
    }

    private static boolean eq(Object a, Object b) {
        return a == null ? b == null : a.equals(b);
    }

    /** 줄의 윗부분·아랫부분 높이를 이 글꼴 크기만큼 늘림 */
    private static void touch(Line line, DocFonts.Font[] ch, float size) {
        if (ch.length == 0) {
            return;
        }
        line.ascent = Math.max(line.ascent, ch[0].ascent * size);
        line.descent = Math.max(line.descent, ch[0].descent * size);
    }

    /** 줄 끝 공백 제거 (Excel은 줄 바꿈 위치의 공백을 폭에 넣지 않음: 가운데·오른쪽 맞춤이 어긋나지 않게) */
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
    public static final class Unit {
        public final String text;
        public final Piece piece;

        Unit(String text, Piece piece) {
            this.text = text;
            this.piece = piece;
        }
    }

    /** 줄을 균등 분할 단위로 나눔 (공백은 단위에 넣지 않음) */
    public static List<Unit> units(Line line) {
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

    /** 한글(음절·자모·호환 자모), 한자, 가나, 전각 문자, 한중일 문장 부호 */
    private static boolean isCjk(int cp) {
        return (cp >= 0xAC00 && cp <= 0xD7A3) || (cp >= 0x1100 && cp <= 0x11FF) || (cp >= 0x3130 && cp <= 0x318F)
                || (cp >= 0x4E00 && cp <= 0x9FFF) || (cp >= 0x3040 && cp <= 0x30FF) || (cp >= 0xFF00 && cp <= 0xFFEF)
                || (cp >= 0x3000 && cp <= 0x303F);
    }

    /** 줄 첫머리에 오면 안 되는 닫는 문장 부호 (금칙 처리) */
    private static boolean isClosing(char c) {
        return ".,!?)]}:;、。」』），．".indexOf(c) >= 0;
    }

    /** 조각 서식에 빠진 글꼴·색을 셀 기본 서식으로 채움 */
    public static TextStyle merge(TextStyle base, TextStyle run) {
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
