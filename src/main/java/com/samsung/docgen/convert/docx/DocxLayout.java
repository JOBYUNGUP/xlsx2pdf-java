package com.samsung.docgen.convert.docx;

import java.awt.Color;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.IdentityHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.render.pdf.DocFonts;
import com.samsung.docgen.convert.xlsx.Page;

/**
 * Word 문서 배치: 문단을 줄로 나누고(글자 폭은 실제 글꼴), 표·떠 있는 개체·머리글/바닥글·각주를 쪽에 놓습니다.
 * 좌표는 쪽 왼쪽 위 기준 pt. 결과는 쪽마다 그리기 명령(Op) 목록입니다.
 *
 * 측정 결과로 맞춘 Word 규칙:
 * <ul>
 * <li>줄 높이: 라틴 글꼴 win 높이(+hhea 줄 간격 보정), 한·중·일 글꼴 win 높이 × 1.3 (DocFonts.Font.wordLine)</li>
 * <li>배수 줄 간격은 늘어난 만큼을 줄 아래에, 최소 줄 간격은 위에, 고정 줄 간격은 기준선을 높이의 80% 위치에</li>
 * <li>문단 사이 간격은 앞 문단 뒤 간격과 다음 문단 앞 간격 중 큰 값</li>
 * </ul>
 */
final class DocxLayout {

    // ================================================================== 그리기 명령

    abstract static class Op {
        abstract void shift(float dx, float dy);
    }

    /** 글자 그리기 명령 (위치는 기준선, 폭은 배치 폭) */
    static final class TextOp extends Op {
        String text;
        float x;
        float y;          // 기준선
        float width;
        float size;
        String family;
        boolean bold;
        boolean italic;
        Color color;
        String href;
        float ascent;
        float descent;
        /** 쪽마다 값이 바뀌는 필드 (PAGE 등): 그릴 때 글자를 정함 */
        DocxModel.Field field;
        /** 글자가 나온 문서 위치 (HTML data-loc) */
        String loc;
        String align;     // 필드 글자 맞춤 (left)

        @Override
        void shift(float dx, float dy) {
            x += dx;
            y += dy;
        }
    }

    /** 사각형 채우기 명령 (음영·강조 표시) */
    static final class RectOp extends Op {
        float x;
        float y;
        float w;
        float h;
        Color fill;

        RectOp(float x, float y, float w, float h, Color fill) {
            this.x = x;
            this.y = y;
            this.w = w;
            this.h = h;
            this.fill = fill;
        }

        @Override
        void shift(float dx, float dy) {
            x += dx;
            y += dy;
        }
    }

    /** 선 그리기 명령 (밑줄·취소선·테두리, style은 Word 선 모양) */
    static final class LineOp extends Op {
        float x1;
        float y1;
        float x2;
        float y2;
        float width;
        Color color;
        String style;     // single, double, dotted, dashed, dotDash, wave ...

        /** @param style single, double, dotted, dashed, thick, wave … */
        LineOp(float x1, float y1, float x2, float y2, float width, Color color, String style) {
            this.x1 = x1;
            this.y1 = y1;
            this.x2 = x2;
            this.y2 = y2;
            this.width = width;
            this.color = color;
            this.style = style;
        }

        @Override
        void shift(float dx, float dy) {
            x1 += dx;
            x2 += dx;
            y1 += dy;
            y2 += dy;
        }
    }

    /** 그림·도형·차트 (회전·뒤집기 포함) */
    static final class DrawOp extends Op {
        DocxModel.Drawing d;
        float x;
        float y;
        float w;
        float h;
        /** 글상자 내용 (절대 좌표) */
        List<Op> content;

        /** 개체와 글상자 내용을 함께 옮김 */
        @Override
        void shift(float dx, float dy) {
            x += dx;
            y += dy;
            if (content != null) {
                for (Op o : content) {
                    o.shift(dx, dy);
                }
            }
        }
    }

    /** 자르기 시작(rect 있음)/끝(rect 없음) */
    static final class ClipOp extends Op {
        final boolean begin;
        float x;
        float y;
        float w;
        float h;

        ClipOp(boolean begin, float x, float y, float w, float h) {
            this.begin = begin;
            this.x = x;
            this.y = y;
            this.w = w;
            this.h = h;
        }

        @Override
        void shift(float dx, float dy) {
            x += dx;
            y += dy;
        }
    }

    // ================================================================== 쪽

    static final class Excl {
        float x0;
        float y0;
        float x1;
        float y1;
        String wrap;      // square, topAndBottom
        String side;      // bothSides, left, right, largest
    }

    /** 배치된 쪽 하나 (크기, 구역, 쪽 번호, 글 뒤·본문·글 앞 명령, 각주, 개체 피하기 영역) */
    static final class Page {
        float w;
        float h;
        DocxModel.Section sec;
        int number;
        String fmt = "decimal";
        boolean firstOfSection;
        int sectionPage;     // 구역 안 쪽 순서 (1부터)
        float bodyTop;
        float bodyBottom;    // 머리글·바닥글을 반영한 본문 아래 (각주 제외)
        float notesH;
        float contentBottom;
        boolean blank;       // 짝수·홀수 구역 시작을 맞추려고 넣은 빈 쪽
        final List<Op> under = new ArrayList<Op>();
        final List<Op> body = new ArrayList<Op>();
        final List<Op> over = new ArrayList<Op>();
        final List<Excl> excl = new ArrayList<Excl>();
        final List<List<DocxModel.Block>> notes = new ArrayList<List<DocxModel.Block>>();
        final List<Integer> noteNumbers = new ArrayList<Integer>();
        final List<Boolean> noteEndnote = new ArrayList<Boolean>();
        // 마무리 때 채움
        final List<Op> hfUnder = new ArrayList<Op>();
        final List<Op> hf = new ArrayList<Op>();
        final List<Op> hfOver = new ArrayList<Op>();
        final List<Op> noteOps = new ArrayList<Op>();
        final List<Op> noteUnder = new ArrayList<Op>();
    }

    // ================================================================== 상태

    private final DocxModel doc;
    private final DocFonts fonts;
    private final ConversionOptions options;
    private final long deadline;
    private final DocxReaderWarn warn;
    final List<Page> pages = new ArrayList<Page>();
    /** 각주 번호 (참조 객체 → 번호) */
    private final Map<DocxModel.NoteRef, Integer> noteNumber = new IdentityHashMap<DocxModel.NoteRef, Integer>();
    private int footnoteCounter;
    private int endnoteCounter;
    private final List<Object[]> endnotesQueue = new ArrayList<Object[]>();
    /** 쪽 전체 수 (마무리 때) */
    private int totalPages = -1;

    interface DocxReaderWarn {
        void warn(String msg);
    }

    DocxLayout(DocxModel doc, DocFonts fonts, ConversionOptions options, long deadline, DocxReaderWarn warn) {
        this.doc = doc;
        this.fonts = fonts;
        this.options = options;
        this.deadline = deadline;
        this.warn = warn;
    }

    private void check() throws ConversionLimitException {
        if (System.currentTimeMillis() > deadline) {
            throw new ConversionLimitException("변환 시간이 제한(" + options.getTimeoutSeconds() + "초)을 초과했습니다.");
        }
    }

    // ================================================================== 글자 측정

    static final class Seg {
        String text;
        String family;
        float width;
        /** 다음 조각까지 더 띄울 간격 (글자 쌍 조정, 음수 가능) */
        float gap;
    }

    /** 한·중·일 문자 (동아시아 글꼴 사용) */
    static boolean eastAsian(int c) {
        return (c >= 0x1100 && c <= 0x11FF) || (c >= 0x2E80 && c <= 0x2FDF) || (c >= 0x3000 && c <= 0x33FF)
                || (c >= 0x3400 && c <= 0x4DBF) || (c >= 0x4E00 && c <= 0x9FFF) || (c >= 0xA960 && c <= 0xA97F)
                || (c >= 0xAC00 && c <= 0xD7FF) || (c >= 0xF900 && c <= 0xFAFF) || (c >= 0xFE30 && c <= 0xFE4F)
                || (c >= 0xFF00 && c <= 0xFFEF) || (c >= 0x20000 && c <= 0x2FFFF);
    }

    /** 동아시아 글꼴 힌트가 있을 때 동아시아 글꼴로 쓰는 공용 문자 */
    private static boolean ambiguous(int c) {
        return (c >= 0x2010 && c <= 0x203B) || (c >= 0x2100 && c <= 0x22FF) || (c >= 0x2460 && c <= 0x27BF)
                || c == 0x00A7 || c == 0x00A8 || c == 0x00B0 || c == 0x00B1 || c == 0x00B4 || c == 0x00B6
                || c == 0x00B7 || c == 0x00D7 || c == 0x00F7;
    }

    private static boolean complex(int c) {
        return (c >= 0x0590 && c <= 0x08FF) || (c >= 0x0E00 && c <= 0x0E7F) || (c >= 0xFB1D && c <= 0xFDFF)
                || (c >= 0xFE70 && c <= 0xFEFF);
    }

    /** 글자 c에 쓸 글꼴 (Word 규칙: 동아시아 → eastAsia, ASCII → ascii, 복합 문자 → cs, 그 밖 hAnsi, 애매한 기호는 hint·언어로) */
    static String familyFor(DocxProps.RunProps rp, int c) {
        if (eastAsian(c)) {
            return rp.eastAsia;
        }
        if ("eastAsia".equals(rp.hint) && ambiguous(c)) {
            return rp.eastAsia;
        }
        if (c < 0x80) {
            return rp.ascii;
        }
        if (complex(c)) {
            return rp.cs;
        }
        if (ambiguous(c) && rp.eastAsiaLang != null && rp.eastAsiaLang.startsWith("ko")
                && (c == 0x00B7 || (c >= 0x2460 && c <= 0x24FF) || (c >= 0x25A0 && c <= 0x26FF))) {
            return rp.eastAsia;
        }
        return rp.hAnsi;
    }

    /** 위·아래 첨자를 반영한 그리는 글자 크기 */
    static float drawSize(DocxProps.RunProps rp) {
        return rp.vertAlign == 0 ? rp.size : rp.size * 0.65f;
    }

    /** 기준선 이동 (아래로 +) */
    static float baselineShift(DocxProps.RunProps rp) {
        float s = -rp.position;
        if (rp.vertAlign == 1) {
            s -= rp.size * 0.33f;
        } else if (rp.vertAlign == 2) {
            s += rp.size * 0.14f;
        }
        return s;
    }

    /** 글자 측정: 글꼴별 조각, 폭, 줄 높이(위·아래). 글자 쌍 간격 조정(w:kern)은 조각 사이 gap 으로 */
    float measure(String text, DocxProps.RunProps rp, List<Seg> out, float[] metric) {
        float size = drawSize(rp);
        float scale = rp.scale / 100f;
        boolean kerning = rp.kern > 0 && size >= rp.kern;
        float total = 0;
        String fam = null;
        StringBuilder sb = new StringBuilder();
        float w = 0;
        float above = 0;
        float below = 0;
        int prevC = -1;
        DocFonts.Font prevFont = null;
        for (int i = 0; i < text.length(); ) {
            int c = text.codePointAt(i);
            i += Character.charCount(c);
            if (c == '	') {
                c = ' ';
            }
            if (c < 0x20) {
                continue;
            }
            String f = familyFor(rp, c);
            DocFonts.Font[] chain = fonts.chain(f, rp.bold, rp.italic);
            DocFonts.Font font = chain.length == 0 ? null : DocFonts.pick(chain, c);
            if (font == null && chain.length > 0) {
                font = chain[0];
            }
            float kern = 0;
            if (kerning && font != null && font == prevFont && f.equals(fam) && sb.length() > 0) {
                kern = font.kern(prevC, c) * size * scale;
            }
            if (sb.length() > 0 && (!f.equals(fam) || kern != 0)) {
                Seg s = new Seg();
                s.text = sb.toString();
                s.family = fam;
                s.width = w;
                s.gap = kern;
                if (out != null) {
                    out.add(s);
                }
                total += w + kern;
                sb.setLength(0);
                w = 0;
            }
            fam = f;
            float adv = font == null ? 0.5f : font.advance(c);
            if (font != null && !font.has(c) && !Character.isWhitespace(c)) {
                adv = 0;
            }
            w += adv * size * scale + rp.spacing;
            sb.appendCodePoint(c);
            prevC = c;
            prevFont = font;
            if (font != null) {
                above = Math.max(above, font.wordAbove * rp.size);
                below = Math.max(below, (font.wordLine - font.wordAbove) * rp.size);
            }
        }
        if (sb.length() > 0) {
            Seg s = new Seg();
            s.text = sb.toString();
            s.family = fam;
            s.width = w;
            if (out != null) {
                out.add(s);
            }
            total += w;
        }
        if (metric != null) {
            metric[0] = above;
            metric[1] = below;
        }
        return total;
    }

    /**
     * 글자 속성의 줄 높이 (위, 아래) — 빈 줄·문단 기호·탭용.
     * Word 는 문단 기호를 라틴(ascii) 글꼴로 잼 (한국어 문서의 빈 Calibri 11pt 문단 13.43pt, Arial 10pt 11.5pt 측정)
     */
    float[] lineMetric(DocxProps.RunProps rp) {
        float[] m = new float[2];
        String fam = rp.ascii != null ? rp.ascii : rp.eastAsia;
        DocFonts.Font[] chain = fonts.chain(fam, rp.bold, rp.italic);
        if (chain.length == 0) {
            m[0] = rp.size * 0.9f;
            m[1] = rp.size * 0.25f;
            return m;
        }
        DocFonts.Font f = chain[0];
        m[0] = f.wordAbove * rp.size;
        m[1] = (f.wordLine - f.wordAbove) * rp.size;
        return m;
    }

    // ================================================================== 줄 안 단위(Atom)

    /** 줄 배치의 최소 단위: 단어, 공백, 탭, 개체, 줄 나누기 등 (폭과 글자 속성) */
    static final class Atom {
        static final int TEXT = 0;
        static final int SPACE = 1;
        static final int TAB = 2;
        static final int BREAK = 3;
        static final int OBJ = 4;
        static final int FIELD = 5;
        static final int PTAB = 6;

        int kind;
        String text = "";
        DocxProps.RunProps rp;
        List<Seg> segs;
        float width;
        float above;
        float below;
        /** 글자마다 줄을 나눌 수 있는 글자 (한자·가나, 단어 단위가 아닌 한글) */
        boolean charBreak;
        boolean label;
        DocxModel.Drawing d;
        int brk;
        DocxModel.Field field;
        DocxModel.NoteRef note;
        DocxModel.PTab ptab;
        // 배치
        float x;
        float drawWidth;      // 탭: 채운 폭
        char leader;

        /** 같은 속성의 다른 글자 원자 (단어를 나눌 때) */
        Atom copyText(String t, DocxLayout lay) {
            Atom a = new Atom();
            a.kind = kind;
            a.rp = rp;
            a.charBreak = charBreak;
            a.label = label;
            a.note = note;
            a.field = field;
            a.setText(t, lay);
            return a;
        }

        void setText(String t, DocxLayout lay) {
            text = t;
            segs = new ArrayList<Seg>();
            float[] m = new float[2];
            width = lay.measure(t, rp, segs, m);
            above = m[0];
            below = m[1];
        }

        char first() {
            return text.isEmpty() ? 0 : text.charAt(0);
        }

        char last() {
            return text.isEmpty() ? 0 : text.charAt(text.length() - 1);
        }
    }

    /** 줄 첫머리에 올 수 없는 글자 */
    private static final String NO_START = "!%),.:;?]}\u00A2\u00B0\u2019\u201D\u2030\u2032\u2033\u2103\u3001\u3002"
            + "\u3009\u300B\u300D\u300F\u3011\u3015\u3017\u3019\u301F\uFF01\uFF05\uFF09\uFF0C\uFF0E"
            + "\uFF1A\uFF1B\uFF1F\uFF3D\uFF5D\uFFE0\u30FC\u3041\u3043\u3045\u3047\u3049\u3063\u3083"
            + "\u3085\u3087\u308E\u30A1\u30A3\u30A5\u30A7\u30A9\u30C3\u30E3\u30E5\u30E7\u30EE\u30F5"
            + "\u30F6\u2026\u2025\u00B7\u30FB\u3005";
    /** 줄 끝에 올 수 없는 글자 */
    private static final String NO_END = "$([\\{\u00A3\u00A5\u2018\u201C\u3008\u300A\u300C\u300E\u3010\u3014"
            + "\u3016\u3018\u301D\uFF04\uFF08\uFF3B\uFF5B\uFFE1\uFFE5\uFFE6\u20A9";

    /** a 와 b 사이에서 줄을 나눌 수 있는지 */
    static boolean canBreak(Atom a, Atom b) {
        if (a == null || b == null) {
            return false;
        }
        if (b.kind == Atom.SPACE || b.kind == Atom.BREAK) {
            return false;
        }
        if (a.kind == Atom.SPACE || a.kind == Atom.TAB || b.kind == Atom.TAB || a.kind == Atom.PTAB
                || b.kind == Atom.PTAB) {
            return true;
        }
        if (a.kind == Atom.OBJ || b.kind == Atom.OBJ) {
            return true;
        }
        if (a.label) {
            return false;
        }
        boolean cjk = a.charBreak || b.charBreak;
        if (!cjk) {
            char l = a.last();
            return (l == '-' || l == '\u2010' || l == '\u2013' || l == '\u2014' || l == '/') && a.text.length() > 1
                    && Character.isLetterOrDigit(b.first());
        }
        if (NO_START.indexOf(b.first()) >= 0 || NO_END.indexOf(a.last()) >= 0) {
            return false;
        }
        return true;
    }

    private static boolean ideograph(int c) {
        return (c >= 0x2E80 && c <= 0x2FDF) || (c >= 0x3000 && c <= 0x30FF) || (c >= 0x3100 && c <= 0x33FF)
                || (c >= 0x3400 && c <= 0x4DBF) || (c >= 0x4E00 && c <= 0x9FFF) || (c >= 0xF900 && c <= 0xFAFF)
                || (c >= 0xFE30 && c <= 0xFE4F) || (c >= 0xFF00 && c <= 0xFFEF) || (c >= 0x20000 && c <= 0x2FFFF);
    }

    private static boolean hangul(int c) {
        return (c >= 0xAC00 && c <= 0xD7AF) || (c >= 0x1100 && c <= 0x11FF) || (c >= 0x3130 && c <= 0x318F)
                || (c >= 0xA960 && c <= 0xA97F) || (c >= 0xD7B0 && c <= 0xD7FF);
    }

    /** 글자 → 단위들 */
    private void tokenize(String text, DocxProps.RunProps rp, boolean wordWrap, List<Atom> out) {
        if (rp.caps) {
            text = text.toUpperCase(Locale.ROOT);
        }
        if (rp.smallCaps && !rp.caps) {
            // 소문자는 대문자로, 크기 80%
            StringBuilder part = new StringBuilder();
            Boolean lower = null;
            for (int i = 0; i < text.length(); i++) {
                char ch = text.charAt(i);
                boolean lw = Character.isLowerCase(ch);
                if (lower != null && lw != lower && part.length() > 0) {
                    tokenizePlain(lower ? part.toString().toUpperCase(Locale.ROOT) : part.toString(),
                            lower ? smaller(rp) : rp, wordWrap, out);
                    part.setLength(0);
                }
                lower = lw;
                part.append(ch);
            }
            if (part.length() > 0) {
                tokenizePlain(lower != null && lower ? part.toString().toUpperCase(Locale.ROOT) : part.toString(),
                        lower != null && lower ? smaller(rp) : rp, wordWrap, out);
            }
            return;
        }
        tokenizePlain(text, rp, wordWrap, out);
    }

    private final Map<DocxProps.RunProps, DocxProps.RunProps> smallCache =
            new IdentityHashMap<DocxProps.RunProps, DocxProps.RunProps>();

    /** 80% 크기 속성 (작은 대문자용, 캐시) */
    private DocxProps.RunProps smaller(DocxProps.RunProps rp) {
        DocxProps.RunProps s = smallCache.get(rp);
        if (s == null) {
            s = rp.copy();
            s.size = rp.size * 0.8f;
            smallCache.put(rp, s);
        }
        return s;
    }

    /** 글자를 단어·공백 원자로 (한자·가나는 글자마다 나눌 수 있는 원자, wordWrap이 꺼지면 한글도 글자마다) */
    private void tokenizePlain(String text, DocxProps.RunProps rp, boolean wordWrap, List<Atom> out) {
        StringBuilder word = new StringBuilder();
        StringBuilder spaces = new StringBuilder();
        for (int i = 0; i < text.length(); ) {
            int c = text.codePointAt(i);
            i += Character.charCount(c);
            if (c == '\r' || c == '\n') {
                c = ' ';
            }
            if (c < 0x20 && c != '\t') {
                continue;
            }
            if (c == ' ' || c == '\t' || c == 0x3000 || c == 0x2002 || c == 0x2003 || c == 0x2009) {
                flushWord(word, rp, false, out);
                spaces.appendCodePoint(c == '\t' ? ' ' : c);
                continue;
            }
            flushSpaces(spaces, rp, out);
            boolean each = ideograph(c) || (!wordWrap && hangul(c));
            if (each) {
                flushWord(word, rp, false, out);
                Atom a = new Atom();
                a.kind = Atom.TEXT;
                a.rp = rp;
                a.charBreak = true;
                a.setText(new String(Character.toChars(c)), this);
                out.add(a);
                continue;
            }
            word.appendCodePoint(c);
            if ((c == '-' || c == 0x2010) && word.length() > 1) {
                flushWord(word, rp, false, out);
            }
            if (word.length() > 200) {
                flushWord(word, rp, false, out);
            }
        }
        flushWord(word, rp, false, out);
        flushSpaces(spaces, rp, out);
    }

    /** 모은 단어를 원자로 내보냄 */
    private void flushWord(StringBuilder word, DocxProps.RunProps rp, boolean cb, List<Atom> out) {
        if (word.length() == 0) {
            return;
        }
        Atom a = new Atom();
        a.kind = Atom.TEXT;
        a.rp = rp;
        a.charBreak = cb;
        a.setText(word.toString(), this);
        out.add(a);
        word.setLength(0);
    }

    /** 모은 공백을 원자로 내보냄 */
    private void flushSpaces(StringBuilder sp, DocxProps.RunProps rp, List<Atom> out) {
        if (sp.length() == 0) {
            return;
        }
        Atom a = new Atom();
        a.kind = Atom.SPACE;
        a.rp = rp;
        a.setText(sp.toString(), this);
        out.add(a);
        sp.setLength(0);
    }

    // ================================================================== 흐름 (쪽 / 상자)

    /** 상자 흐름의 한 줄(또는 표 행) 단위: 표 행을 쪽에서 나눌 때 씀 */
    static final class Slice {
        float top;
        float bottom;
        final List<Op> under = new ArrayList<Op>();
        final List<Op> body = new ArrayList<Op>();
        final List<Op> over = new ArrayList<Op>();
        final List<DocxModel.NoteRef> notes = new ArrayList<DocxModel.NoteRef>();

        /** 조각 전체를 세로로 옮김 */
        void shift(float dy) {
            top += dy;
            bottom += dy;
            for (Op o : under) {
                o.shift(0, dy);
            }
            for (Op o : body) {
                o.shift(0, dy);
            }
            for (Op o : over) {
                o.shift(0, dy);
            }
        }
    }

    static final int TOP_KEEP = 0;
    static final int TOP_DROP = 1;
    static final int TOP_SECTION = 2;

    /** 배치 흐름 (본문 쪽, 표 셀, 글상자, 머리글·바닥글, 각주): 현재 위치·폭, 앞 문단 간격, 명령 출력 대상 */
    abstract class Flow {
        float x;
        float w;
        float y;
        float pendingAfter;
        String prevStyle;
        boolean prevContextual;
        boolean prevValid;
        // 테두리 묶음
        String prevBoxKey;
        float prevBoxBottom = Float.NaN;
        List<Op> pendingBoxBottom;
        List<Op> pendingBoxTarget;
        int depth;
        /** 앞 문단의 뒤 간격 (쪽이 바뀌어도 유지) */
        float lastAfter;
        /**
         * 쪽(단) 첫 문단의 앞 간격 규칙 (Word 측정):
         * TOP_KEEP 그대로(문서 처음·쪽 나누기 문자 뒤), TOP_DROP 없앰(자연 넘김·앞에서 쪽 나눔),
         * TOP_SECTION 앞 문단 뒤 간격만큼 줄임(구역 나누기 뒤)
         */
        int topKind = TOP_KEEP;

        abstract boolean paged();

        /** 줄을 놓을 수 있는 아래 한계 */
        abstract float limit();

        /** 이 단/상자에 아직 아무것도 놓지 않음 */
        abstract boolean atTop();

        /** 다음 단 또는 쪽 */
        abstract void advance(boolean page) throws ConversionLimitException;

        abstract List<Op> under();

        abstract List<Op> body();

        abstract List<Op> over();

        abstract List<Excl> excl();

        /** 줄·행 하나를 놓음 */
        abstract void committed(float top, float bottom);

        /** 줄에 있는 각주 등록 */
        abstract void notes(List<DocxModel.NoteRef> refs) throws ConversionLimitException;

        /** 각주를 넣는 데 더 필요한 높이 */
        abstract float notesNeeded(List<DocxModel.NoteRef> refs) throws ConversionLimitException;

        /** 떠 있는 개체 배치 기준 [쪽 폭, 쪽 높이, 왼쪽 여백, 오른쪽 여백, 위 여백, 아래 여백], 없으면 null */
        abstract float[] geometry();

        abstract String fieldText(DocxModel.Field f);

        /** 쪽 번호 (쪽 흐름의 현재 쪽 순서, 없으면 -1) */
        abstract int pageIndex();

        float bottomY() {
            return y + pendingAfter;
        }
    }

    /** 표 셀·글상자·머리글 등: 높이 제한 없이 아래로 쌓음 */
    final class BoxFlow extends Flow {
        final List<Slice> slices = new ArrayList<Slice>();
        Slice cur = new Slice();
        final float top0;
        final List<Excl> ex = new ArrayList<Excl>();
        float[] geom;
        Page page;           // 머리글·바닥글: 쪽 번호 문맥
        Color bg;            // 셀 음영 (자동 글자색)

        BoxFlow(float x, float y, float w, int depth) {
            this.x = x;
            this.y = y;
            this.w = Math.max(1f, w);
            this.top0 = y;
            this.depth = depth;
        }

        @Override
        boolean paged() {
            return false;
        }

        @Override
        float limit() {
            return Float.MAX_VALUE;
        }

        @Override
        boolean atTop() {
            return slices.isEmpty();
        }

        @Override
        void advance(boolean page) {
            // 상자는 나누지 않음
        }

        @Override
        List<Op> under() {
            return cur.under;
        }

        @Override
        List<Op> body() {
            return cur.body;
        }

        @Override
        List<Op> over() {
            return cur.over;
        }

        @Override
        List<Excl> excl() {
            return ex;
        }

        @Override
        void committed(float top, float bottom) {
            cur.top = top;
            cur.bottom = bottom;
            slices.add(cur);
            cur = new Slice();
        }

        @Override
        void notes(List<DocxModel.NoteRef> refs) {
            cur.notes.addAll(refs);
        }

        @Override
        float notesNeeded(List<DocxModel.NoteRef> refs) {
            return 0;
        }

        @Override
        float[] geometry() {
            return geom;
        }

        @Override
        String fieldText(DocxModel.Field f) {
            return DocxLayout.this.fieldText(f, page);
        }

        @Override
        int pageIndex() {
            return -1;
        }

        /** 남은 명령을 마지막 조각에 붙임 */
        void finish() {
            if (cur.under.isEmpty() && cur.body.isEmpty() && cur.over.isEmpty() && cur.notes.isEmpty()) {
                return;
            }
            if (slices.isEmpty()) {
                cur.top = top0;
                cur.bottom = top0;
                slices.add(cur);
            } else {
                Slice last = slices.get(slices.size() - 1);
                last.under.addAll(cur.under);
                last.body.addAll(cur.body);
                last.over.addAll(cur.over);
                last.notes.addAll(cur.notes);
            }
            cur = new Slice();
        }

        float height() {
            return y + pendingAfter - top0;
        }

        /** 모든 명령 (순서: 아래, 본문, 위) */
        void drain(List<Op> under, List<Op> body, List<Op> over) {
            finish();
            for (Slice s : slices) {
                under.addAll(s.under);
                body.addAll(s.body);
                over.addAll(s.over);
            }
        }
    }

    // ================================================================== 떠 있는 개체

    /** 문단의 떠 있는 개체 배치. 되돌릴 수 있게 만든 명령·제외 영역을 돌려줌 */
    private List<Object> placeFloats(List<Atom> anchors, Flow f, float paraTop, float paraX)
            throws ConversionLimitException {
        List<Object> made = new ArrayList<Object>();
        float[] g = f.geometry();
        for (Atom a : anchors) {
            DocxModel.Drawing d = a.d;
            float x;
            float y;
            float bx;
            float bw;
            float by;
            float bh;
            String hr = d.hRel == null ? "column" : d.hRel;
            String vr = d.vRel == null ? "paragraph" : d.vRel;
            if (g == null) {
                // 셀·글상자 안: 상자 기준
                bx = hr.equals("character") ? paraX : f.x;
                bw = f.w;
                by = paraTop;
                bh = 0;
            } else {
                float pw = g[0];
                float ph = g[1];
                switch (hr) {
                    case "page":
                        bx = 0;
                        bw = pw;
                        break;
                    case "margin":
                    case "insideMargin":
                    case "outsideMargin":
                        bx = g[2];
                        bw = pw - g[2] - g[3];
                        break;
                    case "leftMargin":
                        bx = 0;
                        bw = g[2];
                        break;
                    case "rightMargin":
                        bx = pw - g[3];
                        bw = g[3];
                        break;
                    case "character":
                        bx = paraX;
                        bw = 0;
                        break;
                    default:
                        bx = f.x;
                        bw = f.w;
                        break;
                }
                switch (vr) {
                    case "page":
                        by = 0;
                        bh = ph;
                        break;
                    case "margin":
                    case "insideMargin":
                    case "outsideMargin":
                        by = g[4];
                        bh = ph - g[4] - g[5];
                        break;
                    case "topMargin":
                        by = 0;
                        bh = g[4];
                        break;
                    case "bottomMargin":
                        by = ph - g[5];
                        bh = g[5];
                        break;
                    default:
                        by = paraTop;
                        bh = 0;
                        break;
                }
            }
            if (d.hAlign != null) {
                switch (d.hAlign) {
                    case "center":
                        x = bx + (bw - d.w) / 2;
                        break;
                    case "right":
                    case "outside":
                        x = bx + bw - d.w;
                        break;
                    default:
                        x = bx;
                        break;
                }
            } else {
                x = bx + d.hOff;
            }
            if (d.vAlign != null) {
                switch (d.vAlign) {
                    case "center":
                        y = by + (bh - d.h) / 2;
                        break;
                    case "bottom":
                    case "outside":
                        y = by + bh - d.h;
                        break;
                    default:
                        y = by;
                        break;
                }
            } else {
                y = by + d.vOff;
            }
            if (g != null && (vr.equals("paragraph") || vr.equals("line"))) {
                // Word 는 문단 기준 개체를 쪽 안(아래 여백 위)에 머물게 함
                float maxY = g[1] - g[5] - d.h;
                if (y > maxY) {
                    y = Math.max(g[4], maxY);
                }
            }
            DrawOp op = drawOp(d, x, y, f.depth);
            List<Op> target = d.behind ? f.under() : f.over();
            target.add(op);
            made.add(op);
            boolean wraps = d.wrap.equals("square") || d.wrap.equals("tight") || d.wrap.equals("through")
                    || d.wrap.equals("topAndBottom");
            if (wraps && (f.paged() || g != null)) {
                Excl e = new Excl();
                e.x0 = x - d.distL;
                e.x1 = x + d.w + d.distR;
                e.y0 = y - d.distT;
                e.y1 = y + d.h + d.distB;
                e.wrap = d.wrap.equals("topAndBottom") ? "topAndBottom" : "square";
                e.side = d.wrapText;
                f.excl().add(e);
                made.add(e);
            }
        }
        return made;
    }

    /** 문단을 다시 배치할 때 그 문단이 놓은 떠 있는 개체·피하기 영역을 지움 */
    private void undoFloats(List<Object> made, Flow f) {
        for (Object o : made) {
            if (o instanceof Excl) {
                f.excl().remove(o);
            } else {
                if (!removeIdentity(f.under(), o)) {
                    removeIdentity(f.over(), o);
                }
            }
        }
    }

    /** 같은 객체(equals가 아닌 ==)를 뒤에서부터 찾아 지움 */
    private static boolean removeIdentity(List<Op> list, Object o) {
        for (int i = list.size() - 1; i >= 0; i--) {
            if (list.get(i) == o) {
                list.remove(i);
                return true;
            }
        }
        return false;
    }

    /** 그림·도형 명령 (글상자면 내용 배치) */
    DrawOp drawOp(DocxModel.Drawing d, float x, float y, int depth) throws ConversionLimitException {
        DrawOp op = new DrawOp();
        op.d = d;
        op.x = x;
        op.y = y;
        op.w = d.w;
        op.h = d.h;
        if (d.shape != null && d.shape.text != null && depth < 8) {
            DocxModel.Shape s = d.shape;
            BoxFlow bf = new BoxFlow(x + s.insL, y + s.insT, d.w - s.insL - s.insR, depth + 1);
            blocks(s.text, bf);
            bf.finish();
            float ch = bf.height();
            float room = d.h - s.insT - s.insB;
            float dy = 0;
            if ("ctr".equals(s.anchor)) {
                dy = (room - ch) / 2;
            } else if ("b".equals(s.anchor)) {
                dy = room - ch;
            }
            List<Op> content = new ArrayList<Op>();
            List<Op> u = new ArrayList<Op>();
            List<Op> b = new ArrayList<Op>();
            List<Op> o = new ArrayList<Op>();
            bf.drain(u, b, o);
            content.addAll(u);
            content.addAll(b);
            content.addAll(o);
            if (dy != 0) {
                for (Op c : content) {
                    c.shift(0, dy);
                }
            }
            op.content = content;
        }
        if (d.children != null && depth < 8) {
            for (DocxModel.Drawing c : d.children) {
                // 그룹 자식은 그룹 기준 좌표
                DrawOp co = drawOp(c, x + c.x, y + c.y, depth + 1);
                if (op.content == null) {
                    op.content = new ArrayList<Op>();
                }
                op.content.add(co);
            }
        }
        return op;
    }

    /** [y0, y0+h] 구간에서 글자를 놓을 수 있는 가로 구간들. 막혀 있으면 빈 목록, outNextY[0]에 다시 시도할 y */
    private List<float[]> slots(Flow f, float x0, float x1, float y0, float h, float[] outNextY) {
        List<float[]> list = new ArrayList<float[]>();
        list.add(new float[] {x0, x1});
        outNextY[0] = Float.NaN;
        float y1 = y0 + Math.max(h, 1f);
        for (Excl e : f.excl()) {
            if (e.y1 <= y0 + 0.01f || e.y0 >= y1 - 0.01f) {
                continue;
            }
            if (e.x1 <= x0 || e.x0 >= x1) {
                continue;
            }
            float next = e.y1;
            if (Float.isNaN(outNextY[0]) || next < outNextY[0]) {
                outNextY[0] = next;
            }
            if (e.wrap.equals("topAndBottom")) {
                list.clear();
                return list;
            }
            List<float[]> nl = new ArrayList<float[]>();
            for (float[] s : list) {
                float l0 = s[0];
                float l1 = Math.min(s[1], e.x0);
                float r0 = Math.max(s[0], e.x1);
                float r1 = s[1];
                boolean left = l1 - l0 > 0;
                boolean right = r1 - r0 > 0;
                String side = e.side == null ? "bothSides" : e.side;
                if (side.equals("left")) {
                    right = false;
                } else if (side.equals("right")) {
                    left = false;
                } else if (side.equals("largest")) {
                    if (left && right) {
                        if (l1 - l0 >= r1 - r0) {
                            right = false;
                        } else {
                            left = false;
                        }
                    }
                }
                if (s[1] <= e.x0 || s[0] >= e.x1) {
                    nl.add(s);
                    continue;
                }
                if (left) {
                    nl.add(new float[] {l0, l1});
                }
                if (right) {
                    nl.add(new float[] {r0, r1});
                }
            }
            list = nl;
        }
        // 너무 좁은 구간은 버림 (Word 는 약 1cm 미만이면 글자를 놓지 않음)
        List<float[]> ok = new ArrayList<float[]>();
        for (float[] s : list) {
            if (s[1] - s[0] >= 18f || (list.size() == 1 && s[0] == x0 && s[1] == x1)) {
                ok.add(s);
            }
        }
        return ok;
    }

    // ================================================================== 필드·각주 번호

    /** 필드 글자 (쪽 번호·전체 쪽 수: 쪽 번호 형식과 \* 형식 반영, 쪽이 없으면 저장된 결과) */
    String fieldText(DocxModel.Field fd, Page page) {
        if (page == null) {
            return fd.cached != null && !fd.cached.trim().isEmpty() ? fd.cached.trim() : "1";
        }
        String fmt = page.fmt;
        if (fd.format != null) {
            switch (fd.format) {
                case "ROMAN":
                    fmt = "upperRoman";
                    break;
                case "roman":
                    fmt = "lowerRoman";
                    break;
                case "ALPHABETIC":
                    fmt = "upperLetter";
                    break;
                case "alphabetic":
                    fmt = "lowerLetter";
                    break;
                case "Arabic":
                    fmt = "decimal";
                    break;
                default:
                    break;
            }
        }
        int value;
        switch (fd.kind) {
            case "PAGE":
                value = page.number;
                break;
            case "NUMPAGES":
                if (totalPages < 0) {
                    String c = fd.cached == null ? "" : fd.cached.trim();
                    return c.isEmpty() ? Integer.toString(Math.max(pages.size(), 1)) : c;
                }
                value = totalPages;
                fmt = fd.format == null ? "decimal" : fmt;
                break;
            case "SECTIONPAGES": {
                int n = 0;
                for (Page pg : pages) {
                    if (pg.sec == page.sec) {
                        n++;
                    }
                }
                value = n;
                fmt = fd.format == null ? "decimal" : fmt;
                break;
            }
            default:
                return fd.cached == null ? "" : fd.cached;
        }
        return DocxNumbering.format(value, fmt);
    }

    /** 각주·미주 번호 (나온 순서대로 매김) */
    private int noteNumberOf(DocxModel.NoteRef r) {
        Integer n = noteNumber.get(r);
        if (n == null) {
            if (r.endnote) {
                n = doc.endnoteStart + endnoteCounter++;
            } else {
                n = doc.footnoteStart + footnoteCounter++;
            }
            noteNumber.put(r, n);
        }
        return n;
    }

    String noteText(int n, boolean endnote) {
        return DocxNumbering.format(n, endnote ? doc.endnoteFmt : doc.footnoteFmt);
    }

    /** 각주 내용을 놓는 동안의 번호 (NoteMark 용) */
    private String currentNoteMark = "";

    // ================================================================== 문단 → 단위

    /**
     * 한글 옆 공백: Word 는 앞이나 뒤 글자가 한·중·일 문자인 공백을 글꼴과 관계없이 글자 크기의 절반 폭으로 놓음
     * (맑은 고딕·바탕·Calibri 11/20/28pt 에서 측정). 라틴 글자 사이 공백은 글꼴 폭 그대로. 글자 쌍 조정은 없음.
     */
    private void wideSpaces(List<Atom> atoms) {
        for (int i = 0; i < atoms.size(); i++) {
            Atom a = atoms.get(i);
            if (a.kind != Atom.SPACE || a.text.isEmpty()) {
                continue;
            }
            boolean wide = false;
            for (int k = i - 1; k >= 0; k--) {
                Atom b = atoms.get(k);
                if (b.kind == Atom.SPACE) {
                    continue;
                }
                if ((b.kind == Atom.TEXT || b.kind == Atom.FIELD) && !b.text.isEmpty()) {
                    wide = eastAsian(b.text.codePointBefore(b.text.length()));
                }
                break;
            }
            if (!wide) {
                for (int k = i + 1; k < atoms.size(); k++) {
                    Atom b = atoms.get(k);
                    if (b.kind == Atom.SPACE) {
                        continue;
                    }
                    if ((b.kind == Atom.TEXT || b.kind == Atom.FIELD) && !b.text.isEmpty()) {
                        wide = eastAsian(b.text.codePointAt(0));
                    }
                    break;
                }
            }
            if (wide) {
                int n = 0;
                for (int k = 0; k < a.text.length(); k++) {
                    if (a.text.charAt(k) == ' ') {
                        n++;
                    }
                }
                if (n != a.text.length()) {
                    continue;   // 공백이 아닌 빈칸 글자(nbsp 등)는 그대로
                }
                // 글자 간격(w:spacing)은 이 공백에 두 번 적용됨 (28pt: -0.5 → -1.08, +2 → +3.96 측정)
                float w = n * (drawSize(a.rp) * 0.5f * a.rp.scale / 100f + 2 * a.rp.spacing);
                Seg sg = new Seg();
                sg.text = a.text;
                sg.family = a.rp.eastAsia != null ? a.rp.eastAsia : a.rp.ascii;
                sg.width = w;
                a.segs = new ArrayList<Seg>();
                a.segs.add(sg);
                a.width = w;
            }
        }
    }

    /** 기호 글꼴(Wingdings 등) 글머리 기호를 그 글꼴로 그릴 수 있으면 글꼴 안 코드(F0xx)로, 아니면 null */
    private String symbolText(String raw, String font) {
        if (raw == null || raw.isEmpty() || font == null) {
            return null;
        }
        String lf = font.toLowerCase(Locale.ROOT);
        if (!lf.startsWith("wingdings") && !lf.equals("symbol") && !lf.startsWith("webdings")) {
            return null;
        }
        StringBuilder sb = new StringBuilder();
        DocFonts.Font[] chain = fonts.chain(font, false, false);
        for (int i = 0; i < raw.length(); i++) {
            char c = raw.charAt(i);
            int code = c < 0x100 ? 0xF000 + c : c;
            DocFonts.Font f = chain.length == 0 ? null : DocFonts.pick(chain, code);
            if (f == null || !f.has(code)) {
                return null;
            }
            sb.append((char) code);
        }
        return sb.toString();
    }

    /** 문단의 줄 안 요소 → 원자 목록 (떠 있는 개체는 anchors로 따로) */
    private void buildAtoms(DocxModel.Para p, Flow f, List<Atom> atoms, List<Atom> anchors) {
        boolean ww = p.pp.wordWrap;
        if (p.numText != null) {
            List<Atom> lab = new ArrayList<Atom>();
            String raw = symbolText(p.numRaw, p.numRawFont);
            if (raw != null) {
                DocxProps.RunProps sr = p.numRun.copy();
                sr.ascii = p.numRawFont;
                sr.hAnsi = p.numRawFont;
                sr.eastAsia = p.numRawFont;
                sr.cs = p.numRawFont;
                tokenizePlain(raw, sr, true, lab);
            } else {
                tokenizePlain(p.numText, p.numRun, true, lab);
            }
            for (Atom a : lab) {
                a.label = true;
                a.charBreak = false;
                atoms.add(a);
            }
            if ("tab".equals(p.numSuff)) {
                Atom t = new Atom();
                t.kind = Atom.TAB;
                t.rp = p.numRun;
                t.label = true;
                atoms.add(t);
            } else if ("space".equals(p.numSuff)) {
                Atom sp = new Atom();
                sp.kind = Atom.SPACE;
                sp.rp = p.numRun;
                sp.label = true;
                sp.setText(" ", this);
                atoms.add(sp);
            }
        }
        for (DocxModel.Inline in : p.items) {
            if (in instanceof DocxModel.Text) {
                tokenize(((DocxModel.Text) in).text, in.rp, ww, atoms);
            } else if (in instanceof DocxModel.Tab) {
                Atom t = new Atom();
                t.kind = Atom.TAB;
                t.rp = in.rp;
                atoms.add(t);
            } else if (in instanceof DocxModel.PTab) {
                Atom t = new Atom();
                t.kind = Atom.PTAB;
                t.rp = in.rp;
                t.ptab = (DocxModel.PTab) in;
                atoms.add(t);
            } else if (in instanceof DocxModel.Break) {
                Atom b = new Atom();
                b.kind = Atom.BREAK;
                b.rp = in.rp;
                b.brk = ((DocxModel.Break) in).kind;
                atoms.add(b);
            } else if (in instanceof DocxModel.Field) {
                Atom a = new Atom();
                a.kind = Atom.FIELD;
                a.rp = in.rp;
                a.field = (DocxModel.Field) in;
                a.setText(f.fieldText(a.field), this);
                atoms.add(a);
            } else if (in instanceof DocxModel.NoteRef) {
                DocxModel.NoteRef r = (DocxModel.NoteRef) in;
                if (r.custom != null) {
                    continue;
                }
                if (!(r.endnote ? doc.endnotes : doc.footnotes).containsKey(r.id)) {
                    continue;
                }
                Atom a = new Atom();
                a.kind = Atom.TEXT;
                a.rp = in.rp;
                a.note = r;
                a.setText(noteText(noteNumberOf(r), r.endnote), this);
                atoms.add(a);
            } else if (in instanceof DocxModel.NoteMark) {
                if (!currentNoteMark.isEmpty()) {
                    Atom a = new Atom();
                    a.kind = Atom.TEXT;
                    a.rp = in.rp;
                    a.setText(currentNoteMark, this);
                    atoms.add(a);
                }
            } else if (in instanceof DocxModel.InlineObj) {
                Atom a = new Atom();
                a.kind = Atom.OBJ;
                a.rp = in.rp;
                a.d = ((DocxModel.InlineObj) in).d;
                a.width = a.d.w;
                atoms.add(a);
            } else if (in instanceof DocxModel.AnchorObj) {
                Atom a = new Atom();
                a.kind = Atom.OBJ;
                a.rp = in.rp;
                a.d = ((DocxModel.AnchorObj) in).d;
                anchors.add(a);
            }
        }
        wideSpaces(atoms);
    }

    // ================================================================== 줄 채우기

    /** 배치된 줄 하나 (원자, 줄 높이·기준선, 너비) */
    static final class LineBox {
        final List<Atom> atoms = new ArrayList<Atom>();
        final List<float[]> slots = new ArrayList<float[]>();   // [x0, x1, from, to]
        int end;
        boolean brk;
        int brkKind;
        float above;
        float below;
        float fontAbove;
        float fontBelow;
    }

    private static final class TabState {
        Atom tab;
        float start;
        float stop;
        String type = "left";
        int from;
    }

    /** 다음 탭 위치 {절대 x, 종류(0 왼쪽 1 가운데 2 오른쪽 3 소수점), 채움 글자} */
    private float[] nextStop(float absX, Flow f, DocxProps.ParaProps pp, float indL, float firstLine,
            boolean firstLineOfPara) {
        float rel = absX - f.x;
        float best = Float.POSITIVE_INFINITY;
        float type = 0;
        float leader = 0;
        for (DocxProps.Tab t : pp.tabs) {
            if (t.type.equals("bar") || t.type.equals("clear")) {
                continue;
            }
            if (t.pos > rel + 0.05f) {
                best = t.pos;
                type = t.type.equals("center") ? 1 : t.type.equals("right") ? 2 : t.type.equals("decimal") ? 3 : 0;
                leader = t.leader;
                break;
            }
        }
        if (firstLineOfPara && firstLine < 0 && indL > rel + 0.05f && indL < best) {
            best = indL;
            type = 0;
            leader = 0;
        }
        if (Float.isInfinite(best)) {
            float dt = Math.max(1f, doc.defaultTab);
            best = (float) (Math.floor((rel + 0.05f) / dt) + 1) * dt;
            type = 0;
            leader = 0;
        }
        return new float[] {f.x + best, type, leader};
    }

    /** 가운데·오른쪽·소수점 탭: 탭 뒤 글자 폭만큼 탭 폭을 줄임 */
    private void finishTab(TabState ts, LineBox ln, float[] xRef) {
        if (ts.tab == null) {
            return;
        }
        if (!ts.type.equals("left")) {
            float segW = xRef[0] - ts.start;
            float before = segW;
            if (ts.type.equals("decimal")) {
                before = segW;
                float acc = 0;
                outer:
                for (int i = ts.from; i < ln.atoms.size(); i++) {
                    Atom a = ln.atoms.get(i);
                    if (a.kind == Atom.TEXT || a.kind == Atom.FIELD) {
                        int dot = a.text.indexOf('.');
                        if (dot >= 0) {
                            acc += measure(a.text.substring(0, dot), a.rp, null, null);
                            before = acc;
                            break outer;
                        }
                    }
                    acc += a.kind == Atom.OBJ ? a.d.w : a.width;
                }
            }
            float shift;
            if (ts.type.equals("right")) {
                shift = ts.stop - ts.start - segW;
            } else if (ts.type.equals("center")) {
                shift = ts.stop - ts.start - segW / 2;
            } else {
                shift = ts.stop - ts.start - before;
            }
            shift = Math.max(0, shift);
            ts.tab.drawWidth = shift;
            for (int i = ts.from; i < ln.atoms.size(); i++) {
                ln.atoms.get(i).x += shift;
            }
            xRef[0] += shift;
        }
        ts.tab = null;
    }

    /** 긴 단어를 폭에 맞게 나눔 (적어도 한 글자) */
    private Atom[] split(Atom a, float avail) {
        String t = a.text;
        int best = Character.charCount(t.codePointAt(0));
        int i = best;
        while (i < t.length()) {
            int n = i + Character.charCount(t.codePointAt(i));
            if (measure(t.substring(0, n), a.rp, null, null) > avail) {
                break;
            }
            best = n;
            i = n;
        }
        if (best >= t.length()) {
            return null;
        }
        return new Atom[] {a.copyText(t.substring(0, best), this), a.copyText(t.substring(best), this)};
    }

    /** 한 줄 채우기 (slots: 떠 있는 개체를 피한 가로 구간들, 넘치면 줄 바꿈 위치를 찾음) */
    private LineBox fill(List<Atom> atoms, int start, List<float[]> slots, Flow f, DocxProps.ParaProps pp,
            float indL, float firstLine, boolean firstLineOfPara) {
        LineBox ln = new LineBox();
        int i = start;
        for (int si = 0; si < slots.size() && i < atoms.size(); si++) {
            float[] slot = slots.get(si);
            float[] x = {slot[0]};
            float x1 = slot[1];
            int from = ln.atoms.size();
            int lastBreak = -1;
            TabState ts = new TabState();
            boolean endLine = false;
            while (i < atoms.size()) {
                Atom a = atoms.get(i);
                if (a.kind == Atom.BREAK) {
                    finishTab(ts, ln, x);
                    a.x = x[0];
                    ln.atoms.add(a);
                    i++;
                    ln.brk = true;
                    ln.brkKind = a.brk;
                    endLine = true;
                    break;
                }
                if (a.kind == Atom.TAB || a.kind == Atom.PTAB) {
                    finishTab(ts, ln, x);
                    float[] stop;
                    if (a.kind == Atom.PTAB) {
                        String al = a.ptab.alignment == null ? "left" : a.ptab.alignment;
                        float base = "indent".equals(a.ptab.relativeTo) ? f.x + indL : f.x;
                        float right = "indent".equals(a.ptab.relativeTo) ? f.x + f.w - pp.indRight : f.x + f.w;
                        stop = al.equals("center") ? new float[] {(base + right) / 2, 1, a.ptab.leader}
                                : al.equals("right") ? new float[] {right, 2, a.ptab.leader}
                                : new float[] {base, 0, a.ptab.leader};
                    } else {
                        stop = nextStop(x[0], f, pp, indL, firstLine, firstLineOfPara && si == 0);
                    }
                    boolean onlyLabel = true;
                    for (int k = from; k < ln.atoms.size(); k++) {
                        if (!ln.atoms.get(k).label) {
                            onlyLabel = false;
                        }
                    }
                    if (stop[0] > x1 + 0.5f && stop[1] == 0) {
                        if (ln.atoms.size() > from && !onlyLabel) {
                            endLine = true;     // 탭이 줄을 넘으면 다음 줄로
                            break;
                        }
                        stop[0] = Math.max(x[0], x1);
                    }
                    a.x = x[0];
                    a.leader = (char) stop[2];
                    if (stop[1] == 0) {
                        a.drawWidth = Math.max(0, stop[0] - x[0]);
                        x[0] = Math.max(x[0], stop[0]);
                    } else {
                        a.drawWidth = 0;
                        ts.tab = a;
                        ts.start = x[0];
                        ts.stop = Math.min(stop[0], x1);
                        ts.type = stop[1] == 1 ? "center" : stop[1] == 2 ? "right" : "decimal";
                        ts.from = ln.atoms.size() + 1;
                    }
                    ln.atoms.add(a);
                    i++;
                    lastBreak = ln.atoms.size() - 1;
                    continue;
                }
                float w = a.kind == Atom.OBJ ? a.d.w : a.width;
                if (x[0] + w <= x1 + 0.01f || a.kind == Atom.SPACE) {
                    a.x = x[0];
                    x[0] += w;
                    ln.atoms.add(a);
                    i++;
                    if (i < atoms.size() && canBreak(a, atoms.get(i))) {
                        lastBreak = ln.atoms.size() - 1;
                    }
                    continue;
                }
                // 넘침
                if (lastBreak >= from) {
                    int keep = lastBreak + 1;
                    int drop = ln.atoms.size() - keep;
                    for (int k = 0; k < drop; k++) {
                        ln.atoms.remove(ln.atoms.size() - 1);
                    }
                    i -= drop;
                    if (ts.tab != null && ts.from > ln.atoms.size()) {
                        ts.tab = null;
                    }
                    x[0] = ln.atoms.isEmpty() ? slot[0] : contentEnd(ln, from, slot[0]);
                    break;
                }
                boolean empty = true;
                for (int k = from; k < ln.atoms.size(); k++) {
                    Atom b = ln.atoms.get(k);
                    if (!b.label && b.kind != Atom.SPACE) {
                        empty = false;
                    }
                }
                if (empty) {
                    if (si + 1 < slots.size() && slots.get(si + 1)[1] - slots.get(si + 1)[0] >= w) {
                        break;   // 다음 구간에 들어감
                    }
                    if ((a.kind == Atom.TEXT || a.kind == Atom.FIELD) && a.text.codePointCount(0, a.text.length()) > 1) {
                        Atom[] parts = split(a, Math.max(0, x1 - x[0]));
                        if (parts != null) {
                            atoms.set(i, parts[0]);
                            atoms.add(i + 1, parts[1]);
                            a = parts[0];
                            w = a.width;
                        }
                    }
                    a.x = x[0];
                    x[0] += w;
                    ln.atoms.add(a);
                    i++;
                }
                break;
            }
            finishTab(ts, ln, x);
            ln.slots.add(new float[] {slot[0], x1, from, ln.atoms.size()});
            if (endLine) {
                break;
            }
            if (i < atoms.size() && si + 1 < slots.size()) {
                continue;
            }
        }
        ln.end = i;
        return ln;
    }

    /** from 원자부터의 내용 오른쪽 끝 */
    private static float contentEnd(LineBox ln, int from, float x0) {
        float e = x0;
        for (int k = from; k < ln.atoms.size(); k++) {
            Atom a = ln.atoms.get(k);
            float w = a.kind == Atom.OBJ ? a.d.w : a.kind == Atom.TAB || a.kind == Atom.PTAB ? a.drawWidth : a.width;
            e = Math.max(e, a.x + w);
        }
        return e;
    }

    // ================================================================== 줄 높이

    /** 줄 높이·기준선 (글꼴 줄 높이, 줄 안 개체 높이, 줄 간격 규칙) */
    private void metrics(LineBox ln, DocxModel.Para p, boolean last) {
        float fa = 0;
        float fb = 0;
        float oa = 0;
        boolean text = false;
        for (Atom a : ln.atoms) {
            switch (a.kind) {
                case Atom.OBJ:
                    oa = Math.max(oa, a.d.h);
                    break;
                case Atom.TAB:
                case Atom.PTAB:
                case Atom.BREAK: {
                    float[] m = lineMetric(a.rp);
                    fa = Math.max(fa, m[0]);
                    fb = Math.max(fb, m[1]);
                    break;
                }
                default:
                    if (a.above > 0 || a.below > 0) {
                        fa = Math.max(fa, a.above);
                        fb = Math.max(fb, a.below);
                        text = true;
                    } else {
                        float[] m = lineMetric(a.rp);
                        fa = Math.max(fa, m[0]);
                        fb = Math.max(fb, m[1]);
                    }
                    break;
            }
        }
        // 글자가 있는 줄에서는 문단 기호 크기를 쓰지 않음 (24pt 문단 기호여도 11pt 줄 높이 그대로, Word 측정)
        if (!text && fa == 0) {
            float[] m = lineMetric(p.mark);
            fa = Math.max(fa, m[0]);
            fb = Math.max(fb, m[1]);
        }
        ln.fontAbove = fa;
        ln.fontBelow = fb;
        ln.above = Math.max(fa, oa);
        ln.below = fb;
    }

    /** {줄 높이, 줄 위에서 기준선까지} */
    private float[] lineHeight(LineBox ln, DocxProps.ParaProps pp, float gridPitch) {
        float natural = ln.above + ln.below;
        float fontNatural = ln.fontAbove + ln.fontBelow;
        float h;
        float base;
        if ("exact".equals(pp.lineRule)) {
            h = pp.line;
            base = h * 0.8f;
        } else if ("atLeast".equals(pp.lineRule)) {
            if (natural >= pp.line) {
                h = natural;
                base = ln.above;
            } else {
                h = pp.line;
                base = ln.above + (pp.line - natural);
            }
        } else {
            float m = pp.line / 240f;
            if (gridPitch > 0 && pp.snapToGrid) {
                float need = natural + fontNatural * (m - 1);
                int n = Math.max(1, (int) Math.ceil(need / gridPitch - 0.01f));
                h = n * gridPitch;
                base = ln.above + Math.max(0, (h - need)) / 2;
            } else if (m >= 1) {
                h = natural + fontNatural * (m - 1);
                base = ln.above;
            } else {
                float cut = fontNatural * (1 - m);
                h = natural - cut;
                base = ln.above - cut;
            }
        }
        return new float[] {Math.max(0, h), base};
    }

    // ================================================================== 줄 그리기

    /** 줄 하나를 그리기 명령으로 (맞춤·양쪽 맞춤 간격, 밑줄·취소선, 강조, 링크) */
    private void emitLine(LineBox ln, float lineTop, float baseline, Flow f, boolean justify, String jc,
            Color background) throws ConversionLimitException {
        // 정렬
        for (float[] slot : ln.slots) {
            int from = (int) slot[2];
            int to = (int) slot[3];
            if (to <= from) {
                continue;
            }
            int lastReal = -1;
            int lastTab = -1;
            for (int k = from; k < to; k++) {
                Atom a = ln.atoms.get(k);
                if (a.kind != Atom.SPACE && a.kind != Atom.BREAK) {
                    lastReal = k;
                }
                if (a.kind == Atom.TAB || a.kind == Atom.PTAB) {
                    lastTab = k;
                }
            }
            if (lastReal < 0) {
                continue;
            }
            Atom lr = ln.atoms.get(lastReal);
            float end = lr.x + (lr.kind == Atom.OBJ ? lr.d.w : lr.kind == Atom.TAB || lr.kind == Atom.PTAB
                    ? lr.drawWidth : lr.width);
            float extra = slot[1] - end;
            if (extra <= 0.01f) {
                continue;
            }
            if (jc.equals("center") || jc.equals("right")) {
                if (lastTab >= 0 && (ln.atoms.get(lastTab).kind == Atom.PTAB)) {
                    continue;
                }
                float sh = jc.equals("center") ? extra / 2 : extra;
                int startK = from;
                for (int k = startK; k < to; k++) {
                    ln.atoms.get(k).x += sh;
                }
            } else if (justify && (jc.equals("both") || jc.equals("distribute"))) {
                int startK = lastTab >= 0 ? lastTab + 1 : from;
                int spaces = 0;
                for (int k = startK; k < lastReal; k++) {
                    Atom a = ln.atoms.get(k);
                    if (a.kind == Atom.SPACE && !a.label) {
                        spaces += a.text.length();
                    }
                }
                if (spaces > 0) {
                    float per = extra / spaces;
                    float acc = 0;
                    for (int k = startK; k < to; k++) {
                        Atom a = ln.atoms.get(k);
                        a.x += acc;
                        if (a.kind == Atom.SPACE && !a.label && k < lastReal) {
                            float add = per * a.text.length();
                            a.drawWidth = a.width + add;
                            acc += add;
                        }
                    }
                } else {
                    int gaps = 0;
                    for (int k = startK + 1; k <= lastReal; k++) {
                        if (ln.atoms.get(k).kind != Atom.SPACE) {
                            gaps++;
                        }
                    }
                    if (gaps > 0 && (jc.equals("distribute") || hasCharBreak(ln, startK, lastReal))) {
                        float per = extra / gaps;
                        float acc = 0;
                        for (int k = startK; k < to; k++) {
                            Atom a = ln.atoms.get(k);
                            if (k > startK && a.kind != Atom.SPACE && k <= lastReal) {
                                acc += per;
                            }
                            a.x += acc;
                        }
                    }
                }
            }
        }
        // 뒤 공백 (밑줄 제외)
        int lastReal = -1;
        for (int k = 0; k < ln.atoms.size(); k++) {
            Atom a = ln.atoms.get(k);
            if (a.kind != Atom.SPACE && a.kind != Atom.BREAK) {
                lastReal = k;
            }
        }
        List<DocxModel.NoteRef> refs = null;
        for (int k = 0; k < ln.atoms.size(); k++) {
            Atom a = ln.atoms.get(k);
            boolean trailing = k > lastReal;
            switch (a.kind) {
                case Atom.TEXT:
                case Atom.SPACE:
                case Atom.FIELD: {
                    float w = a.kind == Atom.SPACE && a.drawWidth > a.width ? a.drawWidth : a.width;
                    decorate(a.rp, a.segs.isEmpty() ? a.rp.ascii : a.segs.get(0).family, a.x, w, baseline, ln, f,
                            trailing, a.kind == Atom.SPACE);
                    float bs = baseline + baselineShift(a.rp);
                    float xx = a.x;
                    float ratio = a.width > 0 ? w / a.width : 1;
                    for (Seg s : a.segs) {
                        TextOp t = textOp(s.text, xx, bs, s.width * ratio, a.rp, s.family, background);
                        if (a.kind == Atom.FIELD) {
                            t.field = a.field;
                        }
                        f.body().add(t);
                        xx += (s.width + s.gap) * ratio;
                    }
                    if (a.note != null) {
                        if (refs == null) {
                            refs = new ArrayList<DocxModel.NoteRef>();
                        }
                        refs.add(a.note);
                    }
                    break;
                }
                case Atom.TAB:
                case Atom.PTAB:
                    if (a.drawWidth > 0) {
                        if (a.leader != 0) {
                            leader(a, baseline, f, background);
                        }
                        decorate(a.rp, a.rp.ascii, a.x, a.drawWidth, baseline, ln, f, trailing, false);
                        // 글자 추출용 탭 (공백)
                        TextOp t = textOp(" ", a.x, baseline, a.drawWidth, a.rp, a.rp.ascii, background);
                        t.color = new Color(0, 0, 0, 0);
                        f.body().add(t);
                    }
                    break;
                case Atom.OBJ: {
                    float top = baseline - a.d.h + baselineShift(a.rp);
                    f.body().add(drawOp(a.d, a.x, top, f.depth));
                    break;
                }
                default:
                    break;
            }
        }
        pendingRefs = refs;
    }

    private static boolean hasCharBreak(LineBox ln, int from, int to) {
        for (int k = from; k <= to; k++) {
            if (ln.atoms.get(k).charBreak) {
                return true;
            }
        }
        return false;
    }

    /** 마지막 emitLine 에서 모은 각주 참조 */
    private List<DocxModel.NoteRef> pendingRefs;

    /** 글자 명령 생성 */
    private TextOp textOp(String text, float x, float y, float w, DocxProps.RunProps rp, String family,
            Color background) {
        TextOp t = new TextOp();
        t.loc = curLoc;
        t.text = text;
        t.x = x;
        t.y = y;
        t.width = w;
        t.size = drawSize(rp);
        t.family = family;
        t.bold = rp.bold;
        t.italic = rp.italic;
        t.color = textColor(rp, background);
        t.href = rp.href;
        t.ascent = rp.size * 0.9f;
        t.descent = rp.size * 0.25f;
        return t;
    }

    /** 자동 색: 어두운 배경이면 흰색 */
    static Color textColor(DocxProps.RunProps rp, Color background) {
        if (rp.color != null) {
            return rp.color;
        }
        Color bg = rp.shading != null ? rp.shading : rp.highlight != null ? rp.highlight : background;
        if (bg != null) {
            double lum = 0.299 * bg.getRed() + 0.587 * bg.getGreen() + 0.114 * bg.getBlue();
            if (lum < 96) {
                return Color.WHITE;
            }
        }
        return Color.BLACK;
    }

    /** 탭 채움 글자 (점선 등)를 탭 폭만큼 반복 */
    private void leader(Atom a, float baseline, Flow f, Color background) {
        String ch = String.valueOf(a.leader);
        float cw = measure(ch, a.rp, null, null);
        if (cw <= 0.1f) {
            return;
        }
        float start = a.x + cw * 0.5f;
        float end = a.x + a.drawWidth - cw * 0.5f;
        int n = (int) Math.floor((end - start) / cw);
        if (n <= 0) {
            return;
        }
        if (n > 2000) {
            n = 2000;
        }
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < n; i++) {
            sb.append(a.leader);
        }
        List<Seg> segs = new ArrayList<Seg>();
        measure(sb.toString(), a.rp, segs, null);
        float xx = end - n * cw;
        for (Seg s : segs) {
            f.body().add(textOp(s.text, xx, baseline, s.width, a.rp, s.family, background));
            xx += s.width + s.gap;
        }
    }

    /** 밑줄·취소선·형광펜·글자 음영 */
    /** 밑줄·취소선 위치는 글꼴 표 값 (Word 측정과 같음) */
    private void decorate(DocxProps.RunProps rp, String family, float x, float w, float baseline, LineBox ln, Flow f,
            boolean trailing, boolean space) {
        if (w <= 0) {
            return;
        }
        if (rp.highlight != null || rp.shading != null) {
            Color c = rp.highlight != null ? rp.highlight : rp.shading;
            if (!trailing) {
                addRect(f.under(), new RectOp(x, baseline - ln.fontAbove, w, ln.fontAbove + ln.fontBelow, c));
            }
        }
        float size = drawSize(rp);
        float bs = baseline + baselineShift(rp);
        Color c = rp.color == null ? Color.BLACK : rp.color;
        if (rp.underline != null && !trailing && !(space && "words".equals(rp.underline))) {
            Color uc = rp.underlineColor != null ? rp.underlineColor : c;
            DocFonts.Font font = firstFont(family, rp);
            float th = Math.max(0.25f, size * (font == null ? 0.05f : font.underlineThickness));
            float uy = bs + size * (font == null ? 0.1f : font.underlineTop) + th / 2;
            String u = rp.underline;
            String style = u.startsWith("dotted") || u.equals("dottedHeavy") ? "dotted"
                    : u.startsWith("dash") ? "dashed" : u.startsWith("wav") ? "wave" : "single";
            if (u.equals("thick") || u.endsWith("Heavy")) {
                th *= 2;
            }
            if (u.equals("double") || u.equals("wavyDouble")) {
                addLine(f.body(), new LineOp(x, uy, x + w, uy, th, uc, style));
                addLine(f.body(), new LineOp(x, uy + th * 2, x + w, uy + th * 2, th, uc, style));
            } else {
                addLine(f.body(), new LineOp(x, uy, x + w, uy, th, uc, style));
            }
        }
        if ((rp.strike || rp.dstrike) && !trailing) {
            DocFonts.Font font = firstFont(family, rp);
            float th = Math.max(0.25f, size * (font == null ? 0.05f : font.strikeThickness));
            float sy = bs - size * (font == null ? 0.26f : font.strikeTop) + th / 2;
            if (rp.dstrike) {
                addLine(f.body(), new LineOp(x, sy - th, x + w, sy - th, th, c, "single"));
                addLine(f.body(), new LineOp(x, sy + th, x + w, sy + th, th, c, "single"));
            } else {
                addLine(f.body(), new LineOp(x, sy, x + w, sy, th, c, "single"));
            }
        }
    }

    private DocFonts.Font firstFont(String family, DocxProps.RunProps rp) {
        DocFonts.Font[] chain = fonts.chain(family == null ? rp.ascii : family, rp.bold, rp.italic);
        return chain.length == 0 ? null : chain[0];
    }

    /** 이어지는 같은 색 사각형은 하나로 (글자마다 나눈 형광펜 사이 틈 방지) */
    private static void addRect(List<Op> list, RectOp r) {
        if (!list.isEmpty() && list.get(list.size() - 1) instanceof RectOp) {
            RectOp p = (RectOp) list.get(list.size() - 1);
            if (p.fill.equals(r.fill) && Math.abs(p.y - r.y) < 0.01f && Math.abs(p.h - r.h) < 0.01f
                    && Math.abs(p.x + p.w - r.x) < 0.5f) {
                p.w = r.x + r.w - p.x;
                return;
            }
        }
        list.add(r);
    }

    /** 이어지는 같은 모양 가로선은 하나로 (밑줄 무늬가 끊기지 않게) */
    private static void addLine(List<Op> list, LineOp l) {
        for (int k = list.size() - 1; k >= Math.max(0, list.size() - 4); k--) {
            Op o = list.get(k);
            if (!(o instanceof LineOp)) {
                continue;
            }
            LineOp p = (LineOp) o;
            if (p.y1 == p.y2 && l.y1 == l.y2 && Math.abs(p.y1 - l.y1) < 0.01f && p.color.equals(l.color)
                    && p.width == l.width && p.style.equals(l.style) && Math.abs(p.x2 - l.x1) < 0.5f) {
                p.x2 = l.x2;
                return;
            }
        }
        list.add(l);
    }

    // ================================================================== 문단

    /** 문단 배치 결과 (쪽 나눔 규칙 확인용) */
    static final class ParaInfo {
        int firstPage = -1;
        int lastPage = -1;
        final List<Integer> linePages = new ArrayList<Integer>();
        boolean startedAtTop;
        /** 쪽·단 나누기 문자로 나뉜 문단 (외톨이 줄·줄 함께 규칙 대상 아님) */
        boolean hardBreak;
    }

    private float chars(float charsVal, float pt, DocxProps.RunProps mark) {
        return Float.isNaN(charsVal) ? pt : charsVal * mark.size;
    }

    /** 단락 앞 간격 (자동이면 14pt, 줄 단위 값이면 줄당 12pt) */
    private static float before(DocxProps.ParaProps pp, DocxProps.RunProps mark) {
        if (pp.beforeAuto) {
            return 14f;
        }
        if (!Float.isNaN(pp.beforeLines)) {
            return pp.beforeLines * 12f;
        }
        return pp.before;
    }

    /** 단락 뒤 간격 (자동·줄 단위 처리는 before와 같음) */
    private static float after(DocxProps.ParaProps pp, DocxProps.RunProps mark) {
        if (pp.afterAuto) {
            return 14f;
        }
        if (!Float.isNaN(pp.afterLines)) {
            return pp.afterLines * 12f;
        }
        return pp.after;
    }

    /** 문단 테두리·음영 묶음 키 (같은 키의 이어진 문단은 테두리 하나로 묶임, 없으면 null) */
    private static String boxKey(DocxProps.ParaProps pp) {
        if (!DocxProps.visible(pp.top) && !DocxProps.visible(pp.bottom) && !DocxProps.visible(pp.left)
                && !DocxProps.visible(pp.right) && pp.shading == null) {
            return null;
        }
        StringBuilder sb = new StringBuilder();
        for (DocxProps.Border b : new DocxProps.Border[] {pp.top, pp.bottom, pp.left, pp.right, pp.between}) {
            if (DocxProps.visible(b)) {
                sb.append(b.style).append(b.width).append(b.space).append(b.color.getRGB());
            }
            sb.append('|');
        }
        sb.append(pp.shading == null ? "" : Integer.toString(pp.shading.getRGB())).append('|')
                .append(pp.indLeft).append('|').append(pp.indRight);
        return sb.toString();
    }

    /** 앞 문단의 미룬 아래 테두리 내보내기 */
    void flushBox(Flow f) {
        if (f.pendingBoxBottom != null) {
            (f.pendingBoxTarget != null ? f.pendingBoxTarget : f.body()).addAll(f.pendingBoxBottom);
            f.pendingBoxBottom = null;
            f.pendingBoxTarget = null;
        }
        f.prevBoxKey = null;
    }

    /** 문단 하나 배치. breakBefore: 이 줄 번호 앞에서 다음 쪽으로 (쪽 나눔 규칙 재시도) */
    ParaInfo paragraph(DocxModel.Para p, Flow f, int breakBefore) throws ConversionLimitException {
        String outer = curLoc;   // 글상자 안 문단처럼 배치 중에 다른 문단을 배치해도 되돌림
        curLoc = p.loc;
        try {
            return layoutParagraph(p, f, breakBefore);
        } finally {
            curLoc = outer;
        }
    }

    /** 지금 배치하는 문단의 문서 위치 (글자 명령에 붙임) */
    private String curLoc;

    private ParaInfo layoutParagraph(DocxModel.Para p, Flow f, int breakBefore) throws ConversionLimitException {
        check();
        ParaInfo info = new ParaInfo();
        DocxProps.ParaProps pp = p.pp;
        List<Atom> atoms = new ArrayList<Atom>();
        List<Atom> anchors = new ArrayList<Atom>();
        buildAtoms(p, f, atoms, anchors);
        float indL = chars(pp.leftChars, pp.indLeft, p.mark);
        float indR = chars(pp.rightChars, pp.indRight, p.mark);
        float first = chars(pp.firstLineChars, pp.firstLine, p.mark);
        // 문단 앞 간격
        boolean sameStyle = f.prevValid && pp.styleId != null && pp.styleId.equals(f.prevStyle);
        float prevAfter = sameStyle && f.prevContextual ? 0 : f.pendingAfter;
        float bef = sameStyle && pp.contextualSpacing ? 0 : before(pp, p.mark);
        if (pp.pageBreakBefore && f.paged() && !f.atTop()) {
            flushBox(f);
            f.advance(true);
            prevAfter = 0;
        }
        String key = boxKey(pp);
        boolean merged = key != null && key.equals(f.prevBoxKey);
        if (!merged) {
            flushBox(f);
        } else {
            f.pendingBoxBottom = null;
        }
        float gap;
        if (!f.atTop()) {
            gap = Math.max(prevAfter, bef);
        } else if (f.topKind == TOP_DROP) {
            gap = 0;
        } else if (f.topKind == TOP_SECTION) {
            gap = Math.max(0, bef - f.lastAfter);
        } else {
            gap = bef;
        }
        float boxTopY = f.y + (merged ? 0 : gap);    // 묶음이면 간격도 음영으로 채움
        f.y += gap;
        f.pendingAfter = 0;
        info.startedAtTop = f.atTop();
        // 위 테두리
        boolean hasBox = key != null;
        if (hasBox) {
            if (!merged && DocxProps.visible(pp.top)) {
                f.y += pp.top.width + pp.top.space;
            } else if (merged && DocxProps.visible(pp.between)) {
                f.y += pp.between.width + pp.between.space;
            }
        }
        float paraTop = f.y;
        Color background = pp.shading != null ? pp.shading : f instanceof BoxFlow ? ((BoxFlow) f).bg : null;
        List<Object> floats = null;
        int idx = 0;
        int lineNo = 0;
        boolean markLine = false;
        boolean endedByBreak = false;
        float[] next = new float[1];
        List<Object[]> segments = new ArrayList<Object[]>();   // {under, underIdx, body, top, bottom, pageIndex}
        int guard = 0;
        while (true) {
            if (++guard > 200000) {
                break;
            }
            if (idx >= atoms.size() && lineNo > 0 && !markLine) {
                break;
            }
            markLine = false;
            float lineTop = f.y;
            if (floats == null) {
                floats = placeFloats(anchors, f, lineTop, f.x + indL + first);
            }
            if (lineNo > 0 && lineNo == breakBefore && f.paged() && !f.atTop()) {
                f.advance(true);
                breakBefore = -1;
                continue;
            }
            float startX = f.x + indL + (lineNo == 0 ? first : 0);
            float endX = f.x + f.w - indR;
            if (endX - startX < 1) {
                endX = startX + 1;
            }
            float[] est = lineMetric(p.mark);
            float estH = est[0] + est[1];
            List<float[]> sl = slots(f, startX, endX, lineTop, estH, next);
            if (sl.isEmpty()) {
                if (!Float.isNaN(next[0]) && next[0] > f.y) {
                    f.y = next[0];
                    if (f.paged() && f.y > f.limit()) {
                        if (lineNo == 0 && floats != null) {
                            undoFloats(floats, f);
                            floats = null;
                        }
                        f.advance(false);
                    }
                    continue;
                }
                sl.add(new float[] {startX, endX});
            }
            LineBox ln = fill(atoms, idx, sl, f, pp, indL, first, lineNo == 0);
            if (ln.end == idx && ln.atoms.isEmpty() && idx < atoms.size()) {
                // 아무것도 못 넣음 (구간이 좁음): 아래로
                if (!Float.isNaN(next[0]) && next[0] > f.y) {
                    f.y = next[0];
                    continue;
                }
                ln = fill(atoms, idx, java.util.Collections.singletonList(new float[] {startX, endX}), f, pp, indL,
                        first, lineNo == 0);
            }
            boolean last = ln.end >= atoms.size() && !(ln.brk && (ln.brkKind == DocxModel.Break.PAGE
                    || ln.brkKind == DocxModel.Break.COLUMN));
            metrics(ln, p, last);
            float[] lh = lineHeight(ln, pp, gridPitch(f));
            float h = lh[0];
            if (f.paged() && lineTop + h > f.limit() + 0.01f && !f.atTop()) {
                if (lineNo == 0 && floats != null) {
                    undoFloats(floats, f);
                    floats = null;
                }
                f.advance(false);
                continue;
            }
            // 각주 자리
            List<DocxModel.NoteRef> refs = refsOf(ln);
            if (f.paged() && refs != null && !f.atTop()) {
                float need = f.notesNeeded(refs);
                if (lineTop + h > f.limit() - need + 0.01f) {
                    if (lineNo == 0 && floats != null) {
                        undoFloats(floats, f);
                        floats = null;
                    }
                    f.advance(false);
                    continue;
                }
            }
            // 장식 구간
            Object[] seg = segments.isEmpty() ? null : segments.get(segments.size() - 1);
            if (hasBox && (seg == null || (Integer) seg[5] != f.pageIndex() || seg[0] != f.under())) {
                seg = new Object[] {f.under(), f.under().size(), f.body(), lineTop, lineTop, f.pageIndex()};
                if (segments.isEmpty()) {
                    seg[3] = boxTopY;
                }
                segments.add(seg);
            }
            boolean justify = !last ? !ln.brk || ln.brkKind != DocxModel.Break.LINE : pp.jc.equals("distribute");
            emitLine(ln, lineTop, lineTop + lh[1], f, justify, pp.jc, background);
            f.y = lineTop + h;
            if (seg != null) {
                seg[4] = f.y;
            }
            f.committed(lineTop, f.y);
            if (refs != null) {
                f.notes(refs);
            }
            info.linePages.add(f.pageIndex());
            if (info.firstPage < 0) {
                info.firstPage = f.pageIndex();
            }
            info.lastPage = f.pageIndex();
            idx = ln.end;
            lineNo++;
            if (ln.brk && (ln.brkKind == DocxModel.Break.PAGE || ln.brkKind == DocxModel.Break.COLUMN)) {
                info.hardBreak = true;
                endedByBreak = idx >= atoms.size() && !doc.splitPgBreakAndParaMark;
                if (f.paged()) {
                    flushBox(f);
                    f.advance(ln.brkKind == DocxModel.Break.PAGE);
                    f.topKind = TOP_KEEP;   // 쪽 나누기 문자 뒤: 앞 간격 유지 (suppressSpBfAfterPgBrk 기본값 꺼짐)
                }
                if (idx >= atoms.size() && doc.splitPgBreakAndParaMark) {
                    markLine = true;   // 호환 설정이 있을 때만 문단 기호가 다음 쪽 첫 줄 (없으면 나누기와 같은 줄)
                }
            }
        }
        // 아래 테두리·음영
        if (hasBox) {
            boolean bottom = DocxProps.visible(pp.bottom);
            if (bottom) {
                f.y += pp.bottom.space + pp.bottom.width;
            }
            for (int si = 0; si < segments.size(); si++) {
                Object[] sg = segments.get(si);
                @SuppressWarnings("unchecked")
                List<Op> under = (List<Op>) sg[0];
                @SuppressWarnings("unchecked")
                List<Op> body = (List<Op>) sg[2];
                float top = (Float) sg[3];
                float bot = si == segments.size() - 1 ? f.y : (Float) sg[4];
                float l = f.x + Math.min(indL, indL + first);
                float r = f.x + f.w - indR;
                if (DocxProps.visible(pp.left)) {
                    l -= pp.left.space + pp.left.width;
                }
                if (DocxProps.visible(pp.right)) {
                    r += pp.right.space + pp.right.width;
                }
                if (pp.shading != null) {
                    under.add(Math.min((Integer) sg[1], under.size()), new RectOp(l, top, r - l, bot - top, pp.shading));
                }
                if (DocxProps.visible(pp.left)) {
                    body.add(borderLine(pp.left, l + pp.left.width / 2, top, l + pp.left.width / 2, bot));
                }
                if (DocxProps.visible(pp.right)) {
                    body.add(borderLine(pp.right, r - pp.right.width / 2, top, r - pp.right.width / 2, bot));
                }
                if (si == 0 && !merged && DocxProps.visible(pp.top)) {
                    body.add(borderLine(pp.top, l, top + pp.top.width / 2, r, top + pp.top.width / 2));
                }
                if (si == 0 && merged && DocxProps.visible(pp.between)) {
                    body.add(borderLine(pp.between, l, top + pp.between.width / 2, r, top + pp.between.width / 2));
                }
                if (si == segments.size() - 1 && bottom) {
                    List<Op> pend = new ArrayList<Op>();
                    pend.add(borderLine(pp.bottom, l, bot - pp.bottom.width / 2, r, bot - pp.bottom.width / 2));
                    f.pendingBoxBottom = pend;
                    f.pendingBoxTarget = body;
                }
            }
            f.prevBoxKey = key;
        } else {
            f.prevBoxKey = null;
        }
        // 쪽·단 나누기로 끝난 문단: 뒤 간격은 앞 쪽에 남음 (다음 쪽 첫 표·문단 위에 더하지 않음, Word 측정)
        f.pendingAfter = endedByBreak && f.paged() ? 0 : after(pp, p.mark);
        f.lastAfter = f.pendingAfter;
        f.prevStyle = pp.styleId;
        f.prevContextual = pp.contextualSpacing;
        f.prevValid = true;
        return info;
    }

    /** 줄 안의 각주 참조들 (없으면 null) */
    private List<DocxModel.NoteRef> refsOf(LineBox ln) {
        List<DocxModel.NoteRef> r = null;
        for (Atom a : ln.atoms) {
            if (a.note != null) {
                if (r == null) {
                    r = new ArrayList<DocxModel.NoteRef>();
                }
                r.add(a.note);
            }
        }
        return r;
    }

    float gridPitch(Flow f) {
        return f instanceof PageFlow ? ((PageFlow) f).gridPitch : 0;
    }

    static LineOp borderLine(DocxProps.Border b, float x1, float y1, float x2, float y2) {
        return new LineOp(x1, y1, x2, y2, b.total(), b.color, b.style);
    }

    /** 상자 흐름에 블록들 배치 */
    void blocks(List<DocxModel.Block> blocks, Flow f) throws ConversionLimitException {
        for (DocxModel.Block b : blocks) {
            if (b instanceof DocxModel.Para) {
                paragraph((DocxModel.Para) b, f, -1);
            } else if (b instanceof DocxModel.Table) {
                table((DocxModel.Table) b, f);
            }
        }
        flushBox(f);
    }

    // ================================================================== 표

    /** 셀 하나의 배치 내용 */
    private final class CellBox {
        DocxModel.Cell cell;
        DocxProps.CellProps cp;
        float x;
        float w;
        float mt;
        float mb;
        List<Slice> slices;
        float end;           // 내용 전체 높이
        int next;
        int lastRow;
        float regionTop = Float.NaN;
        boolean drawnTop;

        float remaining() {
            if (next >= slices.size()) {
                return next == 0 ? end : 0;
            }
            return next == 0 ? end : end - slices.get(next).top;
        }
    }

    /** 표 격자 열 너비 (격자가 없으면 셀 수로 만들고, 표 너비·셀 너비로 채움) */
    private float[] widths(DocxModel.Table t, Flow f) {
        int n = t.grid.length;
        if (n == 0) {
            int cols = 1;
            for (DocxModel.Row r : t.rows) {
                int c = r.gridBefore + r.gridAfter;
                for (DocxModel.Cell cell : r.cells) {
                    c += cell.span;
                }
                cols = Math.max(cols, c);
            }
            n = cols;
            t.grid = new float[n];
            java.util.Arrays.fill(t.grid, Float.NaN);
        }
        float[] w = new float[n];
        float known = 0;
        int unknown = 0;
        for (int i = 0; i < n; i++) {
            if (Float.isNaN(t.grid[i]) || t.grid[i] <= 0) {
                unknown++;
            } else {
                known += t.grid[i];
            }
        }
        float total = !Float.isNaN(t.tp.width) ? t.tp.width
                : !Float.isNaN(t.tp.widthPct) ? f.w * t.tp.widthPct : Math.max(known, f.w);
        float fill = unknown == 0 ? 0 : Math.max(10f, (total - known) / unknown);
        for (int i = 0; i < n; i++) {
            w[i] = Float.isNaN(t.grid[i]) || t.grid[i] <= 0 ? (known == 0 ? total / n : fill) : t.grid[i];
        }
        return w;
    }

    /** 셀 여백: 셀 값 → 표 값 → 기본값 */
    private float margin(float cell, float table, float def) {
        if (!Float.isNaN(cell)) {
            return cell;
        }
        if (!Float.isNaN(table)) {
            return table;
        }
        return def;
    }

    /** 바로 위 행에서 같은 열을 덮는 셀의 아래 테두리 (없으면 null) */
    private static DocxProps.Border aboveBorder(DocxModel.Table t, int r, DocxModel.Cell c) {
        if (r <= 0 || r - 1 >= t.rows.size()) {
            return null;
        }
        for (DocxModel.Cell a : t.rows.get(r - 1).cells) {
            if (a.col <= c.col && c.col < a.col + Math.max(1, a.span)) {
                return DocxProps.visible(a.cp.bottom) ? a.cp.bottom : null;
            }
        }
        return null;
    }

    /** 셀 내용을 셀 폭으로 배치해 줄 조각(Slice) 목록으로 */
    private CellBox layoutCell(DocxModel.Table t, int r, DocxModel.Cell c, float[] colX, float[] colW, float x0,
            Flow f)
            throws ConversionLimitException {
        CellBox cb = new CellBox();
        cb.cell = c;
        cb.cp = c.cp;
        int last = Math.min(colX.length - 1, c.col + c.span - 1);
        int firstCol = Math.min(colX.length - 1, Math.max(0, c.col));
        cb.x = x0 + colX[firstCol];
        cb.w = colX[last] + colW[last] - colX[firstCol];
        float ml = margin(c.cp.marLeft, t.tp.marLeft, 5.4f);
        float mr = margin(c.cp.marRight, t.tp.marRight, 5.4f);
        cb.mt = margin(c.cp.marTop, t.tp.marTop, 0);
        cb.mb = margin(c.cp.marBottom, t.tp.marBottom, 0);
        // Word: 위 테두리 두께만큼 행이 높아지고 내용이 아래로 (측정: 0.5pt 선 → 행 27.0 → 27.5pt)
        // 위 행 아래 테두리와 이 셀 위 테두리 중 두꺼운 쪽이 이 행 자리를 차지
        float bt = DocxProps.visible(c.cp.top) ? c.cp.top.total() : 0;
        DocxProps.Border above = aboveBorder(t, r, c);
        if (above != null) {
            bt = Math.max(bt, above.total());
        }
        cb.mt += bt;
        BoxFlow bf = new BoxFlow(cb.x + ml, 0, cb.w - ml - mr, f.depth + 1);
        bf.bg = c.cp.shading;
        if (f.depth < 10) {
            blocks(cellBlocks(c.blocks), bf);
        }
        bf.finish();
        cb.slices = bf.slices;
        cb.end = bf.height();
        return cb;
    }

    /** 표 배치 */
    void table(DocxModel.Table t, Flow f) throws ConversionLimitException {
        check();
        flushBox(f);
        f.y += f.pendingAfter;
        f.pendingAfter = 0;
        f.prevValid = false;
        f.prevBoxKey = null;
        if (t.rows.isEmpty()) {
            return;
        }
        float[] colW = widths(t, f);
        int n = colW.length;
        float[] colX = new float[n];
        float tableW = 0;
        for (int i = 0; i < n; i++) {
            colX[i] = tableW;
            tableW += colW[i];
        }
        float x0 = f.x + t.tp.ind;
        if ("center".equals(t.tp.jc)) {
            x0 = f.x + (f.w - tableW) / 2;
        } else if ("right".equals(t.tp.jc)) {
            x0 = f.x + f.w - tableW;
        } else if (doc.compatMode < 15) {
            DocxModel.Cell fc = t.rows.get(0).cells.isEmpty() ? null : t.rows.get(0).cells.get(0);
            x0 -= margin(fc == null ? Float.NaN : fc.cp.marLeft, t.tp.marLeft, 5.4f);
        }
        int headerRows = 0;
        while (headerRows < t.rows.size() && t.rows.get(headerRows).header) {
            headerRows++;
        }
        if (headerRows == t.rows.size()) {
            headerRows = 0;   // 모두 제목 행이면 반복하지 않음
        }
        Map<DocxModel.Cell, CellBox> merges = new HashMap<DocxModel.Cell, CellBox>();
        List<CellBox> rowBoxes = null;
        boolean fresh = true;
        int bodyRowsOnPage = 0;
        int r = 0;
        int guard = 0;
        while (r < t.rows.size()) {
            if (++guard > 1000000) {
                break;
            }
            check();
            DocxModel.Row row = t.rows.get(r);
            if (fresh) {
                rowBoxes = new ArrayList<CellBox>();
                for (DocxModel.Cell c : row.cells) {
                    if (c.vMerge == 2) {
                        continue;
                    }
                    CellBox cb = layoutCell(t, r, c, colX, colW, x0, f);
                    cb.lastRow = r + (c.vMerge == 1 ? c.rowSpan - 1 : 0);
                    if (cb.lastRow > r) {
                        merges.put(c, cb);
                    } else {
                        rowBoxes.add(cb);
                    }
                }
            }
            float rowTop = f.y;
            for (CellBox m : merges.values()) {
                if (Float.isNaN(m.regionTop)) {
                    m.regionTop = rowTop;
                }
            }
            float need = 0;
            for (CellBox cb : rowBoxes) {
                need = Math.max(need, cb.mt + cb.remaining() + cb.mb);
            }
            for (CellBox m : merges.values()) {
                if (m.lastRow == r) {
                    need = Math.max(need, m.mt + m.remaining() + m.mb - (rowTop - m.regionTop));
                }
            }
            if (fresh) {
                need = Math.max(need, row.height);
            }
            if (row.exact) {
                need = row.height;
            }
            float avail = f.paged() ? f.limit() - rowTop : Float.MAX_VALUE;
            boolean atTop = f.atTop() || bodyRowsOnPage == 0 && f.paged() && r >= headerRows && rowTop <= pageTopAfterHeaders + 0.01f;
            if (need <= avail + 0.01f || !f.paged()) {
                placeRow(t, r, rowBoxes, merges, rowTop, need, f, true, row.exact);
                f.y = rowTop + need;
                f.committed(rowTop, f.y);
                if (r >= headerRows) {
                    bodyRowsOnPage++;
                }
                r++;
                fresh = true;
                continue;
            }
            boolean canSplit = !row.cantSplit && !row.exact;
            if (canSplit && allFit(rowBoxes, merges, r, rowTop, rowTop + avail)) {
                // 내용은 모두 들어가고 마지막 문단 뒤 간격·최소 높이만 넘침: 행을 이 쪽에서 끝냄
                // (나누면 다음 쪽에 빈 행 조각과 반복 제목 행만 남음)
                float h = Math.max(avail, 1f);
                placeRow(t, r, rowBoxes, merges, rowTop, h, f, true, false);
                f.y = rowTop + h;
                f.committed(rowTop, f.y);
                if (r >= headerRows) {
                    bodyRowsOnPage++;
                }
                r++;
                fresh = true;
                continue;
            }
            boolean anyFits = false;
            if (canSplit) {
                for (CellBox cb : rowBoxes) {
                    if (fitsCount(cb, rowTop + cb.mt, rowTop + avail - cb.mb) > 0) {
                        anyFits = true;
                    }
                }
                for (CellBox m : merges.values()) {
                    if (fitsCount(m, m.regionTop + m.mt, rowTop + avail - m.mb) > 0) {
                        anyFits = true;
                    }
                }
            }
            if ((!canSplit || !anyFits) && !atTop) {
                closeRegions(merges, rowTop, f);
                f.advance(false);
                pageTopAfterHeaders = repeatHeaders(t, headerRows, r, colX, colW, x0, f);
                for (CellBox m : merges.values()) {
                    m.regionTop = Float.NaN;
                }
                bodyRowsOnPage = 0;
                continue;
            }
            if (!canSplit || !anyFits) {
                // 쪽보다 큰 행: 넘치더라도 놓음 (나눌 수 있으면 첫 조각만)
                if (canSplit) {
                    float h = Math.max(avail, 1f);
                    placeRow(t, r, rowBoxes, merges, rowTop, h, f, false, false);
                    forceOne(rowBoxes, merges, rowTop, f);
                    f.y = rowTop + h;
                    f.committed(rowTop, f.y);
                    closeRegions(merges, f.y, f);
                    f.advance(false);
                    pageTopAfterHeaders = repeatHeaders(t, headerRows, r, colX, colW, x0, f);
                    for (CellBox m : merges.values()) {
                        m.regionTop = Float.NaN;
                    }
                    bodyRowsOnPage = 0;
                    fresh = false;
                    continue;
                }
                placeRow(t, r, rowBoxes, merges, rowTop, need, f, true, row.exact);
                f.y = rowTop + need;
                f.committed(rowTop, f.y);
                bodyRowsOnPage++;
                r++;
                fresh = true;
                continue;
            }
            // 행 나누기: 이 쪽 조각은 들어간 줄까지만 (Word 는 쪽 끝까지 늘리지 않음, Word 측정)
            float h = splitHeight(rowBoxes, merges, rowTop, avail);
            placeRow(t, r, rowBoxes, merges, rowTop, h, f, false, false);
            f.y = rowTop + h;
            f.committed(rowTop, f.y);
            closeRegions(merges, f.y, f);
            f.advance(false);
            pageTopAfterHeaders = repeatHeaders(t, headerRows, r, colX, colW, x0, f);
            for (CellBox m : merges.values()) {
                m.regionTop = Float.NaN;
            }
            bodyRowsOnPage = 0;
            fresh = false;
        }
        f.y += lastBottomBorder;
        lastBottomBorder = 0;
        f.lastAfter = 0;
        f.prevValid = false;
    }

    /** 제목 행 반복 뒤 본문 행이 시작하는 y */
    private float pageTopAfterHeaders = Float.NaN;

    /** 표가 다음 쪽으로 이어질 때 머리글 행 반복 (반복 후 y) */
    private float repeatHeaders(DocxModel.Table t, int headerRows, int r, float[] colX, float[] colW, float x0, Flow f)
            throws ConversionLimitException {
        if (headerRows == 0 || r < headerRows) {
            return f.y;
        }
        for (int hr = 0; hr < headerRows; hr++) {
            DocxModel.Row row = t.rows.get(hr);
            List<CellBox> boxes = new ArrayList<CellBox>();
            for (DocxModel.Cell c : row.cells) {
                if (c.vMerge == 2) {
                    continue;
                }
                boxes.add(layoutCell(t, hr, c, colX, colW, x0, f));
            }
            float need = row.height;
            for (CellBox cb : boxes) {
                need = Math.max(need, cb.mt + cb.remaining() + cb.mb);
            }
            if (row.exact) {
                need = row.height;
            }
            float top = f.y;
            placeRow(t, hr, boxes, new HashMap<DocxModel.Cell, CellBox>(), top, need, f, true, row.exact);
            f.y = top + need;
            f.committed(top, f.y);
        }
        return f.y;
    }

    /**
     * 칸 끝의 안쪽 표 뒤 빈 문단: Word 2013 이후(호환 모드 15)는 높이 없이 숨김 (행 높이 = 안쪽 표 높이, Word 측정).
     * 이전 호환 모드는 빈 줄로 보임.
     */
    private List<DocxModel.Block> cellBlocks(List<DocxModel.Block> blocks) {
        int n = blocks.size();
        if (doc.compatMode < 15 || n < 2 || !(blocks.get(n - 2) instanceof DocxModel.Table)
                || !(blocks.get(n - 1) instanceof DocxModel.Para)) {
            return blocks;
        }
        DocxModel.Para last = (DocxModel.Para) blocks.get(n - 1);
        if (!last.items.isEmpty() || last.numText != null) {
            return blocks;
        }
        return blocks.subList(0, n - 1);
    }

    /** 나뉘는 행의 이 쪽 조각 높이: 칸마다 들어가는 조각까지의 높이 중 최대 (avail 이하) */
    private static float splitHeight(List<CellBox> boxes, Map<DocxModel.Cell, CellBox> merges, float rowTop,
            float avail) {
        float h = 0;
        for (CellBox cb : boxes) {
            h = Math.max(h, cb.mt + placedHeight(cb, rowTop + cb.mt, rowTop + avail - cb.mb) + cb.mb);
        }
        for (CellBox m : merges.values()) {
            float top = Float.isNaN(m.regionTop) ? rowTop : m.regionTop;
            float used = placedHeight(m, top + m.mt, rowTop + avail - m.mb);
            if (used > 0) {
                h = Math.max(h, top + m.mt + used + m.mb - rowTop);
            }
        }
        return h <= 0 ? avail : Math.min(avail, h);
    }

    /** limit 안에 들어가는 조각들의 높이 */
    private static float placedHeight(CellBox cb, float contentTop, float limit) {
        int k = fitsCount(cb, contentTop, limit);
        if (k == 0) {
            return 0;
        }
        float base = cb.next == 0 ? 0 : cb.slices.get(cb.next).top;
        return cb.slices.get(cb.next + k - 1).bottom - base;
    }

    /** 이 행에서 끝나는 모든 칸의 남은 내용이 limit 안에 들어가는지 */
    private static boolean allFit(List<CellBox> boxes, Map<DocxModel.Cell, CellBox> merges, int r, float rowTop,
            float limit) {
        for (CellBox cb : boxes) {
            if (fitsCount(cb, rowTop + cb.mt, limit - cb.mb) < cb.slices.size() - cb.next) {
                return false;
            }
        }
        for (CellBox m : merges.values()) {
            if (m.lastRow != r) {
                return false;
            }
            float top = Float.isNaN(m.regionTop) ? rowTop : m.regionTop;
            if (fitsCount(m, top + m.mt, limit - m.mb) < m.slices.size() - m.next) {
                return false;
            }
        }
        return true;
    }

    /** 위치 limit 안에 들어가는 조각 수 */
    private static int fitsCount(CellBox cb, float contentTop, float limit) {
        if (cb.next >= cb.slices.size()) {
            return 0;
        }
        float base = cb.next == 0 ? 0 : cb.slices.get(cb.next).top;
        int n = 0;
        for (int k = cb.next; k < cb.slices.size(); k++) {
            float bottom = contentTop + cb.slices.get(k).bottom - base;
            if (bottom > limit + 0.01f) {
                break;
            }
            n++;
        }
        return n;
    }

    /** 조각 놓기: contentTop 에 맞춰 이동해 쪽 목록에 추가 */
    private void placeSlices(CellBox cb, float contentTop, int count, Flow f) {
        // 앞 쪽에서 내용을 다 놓은 칸 (같은 행의 다른 칸만 다음 쪽으로 이어짐)
        if (count <= 0 || cb.next >= cb.slices.size()) {
            return;
        }
        float base = cb.next == 0 ? 0 : cb.slices.get(cb.next).top;
        float dy = contentTop - base;
        for (int k = 0; k < count && cb.next < cb.slices.size(); k++) {
            Slice s = cb.slices.get(cb.next++);
            s.shift(dy);
            f.under().addAll(s.under);
            f.body().addAll(s.body);
            f.over().addAll(s.over);
            if (!s.notes.isEmpty()) {
                try {
                    f.notes(s.notes);
                } catch (ConversionLimitException e) {
                    throw new IllegalStateException(e);
                }
            }
        }
    }

    /** 빈 쪽에서도 한 줄도 안 들어가면 셀 하나에서 한 조각을 강제로 놓음 (무한 반복 방지) */
    private void forceOne(List<CellBox> boxes, Map<DocxModel.Cell, CellBox> merges, float rowTop, Flow f) {
        boolean placed = false;
        for (CellBox cb : boxes) {
            if (cb.next < cb.slices.size() && !placed) {
                placeSlices(cb, rowTop + cb.mt, 1, f);
                placed = true;
            }
        }
    }

    /** 행 배치 (whole: 행 전체가 들어감, clip: 정확한 높이로 자름) */
    private void placeRow(DocxModel.Table t, int r, List<CellBox> boxes, Map<DocxModel.Cell, CellBox> merges,
            float top, float h, Flow f, boolean whole, boolean clip) {
        float bottom = top + h;
        lastBottomBorder = 0;
        // 음영
        for (CellBox cb : boxes) {
            if (cb.cp.shading != null) {
                f.under().add(new RectOp(cb.x, top, cb.w, h, cb.cp.shading));
            }
        }
        // 내용
        for (CellBox cb : boxes) {
            float contentTop = top + cb.mt;
            int count = fitsCount(cb, contentTop, bottom - cb.mb);
            // 나뉜 행이라도 남은 내용이 이 쪽에 다 들어가는 칸은 조각 안에서 세로 맞춤 (Word 측정)
            if (whole || count > 0 && count == cb.slices.size() - cb.next) {
                count = cb.slices.size() - cb.next;
                float room = h - cb.mt - cb.mb;
                float rem = cb.remaining();
                if ("center".equals(cb.cp.vAlign) && rem < room) {
                    contentTop += (room - rem) / 2;
                } else if ("bottom".equals(cb.cp.vAlign) && rem < room) {
                    contentTop += room - rem;
                }
            }
            if (clip) {
                f.body().add(new ClipOp(true, cb.x, top, cb.w, h));
                f.under().add(new ClipOp(true, cb.x, top, cb.w, h));
            }
            placeSlices(cb, contentTop, count, f);
            if (clip) {
                f.body().add(new ClipOp(false, 0, 0, 0, 0));
                f.under().add(new ClipOp(false, 0, 0, 0, 0));
            }
        }
        // 테두리
        for (CellBox cb : boxes) {
            cellBorders(cb.cp, cb.cp, cb.x, top, cb.w, h, f);
        }
        // 이 행에서 끝나는 병합 영역
        List<DocxModel.Cell> done = new ArrayList<DocxModel.Cell>();
        for (Map.Entry<DocxModel.Cell, CellBox> e : merges.entrySet()) {
            CellBox m = e.getValue();
            if (m.lastRow == r) {
                drawRegion(m, bottom, f, true);
                done.add(e.getKey());
            }
        }
        for (DocxModel.Cell c : done) {
            merges.remove(c);
        }
    }

    /** 쪽 끝에서 병합 영역 마무리 (남은 내용은 다음 쪽) */
    private void closeRegions(Map<DocxModel.Cell, CellBox> merges, float bottom, Flow f) {
        for (CellBox m : merges.values()) {
            if (!Float.isNaN(m.regionTop) && bottom > m.regionTop) {
                drawRegion(m, bottom, f, false);
            }
        }
    }

    /** 병합 셀의 이 쪽 부분: 음영과 들어가는 조각 */
    private void drawRegion(CellBox m, float bottom, Flow f, boolean end) {
        float top = Float.isNaN(m.regionTop) ? bottom : m.regionTop;
        float h = bottom - top;
        if (m.cp.shading != null && h > 0) {
            f.under().add(new RectOp(m.x, top, m.w, h, m.cp.shading));
        }
        float contentTop = top + m.mt;
        int count = end ? m.slices.size() - m.next : fitsCount(m, contentTop, bottom - m.mb);
        if (end && m.next == 0) {
            float room = h - m.mt - m.mb;
            float rem = m.remaining();
            if ("center".equals(m.cp.vAlign) && rem < room) {
                contentTop += (room - rem) / 2;
            } else if ("bottom".equals(m.cp.vAlign) && rem < room) {
                contentTop += room - rem;
            }
        }
        placeSlices(m, contentTop, count, f);
        cellBorders(m.cp, m.cp, m.x, top, m.w, h, f);
        m.regionTop = Float.NaN;
    }

    /** 마지막으로 놓은 행의 아래 테두리 두께 (표 끝에서 높이에 더함) */
    private float lastBottomBorder;

    /** 셀 테두리 (cp2: 이웃 셀과 겹치는 변의 상대 속성) */
    private void cellBorders(DocxProps.CellProps cp, DocxProps.CellProps cp2, float x, float y, float w, float h,
            Flow f) {
        // 가로 테두리는 행 안쪽 위 (두께만큼 차지), 아래 테두리는 다음 행(또는 표 아래) 자리
        float top = DocxProps.visible(cp.top) ? cp.top.total() / 2 : 0;
        float bot = DocxProps.visible(cp2.bottom) ? cp2.bottom.total() / 2 : 0;
        if (DocxProps.visible(cp.top)) {
            f.body().add(borderLine(cp.top, x, y + top, x + w, y + top));
        }
        if (DocxProps.visible(cp2.bottom)) {
            f.body().add(borderLine(cp2.bottom, x, y + h + bot, x + w, y + h + bot));
            lastBottomBorder = Math.max(lastBottomBorder, bot * 2);
        }
        if (DocxProps.visible(cp.left)) {
            f.body().add(borderLine(cp.left, x, y, x, y + h + bot * 2));
        }
        if (DocxProps.visible(cp.right)) {
            f.body().add(borderLine(cp.right, x + w, y, x + w, y + h + bot * 2));
        }
        if (DocxProps.visible(cp.tl2br)) {
            f.body().add(borderLine(cp.tl2br, x, y, x + w, y + h));
        }
        if (DocxProps.visible(cp.tr2bl)) {
            f.body().add(borderLine(cp.tr2bl, x + w, y, x, y + h));
        }
    }

    // ================================================================== 쪽 흐름

    /** 각주 구분선 위아래 높이 (본문과 각주 사이) */
    private float separatorH = -1;

    /** 구분선 문단 안에서 선의 위치 (문단 위에서) */
    private float separatorLine;

    /**
     * 각주 구분선 문단 높이: 기본 문단 스타일 줄 높이(줄 간격 포함, 뒤 간격 0).
     * 선은 취소선 자리 (기준선보다 글자 크기의 약 0.25 위, Word 측정: 11pt 맑은 고딕 2.73pt 위)
     */
    private float separatorHeight() {
        if (separatorH < 0) {
            DocxProps.RunProps rp = doc.styles.paragraphRun(null, null);
            doc.styles.finishFonts(rp);
            DocxProps.ParaProps pp = doc.styles.paragraph(null, null);
            LineBox ln = new LineBox();
            float[] m = lineMetric(rp);
            ln.above = m[0];
            ln.below = m[1];
            ln.fontAbove = m[0];
            ln.fontBelow = m[1];
            float[] lh = lineHeight(ln, pp, 0);
            separatorH = lh[0];
            separatorLine = Math.max(0, lh[1] - rp.size * 0.25f);
        }
        return separatorH;
    }

    /** 본문 흐름: 쪽·단 넘김, 각주 공간, 머리글·바닥글 */
    final class PageFlow extends Flow {
        Page page;
        DocxModel.Section sec;
        int col;
        float colTop;
        float gridPitch;
        boolean placed;      // 현재 단에 무엇이든 놓음
        boolean secPlaced;   // 현재 구역에서 무엇이든 놓음

        @Override
        boolean paged() {
            return true;
        }

        @Override
        float limit() {
            float notes = page.notesH > 0 ? page.notesH + separatorHeight() : 0;
            return page.bodyBottom - notes;
        }

        @Override
        boolean atTop() {
            return !placed;
        }

        /** 다음 단으로, 마지막 단이거나 newPage면 새 쪽으로 */
        @Override
        void advance(boolean newPage) throws ConversionLimitException {
            flushBox(this);
            if (!newPage && col + 1 < sec.cols) {
                col++;
                setColumn();
                y = colTop;
            } else {
                newPage(sec, false);
            }
            pendingAfter = 0;
            placed = false;
            topKind = TOP_DROP;
        }

        /** 현재 단의 x·폭 (단 너비 지정이 있으면 그것, 없으면 균등) */
        void setColumn() {
            float textW = sec.pageW - sec.left - sec.right;
            if (sec.cols <= 1) {
                x = sec.left;
                w = textW;
                return;
            }
            if (sec.colWidths != null && sec.colWidths.length == sec.cols) {
                float xx = sec.left;
                for (int i = 0; i < col; i++) {
                    xx += sec.colWidths[i] + sec.colSpaces[i];
                }
                x = xx;
                w = sec.colWidths[col];
            } else {
                float cw = (textW - sec.colSpace * (sec.cols - 1)) / sec.cols;
                x = sec.left + col * (cw + sec.colSpace);
                w = Math.max(10, cw);
            }
        }

        @Override
        List<Op> under() {
            return page.under;
        }

        @Override
        List<Op> body() {
            return page.body;
        }

        @Override
        List<Op> over() {
            return page.over;
        }

        @Override
        List<Excl> excl() {
            return page.excl;
        }

        @Override
        void committed(float top, float bottom) {
            placed = true;
            secPlaced = true;
            page.contentBottom = Math.max(page.contentBottom, bottom);
        }

        /** 이 쪽에 각주 추가 */
        @Override
        void notes(List<DocxModel.NoteRef> refs) throws ConversionLimitException {
            for (DocxModel.NoteRef r : refs) {
                if (r.endnote) {
                    if (!queued.contains(r)) {
                        queued.add(r);
                    }
                    continue;
                }
                List<DocxModel.Block> blocks = doc.footnotes.get(r.id);
                if (blocks == null) {
                    continue;
                }
                int n = noteNumberOf(r);
                page.notes.add(blocks);
                page.noteNumbers.add(n);
                page.noteEndnote.add(Boolean.FALSE);
                page.notesH += noteHeight(blocks, n, w);
            }
        }

        /** 각주들을 넣는 데 필요한 높이 (미주 제외) */
        @Override
        float notesNeeded(List<DocxModel.NoteRef> refs) throws ConversionLimitException {
            float need = 0;
            for (DocxModel.NoteRef r : refs) {
                if (r.endnote) {
                    continue;
                }
                List<DocxModel.Block> blocks = doc.footnotes.get(r.id);
                if (blocks != null) {
                    need += noteHeight(blocks, noteNumberOf(r), w);
                }
            }
            if (need > 0 && page.notesH == 0) {
                need += separatorHeight();
            }
            return need;
        }

        @Override
        float[] geometry() {
            return new float[] {page.w, page.h, sec.left, sec.right, page.bodyTop, page.h - page.bodyBottom};
        }

        @Override
        String fieldText(DocxModel.Field f) {
            return DocxLayout.this.fieldText(f, page);
        }

        @Override
        int pageIndex() {
            return (pages.size() - 1) * 64 + col;
        }
    }

    /** 미주 (문서 끝에 놓음) */
    private final List<DocxModel.NoteRef> queued = new ArrayList<DocxModel.NoteRef>();

    private final Map<List<DocxModel.Block>, Float> noteHeights = new IdentityHashMap<List<DocxModel.Block>, Float>();

    /** 각주 내용 높이 (캐시) */
    private float noteHeight(List<DocxModel.Block> blocks, int n, float w) throws ConversionLimitException {
        Float h = noteHeights.get(blocks);
        if (h == null) {
            BoxFlow bf = new BoxFlow(0, 0, w, 1);
            String saved = currentNoteMark;
            currentNoteMark = noteText(n, false);
            try {
                blocks(blocks, bf);
            } finally {
                currentNoteMark = saved;
            }
            bf.finish();
            h = bf.height();
            noteHeights.put(blocks, h);
        }
        return h;
    }

    private PageFlow flow;
    private int pageNumber;

    /** 현재 쪽 가운데에서 시작한 연속 구역 */
    private DocxModel.Section continuousSection;

    /** 새 쪽 만들기 */
    private void newPage(DocxModel.Section sec, boolean sectionStart) throws ConversionLimitException {
        check();
        if (pages.size() >= options.getMaxPages()) {
            throw new ConversionLimitException("출력할 쪽 수가 제한(" + options.getMaxPages() + "쪽)을 초과합니다.");
        }
        Page pg = new Page();
        pg.w = sec.pageW;
        pg.h = sec.pageH;
        pg.sec = sec;
        pg.fmt = sec.pageFmt == null ? "decimal" : sec.pageFmt;
        Page prev = pages.isEmpty() ? null : pages.get(pages.size() - 1);
        if (sectionStart && sec.pageStart >= 0) {
            pageNumber = sec.pageStart;
        } else {
            pageNumber++;
        }
        pg.number = pageNumber;
        // 연속 구역은 시작한 쪽(머리글은 앞 구역 것)이 그 구역의 첫 쪽: 다음 쪽은 2쪽째 (Word 측정)
        boolean continued = !sectionStart && prev != null && prev.sec != sec && sec == continuousSection;
        pg.firstOfSection = sectionStart || prev == null || prev.sec != sec && !continued;
        pg.sectionPage = pg.firstOfSection ? 1 : continued ? 2 : prev.sectionPage + 1;
        pages.add(pg);
        // 머리글·바닥글 높이
        float textW = sec.pageW - sec.left - sec.right;
        float top = Math.abs(sec.top);
        float bottom = Math.abs(sec.bottom);
        List<DocxModel.Block> header = headerFooter(sec, pg, true);
        if (header != null && sec.top >= 0) {
            BoxFlow bf = hfFlow(sec, pg, sec.header, textW);
            blocks(header, bf);
            bf.finish();
            top = Math.max(top, sec.header + bf.height());
        }
        List<DocxModel.Block> footer = headerFooter(sec, pg, false);
        if (footer != null && sec.bottom >= 0) {
            BoxFlow bf = hfFlow(sec, pg, 0, textW);
            blocks(footer, bf);
            bf.finish();
            bottom = Math.max(bottom, sec.footer + bf.height());
        }
        pg.bodyTop = top;
        pg.bodyBottom = Math.max(top + 20, sec.pageH - bottom);
        pg.contentBottom = top;
        if (flow != null) {
            flow.page = pg;
            flow.sec = sec;
            flow.col = 0;
            flow.colTop = top;
            flow.setColumn();
            flow.y = top;
            flow.placed = false;
            flow.pendingAfter = 0;
        }
    }

    private BoxFlow hfFlow(DocxModel.Section sec, Page pg, float y, float w) {
        BoxFlow bf = new BoxFlow(sec.left, y, w, 1);
        bf.page = pg;
        bf.geom = new float[] {sec.pageW, sec.pageH, sec.left, sec.right, Math.abs(sec.top), Math.abs(sec.bottom)};
        return bf;
    }

    /** 쪽에 쓸 머리글·바닥글 (첫 쪽 다르게 → first, 짝수 쪽 → even, 그 밖 default) */
    private List<DocxModel.Block> headerFooter(DocxModel.Section sec, Page pg, boolean header) {
        Map<String, List<DocxModel.Block>> m = header ? sec.headers : sec.footers;
        if (sec.titlePg && pg.sectionPage == 1) {
            return m.get("first");
        }
        if (doc.evenAndOdd && pg.number % 2 == 0) {
            return m.get("even");
        }
        return m.get("default");
    }

    // ================================================================== 되돌리기 (쪽 나눔 규칙)

    /** 배치 상태 저장점 (다음 문단과 함께, 줄 나눔 금지 등에서 되돌려 다시 배치) */
    private final class Checkpoint {
        final int pageCount = pages.size();
        final int under = flow.page.under.size();
        final int body = flow.page.body.size();
        final int over = flow.page.over.size();
        final int excl = flow.page.excl.size();
        final int notes = flow.page.notes.size();
        final float notesH = flow.page.notesH;
        final float contentBottom = flow.page.contentBottom;
        final int queuedN = queued.size();
        final int pageNumber0 = pageNumber;
        final float x = flow.x;
        final float w = flow.w;
        final float y = flow.y;
        final float pendingAfter = flow.pendingAfter;
        final String prevStyle = flow.prevStyle;
        final boolean prevContextual = flow.prevContextual;
        final boolean prevValid = flow.prevValid;
        final String prevBoxKey = flow.prevBoxKey;
        final List<Op> pendingBoxBottom = flow.pendingBoxBottom;
        final List<Op> pendingBoxTarget = flow.pendingBoxTarget;
        final int col = flow.col;
        final float colTop = flow.colTop;
        final boolean placed = flow.placed;
        final boolean secPlaced = flow.secPlaced;
        final Page page = flow.page;
        final DocxModel.Section sec = flow.sec;

        /** 저장점 이후 추가된 쪽·명령·각주를 지우고 흐름 상태를 되돌림 */
        void restore() {
            while (pages.size() > pageCount) {
                pages.remove(pages.size() - 1);
            }
            truncate(page.under, under);
            truncate(page.body, body);
            truncate(page.over, over);
            while (page.excl.size() > excl) {
                page.excl.remove(page.excl.size() - 1);
            }
            while (page.notes.size() > notes) {
                page.notes.remove(page.notes.size() - 1);
                page.noteNumbers.remove(page.noteNumbers.size() - 1);
                page.noteEndnote.remove(page.noteEndnote.size() - 1);
            }
            page.notesH = notesH;
            page.contentBottom = contentBottom;
            while (queued.size() > queuedN) {
                queued.remove(queued.size() - 1);
            }
            pageNumber = pageNumber0;
            flow.page = page;
            flow.sec = sec;
            flow.x = x;
            flow.w = w;
            flow.y = y;
            flow.pendingAfter = pendingAfter;
            flow.prevStyle = prevStyle;
            flow.prevContextual = prevContextual;
            flow.prevValid = prevValid;
            flow.prevBoxKey = prevBoxKey;
            flow.pendingBoxBottom = pendingBoxBottom;
            flow.pendingBoxTarget = pendingBoxTarget;
            flow.col = col;
            flow.colTop = colTop;
            flow.placed = placed;
            flow.secPlaced = secPlaced;
        }
    }

    private static void truncate(List<Op> list, int n) {
        while (list.size() > n) {
            list.remove(list.size() - 1);
        }
    }

    // ================================================================== 문서 전체

    /** 전체 배치: 구역마다 블록을 흐름에 넣고, 끝에 미주와 머리글·바닥글 */
    void layout() throws ConversionLimitException {
        flow = new PageFlow();
        boolean first = true;
        for (DocxModel.Section sec : doc.sections) {
            check();
            startSection(sec, first);
            first = false;
            sectionBlocks(sec.blocks);
            flushBox(flow);
        }
        if (first) {
            DocxModel.Section sec = new DocxModel.Section();
            startSection(sec, true);
        }
        endnotes();
        finish();
    }

    /** 구역 시작 (이어서/새 쪽/홀수·짝수 쪽/새 단, 용지가 다르면 새 쪽) */
    private void startSection(DocxModel.Section sec, boolean first) throws ConversionLimitException {
        flushBox(flow);
        String type = sec.type == null ? "nextPage" : sec.type;
        Page cur = flow.page;
        boolean sameGeometry = cur != null && Math.abs(cur.w - sec.pageW) < 0.5f && Math.abs(cur.h - sec.pageH) < 0.5f;
        if (first || cur == null) {
            newPage(sec, true);
        } else if (type.equals("continuous") && sameGeometry) {
            // 같은 쪽에서 이어짐: 새 단 구성은 현재 위치에서 시작
            continuousSection = sec;
            float y = flow.y + flow.pendingAfter;
            flow.sec = sec;
            flow.col = 0;
            flow.colTop = y;
            flow.setColumn();
            flow.y = y;
            flow.pendingAfter = 0;
            flow.prevValid = false;
            if (sec.pageStart >= 0) {
                pageNumber = sec.pageStart;
                cur.number = pageNumber;
            }
        } else if (type.equals("nextColumn") && flow.sec != null && flow.col + 1 < flow.sec.cols && sameGeometry) {
            flow.sec = sec;
            flow.advance(false);
        } else {
            int prevNumber = cur.number;
            newPage(sec, true);
            if (doc.evenAndOdd && type.equals("nextPage") && (flow.page.number - prevNumber) % 2 == 0) {
                // 홀짝 머리글 문서에서 쪽 번호를 다시 시작해 홀짝이 이어지지 않으면 Word 는 빈 쪽을 넣음
                // (1쪽 뒤 1부터 다시 시작하는 구역: 2쪽이 빈 쪽, 3쪽이 "1", Word 측정)
                int number = flow.page.number;
                flow.page.blank = true;
                newPage(sec, false);
                pageNumber = number;
                flow.page.number = number;
                flow.page.firstOfSection = true;
                flow.page.sectionPage = 1;
            }
            if (type.equals("evenPage") || type.equals("oddPage")) {
                boolean wantEven = type.equals("evenPage");
                if ((flow.page.number % 2 == 0) != wantEven) {
                    Page blankPage = flow.page;
                    blankPage.blank = true;
                    newPage(sec, false);
                    flow.page.firstOfSection = true;
                    flow.page.sectionPage = 1;
                }
            }
        }
        flow.secPlaced = false;
        if (!type.equals("continuous") || first) {
            flow.topKind = first ? TOP_KEEP : TOP_SECTION;
        }
        flow.gridPitch = sec.gridType != null && (sec.gridType.equals("lines") || sec.gridType.equals("linesAndChars")
                || sec.gridType.equals("snapToChars")) ? sec.linePitch : 0;
    }

    /** 구역 본문: 문단 쪽 나눔 규칙(다음 문단과 함께, 줄 함께, 외톨이 줄) 적용 */
    private void sectionBlocks(List<DocxModel.Block> blocks) throws ConversionLimitException {
        int chainStart = -1;
        Checkpoint chainCp = null;
        int noKeepUntil = -1;
        int retries = 0;
        for (int i = 0; i < blocks.size(); i++) {
            check();
            DocxModel.Block b = blocks.get(i);
            boolean keepRules = i > noKeepUntil;
            Checkpoint cp = new Checkpoint();
            if (b instanceof DocxModel.Table) {
                table((DocxModel.Table) b, flow);
            } else {
                DocxModel.Para p = (DocxModel.Para) b;
                ParaInfo info = paragraph(p, flow, -1);
                // 쪽 나누기 문자로 나뉜 문단은 다시 배치하지 않음 (다시 배치하면 나누기가 한 번 더 일어나 빈 쪽이 생김)
                if (keepRules && info.linePages.size() > 1 && !info.hardBreak) {
                    List<Integer> lp = info.linePages;
                    int firstP = lp.get(0);
                    int lastP = lp.get(lp.size() - 1);
                    if (firstP != lastP) {
                        int breakAt = -1;
                        if (p.pp.keepLines && !info.startedAtTop) {
                            breakAt = 0;
                        } else if (p.pp.widowControl) {
                            int onFirst = 0;
                            while (onFirst < lp.size() && lp.get(onFirst) == firstP) {
                                onFirst++;
                            }
                            int onLast = 0;
                            for (int k = lp.size() - 1; k >= 0 && lp.get(k) == lastP; k--) {
                                onLast++;
                            }
                            if (onFirst == 1 && !info.startedAtTop) {
                                breakAt = 0;
                            } else if (onLast == 1 && lp.size() >= 3 && onFirst >= 2) {
                                // 마지막 쪽에 한 줄만: 앞 쪽 마지막 줄을 함께 넘김
                                int idx = lp.size() - 2;
                                if (lp.get(idx) != lastP) {
                                    breakAt = idx;
                                }
                            }
                        }
                        if (breakAt >= 0 && retries < 1000) {
                            retries++;
                            cp.restore();
                            if (breakAt == 0) {
                                flushBox(flow);
                                flow.advance(false);
                                paragraph(p, flow, -1);
                            } else {
                                paragraph(p, flow, breakAt);
                            }
                            info = null;
                        }
                    }
                }
                // 다음 문단과 함께
                if (keepRules && p.pp.keepNext && i + 1 < blocks.size()) {
                    if (chainStart < 0) {
                        chainStart = i;
                        chainCp = cp;
                    }
                    continue;
                }
            }
            if (chainStart >= 0) {
                // 묶음 다음 블록이 묶음 마지막 문단과 다른 쪽에서 시작하면 묶음 전체를 다음 쪽으로
                int startPage = (chainCp.pageCount - 1) * 64 + chainCp.col;
                int nowStart = (cp.pageCount - 1) * 64 + cp.col;
                boolean moved = flow.pageIndex() != startPage || nowStart != startPage;
                boolean chainAtTop = !chainCp.placed;
                if (moved && !chainAtTop && retries < 1000) {
                    retries++;
                    chainCp.restore();
                    flushBox(flow);
                    flow.advance(false);
                    noKeepUntil = i;
                    i = chainStart - 1;
                    chainStart = -1;
                    chainCp = null;
                    continue;
                }
                chainStart = -1;
                chainCp = null;
            }
        }
    }

    /** 문서 끝 미주 */
    private void endnotes() throws ConversionLimitException {
        if (queued.isEmpty()) {
            return;
        }
        flushBox(flow);
        flow.y += flow.pendingAfter;
        flow.pendingAfter = 0;
        float sep = separatorHeight();
        if (flow.y + sep > flow.limit()) {
            flow.advance(false);
        }
        flow.page.body.add(new LineOp(flow.x, flow.y + separatorLine, flow.x + 144, flow.y + separatorLine, 0.5f,
                Color.BLACK, "single"));
        flow.y += sep;
        flow.prevValid = false;
        for (DocxModel.NoteRef r : queued) {
            List<DocxModel.Block> blocks = doc.endnotes.get(r.id);
            if (blocks == null) {
                continue;
            }
            currentNoteMark = noteText(noteNumberOf(r), true);
            for (DocxModel.Block b : blocks) {
                if (b instanceof DocxModel.Para) {
                    paragraph((DocxModel.Para) b, flow, -1);
                } else {
                    table((DocxModel.Table) b, flow);
                }
            }
            flushBox(flow);
        }
        currentNoteMark = "";
    }

    /** 쪽 수가 정해진 뒤: 머리글·바닥글, 각주, 세로 맞춤 */
    private void finish() throws ConversionLimitException {
        totalPages = pages.size();
        for (Page pg : pages) {
            check();
            DocxModel.Section sec = pg.sec;
            float textW = sec.pageW - sec.left - sec.right;
            if (sec.vAlign != null && !pg.blank && (sec.vAlign.equals("center") || sec.vAlign.equals("bottom"))) {
                float room = pg.bodyBottom - pg.contentBottom;
                float dy = sec.vAlign.equals("center") ? room / 2 : room;
                if (dy > 0) {
                    for (List<Op> l : Arrays.asList(pg.under, pg.body, pg.over)) {
                        for (Op o : l) {
                            o.shift(0, dy);
                        }
                    }
                }
            }
            if (pg.blank) {
                // 홀수·짝수 쪽 맞춤으로 넣은 빈 쪽: Word 는 머리글·바닥글·쪽 테두리 없이 비워 둠 (쪽 수에는 셈)
                continue;
            }
            {
                List<DocxModel.Block> header = headerFooter(sec, pg, true);
                if (header != null) {
                    BoxFlow bf = hfFlow(sec, pg, sec.header, textW);
                    blocks(header, bf);
                    bf.drain(pg.hfUnder, pg.hf, pg.hfOver);
                }
                List<DocxModel.Block> footer = headerFooter(sec, pg, false);
                if (footer != null) {
                    BoxFlow probe = hfFlow(sec, pg, 0, textW);
                    blocks(footer, probe);
                    probe.finish();
                    float h = probe.height();
                    BoxFlow bf = hfFlow(sec, pg, sec.pageH - sec.footer - h, textW);
                    blocks(footer, bf);
                    bf.drain(pg.hfUnder, pg.hf, pg.hfOver);
                }
            }
            // 각주
            if (!pg.notes.isEmpty()) {
                float sep = separatorHeight();
                float y = pg.bodyBottom - pg.notesH;
                float top = y - sep;
                pg.noteOps.add(new LineOp(sec.left, top + separatorLine, sec.left + 144, top + separatorLine, 0.5f,
                        Color.BLACK, "single"));
                for (int k = 0; k < pg.notes.size(); k++) {
                    BoxFlow bf = new BoxFlow(sec.left, y, textW, 1);
                    bf.page = pg;
                    currentNoteMark = noteText(pg.noteNumbers.get(k), pg.noteEndnote.get(k));
                    blocks(pg.notes.get(k), bf);
                    bf.finish();
                    List<Op> body = new ArrayList<Op>();
                    bf.drain(pg.noteUnder, body, body);
                    pg.noteOps.addAll(body);
                    y += bf.height();
                }
                currentNoteMark = "";
            }
            // 쪽 테두리
            pageBorders(pg);
        }
    }

    /** 쪽 테두리 (여백 기준 또는 글 기준) */
    private void pageBorders(Page pg) {
        DocxModel.Section s = pg.sec;
        if (!DocxProps.visible(s.pgTop) && !DocxProps.visible(s.pgBottom) && !DocxProps.visible(s.pgLeft)
                && !DocxProps.visible(s.pgRight)) {
            return;
        }
        float l;
        float t;
        float r;
        float b;
        if (s.pgBorderFromText) {
            l = s.left - (s.pgLeft == null ? 0 : s.pgLeft.space + s.pgLeft.width / 2);
            r = s.pageW - s.right + (s.pgRight == null ? 0 : s.pgRight.space + s.pgRight.width / 2);
            t = pg.bodyTop - (s.pgTop == null ? 0 : s.pgTop.space + s.pgTop.width / 2);
            b = pg.bodyBottom + (s.pgBottom == null ? 0 : s.pgBottom.space + s.pgBottom.width / 2);
        } else {
            l = s.pgLeft == null ? 24 : s.pgLeft.space + s.pgLeft.width / 2;
            r = s.pageW - (s.pgRight == null ? 24 : s.pgRight.space + s.pgRight.width / 2);
            t = s.pgTop == null ? 24 : s.pgTop.space + s.pgTop.width / 2;
            b = s.pageH - (s.pgBottom == null ? 24 : s.pgBottom.space + s.pgBottom.width / 2);
        }
        if (DocxProps.visible(s.pgTop)) {
            pg.hfOver.add(borderLine(s.pgTop, l, t, r, t));
        }
        if (DocxProps.visible(s.pgBottom)) {
            pg.hfOver.add(borderLine(s.pgBottom, l, b, r, b));
        }
        if (DocxProps.visible(s.pgLeft)) {
            pg.hfOver.add(borderLine(s.pgLeft, l, t, l, b));
        }
        if (DocxProps.visible(s.pgRight)) {
            pg.hfOver.add(borderLine(s.pgRight, r, t, r, b));
        }
    }
}
