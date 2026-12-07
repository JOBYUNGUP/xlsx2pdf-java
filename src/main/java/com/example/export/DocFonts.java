package com.example.export;

import java.io.ByteArrayInputStream;
import java.io.Closeable;
import java.io.IOException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.fontbox.ttf.CmapLookup;
import org.apache.fontbox.ttf.OS2WindowsMetricsTable;
import org.apache.fontbox.ttf.TTFParser;
import org.apache.fontbox.ttf.TrueTypeCollection;
import org.apache.fontbox.ttf.TrueTypeFont;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.font.PDType0Font;

/** 문서 하나에서 쓰는 글꼴 (PDF 삽입 객체, 글자 폭 측정, 글자 단위 대체 글꼴) */
final class DocFonts implements Closeable {

    /** PDF에 삽입된 글꼴 하나 */
    static final class Font {
        final PDType0Font pdf;
        final boolean syntheticBold;
        final boolean syntheticItalic;
        final float ascent;   // 1pt 기준
        final float descent;  // 1pt 기준 (양수)
        private final TrueTypeFont ttf;
        private final CmapLookup cmap;
        private final float unitsPerEm;
        private final Map<Integer, Float> widths = new HashMap<Integer, Float>();

        Font(PDType0Font pdf, TrueTypeFont ttf, boolean syntheticBold, boolean syntheticItalic) throws IOException {
            this.pdf = pdf;
            this.ttf = ttf;
            this.cmap = ttf.getUnicodeCmapLookup(false);
            this.unitsPerEm = ttf.getUnitsPerEm();
            this.syntheticBold = syntheticBold;
            this.syntheticItalic = syntheticItalic;
            OS2WindowsMetricsTable os2 = ttf.getOS2Windows();
            float a;
            float d;
            if (os2 != null && os2.getWinAscent() > 0) {
                a = os2.getWinAscent();
                d = Math.abs(os2.getWinDescent());
            } else {
                a = ttf.getHorizontalHeader().getAscender();
                d = Math.abs(ttf.getHorizontalHeader().getDescender());
            }
            this.ascent = a / unitsPerEm;
            this.descent = d / unitsPerEm;
        }

        boolean has(int codePoint) {
            return cmap != null && cmap.getGlyphId(codePoint) > 0;
        }

        /** 1pt 기준 폭 */
        float advance(int codePoint) {
            Float w = widths.get(codePoint);
            if (w == null) {
                float v = 0;
                try {
                    int gid = cmap == null ? 0 : cmap.getGlyphId(codePoint);
                    v = ttf.getAdvanceWidth(gid) / unitsPerEm;
                } catch (IOException e) {
                    v = 0.5f;
                }
                w = v;
                widths.put(codePoint, w);
            }
            return w;
        }
    }

    /** 같은 글꼴로 그릴 글자 묶음 */
    static final class Segment {
        final Font font;
        final String text;
        final float width; // 1pt 기준

        Segment(Font font, String text, float width) {
            this.font = font;
            this.text = text;
            this.width = width;
        }
    }

    private final FontRegistry registry;
    private final PDDocument doc;
    private final String defaultFamily;
    private final List<String> fallbackFamilies;
    private final Map<String, Font> loaded = new HashMap<String, Font>();
    private final Map<String, Font[]> chains = new HashMap<String, Font[]>();
    private final List<Closeable> closeables = new ArrayList<Closeable>();
    private final ConversionReport report;
    private Map<String, String> substitutes = new HashMap<String, String>();

    void setSubstitutes(Map<String, String> map) {
        substitutes = new HashMap<String, String>();
        for (Map.Entry<String, String> e : map.entrySet()) {
            substitutes.put(FontRegistry.key(e.getKey()), e.getValue());
        }
    }

    DocFonts(FontRegistry registry, PDDocument doc, String defaultFamily, List<String> fallbackFamilies,
            ConversionReport report) {
        this.registry = registry;
        this.doc = doc;
        this.defaultFamily = defaultFamily;
        this.fallbackFamilies = fallbackFamilies;
        this.report = report;
    }

    boolean available(String family) {
        if (registry.contains(family)) {
            return true;
        }
        String sub = substitutes.get(FontRegistry.key(family));
        return sub != null && registry.contains(sub);
    }

    /** 글꼴 + 대체 글꼴 목록 (앞에서부터 글자가 있는 글꼴을 사용) */
    Font[] chain(String family, boolean bold, boolean italic) {
        String k = FontRegistry.key(family == null ? "" : family) + '|' + bold + '|' + italic;
        Font[] c = chains.get(k);
        if (c != null) {
            return c;
        }
        List<Font> list = new ArrayList<Font>();
        String fam = family;
        if (fam != null && !registry.contains(fam)) {
            String sub = substitutes.get(FontRegistry.key(fam));
            if (sub != null && registry.contains(sub)) {
                fam = sub;
            } else {
                report.warn("서버에 없는 글꼴을 기본 글꼴로 대체: " + family);
            }
        }
        add(list, fam, bold, italic);
        add(list, defaultFamily, bold, italic);
        for (String f : fallbackFamilies) {
            add(list, f, bold, italic);
        }
        c = list.toArray(new Font[0]);
        chains.put(k, c);
        return c;
    }

    private void add(List<Font> list, String family, boolean bold, boolean italic) {
        Font f = load(family, bold, italic);
        if (f != null && !list.contains(f)) {
            list.add(f);
        }
    }

    private Font load(String family, boolean bold, boolean italic) {
        FontRegistry.Face face = registry.find(family, bold, italic);
        if (face == null) {
            return null;
        }
        String k = face.file.getPath() + '#' + face.postScriptName + '|' + (bold && !face.bold) + '|' + (italic && !face.italic);
        if (loaded.containsKey(k)) {
            return loaded.get(k);
        }
        Font font = null;
        try {
            byte[] data = registry.data(face.file);
            TrueTypeFont ttf;
            if (face.collection) {
                TrueTypeCollection ttc = new TrueTypeCollection(new ByteArrayInputStream(data));
                closeables.add(ttc);
                ttf = ttc.getFontByName(face.postScriptName);
            } else {
                ttf = new TTFParser().parse(new ByteArrayInputStream(data));
                closeables.add(ttf);
            }
            if (ttf != null) {
                PDType0Font pdf = PDType0Font.load(doc, ttf, true);
                font = new Font(pdf, ttf, bold && !face.bold, italic && !face.italic);
            }
        } catch (IOException | RuntimeException e) {
            report.warn("글꼴을 읽을 수 없음: " + face.file.getName());
        }
        loaded.put(k, font);
        return font;
    }

    /** 글꼴 대체를 적용해 문자열을 나눔 */
    static List<Segment> segments(Font[] chain, String text) {
        List<Segment> out = new ArrayList<Segment>();
        if (chain.length == 0 || text.isEmpty()) {
            return out;
        }
        Font current = null;
        StringBuilder sb = new StringBuilder();
        float w = 0;
        for (int i = 0; i < text.length(); ) {
            int cp = text.codePointAt(i);
            i += Character.charCount(cp);
            if (cp < 0x20 && cp != '\t') {
                continue;
            }
            if (cp == '\t') {
                cp = ' ';
            }
            Font f = pick(chain, cp);
            if (f == null) {
                continue; // 어느 글꼴에도 없는 글자는 생략
            }
            if (f != current && sb.length() > 0) {
                out.add(new Segment(current, sb.toString(), w));
                sb.setLength(0);
                w = 0;
            }
            current = f;
            sb.appendCodePoint(cp);
            w += f.advance(cp);
        }
        if (sb.length() > 0) {
            out.add(new Segment(current, sb.toString(), w));
        }
        return out;
    }

    static Font pick(Font[] chain, int cp) {
        for (Font f : chain) {
            if (f.has(cp)) {
                return f;
            }
        }
        // 공백류는 첫 글꼴의 폭 사용
        return Character.isWhitespace(cp) || Character.isSpaceChar(cp) ? (chain[0].has(' ') ? chain[0] : null) : null;
    }

    /** 1pt 기준 문자열 폭 */
    static float width(Font[] chain, String text) {
        float w = 0;
        for (int i = 0; i < text.length(); ) {
            int cp = text.codePointAt(i);
            i += Character.charCount(cp);
            if (cp == '\t') {
                cp = ' ';
            }
            Font f = chain.length == 0 ? null : pick(chain, cp);
            if (f != null) {
                w += f.advance(cp);
            }
        }
        return w;
    }

    @Override
    public void close() {
        for (Closeable c : closeables) {
            try {
                c.close();
            } catch (IOException ignore) {
                // 무시
            }
        }
        closeables.clear();
    }
}
