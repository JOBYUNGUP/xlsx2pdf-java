package com.samsung.docgen.render.pdf;

import java.io.ByteArrayInputStream;
import java.io.Closeable;
import java.io.IOException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.fontbox.ttf.CmapLookup;
import org.apache.fontbox.ttf.KerningSubtable;
import org.apache.fontbox.ttf.KerningTable;
import org.apache.fontbox.ttf.OS2WindowsMetricsTable;
import org.apache.fontbox.ttf.TTFParser;
import org.apache.fontbox.ttf.TrueTypeCollection;
import org.apache.fontbox.ttf.TrueTypeFont;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.font.PDType0Font;
import com.samsung.docgen.core.ConversionReport;

/**
 * 문서(변환 1건) 하나에서 쓰는 글꼴 모음: PDF 삽입 객체, 글자 폭 측정, 글자 단위 대체 글꼴.
 * <p>글꼴 목록(chain): 요청한 글꼴 → 설정의 기본 글꼴 → 대체 글꼴 목록 순서. 글자마다 앞에서부터 그 글자가 있는
 * 글꼴을 고릅니다({@link #pick}). 예: Calibri로 지정된 한글은 Calibri에 한글이 없으므로 맑은 고딕으로 그려짐.
 * <p>서버에 없는 글꼴은 설정의 "이름 바꿔 쓰기" 표(Calibri → Carlito 등)를 먼저 보고, 그래도 없으면 기본 글꼴로
 * 대체하며 보고서에 경고를 남깁니다. 굵게·기울임 글꼴 파일이 없으면 PDF에서 인위적으로 굵게(윤곽선 덧칠)·
 * 기울여(기울임 변환) 그립니다(syntheticBold/Italic).
 * <p>PDF에는 실제로 쓴 글자만 넣습니다(부분 삽입, subset). 닫을 때 글꼴 파일 객체를 정리합니다.
 */
/** 문서 하나에서 쓰는 글꼴 (PDF 삽입 객체, 글자 폭 측정, 글자 단위 대체 글꼴) */
public final class DocFonts implements Closeable {

    /** PDF에 삽입된 글꼴 하나 */
    public static final class Font {
        /** PDF에 넣을 글꼴 (부분 삽입) */
        final PDType0Font pdf;
        /** 굵은 글꼴 파일이 없어 인위적으로 굵게 그림 */
        final boolean syntheticBold;
        /** 기울임 글꼴 파일이 없어 인위적으로 기울여 그림 */
        final boolean syntheticItalic;
        public final float ascent;   // 1pt 기준
        public final float descent;  // 1pt 기준 (양수)
        /** Word 한 줄 높이 (1pt 기준): 라틴은 win 높이 + hhea 줄 간격 보정, 한·중·일 글꼴은 win 높이 × 1.3 */
        public final float wordLine;
        /** Word 한 줄에서 기준선 위 높이 (1pt 기준) */
        public final float wordAbove;
        /** 한·중·일 문자 집합을 가진 글꼴 (OS/2 코드 페이지) */
        final boolean eastAsian;
        /** 글꼴 파일 (폭·커닝·표 읽기용) */
        private final TrueTypeFont ttf;
        /** 문자 → 글리프 번호 표 */
        private final CmapLookup cmap;
        /** 글꼴 설계 단위 (보통 1000 또는 2048, 치수를 1pt 기준으로 나눌 때 씀) */
        private final float unitsPerEm;
        /** 문자별 폭 캐시 */
        private final Map<Integer, Float> widths = new HashMap<Integer, Float>();
        /** 밑줄 위쪽 가장자리의 기준선 아래 거리, 두께 (1pt 기준, post 표) */
        public final float underlineTop;
        public final float underlineThickness;
        /** 취소선 위쪽 가장자리의 기준선 위 거리, 두께 (1pt 기준, OS/2 표) */
        public final float strikeTop;
        public final float strikeThickness;

        /** 글꼴 표(OS/2, post, hhea)에서 밑줄·취소선·위아래 높이 치수를 읽어 둠 */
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
            // Word 줄 높이 (Word "PDF로 저장" 결과로 측정: 맑은 고딕 10pt 17.28, Calibri 11pt 13.43, Arial 10pt 11.5)
            boolean ea = false;
            if (os2 != null) {
                long cp = os2.getCodePageRange1();
                ea = (cp & ((1L << 17) | (1L << 18) | (1L << 19) | (1L << 20) | (1L << 21))) != 0;
            }
            this.eastAsian = ea;
            float sum = a + d;
            float line;
            float above;
            if (ea) {
                line = sum * 1.3f;
                above = a + (line - sum) / 2;
            } else {
                float ha = ttf.getHorizontalHeader().getAscender();
                float hd = Math.abs(ttf.getHorizontalHeader().getDescender());
                float gap = Math.max(0, ttf.getHorizontalHeader().getLineGap());
                float extra = Math.max(0, gap - (sum - (ha + hd)));
                line = sum + extra;
                above = a + extra;
            }
            this.wordLine = line / unitsPerEm;
            this.wordAbove = above / unitsPerEm;
            // Word 는 밑줄·취소선을 글꼴 표 값대로 그림 (Arial 20pt 밑줄 위 2.14pt·두께 1.44pt 측정)
            float ut = 0.1f;
            float uh = 0.05f;
            try {
                org.apache.fontbox.ttf.PostScriptTable post = ttf.getPostScript();
                if (post != null && post.getUnderlineThickness() > 0) {
                    ut = -post.getUnderlinePosition() / (float) unitsPerEm;
                    uh = post.getUnderlineThickness() / (float) unitsPerEm;
                }
            } catch (IOException | RuntimeException e) {
                // 기본값
            }
            float st = 0.26f;
            float sh = uh;
            if (os2 != null && os2.getStrikeoutSize() > 0) {
                st = os2.getStrikeoutPosition() / (float) unitsPerEm;
                sh = os2.getStrikeoutSize() / (float) unitsPerEm;
            }
            this.underlineTop = Math.max(-0.2f, Math.min(0.6f, ut));
            this.underlineThickness = Math.max(0.01f, Math.min(0.3f, uh));
            this.strikeTop = Math.max(0f, Math.min(0.9f, st));
            this.strikeThickness = Math.max(0.01f, Math.min(0.3f, sh));
        }

        public boolean has(int codePoint) {
            return cmap != null && cmap.getGlyphId(codePoint) > 0;
        }

        private KerningSubtable kernTable;
        private boolean kernLoaded;

        /** 1pt 기준 글자 쌍 간격 조정 (kern 표, 없으면 0) */
        public float kern(int left, int right) {
            if (!kernLoaded) {
                kernLoaded = true;
                try {
                    KerningTable k = ttf.getKerning();
                    kernTable = k == null ? null : k.getHorizontalKerningSubtable();
                } catch (IOException | RuntimeException e) {
                    kernTable = null;
                }
            }
            if (kernTable == null || cmap == null) {
                return 0;
            }
            int a = cmap.getGlyphId(left);
            int b = cmap.getGlyphId(right);
            if (a <= 0 || b <= 0) {
                return 0;
            }
            try {
                return kernTable.getKerning(a, b) / unitsPerEm;
            } catch (RuntimeException e) {
                return 0;
            }
        }

        /** 1pt 기준 폭 */
        public float advance(int codePoint) {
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

    /** 서버 글꼴 목록 */
    private final FontRegistry registry;
    /** 글꼴을 넣을 PDF 문서 */
    private final PDDocument doc;
    private final String defaultFamily;
    /** 글자가 없을 때 차례로 찾아볼 글꼴 */
    private final List<String> fallbackFamilies;
    /** 글꼴 파일·스타일 → 불러온 글꼴 (같은 글꼴을 두 번 넣지 않음) */
    private final Map<String, Font> loaded = new HashMap<String, Font>();
    /** 이름·스타일 → 글꼴 목록 캐시 */
    private final Map<String, Font[]> chains = new HashMap<String, Font[]>();
    /** 닫아야 할 글꼴 파일 객체 */
    private final List<Closeable> closeables = new ArrayList<Closeable>();
    private final ConversionReport report;
    /** 글꼴 이름 바꿔 쓰기 (정규화한 이름 → 대신 쓸 이름) */
    private Map<String, String> substitutes = new HashMap<String, String>();

    /** 이름 바꿔 쓰기 표 설정 (설정의 fontSubstitutes) */
    public void setSubstitutes(Map<String, String> map) {
        substitutes = new HashMap<String, String>();
        for (Map.Entry<String, String> e : map.entrySet()) {
            substitutes.put(FontRegistry.key(e.getKey()), e.getValue());
        }
    }

    public DocFonts(FontRegistry registry, PDDocument doc, String defaultFamily, List<String> fallbackFamilies,
            ConversionReport report) {
        this.registry = registry;
        this.doc = doc;
        this.defaultFamily = defaultFamily;
        this.fallbackFamilies = fallbackFamilies;
        this.report = report;
    }

    /** 글꼴(또는 바꿔 쓸 글꼴)이 서버에 있는지 */
    public boolean available(String family) {
        if (registry.contains(family)) {
            return true;
        }
        String sub = substitutes.get(FontRegistry.key(family));
        return sub != null && registry.contains(sub);
    }

    /** 글꼴 + 대체 글꼴 목록 (앞에서부터 글자가 있는 글꼴을 사용) */
    public Font[] chain(String family, boolean bold, boolean italic) {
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

    /** 글꼴을 불러와 목록 끝에 추가 (없거나 이미 있으면 건너뜀) */
    private void add(List<Font> list, String family, boolean bold, boolean italic) {
        Font f = load(family, bold, italic);
        if (f != null && !list.contains(f)) {
            list.add(f);
        }
    }

    /** 글꼴 파일을 읽어 PDF 글꼴로 불러옴 (TTC는 PostScript 이름으로 찾음). 실패하면 null + 경고 */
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
    public static List<Segment> segments(Font[] chain, String text) {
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

    /** 글자를 그릴 글꼴 (목록 앞에서부터 그 글자가 있는 첫 글꼴, 없으면 null: 그 글자는 생략) */
    public static Font pick(Font[] chain, int cp) {
        for (Font f : chain) {
            if (f.has(cp)) {
                return f;
            }
        }
        // 공백류는 첫 글꼴의 폭 사용
        return Character.isWhitespace(cp) || Character.isSpaceChar(cp) ? (chain[0].has(' ') ? chain[0] : null) : null;
    }

    /** 1pt 기준 문자열 폭 */
    public static float width(Font[] chain, String text) {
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

    /** 글꼴 파일 객체 닫기 (PDF 저장 후 호출) */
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
