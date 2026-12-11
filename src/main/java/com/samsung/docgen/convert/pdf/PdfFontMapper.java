package com.samsung.docgen.convert.pdf;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.util.Locale;
import java.util.Map;
import java.util.concurrent.ConcurrentHashMap;

import org.apache.fontbox.FontBoxFont;
import org.apache.fontbox.ttf.TTFParser;
import org.apache.fontbox.ttf.TrueTypeCollection;
import org.apache.fontbox.ttf.TrueTypeFont;
import org.apache.pdfbox.pdmodel.font.CIDFontMapping;
import org.apache.pdfbox.pdmodel.font.FontMapper;
import org.apache.pdfbox.pdmodel.font.FontMappers;
import org.apache.pdfbox.pdmodel.font.FontMapping;
import org.apache.pdfbox.pdmodel.font.PDCIDSystemInfo;
import org.apache.pdfbox.pdmodel.font.PDFontDescriptor;
import com.samsung.docgen.render.pdf.FontRegistry;

/**
 * PDF 안에 넣어지지 않은 글꼴을 설정된 글꼴 폴더(FontRegistry)에서만 찾는 PDFBox 글꼴 대응기.
 *
 * <p>PDFBox 기본 대응기는 시스템 글꼴 폴더 전체를 훑고 사용자 폴더에 캐시 파일(.pdfbox.cache)을 씁니다.
 * "글꼴은 설정된 폴더에서만 읽음" 규칙을 지키려고, PDF를 읽기 전에 이 대응기를 설치합니다 ({@link #install}).
 * FontMappers는 JVM 전역 설정이므로 마지막에 설치한 변환기의 글꼴 폴더를 씁니다.
 *
 * <ul>
 * <li>이름 정리: 부분 글꼴 접두어(ABCDEF+) 제거, "-Bold"·",Italic" 같은 스타일 꼬리를 굵게·기울임으로</li>
 * <li>표준 14 글꼴은 비슷한 글꼴로: Helvetica → Arial, Times → Times New Roman, Courier → Courier New</li>
 * <li>못 찾으면 글꼴 설명의 고정폭·세리프 표시를 보고, 그래도 없으면 기본 글꼴 (대체 표시)</li>
 * </ul>
 */
public final class PdfFontMapper implements FontMapper {

    private final FontRegistry registry;
    private final String defaultFamily;
    /** 글꼴 파일·이름 → 해석한 글꼴 (PDFBox 기본 대응기처럼 문서 사이에 공유) */
    private final Map<String, TrueTypeFont> cache = new ConcurrentHashMap<String, TrueTypeFont>();

    private PdfFontMapper(FontRegistry registry, String defaultFamily) {
        this.registry = registry;
        this.defaultFamily = defaultFamily;
    }

    /** 이 변환기의 글꼴 폴더로 PDFBox 글꼴 대응기를 바꿈 (PDF를 읽는 변환기 생성 시 호출) */
    public static synchronized void install(FontRegistry registry, String defaultFamily) {
        FontMappers.set(new PdfFontMapper(registry, defaultFamily));
    }

    @Override
    public FontMapping<TrueTypeFont> getTrueTypeFont(String baseFont, PDFontDescriptor fd) {
        TrueTypeFont f = lookup(baseFont, fd);
        if (f != null) {
            return new FontMapping<TrueTypeFont>(f, false);
        }
        return new FontMapping<TrueTypeFont>(fallback(fd), true);
    }

    @Override
    public FontMapping<FontBoxFont> getFontBoxFont(String baseFont, PDFontDescriptor fd) {
        TrueTypeFont f = lookup(baseFont, fd);
        if (f != null) {
            return new FontMapping<FontBoxFont>(f, false);
        }
        return new FontMapping<FontBoxFont>(fallback(fd), true);
    }

    @Override
    public CIDFontMapping getCIDFont(String baseFont, PDFontDescriptor fd, PDCIDSystemInfo cid) {
        TrueTypeFont f = lookup(baseFont, fd);
        if (f != null) {
            return new CIDFontMapping(null, f, false);
        }
        return new CIDFontMapping(null, fallback(fd), true);   // 한·중·일 글꼴은 기본 글꼴(맑은 고딕 등)
    }

    /** 이름으로 찾기 (없으면 null) */
    private TrueTypeFont lookup(String baseFont, PDFontDescriptor fd) {
        if (baseFont == null) {
            return null;
        }
        String name = baseFont;
        int plus = name.indexOf('+');
        if (plus == 6) {
            name = name.substring(7);   // 부분 글꼴 접두어
        }
        String lower = name.toLowerCase(Locale.ROOT);
        boolean bold = lower.contains("bold") || lower.contains("black") || lower.contains("heavy")
                || (fd != null && (fd.isForceBold() || fd.getFontWeight() >= 600));
        boolean italic = lower.contains("italic") || lower.contains("oblique") || (fd != null && fd.isItalic());
        String family = name;
        int cut = indexOfAny(family, ",-");
        if (cut > 0) {
            family = family.substring(0, cut);
        }
        family = standard(family);
        TrueTypeFont f = load(registry.find(family, bold, italic));
        if (f == null && !family.equals(name)) {
            f = load(registry.find(name, bold, italic));
        }
        return f;   // "MalgunGothic"처럼 띄어쓰기 없는 이름도 찾음 (등록 이름 비교가 공백을 무시)
    }

    /** 표준 14 글꼴 → 비슷한 Windows 글꼴 */
    private static String standard(String family) {
        String k = family.toLowerCase(Locale.ROOT).replace(" ", "");
        if (k.equals("helvetica") || k.equals("arialmt")) {
            return "Arial";
        }
        if (k.startsWith("times")) {
            return "Times New Roman";
        }
        if (k.startsWith("courier")) {
            return "Courier New";
        }
        return family;
    }

    /** 대체 글꼴: 고정폭이면 Courier New, 세리프면 바탕/Times New Roman, 아니면 기본 글꼴 */
    private TrueTypeFont fallback(PDFontDescriptor fd) {
        TrueTypeFont f = null;
        if (fd != null && fd.isFixedPitch()) {
            f = load(registry.find("Courier New", false, false));
        } else if (fd != null && fd.isSerif()) {
            f = load(registry.find("바탕", false, false));
            if (f == null) {
                f = load(registry.find("Times New Roman", false, false));
            }
        }
        if (f == null) {
            f = load(registry.find(defaultFamily, false, false));
        }
        return f;
    }

    /** 글꼴 파일 해석 (캐시, 실패하면 null) */
    private TrueTypeFont load(FontRegistry.Face face) {
        if (face == null) {
            return null;
        }
        String key = face.file.getPath() + "|" + face.postScriptName;
        TrueTypeFont f = cache.get(key);
        if (f != null) {
            return f;
        }
        try {
            byte[] data = registry.data(face.file);
            if (face.collection) {
                TrueTypeCollection ttc = new TrueTypeCollection(new ByteArrayInputStream(data));
                f = ttc.getFontByName(face.postScriptName);
            } else {
                f = new TTFParser().parse(new ByteArrayInputStream(data));
            }
        } catch (IOException | RuntimeException e) {
            return null;
        }
        if (f != null) {
            cache.put(key, f);
        }
        return f;
    }

    private static int indexOfAny(String s, String chars) {
        for (int i = 0; i < s.length(); i++) {
            if (chars.indexOf(s.charAt(i)) >= 0) {
                return i;
            }
        }
        return -1;
    }
}
