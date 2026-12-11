package com.samsung.docgen.render.pdf;

import java.awt.Color;
import java.io.InputStream;
import java.util.Locale;

import javax.xml.parsers.DocumentBuilder;
import javax.xml.parsers.DocumentBuilderFactory;

import org.apache.poi.ss.usermodel.FontScheme;
import org.apache.poi.xssf.model.ThemesTable;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NodeList;

/**
 * 엑셀 색·테마 글꼴 해석기.
 * <p>엑셀 파일의 색은 여러 방식으로 저장됩니다. 이 클래스는 모두 최종 RGB({@link java.awt.Color})로 바꿉니다.
 * <ul>
 * <li>직접 RGB (ARGB 8자리 16진수)</li>
 * <li>테마 색 번호 + 색조(tint): 테마 파일(theme1.xml)의 색에 밝기 보정 → {@link #themeColor(int, double)}</li>
 * <li>색 번호(indexed): 기본 팔레트 또는 통합 문서의 사용자 팔레트</li>
 * <li>자동 색: null (호출 측이 검정 등 기본값을 정함)</li>
 * </ul>
 * 또 "테마 글꼴"(본문 minor / 제목 major)로 지정된 셀의 실제 글꼴 이름을 알려 줍니다
 * (한국어 Excel은 테마의 한글(Hang) 글꼴, 보통 맑은 고딕으로 그림).
 * <p>pptx 차트를 그릴 때는 슬라이드 테마의 색·글꼴을 직접 넣은 객체를 씁니다.
 * 테마 XML은 DOCTYPE·외부 개체를 금지한 파서로 읽습니다.
 */
public final class Colors {

    /** DrawingML 이름공간 (테마 XML의 글꼴 요소) */
    private static final String DML = "http://schemas.openxmlformats.org/drawingml/2006/main";
    /** 한국어 Excel 기본 테마의 한글 글꼴 */
    static final String KOREAN_THEME_FONT = "맑은 고딕";

    /** 통합 문서 테마 (없거나 읽을 수 없으면 null) */
    private final ThemesTable theme;
    /** 테마 글꼴(scheme=minor/major)을 실제로 그릴 글꼴. null이면 글꼴 이름 그대로 */
    private final String minorFont;
    private final String majorFont;

    /** 직접 준 테마 색 (pptx 테마: 0 lt1, 1 dk1, 2 lt2, 3 dk2, 4~9 강조1~6, 10 hlink, 11 folHlink) */
    private final Color[] themeColors;

    /** 한국어 Excel 기준으로 해석 */
    public Colors(XSSFWorkbook wb) {
        this(wb, Locale.KOREA);
    }

    /** pptx 차트용: 테마 색·글꼴을 직접 지정 */
    public Colors(Color[] themeColors, String minorFont, String majorFont) {
        this.theme = null;
        this.themeColors = themeColors == null ? null : themeColors.clone();
        this.minorFont = minorFont;
        this.majorFont = majorFont;
    }

    /**
     * @param locale Excel 표시 언어. 한국어 Excel은 테마 글꼴 셀을 테마의 한글(Hang) 글꼴로 그림
     *               (글꼴 이름이 Calibri여도, 테마가 없어도 맑은 고딕 — Excel에서 확인)
     */
    public Colors(XSSFWorkbook wb, Locale locale) {
        ThemesTable t = null;
        try {
            t = wb.getStylesSource().getTheme();
        } catch (RuntimeException e) {
            t = null;
        }
        this.theme = t;
        this.themeColors = null;
        boolean korean = locale != null && "ko".equals(locale.getLanguage());
        String[] fonts = themeFonts(t, korean);
        this.minorFont = fonts[0];
        this.majorFont = fonts[1];
    }

    /** 셀 글꼴 이름: 테마 글꼴이면 Excel이 실제로 쓰는 글꼴 */
    public String fontFamily(XSSFFont f) {
        FontScheme sc = null;
        try {
            sc = f.getScheme();
        } catch (RuntimeException e) {
            sc = null;
        }
        if (sc == FontScheme.MINOR && minorFont != null) {
            return minorFont;
        }
        if (sc == FontScheme.MAJOR && majorFont != null) {
            return majorFont;
        }
        return f.getFontName();
    }

    /** {본문(minor), 제목(major)} 글꼴 */
    private static String[] themeFonts(ThemesTable t, boolean korean) {
        String[] out = {korean ? KOREAN_THEME_FONT : null, korean ? KOREAN_THEME_FONT : null};
        if (t == null) {
            return out;
        }
        try (InputStream in = t.getPackagePart().getInputStream()) {
            Document d = parse(in);
            String[] tags = {"minorFont", "majorFont"};
            for (int i = 0; i < 2; i++) {
                NodeList l = d.getElementsByTagNameNS(DML, tags[i]);
                if (l.getLength() == 0) {
                    continue;
                }
                Element e = (Element) l.item(0);
                String f = korean ? scriptFont(e, "Hang") : null;
                if (korean && isEmpty(f)) {
                    f = typeface(e, "ea");
                }
                if (!korean) {
                    f = typeface(e, "latin");
                }
                if (!isEmpty(f)) {
                    out[i] = f;
                }
            }
        } catch (Exception e) {
            // 테마를 읽을 수 없으면 기본값
        }
        return out;
    }

    /** 테마 글꼴 목록에서 문자 체계(script, 예: "Hang")별 글꼴 이름 */
    private static String scriptFont(Element parent, String script) {
        NodeList l = parent.getElementsByTagNameNS(DML, "font");
        for (int i = 0; i < l.getLength(); i++) {
            Element e = (Element) l.item(i);
            if (script.equals(e.getAttribute("script"))) {
                return e.getAttribute("typeface");
            }
        }
        return null;
    }

    /** 테마 글꼴의 latin/ea/cs 요소 글꼴 이름 */
    private static String typeface(Element parent, String tag) {
        NodeList l = parent.getElementsByTagNameNS(DML, tag);
        return l.getLength() == 0 ? null : ((Element) l.item(0)).getAttribute("typeface");
    }

    /** 비었거나 다른 테마 글꼴을 가리키는 이름("+mn-ea" 등)인지 */
    private static boolean isEmpty(String s) {
        return s == null || s.trim().isEmpty() || s.startsWith("+");
    }

    /** 안전한 XML 파싱 (DOCTYPE 금지, 외부 개체·XInclude 끔) */
    private static Document parse(InputStream in) throws Exception {
        DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
        f.setNamespaceAware(true);
        f.setFeature("http://javax.xml.XMLConstants/feature/secure-processing", true);
        f.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true);
        f.setFeature("http://xml.org/sax/features/external-general-entities", false);
        f.setFeature("http://xml.org/sax/features/external-parameter-entities", false);
        f.setXIncludeAware(false);
        f.setExpandEntityReferences(false);
        DocumentBuilder b = f.newDocumentBuilder();
        b.setErrorHandler(null);
        return b.parse(in);
    }

    /** 자동 색이거나 지정이 없으면 null */
    public Color rgb(org.apache.poi.ss.usermodel.Color c) {
        if (!(c instanceof XSSFColor)) {
            return null;
        }
        XSSFColor x = (XSSFColor) c;
        try {
            if (x.isAuto() && !x.isRGB() && !x.isThemed()) {
                return null;
            }
            if (x.isThemed() && theme != null) {
                XSSFColor t = theme.getThemeColor(x.getTheme());
                if (t != null && t.getRGB() != null) {
                    byte[] base = t.getRGB();
                    return tint(base, x.getTint());
                }
            }
            byte[] rgb = x.getRGB();
            if (rgb == null) {
                if (x.isIndexed() && x.getIndex() == 64) {
                    return null; // 시스템 전경색 = 자동
                }
                return null;
            }
            return tint(rgb, x.getTint());
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** 테마 색 번호 (0=lt1 ... ) → RGB */
    public Color themeColor(int index, double tint) {
        if (themeColors != null) {
            Color c = index >= 0 && index < themeColors.length ? themeColors[index] : null;
            return c == null ? null : tint(new byte[] {(byte) c.getRed(), (byte) c.getGreen(), (byte) c.getBlue()}, tint);
        }
        if (theme == null) {
            return null;
        }
        try {
            XSSFColor t = theme.getThemeColor(index);
            return t == null || t.getRGB() == null ? null : tint(t.getRGB(), tint);
        } catch (RuntimeException e) {
            return null;
        }
    }

    /**
     * 색조(tint) 적용: 엑셀 방식대로 HLS 색 공간에서 밝기(L)만 바꿈.
     * tint &lt; 0이면 어둡게 (L × (1 + tint)), tint &gt; 0이면 밝게 (L × (1 − tint) + tint).
     *
     * @param rgb  RGB 3바이트 또는 ARGB 4바이트
     * @param tint −1 ~ 1
     */
    public static Color tint(byte[] rgb, double tint) {
        int off = rgb.length == 4 ? 1 : 0;
        int r = rgb[off] & 0xFF;
        int g = rgb[off + 1] & 0xFF;
        int b = rgb[off + 2] & 0xFF;
        if (tint == 0) {
            return new Color(r, g, b);
        }
        // Excel 방식: HLS의 밝기에 색조 적용
        float[] hls = rgbToHls(r, g, b);
        double l = tint < 0 ? hls[1] * (1 + tint) : hls[1] * (1 - tint) + tint;
        return hlsToRgb(hls[0], (float) Math.max(0, Math.min(1, l)), hls[2]);
    }

    /** 두 색을 t(0~1) 비율로 섞음 (0이면 a, 1이면 b) — 그라데이션·색조 무늬용 */
    public static Color mix(Color a, Color b, float t) {
        t = Math.max(0, Math.min(1, t));
        return new Color(
                Math.round(a.getRed() + (b.getRed() - a.getRed()) * t),
                Math.round(a.getGreen() + (b.getGreen() - a.getGreen()) * t),
                Math.round(a.getBlue() + (b.getBlue() - a.getBlue()) * t));
    }

    /** "RRGGBB" 또는 "AARRGGBB" 문자열 → 색 (알파는 무시). 형식이 틀리면 null */
    public static Color parseHex(String hex) {
        if (hex == null) {
            return null;
        }
        String h = hex.trim();
        if (h.length() == 8) {
            h = h.substring(2);
        }
        if (h.length() != 6) {
            return null;
        }
        try {
            return new Color(Integer.parseInt(h, 16));
        } catch (NumberFormatException e) {
            return null;
        }
    }

    /** RGB(0~255) → {색상 H, 밝기 L, 채도 S} (각 0~1) */
    private static float[] rgbToHls(int r, int g, int b) {
        float rf = r / 255f;
        float gf = g / 255f;
        float bf = b / 255f;
        float max = Math.max(rf, Math.max(gf, bf));
        float min = Math.min(rf, Math.min(gf, bf));
        float h = 0;
        float s = 0;
        float l = (max + min) / 2;
        if (max != min) {
            float d = max - min;
            s = l > 0.5f ? d / (2 - max - min) : d / (max + min);
            if (max == rf) {
                h = (gf - bf) / d + (gf < bf ? 6 : 0);
            } else if (max == gf) {
                h = (bf - rf) / d + 2;
            } else {
                h = (rf - gf) / d + 4;
            }
            h /= 6;
        }
        return new float[] {h, l, s};
    }

    /** HLS(0~1) → RGB */
    private static Color hlsToRgb(float h, float l, float s) {
        float r;
        float g;
        float b;
        if (s == 0) {
            r = l;
            g = l;
            b = l;
        } else {
            float q = l < 0.5f ? l * (1 + s) : l + s - l * s;
            float p = 2 * l - q;
            r = hue(p, q, h + 1f / 3);
            g = hue(p, q, h);
            b = hue(p, q, h - 1f / 3);
        }
        return new Color(clamp(r), clamp(g), clamp(b));
    }

    /** HLS → RGB 변환의 보조 계산 (표준 공식) */
    private static float hue(float p, float q, float t) {
        if (t < 0) {
            t += 1;
        }
        if (t > 1) {
            t -= 1;
        }
        if (t < 1f / 6) {
            return p + (q - p) * 6 * t;
        }
        if (t < 0.5f) {
            return q;
        }
        if (t < 2f / 3) {
            return p + (q - p) * (2f / 3 - t) * 6;
        }
        return p;
    }

    /** 0~1 값을 0~255 정수로 (반올림, 범위 제한) */
    private static int clamp(float v) {
        return Math.max(0, Math.min(255, Math.round(v * 255)));
    }
}
