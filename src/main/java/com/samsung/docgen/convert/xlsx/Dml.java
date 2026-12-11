package com.samsung.docgen.convert.xlsx;

import java.awt.Color;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import com.samsung.docgen.render.pdf.Colors;

/**
 * DrawingML(도형·차트) XML 조각에서 색, 채우기, 선 정보를 읽는 도우미.
 * <p>엑셀 도형·차트의 서식은 POI 경량 스키마로 다루기 어려워, {@link Drawings#xml}로 접두어를 a:/c:로 통일한
 * XML 문자열을 정규식과 간단한 태그 검색으로 읽습니다. 입력은 이미 XML 파서를 거친 POI 객체를 다시 쓴 문자열이므로
 * 형식이 올바르다고 가정합니다.
 * <p>색 표현: srgbClr(RGB), schemeClr(테마 색 이름), sysClr(시스템 색, lastClr 값 사용), prstClr(이름 색),
 * scrgbClr(백분율 RGB)과 그 안의 변경자(lumMod·lumOff 밝기, shade 어둡게, tint 밝게, alpha 투명도).
 */
/** DrawingML(도형·차트) XML 조각에서 색, 채우기, 선 정보를 읽는 도우미 */
public final class Dml {

    /** 채우기 없음 표시용 */
    public static final Color NONE = new Color(0, 0, 0, 0);

    /** 색 요소 하나 (종류, 속성, 변경자 내용) */
    private static final Pattern COLOR = Pattern.compile(
            "<a:(srgbClr|schemeClr|sysClr|prstClr|scrgbClr)\\b([^>]*?)(/>|>(.*?)</a:\\1>)", Pattern.DOTALL);
    private static final Pattern VAL = Pattern.compile("\\bval=\"([^\"]*)\"");
    private static final Pattern LAST = Pattern.compile("\\blastClr=\"([0-9A-Fa-f]{6})\"");
    /** 색 변경자 (값은 1/1000 % 단위: 100000 = 100%) */
    private static final Pattern MOD = Pattern.compile("<a:(lumMod|lumOff|shade|tint|alpha)\\b[^>]*\\bval=\"(\\d+)\"");

    private Dml() {
    }

    /** 조각 안의 첫 번째 색 */
    public static Color color(String frag, Colors colors) {
        if (frag == null) {
            return null;
        }
        Matcher m = COLOR.matcher(frag);
        if (!m.find()) {
            return null;
        }
        String kind = m.group(1);
        String attrs = m.group(2);
        String mods = m.group(4) == null ? "" : m.group(4);
        Matcher v = VAL.matcher(attrs);
        String val = v.find() ? v.group(1) : "";
        Color base;
        if (kind.equals("srgbClr")) {
            base = Colors.parseHex(val);
        } else if (kind.equals("schemeClr")) {
            base = scheme(val, colors);
        } else if (kind.equals("sysClr")) {
            Matcher l = LAST.matcher(attrs);
            base = l.find() ? Colors.parseHex(l.group(1)) : ("window".equals(val) ? Color.WHITE : Color.BLACK);
        } else if (kind.equals("prstClr")) {
            base = preset(val);
        } else {
            base = Color.BLACK;
        }
        if (base == null) {
            return null;
        }
        return modify(base, mods);
    }

    /** 테마 색 이름(bg1, tx1, accent1~6, hlink …) → 색 */
    static Color scheme(String name, Colors colors) {
        int idx;
        switch (name) {
            case "bg1":
            case "lt1":
                idx = 0;
                break;
            case "tx1":
            case "dk1":
                idx = 1;
                break;
            case "bg2":
            case "lt2":
                idx = 2;
                break;
            case "tx2":
            case "dk2":
                idx = 3;
                break;
            case "accent1":
                idx = 4;
                break;
            case "accent2":
                idx = 5;
                break;
            case "accent3":
                idx = 6;
                break;
            case "accent4":
                idx = 7;
                break;
            case "accent5":
                idx = 8;
                break;
            case "accent6":
                idx = 9;
                break;
            case "hlink":
                idx = 10;
                break;
            case "folHlink":
                idx = 11;
                break;
            default:
                idx = 1;
        }
        Color c = colors.themeColor(idx, 0);
        if (c != null) {
            return c;
        }
        // 테마가 없으면 Office 기본 테마
        String[] office = {"FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000",
            "5B9BD5", "70AD47", "0563C1", "954F72"};
        return Colors.parseHex(office[idx]);
    }

    /** 테마 강조색 1~6 */
    static Color accent(int i, Colors colors) {
        return scheme("accent" + (i % 6 + 1), colors);
    }

    /** 이름 색 (자주 쓰는 것만, 그 밖은 검정) */
    private static Color preset(String n) {
        switch (n) {
            case "white":
                return Color.WHITE;
            case "red":
                return Color.RED;
            case "green":
                return new Color(0, 128, 0);
            case "blue":
                return Color.BLUE;
            case "yellow":
                return Color.YELLOW;
            case "gray":
            case "grey":
                return Color.GRAY;
            default:
                return Color.BLACK;
        }
    }

    /** 색 변경자를 차례로 적용 (lumMod/lumOff는 HLS 밝기에, shade/tint는 RGB에) */
    private static Color modify(Color c, String mods) {
        if (mods.isEmpty()) {
            return c;
        }
        float[] hsl = java.awt.Color.RGBtoHSB(c.getRed(), c.getGreen(), c.getBlue(), null);
        // HSL 밝기 조정은 RGB 근사로 처리
        double r = c.getRed() / 255.0;
        double g = c.getGreen() / 255.0;
        double b = c.getBlue() / 255.0;
        Matcher m = MOD.matcher(mods);
        double lumMod = 1;
        double lumOff = 0;
        int alpha = 255;
        while (m.find()) {
            double v = Integer.parseInt(m.group(2)) / 100000.0;
            switch (m.group(1)) {
                case "lumMod":
                    lumMod = v;
                    break;
                case "lumOff":
                    lumOff = v;
                    break;
                case "shade":
                    r *= v;
                    g *= v;
                    b *= v;
                    break;
                case "tint":
                    r = 1 - (1 - r) * v;
                    g = 1 - (1 - g) * v;
                    b = 1 - (1 - b) * v;
                    break;
                case "alpha":
                    alpha = (int) Math.round(v * 255);
                    break;
                default:
                    break;
            }
        }
        if (lumMod != 1 || lumOff != 0) {
            double max = Math.max(r, Math.max(g, b));
            double min = Math.min(r, Math.min(g, b));
            double l = (max + min) / 2;
            double nl = Math.max(0, Math.min(1, l * lumMod + lumOff));
            Color t = Colors.tint(new byte[] {(byte) Math.round(r * 255), (byte) Math.round(g * 255),
                (byte) Math.round(b * 255)}, 0);
            // 밝기만 바꿈: HLS로 변환해 L 교체
            float[] hls = rgbToHls(t);
            Color out = hlsToRgb(hls[0], (float) nl, hls[2]);
            return alpha < 255 ? new Color(out.getRed(), out.getGreen(), out.getBlue(), alpha) : out;
        }
        hsl[0] = 0;
        Color out = new Color(clamp(r), clamp(g), clamp(b));
        return alpha < 255 ? new Color(out.getRed(), out.getGreen(), out.getBlue(), alpha) : out;
    }

    /** 0~1 → 0~255 */
    private static int clamp(double v) {
        return (int) Math.max(0, Math.min(255, Math.round(v * 255)));
    }

    /** RGB → {H, L, S} */
    private static float[] rgbToHls(Color c) {
        float r = c.getRed() / 255f;
        float g = c.getGreen() / 255f;
        float b = c.getBlue() / 255f;
        float max = Math.max(r, Math.max(g, b));
        float min = Math.min(r, Math.min(g, b));
        float h = 0;
        float s = 0;
        float l = (max + min) / 2;
        if (max != min) {
            float d = max - min;
            s = l > 0.5f ? d / (2 - max - min) : d / (max + min);
            if (max == r) {
                h = (g - b) / d + (g < b ? 6 : 0);
            } else if (max == g) {
                h = (b - r) / d + 2;
            } else {
                h = (r - g) / d + 4;
            }
            h /= 6;
        }
        return new float[] {h, l, s};
    }

    /** HLS → RGB */
    private static Color hlsToRgb(float h, float l, float s) {
        if (s == 0) {
            int v = Math.round(l * 255);
            return new Color(v, v, v);
        }
        float q = l < 0.5f ? l * (1 + s) : l + s - l * s;
        float p = 2 * l - q;
        return new Color(Math.round(hue(p, q, h + 1f / 3) * 255), Math.round(hue(p, q, h) * 255),
                Math.round(hue(p, q, h - 1f / 3) * 255));
    }

    /** HLS → RGB 보조 계산 */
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

    // ------------------------------------------------------------------ spPr

    /** 요소 블록 추출 (첫 번째) */
    static String block(String xml, String qname) {
        if (xml == null) {
            return null;
        }
        int s = indexOfTag(xml, qname, 0);
        if (s < 0) {
            return null;
        }
        int gt = xml.indexOf('>', s);
        if (gt < 0) {
            return null;
        }
        if (xml.charAt(gt - 1) == '/') {
            return xml.substring(s, gt + 1);
        }
        int depth = 1;
        int i = gt + 1;
        String open = "<" + qname;
        String close = "</" + qname + ">";
        while (depth > 0) {
            int no = indexOfTag(xml, qname, i);
            int nc = xml.indexOf(close, i);
            if (nc < 0) {
                return xml.substring(s);
            }
            if (no >= 0 && no < nc) {
                int g2 = xml.indexOf('>', no);
                if (g2 > 0 && xml.charAt(g2 - 1) != '/') {
                    depth++;
                }
                i = g2 + 1;
            } else {
                depth--;
                i = nc + close.length();
            }
        }
        return open.isEmpty() ? null : xml.substring(s, i);
    }

    /** 태그 시작 위치 (이름이 정확히 같은 것만: "&lt;a:ln"이 "&lt;a:lnRef"에 맞지 않게) */
    private static int indexOfTag(String xml, String qname, int from) {
        String open = "<" + qname;
        int i = xml.indexOf(open, from);
        while (i >= 0) {
            char c = i + open.length() < xml.length() ? xml.charAt(i + open.length()) : ' ';
            if (c == ' ' || c == '>' || c == '/' || c == '\n' || c == '\t' || c == '\r') {
                return i;
            }
            i = xml.indexOf(open, i + 1);
        }
        return -1;
    }

    /** spPr의 채우기: null=지정 없음, NONE=채우기 없음 */
    public static Color fill(String spPr, Colors colors) {
        if (spPr == null) {
            return null;
        }
        String noLine = removeBlock(spPr, "a:ln");
        if (indexOfTag(noLine, "a:noFill", 0) >= 0 && indexOfTag(noLine, "a:solidFill", 0) < 0
                && indexOfTag(noLine, "a:gradFill", 0) < 0) {
            return NONE;
        }
        String solid = block(noLine, "a:solidFill");
        if (solid != null) {
            return color(solid, colors);
        }
        String grad = block(noLine, "a:gradFill");
        if (grad != null) {
            return color(grad, colors); // 첫 색으로 근사
        }
        return null;
    }

    /** 선 {색(NONE=없음, null=지정 없음), 굵기 pt} */
    public static Object[] line(String spPr, Colors colors) {
        String ln = block(spPr, "a:ln");
        if (ln == null) {
            return new Object[] {null, null};
        }
        Float w = null;
        Matcher m = Pattern.compile("<a:ln\\b[^>]*\\bw=\"(\\d+)\"").matcher(ln);
        if (m.find()) {
            w = Integer.parseInt(m.group(1)) / 12700f;
        }
        if (indexOfTag(ln, "a:noFill", 0) >= 0) {
            return new Object[] {NONE, w};
        }
        String solid = block(ln, "a:solidFill");
        return new Object[] {solid == null ? null : color(solid, colors), w};
    }

    /** 첫 번째 요소 블록을 지운 문자열 (예: 선 블록 안 색을 채우기 색으로 잘못 읽지 않게) */
    static String removeBlock(String xml, String qname) {
        String b = block(xml, qname);
        return b == null ? xml : xml.replace(b, "");
    }

    /** 태그 글자에서 속성 값 (없으면 null, 이스케이프는 풀지 않음) */
    static String attr(String tagText, String name) {
        Matcher m = Pattern.compile("\\b" + name + "=\"([^\"]*)\"").matcher(tagText);
        return m.find() ? m.group(1) : null;
    }

    /** XML 기본 문자 참조 풀기 (&amp;amp;는 마지막에 풀어 이중 해석 방지) */
    static String unescape(String s) {
        return s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", "\"").replace("&apos;", "'")
                .replace("&amp;", "&");
    }
}
