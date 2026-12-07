package com.example.export;

import java.awt.Color;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/** DrawingML(도형·차트) XML 조각에서 색, 채우기, 선 정보를 읽는 도우미 */
final class Dml {

    /** 채우기 없음 표시용 */
    static final Color NONE = new Color(0, 0, 0, 0);

    private static final Pattern COLOR = Pattern.compile(
            "<a:(srgbClr|schemeClr|sysClr|prstClr|scrgbClr)\\b([^>]*?)(/>|>(.*?)</a:\\1>)", Pattern.DOTALL);
    private static final Pattern VAL = Pattern.compile("\\bval=\"([^\"]*)\"");
    private static final Pattern LAST = Pattern.compile("\\blastClr=\"([0-9A-Fa-f]{6})\"");
    private static final Pattern MOD = Pattern.compile("<a:(lumMod|lumOff|shade|tint|alpha)\\b[^>]*\\bval=\"(\\d+)\"");

    private Dml() {
    }

    /** 조각 안의 첫 번째 색 */
    static Color color(String frag, Colors colors) {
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

    private static int clamp(double v) {
        return (int) Math.max(0, Math.min(255, Math.round(v * 255)));
    }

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
    static Color fill(String spPr, Colors colors) {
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
    static Object[] line(String spPr, Colors colors) {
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

    static String removeBlock(String xml, String qname) {
        String b = block(xml, qname);
        return b == null ? xml : xml.replace(b, "");
    }

    static String attr(String tagText, String name) {
        Matcher m = Pattern.compile("\\b" + name + "=\"([^\"]*)\"").matcher(tagText);
        return m.find() ? m.group(1) : null;
    }

    static String unescape(String s) {
        return s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", "\"").replace("&apos;", "'")
                .replace("&amp;", "&");
    }
}
