package com.example.export;

import java.awt.Color;

import org.apache.poi.xssf.model.ThemesTable;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/** POI 색 → RGB (테마 색, 색조(tint), 사용자 팔레트 반영) */
final class Colors {

    private final ThemesTable theme;

    Colors(XSSFWorkbook wb) {
        this.theme = wb.getStylesSource().getTheme();
    }

    /** 자동 색이거나 지정이 없으면 null */
    Color rgb(org.apache.poi.ss.usermodel.Color c) {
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
    Color themeColor(int index, double tint) {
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

    static Color tint(byte[] rgb, double tint) {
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

    static Color mix(Color a, Color b, float t) {
        t = Math.max(0, Math.min(1, t));
        return new Color(
                Math.round(a.getRed() + (b.getRed() - a.getRed()) * t),
                Math.round(a.getGreen() + (b.getGreen() - a.getGreen()) * t),
                Math.round(a.getBlue() + (b.getBlue() - a.getBlue()) * t));
    }

    static Color parseHex(String hex) {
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

    private static int clamp(float v) {
        return Math.max(0, Math.min(255, Math.round(v * 255)));
    }
}
