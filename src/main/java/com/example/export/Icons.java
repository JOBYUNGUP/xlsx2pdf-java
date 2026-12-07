package com.example.export;

import java.awt.Color;
import java.io.IOException;

/** 조건부 서식 아이콘 집합 (벡터로 직접 그림). 번호 0이 가장 낮은 값 */
final class Icons {

    static final String[] NAMES = {
        "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2",
        "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating",
        "5Quarters", "3Stars", "3Triangles", "5Boxes"
    };

    private static final Color RED = new Color(0xE6, 0x4B, 0x3C);
    private static final Color YELLOW = new Color(0xF5, 0xC1, 0x3B);
    private static final Color GREEN = new Color(0x3A, 0xA6, 0x55);
    private static final Color GRAY = new Color(0x80, 0x80, 0x80);
    private static final Color BLACK = new Color(0x40, 0x40, 0x40);
    private static final Color PINK = new Color(0xF4, 0xA0, 0xA0);
    private static final Color BLUE = new Color(0x2F, 0x6E, 0xBA);
    private static final Color GOLD = new Color(0xF5, 0xB4, 0x00);
    private static final Color LIGHT = new Color(0xD9, 0xD9, 0xD9);

    private Icons() {
    }

    static int count(String set) {
        if (set == null || set.isEmpty()) {
            return 0;
        }
        char c = set.charAt(0);
        return c >= '3' && c <= '5' ? c - '0' : 0;
    }

    /** (x, top)부터 size 크기 정사각형 안에 그림 */
    static void draw(Canvas g, String set, int idx, float x, float top, float s) throws IOException {
        int n = count(set);
        float cx = x + s / 2;
        float cy = top + s / 2;
        switch (set) {
            case "3Arrows":
                arrow(g, cx, cy, s, idx == 0 ? 180 : idx == 1 ? 90 : 0, idx == 0 ? RED : idx == 1 ? YELLOW : GREEN);
                break;
            case "3ArrowsGray":
                arrow(g, cx, cy, s, idx == 0 ? 180 : idx == 1 ? 90 : 0, GRAY);
                break;
            case "4Arrows":
                arrow(g, cx, cy, s, new int[] {180, 135, 45, 0}[idx], new Color[] {RED, YELLOW, YELLOW, GREEN}[idx]);
                break;
            case "4ArrowsGray":
                arrow(g, cx, cy, s, new int[] {180, 135, 45, 0}[idx], GRAY);
                break;
            case "5Arrows":
                arrow(g, cx, cy, s, new int[] {180, 135, 90, 45, 0}[idx],
                        new Color[] {RED, YELLOW, YELLOW, YELLOW, GREEN}[idx]);
                break;
            case "5ArrowsGray":
                arrow(g, cx, cy, s, new int[] {180, 135, 90, 45, 0}[idx], GRAY);
                break;
            case "3Flags":
                flag(g, x, top, s, idx == 0 ? RED : idx == 1 ? YELLOW : GREEN);
                break;
            case "3TrafficLights1":
                light(g, cx, cy, s, idx == 0 ? RED : idx == 1 ? YELLOW : GREEN, false);
                break;
            case "3TrafficLights2":
                light(g, cx, cy, s, idx == 0 ? RED : idx == 1 ? YELLOW : GREEN, true);
                break;
            case "4TrafficLights":
                light(g, cx, cy, s, new Color[] {BLACK, RED, YELLOW, GREEN}[idx], false);
                break;
            case "4RedToBlack":
                light(g, cx, cy, s, new Color[] {BLACK, GRAY, PINK, RED}[idx], false);
                break;
            case "3Signs":
                sign(g, cx, cy, s, idx);
                break;
            case "3Symbols":
                symbol(g, cx, cy, s, idx, true);
                break;
            case "3Symbols2":
                symbol(g, cx, cy, s, idx, false);
                break;
            case "4Rating":
                bars(g, x, top, s, idx + 1, 4);
                break;
            case "5Rating":
                bars(g, x, top, s, idx, 4);
                break;
            case "5Quarters":
                quarters(g, cx, cy, s, idx);
                break;
            case "3Stars":
                star(g, cx, cy, s, idx);
                break;
            case "3Triangles":
                triangle(g, cx, cy, s, idx);
                break;
            case "5Boxes":
                boxes(g, x, top, s, idx);
                break;
            default:
                light(g, cx, cy, s, n <= 0 ? GRAY : Colors.mix(RED, GREEN, idx / (float) Math.max(1, n - 1)), false);
        }
    }

    /** 방향: 0=위, 90=오른쪽, 180=아래 */
    private static void arrow(Canvas g, float cx, float cy, float s, double deg, Color c) throws IOException {
        float h = s * 0.9f;
        float[][] pts = {
            {0, -h / 2}, {h * 0.42f, -h * 0.05f}, {h * 0.16f, -h * 0.05f}, {h * 0.16f, h / 2},
            {-h * 0.16f, h / 2}, {-h * 0.16f, -h * 0.05f}, {-h * 0.42f, -h * 0.05f}
        };
        double a = Math.toRadians(deg);
        float[] xs = new float[pts.length];
        float[] ys = new float[pts.length];
        for (int i = 0; i < pts.length; i++) {
            xs[i] = (float) (cx + pts[i][0] * Math.cos(a) - pts[i][1] * Math.sin(a));
            ys[i] = (float) (cy + pts[i][0] * Math.sin(a) + pts[i][1] * Math.cos(a));
        }
        g.fillPolygon(xs, ys, c);
    }

    private static void flag(Canvas g, float x, float top, float s, Color c) throws IOException {
        g.line(x + s * 0.25f, top + s * 0.08f, x + s * 0.25f, top + s * 0.95f, BLACK, s * 0.07f, null);
        g.fillPolygon(new float[] {x + s * 0.28f, x + s * 0.9f, x + s * 0.28f},
                new float[] {top + s * 0.08f, top + s * 0.3f, top + s * 0.55f}, c);
    }

    private static void light(Canvas g, float cx, float cy, float s, Color c, boolean box) throws IOException {
        if (box) {
            g.roundRect(cx - s / 2, cy - s / 2, s, s, s * 0.2f, BLACK, null, 0);
        }
        float r = s * (box ? 0.36f : 0.44f);
        g.ellipse(cx - r, cy - r, r * 2, r * 2, c, Colors.mix(c, Color.BLACK, 0.3f), s * 0.04f);
    }

    private static void sign(Canvas g, float cx, float cy, float s, int idx) throws IOException {
        float r = s * 0.46f;
        if (idx == 0) {
            g.fillPolygon(new float[] {cx, cx + r, cx, cx - r}, new float[] {cy - r, cy, cy + r, cy}, RED);
        } else if (idx == 1) {
            g.fillPolygon(new float[] {cx, cx + r, cx - r}, new float[] {cy - r, cy + r * 0.8f, cy + r * 0.8f}, YELLOW);
        } else {
            g.ellipse(cx - r, cy - r, r * 2, r * 2, GREEN, null, 0);
        }
    }

    private static void symbol(Canvas g, float cx, float cy, float s, int idx, boolean circled) throws IOException {
        float r = s * 0.45f;
        Color c = idx == 0 ? RED : idx == 1 ? YELLOW : GREEN;
        Color mark = circled ? Color.WHITE : c;
        if (circled) {
            g.ellipse(cx - r, cy - r, r * 2, r * 2, c, null, 0);
        }
        float w = s * (circled ? 0.11f : 0.16f);
        float k = r * 0.5f;
        if (idx == 0) {
            g.line(cx - k, cy - k, cx + k, cy + k, mark, w, null);
            g.line(cx - k, cy + k, cx + k, cy - k, mark, w, null);
        } else if (idx == 1) {
            g.line(cx, cy - k * 1.2f, cx, cy + k * 0.3f, mark, w, null);
            g.fillRect(cx - w / 2, cy + k * 0.65f, w, w, mark);
        } else {
            g.polyline(new float[] {cx - k, cx - k * 0.2f, cx + k}, new float[] {cy, cy + k * 0.7f, cy - k * 0.8f},
                    mark, w, false);
        }
    }

    private static void bars(Canvas g, float x, float top, float s, int filled, int total) throws IOException {
        float bw = s / (total * 1.6f);
        for (int i = 0; i < total; i++) {
            float h = s * (0.3f + 0.7f * (i + 1) / total);
            float bx = x + s * 0.08f + i * bw * 1.6f;
            g.fillRect(bx, top + s - h, bw, h, i < filled ? BLUE : LIGHT);
        }
    }

    private static void quarters(Canvas g, float cx, float cy, float s, int idx) throws IOException {
        float r = s * 0.44f;
        g.ellipse(cx - r, cy - r, r * 2, r * 2, Color.WHITE, BLACK, s * 0.06f);
        if (idx == 4) {
            g.ellipse(cx - r, cy - r, r * 2, r * 2, BLACK, null, 0);
        } else if (idx > 0) {
            g.pieSlice(cx, cy, r, 0, 90 * idx, BLACK, null, 0, 0);
        }
    }

    private static void star(Canvas g, float cx, float cy, float s, int idx) throws IOException {
        float r = s * 0.5f;
        float ri = r * 0.42f;
        float[] xs = new float[10];
        float[] ys = new float[10];
        for (int i = 0; i < 10; i++) {
            double a = Math.toRadians(i * 36);
            float rr = i % 2 == 0 ? r : ri;
            xs[i] = (float) (cx + rr * Math.sin(a));
            ys[i] = (float) (cy + r * 0.1f - rr * Math.cos(a));
        }
        g.fillPolygon(xs, ys, idx == 2 ? GOLD : Color.WHITE);
        if (idx == 1) {
            g.save();
            g.clip(cx - r, cy - r, r, r * 2);
            g.fillPolygon(xs, ys, GOLD);
            g.restore();
        }
        g.polyline(xs, ys, GOLD, s * 0.05f, true);
    }

    private static void triangle(Canvas g, float cx, float cy, float s, int idx) throws IOException {
        float r = s * 0.4f;
        if (idx == 0) {
            g.fillPolygon(new float[] {cx - r, cx + r, cx}, new float[] {cy - r * 0.6f, cy - r * 0.6f, cy + r * 0.7f}, RED);
        } else if (idx == 1) {
            g.fillRect(cx - r * 0.8f, cy - s * 0.07f, r * 1.6f, s * 0.14f, YELLOW);
        } else {
            g.fillPolygon(new float[] {cx - r, cx + r, cx}, new float[] {cy + r * 0.6f, cy + r * 0.6f, cy - r * 0.7f}, GREEN);
        }
    }

    private static void boxes(Canvas g, float x, float top, float s, int idx) throws IOException {
        float b = s * 0.42f;
        float gap = s * 0.08f;
        for (int i = 0; i < 4; i++) {
            float bx = x + (i % 2) * (b + gap) + s * 0.04f;
            float by = top + (i / 2) * (b + gap) + s * 0.04f;
            g.fillRect(bx, by, b, b, i < idx ? BLUE : LIGHT);
        }
    }
}
