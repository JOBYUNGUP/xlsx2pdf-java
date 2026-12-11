package com.samsung.docgen.convert.pptx;

import java.awt.Color;
import java.awt.Graphics2D;
import java.awt.Paint;

import org.apache.poi.sl.draw.DrawPaint;
import org.apache.poi.sl.usermodel.AbstractColorStyle;
import org.apache.poi.sl.usermodel.ColorStyle;
import org.apache.poi.sl.usermodel.Insets2D;
import org.apache.poi.sl.usermodel.PaintStyle;
import org.apache.poi.sl.usermodel.PaintStyle.GradientPaint;
import org.apache.poi.sl.usermodel.PaintStyle.GradientPaint.GradientType;
import org.apache.poi.sl.usermodel.PaintStyle.PaintModifier;
import org.apache.poi.sl.usermodel.PaintStyle.SolidPaint;
import org.apache.poi.sl.usermodel.PlaceableShape;

/**
 * 색 변환을 PowerPoint와 같게 계산하는 DrawPaint.
 *
 * POI는 tint/shade를 HSL 밝기로 처리해 표 스타일·테마 색이 PowerPoint보다 진하게 나옵니다.
 * PowerPoint는 tint/shade를 선형 RGB(scRGB)에서, lumMod/lumOff·satMod·hueMod는 HSL에서 계산합니다.
 */
class SlidePaint extends DrawPaint {

    /** 이 도형의 채우기 대신 쓸 칠 (무늬 채우기). 없으면 null */
    private final Paint override;

    SlidePaint(PlaceableShape<?, ?> shape) {
        this(shape, null);
    }

    SlidePaint(PlaceableShape<?, ?> shape, Paint override) {
        super(shape);
        this.override = override;
    }

    @Override
    public Paint getPaint(Graphics2D graphics, PaintStyle paint, PaintModifier modifier) {
        if (override != null && modifier != PaintModifier.NONE) {
            return override;
        }
        return super.getPaint(graphics, paint, modifier);
    }

    /** 그림 채우기를 직접 처리하는 쪽 (그림 렌더러) */
    interface Textures {
        Paint stretch(PaintStyle.TexturePaint fill, java.awt.geom.Rectangle2D bounds);
    }

    /** 그림 채우기: 늘이기(scale 없음)면 이 모듈 그림 채우기(벡터 출력에 원본 그림), 바둑판식이면 POI 기본 */
    @Override
    protected Paint getTexturePaint(PaintStyle.TexturePaint fill, Graphics2D graphics) {
        Object h = graphics == null ? null : graphics.getRenderingHint(org.apache.poi.sl.draw.Drawable.IMAGE_RENDERER);
        if (h instanceof Textures && fill.getScale() == null) {
            java.awt.geom.Rectangle2D a = org.apache.poi.sl.draw.DrawShape.getAnchor(graphics, shape);
            if (a != null && a.getWidth() > 0 && a.getHeight() > 0) {
                Paint p = ((Textures) h).stretch(fill, a);
                if (p != null) {
                    return p;
                }
            }
        }
        return super.getTexturePaint(fill, graphics);
    }

    @Override
    protected Paint getSolidPaint(SolidPaint fill, Graphics2D graphics, PaintModifier modifier) {
        return color(fill.getSolidColor(), modifier);
    }

    /** 그라데이션: 색을 먼저 보정(tint/shade 등)하고, 선형은 길이 보정, 경로형(사각형·원형)은 PathGradient로 */
    @Override
    protected Paint getGradientPaint(final GradientPaint fill, Graphics2D graphics) {
        ColorStyle[] src = fill.getGradientColors();
        final ColorStyle[] done = new ColorStyle[src == null ? 0 : src.length];
        for (int i = 0; i < done.length; i++) {
            done[i] = plain(color(src[i], PaintModifier.NORM));
        }
        GradientPaint proxy = new GradientPaint() {
            @Override
            public double getGradientAngle() {
                return fill.getGradientAngle();
            }

            @Override
            public ColorStyle[] getGradientColors() {
                return done;
            }

            @Override
            public float[] getGradientFractions() {
                return fill.getGradientFractions();
            }

            @Override
            public boolean isRotatedWithShape() {
                return fill.isRotatedWithShape();
            }

            @Override
            public GradientType getGradientType() {
                return fill.getGradientType();
            }

            @Override
            public Insets2D getFillToInsets() {
                return fill.getFillToInsets();
            }
        };
        // 위치 순으로 정렬한 색 멈춤점
        float[] fr = fill.getGradientFractions();
        int n = Math.min(fr == null ? 0 : fr.length, done.length);
        if (n == 0) {
            return null;
        }
        java.util.TreeMap<Float, Color> stops = new java.util.TreeMap<Float, Color>();
        for (int i = 0; i < n; i++) {
            stops.put(Math.max(0f, Math.min(1f, fr[i])), done[i].getColor() == null ? new Color(0, 0, 0, 0)
                    : withAlpha(done[i].getColor(), done[i].getAlpha()));
        }
        float[] f = new float[stops.size()];
        Color[] c = new Color[stops.size()];
        int k = 0;
        for (java.util.Map.Entry<Float, Color> e : stops.entrySet()) {
            f[k] = e.getKey();
            c[k++] = e.getValue();
        }
        GradientType type = fill.getGradientType();
        if (type != GradientType.linear) {
            java.awt.geom.Rectangle2D anchor = org.apache.poi.sl.draw.DrawShape.getAnchor(graphics, shape);
            if (anchor == null) {
                return null;
            }
            return new PathGradient(anchor, fill.getFillToInsets(), f, c, type == GradientType.circular);
        }
        Paint p = super.getGradientPaint(proxy, graphics);
        if (p instanceof java.awt.LinearGradientPaint) {
            java.awt.LinearGradientPaint lp = (java.awt.LinearGradientPaint) p;
            Object[] rs = resample(f, c);
            java.awt.geom.Point2D p1 = lp.getStartPoint();
            java.awt.geom.Point2D p2 = lp.getEndPoint();
            // POI 오류 보정: 시작점을 중심-대각선/2, 끝점을 오른쪽 끝으로 잡아 길이·중심이 어긋남.
            // OOXML: 중심을 지나는 방향선에 도형 모서리를 투영한 범위가 0~1
            java.awt.geom.Rectangle2D an = org.apache.poi.sl.draw.DrawShape.getAnchor(graphics, shape);
            if (an != null) {
                double dx = p2.getX() - an.getCenterX();
                double dy = p2.getY() - an.getCenterY();
                double len = Math.hypot(dx, dy);
                if (len > 1e-9) {
                    dx /= len;
                    dy /= len;
                    double half = (an.getWidth() * Math.abs(dx) + an.getHeight() * Math.abs(dy)) / 2;
                    if (half > 1e-6) {
                        p1 = new java.awt.geom.Point2D.Double(an.getCenterX() - dx * half, an.getCenterY() - dy * half);
                        p2 = new java.awt.geom.Point2D.Double(an.getCenterX() + dx * half, an.getCenterY() + dy * half);
                    }
                }
            }
            return new java.awt.LinearGradientPaint(p1, p2, (float[]) rs[0],
                    (Color[]) rs[1], lp.getCycleMethod(), java.awt.MultipleGradientPaint.ColorSpaceType.SRGB,
                    lp.getTransform());
        }
        return p;
    }

    private static Color withAlpha(Color c, int alpha) {
        int a = alpha == -1 ? 255 : (int) Math.round(Math.max(0, Math.min(100000, alpha)) * 255.0 / 100000);
        return new Color(c.getRed(), c.getGreen(), c.getBlue(), a);
    }

    /**
     * PowerPoint 그라데이션 보간: 선형 RGB에서, 구간마다 (1-cos πt)/2 곡선으로 변함.
     * (PowerPoint "PDF로 저장" 결과를 재어 확인: 25% 지점 0.14, 50% 0.5, 75% 0.86)
     * PDF 셰이딩은 sRGB 선형 보간이므로 구간을 잘게 나눠 근사합니다.
     */
    static Object[] resample(float[] f, Color[] c) {
        final int steps = 16;
        int n = f.length;
        if (n == 1) {
            return new Object[] {new float[] {0f, 1f}, new Color[] {c[0], c[0]}};
        }
        java.util.List<Float> nf = new java.util.ArrayList<Float>();
        java.util.List<Color> nc = new java.util.ArrayList<Color>();
        if (f[0] > 0) {
            nf.add(0f);
            nc.add(c[0]);
        }
        for (int i = 0; i < n - 1; i++) {
            float a = f[i];
            float b = f[i + 1];
            for (int s = 0; s < steps; s++) {
                float t = s / (float) steps;
                float pos = a + (b - a) * t;
                if (!nf.isEmpty() && pos <= nf.get(nf.size() - 1)) {
                    continue;
                }
                nf.add(pos);
                nc.add(mix(c[i], c[i + 1], t));
            }
        }
        if (nf.isEmpty() || f[n - 1] > nf.get(nf.size() - 1)) {
            nf.add(f[n - 1]);
            nc.add(c[n - 1]);
        }
        if (nf.get(nf.size() - 1) < 1f) {
            nf.add(1f);
            nc.add(c[n - 1]);
        }
        if (nf.size() < 2) {
            return new Object[] {new float[] {0f, 1f}, new Color[] {c[0], c[n - 1]}};
        }
        float[] rf = new float[nf.size()];
        for (int i = 0; i < rf.length; i++) {
            rf[i] = nf.get(i);
        }
        return new Object[] {rf, nc.toArray(new Color[0])};
    }

    /** 두 색 사이 t 위치 (선형 RGB, 곡선 보간) */
    static Color mix(Color a, Color b, double t) {
        double e = (1 - Math.cos(Math.PI * Math.max(0, Math.min(1, t)))) / 2;
        double r = gamma(linear(a.getRed() / 255.0) * (1 - e) + linear(b.getRed() / 255.0) * e);
        double g = gamma(linear(a.getGreen() / 255.0) * (1 - e) + linear(b.getGreen() / 255.0) * e);
        double bl = gamma(linear(a.getBlue() / 255.0) * (1 - e) + linear(b.getBlue() / 255.0) * e);
        double al = (a.getAlpha() * (1 - e) + b.getAlpha() * e) / 255.0;
        return new Color(to255(r), to255(g), to255(bl), to255(al));
    }

    /** 경로 그라데이션 (사각형·원형): 가운데 사각형(fillToRect)에서 바깥으로 */
    static final class PathGradient implements Paint {
        private final java.awt.geom.Rectangle2D bounds;
        private final double fx0;
        private final double fy0;
        private final double fx1;
        private final double fy1;
        private final float[] f;
        private final Color[] c;
        private final boolean circle;
        private final boolean opaque;

        /**
         * @param fillTo 가운데 사각형 (도형 크기 비율 여백, null이면 가운데 점)
         * @param f      정지점 위치 (0~1, 오름차순)
         * @param c      정지점 색
         * @param circle true면 원형, false면 사각형 퍼짐
         */
        PathGradient(java.awt.geom.Rectangle2D bounds, Insets2D fillTo, float[] f, Color[] c, boolean circle) {
            this.bounds = bounds;
            Insets2D in = fillTo == null ? new Insets2D(0.5, 0.5, 0.5, 0.5) : fillTo;
            double l = clamp(in.left);
            double r = clamp(in.right);
            double t = clamp(in.top);
            double b = clamp(in.bottom);
            fx0 = bounds.getX() + bounds.getWidth() * Math.min(l, 1 - r);
            fx1 = bounds.getX() + bounds.getWidth() * Math.max(l, 1 - r);
            fy0 = bounds.getY() + bounds.getHeight() * Math.min(t, 1 - b);
            fy1 = bounds.getY() + bounds.getHeight() * Math.max(t, 1 - b);
            this.f = f;
            this.c = c;
            this.circle = circle;
            boolean op = true;
            for (Color x : c) {
                op &= x.getAlpha() == 255;
            }
            this.opaque = op;
        }

        @Override
        public int getTransparency() {
            return opaque ? OPAQUE : TRANSLUCENT;
        }

        /** 점 (x, y)의 그라데이션 위치 (가운데 사각형 안이면 0, 도형 가장자리 1) */
        double position(double x, double y) {
            double dx = 0;
            double dy = 0;
            if (x < fx0) {
                dx = (fx0 - x) / Math.max(1e-6, fx0 - bounds.getMinX());
            } else if (x > fx1) {
                dx = (x - fx1) / Math.max(1e-6, bounds.getMaxX() - fx1);
            }
            if (y < fy0) {
                dy = (fy0 - y) / Math.max(1e-6, fy0 - bounds.getMinY());
            } else if (y > fy1) {
                dy = (y - fy1) / Math.max(1e-6, bounds.getMaxY() - fy1);
            }
            double t = circle ? Math.sqrt(dx * dx + dy * dy) / Math.sqrt(2) : Math.max(dx, dy);
            return Math.max(0, Math.min(1, t));
        }

        /** 위치 t의 색 (정지점 사이 선형 보간) */
        int argb(double t) {
            int i = 0;
            while (i < f.length - 1 && t > f[i + 1]) {
                i++;
            }
            Color col;
            if (t <= f[0]) {
                col = c[0];
            } else if (i >= f.length - 1) {
                col = c[c.length - 1];
            } else {
                double span = f[i + 1] - f[i];
                col = mix(c[i], c[i + 1], span <= 0 ? 1 : (t - f[i]) / span);
            }
            return col.getRGB();
        }

        /** 래스터 칠하기 (화소마다 위치를 계산) */
        @Override
        public java.awt.PaintContext createContext(java.awt.image.ColorModel cm, java.awt.Rectangle deviceBounds,
                java.awt.geom.Rectangle2D userBounds, java.awt.geom.AffineTransform xform,
                java.awt.RenderingHints hints) {
            java.awt.geom.AffineTransform inv;
            try {
                inv = xform.createInverse();
            } catch (java.awt.geom.NoninvertibleTransformException e) {
                inv = new java.awt.geom.AffineTransform();
            }
            final java.awt.geom.AffineTransform toUser = inv;
            return new java.awt.PaintContext() {
                @Override
                public void dispose() {
                }

                @Override
                public java.awt.image.ColorModel getColorModel() {
                    return java.awt.image.ColorModel.getRGBdefault();
                }

                @Override
                public java.awt.image.Raster getRaster(int x, int y, int w, int h) {
                    java.awt.image.WritableRaster r = getColorModel().createCompatibleWritableRaster(w, h);
                    int[] row = new int[w];
                    double[] pt = new double[2];
                    for (int j = 0; j < h; j++) {
                        for (int i = 0; i < w; i++) {
                            pt[0] = x + i + 0.5;
                            pt[1] = y + j + 0.5;
                            toUser.transform(pt, 0, pt, 0, 1);
                            row[i] = argb(position(pt[0], pt[1]));
                        }
                        r.setDataElements(0, j, w, 1, row);
                    }
                    return r;
                }
            };
        }
    }

    // ------------------------------------------------------------------ XML

    private static final String NS_A = "declare namespace a='http://schemas.openxmlformats.org/drawingml/2006/main' ";

    /**
     * 상대 경로(a: 접두어)로 첫 요소 찾기. XmlObject.selectPath는 결과 형식에 따라 ArrayStoreException이
     * 나므로 커서로 찾습니다.
     */
    static org.apache.xmlbeans.XmlObject first(org.apache.xmlbeans.XmlObject o, String path) {
        if (o == null) {
            return null;
        }
        org.apache.xmlbeans.XmlCursor c = o.newCursor();
        try {
            c.selectPath(NS_A + path);
            return c.toNextSelection() ? c.getObject() : null;
        } catch (RuntimeException e) {
            return null;
        } finally {
            c.dispose();
        }
    }

    // ------------------------------------------------------------------ 무늬 채우기

    /** 도형 속성(spPr)의 무늬 채우기 → 칠. 없으면 null */
    static Paint pattern(org.apache.poi.sl.usermodel.Shape<?, ?> shape) {
        if (!(shape instanceof org.apache.poi.xslf.usermodel.XSLFShape)) {
            return null;
        }
        try {
            org.apache.poi.xslf.usermodel.XSLFShape xs = (org.apache.poi.xslf.usermodel.XSLFShape) shape;
            // 경량 스키마에는 CTPatternFillProperties가 없어 일반 XML로 읽음
            org.apache.xmlbeans.XmlObject r = first(xs.getXmlObject(), "./*/a:pattFill");
            if (r == null) {
                return null;
            }
            org.apache.poi.xslf.usermodel.XSLFSheet sheet = xs.getSheet();
            String prst = attr(r, "prst");
            Color fg = patternColor(first(r, "./a:fgClr"), sheet, Color.BLACK);
            Color bg = patternColor(first(r, "./a:bgClr"), sheet, Color.WHITE);
            if (prst == null || prst.isEmpty()) {
                prst = "pct5";
            }
            return patternPaint(prst, fg, bg);
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** 도형 속성(spPr)의 단색 채우기. 없으면 null */
    static Paint solidFill(org.apache.poi.sl.usermodel.Shape<?, ?> shape) {
        if (!(shape instanceof org.apache.poi.xslf.usermodel.XSLFShape)) {
            return null;
        }
        try {
            org.apache.poi.xslf.usermodel.XSLFShape xs = (org.apache.poi.xslf.usermodel.XSLFShape) shape;
            org.apache.xmlbeans.XmlObject r = first(xs.getXmlObject(), "./*/a:solidFill");
            if (r == null) {
                return null;
            }
            org.apache.poi.xslf.usermodel.XSLFSheet sheet = xs.getSheet();
            org.apache.poi.xslf.usermodel.XSLFColor c =
                    new org.apache.poi.xslf.usermodel.XSLFColor(r, sheet.getTheme(), null, sheet);
            return c.getColor() == null ? null : color(c.getColorStyle(), PaintModifier.NORM);
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** XML 객체 속성 값 */
    private static String attr(org.apache.xmlbeans.XmlObject o, String name) {
        org.apache.xmlbeans.XmlCursor c = o.newCursor();
        try {
            return c.getAttributeText(new javax.xml.namespace.QName(name));
        } finally {
            c.dispose();
        }
    }

    /** 색 요소(a:fgClr 등)를 CTColor로 다시 읽어 테마 색까지 계산 */
    private static Color patternColor(org.apache.xmlbeans.XmlObject el, org.apache.poi.xslf.usermodel.XSLFSheet sheet,
            Color def) {
        if (el == null) {
            return def;
        }
        try {
            org.apache.xmlbeans.XmlOptions o = new org.apache.xmlbeans.XmlOptions();
            o.setLoadReplaceDocumentElement(null);
            org.openxmlformats.schemas.drawingml.x2006.main.CTColor c =
                    org.openxmlformats.schemas.drawingml.x2006.main.CTColor.Factory.parse(el.getDomNode(), o);
            org.apache.poi.xslf.usermodel.XSLFColor xc =
                    new org.apache.poi.xslf.usermodel.XSLFColor(c, sheet.getTheme(), null, sheet);
            return xc.getColor() == null ? def : color(xc.getColorStyle(), PaintModifier.NORM);
        } catch (org.apache.xmlbeans.XmlException | RuntimeException e) {
            return def;
        }
    }

    /** 8x8 무늬 (행마다 왼쪽 화소가 최상위 비트). 무늬 화소 하나 = 0.75pt (96dpi 화면 한 점) */
    static java.awt.TexturePaint patternPaint(String prst, Color fg, Color bg) {
        int[] rows = patternRows(prst);
        java.awt.image.BufferedImage img = new java.awt.image.BufferedImage(8, 8,
                java.awt.image.BufferedImage.TYPE_INT_ARGB);
        for (int y = 0; y < 8; y++) {
            for (int x = 0; x < 8; x++) {
                img.setRGB(x, y, ((rows[y] >> (7 - x)) & 1) != 0 ? fg.getRGB() : bg.getRGB());
            }
        }
        return new java.awt.TexturePaint(img, new java.awt.geom.Rectangle2D.Double(0, 0, 6, 6));
    }

    /** 무늬 이름(prst) → 8행 비트 무늬 (PowerPoint 무늬 모양) */
    private static int[] patternRows(String p) {
        switch (p) {
            case "pct5": return r(0x80, 0, 0, 0, 0x08, 0, 0, 0);
            case "pct10": return r(0x80, 0, 0x08, 0, 0x80, 0, 0x08, 0);
            case "pct20": return r(0x88, 0, 0x22, 0, 0x88, 0, 0x22, 0);
            case "pct25": return r(0x88, 0x22, 0x88, 0x22, 0x88, 0x22, 0x88, 0x22);
            case "pct30": return r(0xAA, 0x44, 0xAA, 0x11, 0xAA, 0x44, 0xAA, 0x11);
            case "pct40": return r(0xAA, 0x55, 0xAA, 0x15, 0xAA, 0x55, 0xAA, 0x51);
            case "pct50": return r(0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55);
            case "pct60": return r(0xEE, 0x55, 0xBB, 0x55, 0xEE, 0x55, 0xBB, 0x55);
            case "pct70": return r(0x77, 0xFF, 0xDD, 0xFF, 0x77, 0xBB, 0xDD, 0xEE);
            case "pct75": return r(0xEE, 0xBB, 0xEE, 0xBB, 0xEE, 0xBB, 0xEE, 0xBB);
            case "pct80": return r(0xF7, 0xFF, 0x7F, 0xFF, 0xF7, 0xFF, 0x7F, 0xFF);
            case "pct90": return r(0xFF, 0xF7, 0xFF, 0xFF, 0xFF, 0x7F, 0xFF, 0xFF);
            case "horz": return r(0xFF, 0, 0, 0, 0, 0, 0, 0);
            case "vert": return r(0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80);
            case "ltHorz": return r(0xFF, 0, 0, 0, 0xFF, 0, 0, 0);
            case "ltVert": return r(0x88, 0x88, 0x88, 0x88, 0x88, 0x88, 0x88, 0x88);
            case "dkHorz": return r(0xFF, 0xFF, 0, 0, 0xFF, 0xFF, 0, 0);
            case "dkVert": return r(0xCC, 0xCC, 0xCC, 0xCC, 0xCC, 0xCC, 0xCC, 0xCC);
            case "narHorz": return r(0xFF, 0, 0xFF, 0, 0xFF, 0, 0xFF, 0);
            case "narVert": return r(0xAA, 0xAA, 0xAA, 0xAA, 0xAA, 0xAA, 0xAA, 0xAA);
            case "dashHorz": return r(0xF0, 0, 0, 0, 0x0F, 0, 0, 0);
            case "dashVert": return r(0x80, 0x80, 0x80, 0x80, 0x08, 0x08, 0x08, 0x08);
            case "dnDiag":
            case "ltDnDiag": return r(0x88, 0x44, 0x22, 0x11, 0x88, 0x44, 0x22, 0x11);
            case "upDiag":
            case "ltUpDiag": return r(0x11, 0x22, 0x44, 0x88, 0x11, 0x22, 0x44, 0x88);
            case "dkDnDiag": return r(0xCC, 0x66, 0x33, 0x99, 0xCC, 0x66, 0x33, 0x99);
            case "dkUpDiag": return r(0x33, 0x66, 0xCC, 0x99, 0x33, 0x66, 0xCC, 0x99);
            case "wdDnDiag": return r(0xC1, 0xE0, 0x70, 0x38, 0x1C, 0x0E, 0x07, 0x83);
            case "wdUpDiag": return r(0x83, 0x07, 0x0E, 0x1C, 0x38, 0x70, 0xE0, 0xC1);
            case "dashDnDiag": return r(0x88, 0x44, 0x22, 0x11, 0, 0, 0, 0);
            case "dashUpDiag": return r(0x11, 0x22, 0x44, 0x88, 0, 0, 0, 0);
            case "cross":
            case "smGrid": return r(0xFF, 0x88, 0x88, 0x88, 0xFF, 0x88, 0x88, 0x88);
            case "lgGrid": return r(0xFF, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80);
            case "dotGrid": return r(0xAA, 0, 0x80, 0, 0x80, 0, 0x80, 0);
            case "diagCross":
            case "openDmnd": return r(0x81, 0x42, 0x24, 0x18, 0x18, 0x24, 0x42, 0x81);
            case "smCheck": return r(0x99, 0x66, 0x66, 0x99, 0x99, 0x66, 0x66, 0x99);
            case "lgCheck": return r(0xF0, 0xF0, 0xF0, 0xF0, 0x0F, 0x0F, 0x0F, 0x0F);
            case "solidDmnd": return r(0x10, 0x38, 0x7C, 0xFE, 0x7C, 0x38, 0x10, 0x00);
            case "dotDmnd": return r(0x80, 0, 0x22, 0, 0x08, 0, 0x22, 0);
            case "trellis": return r(0xFF, 0x66, 0xFF, 0x99, 0xFF, 0x66, 0xFF, 0x99);
            case "zigZag": return r(0x81, 0x42, 0x24, 0x18, 0x81, 0x42, 0x24, 0x18);
            case "wave": return r(0x00, 0x18, 0xA4, 0x03, 0x00, 0x18, 0xA4, 0x03);
            case "horzBrick": return r(0xFF, 0x80, 0x80, 0x80, 0xFF, 0x08, 0x08, 0x08);
            case "diagBrick": return r(0x80, 0x40, 0x20, 0x10, 0x18, 0x24, 0x42, 0x81);
            case "weave": return r(0x88, 0x54, 0x22, 0x45, 0x88, 0x14, 0x22, 0x51);
            case "plaid": return r(0xAA, 0x55, 0xAA, 0x55, 0xF0, 0xF0, 0xF0, 0xF0);
            case "divot": return r(0, 0x08, 0x04, 0x08, 0, 0x80, 0x40, 0x80);
            case "shingle": return r(0x03, 0x84, 0x48, 0x30, 0x0C, 0x02, 0x01, 0x01);
            case "sphere": return r(0x77, 0x98, 0xF8, 0xF8, 0x77, 0x89, 0x8F, 0x8F);
            case "smConfetti": return r(0x80, 0x10, 0x02, 0x40, 0x04, 0x20, 0x01, 0x08);
            case "lgConfetti": return r(0xB1, 0x30, 0x03, 0x1B, 0xD8, 0xC0, 0x0C, 0x8D);
            default: return r(0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55);
        }
    }

    private static int[] r(int... v) {
        return v;
    }

    /** 변환이 끝난 색 (POI가 다시 변환하지 않도록) */
    private static ColorStyle plain(final Color c) {
        return new AbstractColorStyle() {
            @Override
            public Color getColor() {
                return new Color(c.getRed(), c.getGreen(), c.getBlue());
            }

            @Override
            public int getAlpha() {
                return (int) Math.round(c.getAlpha() * 100000.0 / 255);
            }

            @Override
            public int getHueOff() {
                return -1;
            }

            @Override
            public int getHueMod() {
                return -1;
            }

            @Override
            public int getSatOff() {
                return -1;
            }

            @Override
            public int getSatMod() {
                return -1;
            }

            @Override
            public int getLumOff() {
                return -1;
            }

            @Override
            public int getLumMod() {
                return -1;
            }

            @Override
            public int getShade() {
                return -1;
            }

            @Override
            public int getTint() {
                return -1;
            }
        };
    }

    /** 색 변환 (Office 규칙) */
    static Color color(ColorStyle cs, PaintModifier modifier) {
        if (cs == null || cs.getColor() == null) {
            return new Color(0, 0, 0, 0);
        }
        Color c = cs.getColor();
        double a = c.getAlpha() / 255.0;
        if (cs.getAlpha() != -1) {
            a *= Math.max(0, Math.min(100000, cs.getAlpha())) / 100000.0;
        }
        double r = c.getRed() / 255.0;
        double g = c.getGreen() / 255.0;
        double b = c.getBlue() / 255.0;

        boolean hsl = cs.getHueMod() != -1 || cs.getHueOff() != -1 || cs.getSatMod() != -1 || cs.getSatOff() != -1
                || cs.getLumMod() != -1 || cs.getLumOff() != -1;
        if (hsl) {
            double[] h = toHsl(r, g, b);
            h[0] = modOff(h[0], cs.getHueMod(), cs.getHueOff() == -1 ? -1 : cs.getHueOff() / 60000.0 / 360.0 * 100000);
            h[0] = h[0] - Math.floor(h[0]);
            h[1] = clamp(modOff(h[1], cs.getSatMod(), cs.getSatOff()));
            h[2] = clamp(modOff(h[2], cs.getLumMod(), cs.getLumOff()));
            double[] rgb = fromHsl(h[0], h[1], h[2]);
            r = rgb[0];
            g = rgb[1];
            b = rgb[2];
        }
        double shade = cs.getShade() == -1 ? 1 : clamp(cs.getShade() / 100000.0);
        double tint = cs.getTint() == -1 ? 1 : clamp(cs.getTint() / 100000.0);
        if (modifier == PaintModifier.DARKEN) {
            shade *= 0.6;
        } else if (modifier == PaintModifier.DARKEN_LESS) {
            shade *= 0.8;
        } else if (modifier == PaintModifier.LIGHTEN) {
            tint *= 0.6;
        } else if (modifier == PaintModifier.LIGHTEN_LESS) {
            tint *= 0.8;
        }
        if (shade != 1 || tint != 1) {
            double lr = linear(r);
            double lg = linear(g);
            double lb = linear(b);
            lr *= shade;
            lg *= shade;
            lb *= shade;
            lr = 1 - (1 - lr) * tint;
            lg = 1 - (1 - lg) * tint;
            lb = 1 - (1 - lb) * tint;
            r = gamma(lr);
            g = gamma(lg);
            b = gamma(lb);
        }
        return new Color(to255(r), to255(g), to255(b), to255(a));
    }

    /** 색 성분에 배율(mod, 1/1000 %)과 더하기(off) 적용 */
    private static double modOff(double v, int mod, double off) {
        if (mod != -1) {
            v *= mod / 100000.0;
        }
        if (off != -1) {
            v += off / 100000.0;
        }
        return v;
    }

    private static double clamp(double v) {
        return v < 0 ? 0 : v > 1 ? 1 : v;
    }

    private static int to255(double v) {
        return (int) Math.round(clamp(v) * 255);
    }

    private static double linear(double c) {
        return c <= 0.04045 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4);
    }

    private static double gamma(double c) {
        c = clamp(c);
        return c <= 0.0031308 ? c * 12.92 : 1.055 * Math.pow(c, 1 / 2.4) - 0.055;
    }

    /** RGB(0~1) → {H, S, L} */
    static double[] toHsl(double r, double g, double b) {
        double max = Math.max(r, Math.max(g, b));
        double min = Math.min(r, Math.min(g, b));
        double l = (max + min) / 2;
        double h = 0;
        double s = 0;
        if (max != min) {
            double d = max - min;
            s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
            if (max == r) {
                h = (g - b) / d + (g < b ? 6 : 0);
            } else if (max == g) {
                h = (b - r) / d + 2;
            } else {
                h = (r - g) / d + 4;
            }
            h /= 6;
        }
        return new double[] {h, s, l};
    }

    /** HSL → RGB(0~1) */
    static double[] fromHsl(double h, double s, double l) {
        if (s == 0) {
            return new double[] {l, l, l};
        }
        double q = l < 0.5 ? l * (1 + s) : l + s - l * s;
        double p = 2 * l - q;
        return new double[] {hue(p, q, h + 1.0 / 3), hue(p, q, h), hue(p, q, h - 1.0 / 3)};
    }

    /** HSL → RGB 보조 계산 */
    private static double hue(double p, double q, double t) {
        if (t < 0) {
            t += 1;
        }
        if (t > 1) {
            t -= 1;
        }
        if (t < 1.0 / 6) {
            return p + (q - p) * 6 * t;
        }
        if (t < 0.5) {
            return q;
        }
        if (t < 2.0 / 3) {
            return p + (q - p) * (2.0 / 3 - t) * 6;
        }
        return p;
    }
}
