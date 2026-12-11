package com.samsung.docgen.render.html;

import java.awt.BasicStroke;
import java.awt.Color;
import java.awt.GradientPaint;
import java.awt.Graphics2D;
import java.awt.LinearGradientPaint;
import java.awt.MultipleGradientPaint;
import java.awt.Paint;
import java.awt.RadialGradientPaint;
import java.awt.RenderingHints;
import java.awt.Shape;
import java.awt.TexturePaint;
import java.awt.geom.AffineTransform;
import java.awt.geom.PathIterator;
import java.awt.geom.Point2D;
import java.awt.geom.Rectangle2D;
import java.awt.image.BufferedImage;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.Base64;
import java.util.HashMap;
import java.util.IdentityHashMap;
import java.util.Locale;
import java.util.Map;

import javax.imageio.ImageIO;
import com.samsung.docgen.security.OoxmlSanitizer;
import com.samsung.docgen.render.pdf.VectorGraphics2D;
import com.samsung.docgen.render.pdf.PdfGraphics2D;

/**
 * SVG로 그리는 Graphics2D (HTML 안의 &lt;svg&gt; 하나 = 슬라이드 하나). 좌표는 왼쪽 위 원점, pt 단위.
 *
 * <ul>
 * <li>도형은 path, 선형·원형 그라데이션은 SVG 그라데이션, 무늬 채우기는 pattern</li>
 * <li>SVG로 나타낼 수 없는 채우기(경로 그라데이션 등)는 도형 영역만 PNG 그림으로</li>
 * <li>그림은 문서 전체에서 한 번만 넣고(id) use로 다시 씀. JPEG·PNG는 원본 바이트 그대로</li>
 * <li>글자는 선택·검색 가능한 text 요소. textLength로 레이아웃 폭에 맞춰 줄 배치를 유지</li>
 * <li>글꼴 조합은 CSS 클래스로 (HTML 용량 절약)</li>
 * </ul>
 */
public final class SvgGraphics2D extends VectorGraphics2D {

    private static final float RASTER_SCALE = 2f;
    private static final long RASTER_MAX_PIXELS = 6_000_000L;

    /** 문서 전체에서 공유: id 번호, 그림, 글꼴 클래스 */
    public static final class Resources {
        private int next;
        final Map<String, String> images = new HashMap<String, String>();
        final Map<BufferedImage, String> decoded = new IdentityHashMap<BufferedImage, String>();
        final Html.Classes fonts = new Html.Classes("t");
        /** 그림 id → 화소 크기 */
        final Map<String, int[]> sizes = new HashMap<String, int[]>();
        private int fontsWritten;

        String id(String prefix) {
            return prefix + Integer.toString(next++, 36);
        }
    }

    /** 슬라이드 하나의 출력 (복사본끼리 공유) */
    public static final class Sink {
        final Resources res;
        final StringBuilder defs = new StringBuilder();
        final StringBuilder body = new StringBuilder();
        final Map<String, String> clips = new HashMap<String, String>();
        /**
         * 미뤄 둔 글자: 같은 줄·같은 서식의 조각을 text 하나로 모음 (검색·선택이 끊기지 않게).
         * 바로 이어지는 조각은 같은 tspan에, 떨어진 조각(단어별 배치 등)은 위치를 지정한 새 tspan에.
         */
        String pendKey;
        String pendHead;
        String pendTail;
        String pendClip;
        final StringBuilder pendSpans = new StringBuilder();
        float pendX;
        float pendWidth;
        boolean pendWord;
        String pendClass;
        final StringBuilder pendText = new StringBuilder();
        final float width;
        final float height;

        public Sink(Resources res, float width, float height) {
            this.res = res;
            this.width = width;
            this.height = height;
        }

        /** 지금 조각을 tspan으로 마감 */
        void closeSpan() {
            pendSpans.append("<tspan class=\"").append(pendClass).append("\" x=\"").append(num3(pendX)).append("\" textLength=\"").append(num3(pendWidth))
                    .append("\" lengthAdjust=\"spacingAndGlyphs\">");
            Html.text(pendSpans, pendText.toString());
            pendSpans.append("</tspan>");
            pendText.setLength(0);
        }

        /** 미뤄 둔 글자 출력 */
        void flush() {
            if (pendKey == null) {
                return;
            }
            if (pendClip != null) {
                body.append("<g clip-path=\"url(#").append(pendClip).append(")\">");
            }
            body.append(pendHead);
            if (pendSpans.length() == 0) {
                // 조각 하나: tspan 없이
                body.append(" class=\"").append(pendClass).append("\" x=\"").append(num3(pendX)).append("\" textLength=\"").append(num3(pendWidth))
                        .append("\" lengthAdjust=\"spacingAndGlyphs\"").append(pendTail).append('>');
                Html.text(body, pendText.toString());
            } else {
                closeSpan();
                body.append(pendTail).append('>').append(pendSpans);
            }
            body.append("</text>");
            if (pendClip != null) {
                body.append("</g>");
            }
            pendKey = null;
            pendText.setLength(0);
            pendSpans.setLength(0);
        }

        /** 완성된 &lt;svg&gt; 요소 */
        public String finish() {
            flush();
            StringBuilder sb = new StringBuilder(body.length() + defs.length() + 256);
            sb.append("<svg class=\"slide\" xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 ")
                    .append(Html.num(width)).append(' ').append(Html.num(height)).append("\" width=\"")
                    .append(Html.num(width / 0.75f)).append("\" height=\"").append(Html.num(height / 0.75f))
                    .append("\">");
            // 이 슬라이드에서 처음 쓴 글꼴 클래스 (CSS는 문서 전체에 적용)
            String css = newFontCss();
            if (!css.isEmpty()) {
                sb.append("<style>").append(css).append("</style>");
            }
            if (defs.length() > 0) {
                sb.append("<defs>").append(defs).append("</defs>");
            }
            sb.append(body).append("</svg>");
            return sb.toString();
        }

        /** 아직 출력하지 않은 글꼴 클래스 CSS (슬라이드마다 새로 생긴 것만) */
        private String newFontCss() {
            StringBuilder sb = new StringBuilder();
            int i = 0;
            for (Map.Entry<String, String> e : res.fonts.entries()) {
                if (i++ < res.fontsWritten) {
                    continue;
                }
                sb.append('.').append(e.getValue()).append('{').append(e.getKey()).append('}');
            }
            res.fontsWritten = i;
            return sb.toString();
        }
    }

    private final Sink sink;

    public SvgGraphics2D(Sink sink) {
        this.sink = sink;
    }

    private SvgGraphics2D(SvgGraphics2D o) {
        super(o);
        this.sink = o.sink;
    }

    @Override
    protected VectorGraphics2D copy() {
        return new SvgGraphics2D(this);
    }

    // ------------------------------------------------------------------ 채우기·선

    /** 채우기 → &lt;path&gt; (그라데이션·무늬는 defs 정의를 참조, 그 밖의 칠은 그림으로) */
    @Override
    protected void doFill(Shape shape) {
        if (clippedOut()) {
            return;
        }
        Paint p = paint;
        if (p instanceof GradientPaint && !((GradientPaint) p).isCyclic()) {
            GradientPaint gp = (GradientPaint) p;
            p = new LinearGradientPaint(gp.getPoint1(), gp.getPoint2(), new float[] {0f, 1f},
                    new Color[] {gp.getColor1(), gp.getColor2()});
        }
        String d = path(shape);
        if (d == null) {
            return;
        }
        String fill;
        float a = alpha();
        if (p instanceof Color) {
            Color c = (Color) p;
            a *= c.getAlpha() / 255f;
            fill = Html.color(c);
        } else if (gradient(p)) {
            fill = "url(#" + gradientDef((MultipleGradientPaint) p) + ")";
        } else if (p != null && p.getClass() == TexturePaint.class && tilable((TexturePaint) p)) {
            fill = "url(#" + patternDef((TexturePaint) p) + ")";
        } else {
            raster(shape, p);
            return;
        }
        if (a <= 0.001f) {
            return;
        }
        StringBuilder sb = open();
        sb.append("<path d=\"").append(d).append('"');
        transformAttr(sb, transform);
        if (!"#000000".equals(fill)) {
            sb.append(" fill=\"").append(fill).append('"');
        }
        if (a < 0.999f) {
            sb.append(" fill-opacity=\"").append(Html.num(a)).append('"');
        }
        if (evenOdd(shape)) {
            sb.append(" fill-rule=\"evenodd\"");
        }
        sb.append("/>");
        close();
    }

    /** 선 → &lt;path&gt; stroke (굵기·끝 모양·이음·점선, 그라데이션 선은 대표 색) */
    @Override
    protected void doStroke(Shape shape, BasicStroke s) {
        if (clippedOut()) {
            return;
        }
        if (!(paint instanceof Color)) {
            doFill(s.createStrokedShape(shape));
            return;
        }
        Color c = (Color) paint;
        float a = alpha() * c.getAlpha() / 255f;
        if (a <= 0.001f) {
            return;
        }
        String d = path(shape);
        if (d == null) {
            return;
        }
        StringBuilder sb = open();
        sb.append("<path d=\"").append(d).append('"');
        transformAttr(sb, transform);
        sb.append(" fill=\"none\" stroke=\"").append(Html.color(c)).append('"');
        if (a < 0.999f) {
            sb.append(" stroke-opacity=\"").append(Html.num(a)).append('"');
        }
        if (Math.abs(s.getLineWidth() - 1f) > 0.001f) {
            sb.append(" stroke-width=\"").append(num3(s.getLineWidth())).append('"');
        }
        if (s.getEndCap() == BasicStroke.CAP_ROUND) {
            sb.append(" stroke-linecap=\"round\"");
        } else if (s.getEndCap() == BasicStroke.CAP_SQUARE) {
            sb.append(" stroke-linecap=\"square\"");
        }
        if (s.getLineJoin() == BasicStroke.JOIN_ROUND) {
            sb.append(" stroke-linejoin=\"round\"");
        } else if (s.getLineJoin() == BasicStroke.JOIN_BEVEL) {
            sb.append(" stroke-linejoin=\"bevel\"");
        } else if (Math.abs(s.getMiterLimit() - 4f) > 0.001f) {
            sb.append(" stroke-miterlimit=\"").append(Html.num(Math.max(1f, s.getMiterLimit()))).append('"');
        }
        float[] dash = s.getDashArray();
        if (dash != null && dash.length > 0 && positive(dash)) {
            sb.append(" stroke-dasharray=\"");
            for (int i = 0; i < dash.length; i++) {
                if (i > 0) {
                    sb.append(' ');
                }
                sb.append(num3(dash[i]));
            }
            sb.append('"');
            if (s.getDashPhase() != 0) {
                sb.append(" stroke-dashoffset=\"").append(num3(s.getDashPhase())).append('"');
            }
        }
        sb.append("/>");
        close();
    }

    /** 점선 무늬에 길이가 있는지 (모두 0이면 실선으로) */
    private static boolean positive(float[] dash) {
        float sum = 0;
        for (float d : dash) {
            if (d < 0 || Float.isNaN(d) || Float.isInfinite(d)) {
                return false;
            }
            sum += d;
        }
        return sum > 0;
    }

    private static boolean evenOdd(Shape s) {
        return s.getPathIterator(null).getWindingRule() == PathIterator.WIND_EVEN_ODD;
    }

    // ------------------------------------------------------------------ 자르기

    private boolean clipped;

    /** 자르기 영역이 있으면 &lt;g clip-path&gt;로 감쌈 (자르기는 장치 좌표) */
    private StringBuilder open() {
        sink.flush();
        StringBuilder sb = sink.body;
        clipped = false;
        String id = clipId();
        if (id != null) {
            sb.append("<g clip-path=\"url(#").append(id).append(")\">");
            clipped = true;
        }
        return sb;
    }

    /** 현재 자르기 영역의 clipPath id (처음이면 정의). 자르기가 없으면 null */
    private String clipId() {
        if (clip == null) {
            return null;
        }
        String d = pathData(clip, null);
        if (d == null) {
            return null;
        }
        String key = d + (evenOdd(clip) ? "|e" : "");
        String id = sink.clips.get(key);
        if (id == null) {
            id = sink.res.id("c");
            sink.clips.put(key, id);
            sink.defs.append("<clipPath id=\"").append(id).append("\"><path d=\"").append(d).append('"');
            if (evenOdd(clip)) {
                sink.defs.append(" clip-rule=\"evenodd\"");
            }
            sink.defs.append("/></clipPath>");
        }
        return id;
    }

    private void close() {
        if (clipped) {
            sink.body.append("</g>");
            clipped = false;
        }
    }

    // ------------------------------------------------------------------ 경로

    private String path(Shape s) {
        return pathData(s, null);
    }

    /** SVG 경로 데이터. 그릴 선분이 없거나 좌표가 유한하지 않으면 null */
    private static String pathData(Shape s, AffineTransform at) {
        PathIterator it = s.getPathIterator(at);
        float[] c = new float[6];
        StringBuilder sb = new StringBuilder();
        boolean any = false;
        boolean open = false;
        float cx = 0;
        float cy = 0;
        while (!it.isDone()) {
            int t = it.currentSegment(c);
            int n = t == PathIterator.SEG_CUBICTO ? 6 : t == PathIterator.SEG_QUADTO ? 4 : t == PathIterator.SEG_CLOSE ? 0 : 2;
            for (int i = 0; i < n; i++) {
                if (Float.isNaN(c[i]) || Float.isInfinite(c[i])) {
                    return null;
                }
            }
            switch (t) {
                case PathIterator.SEG_MOVETO:
                    sb.append('M').append(Html.num(c[0])).append(' ').append(Html.num(c[1]));
                    cx = c[0];
                    cy = c[1];
                    open = true;
                    break;
                case PathIterator.SEG_LINETO:
                    if (!open) {
                        sb.append('M').append(Html.num(cx)).append(' ').append(Html.num(cy));
                        open = true;
                    }
                    sb.append('L').append(Html.num(c[0])).append(' ').append(Html.num(c[1]));
                    cx = c[0];
                    cy = c[1];
                    any = true;
                    break;
                case PathIterator.SEG_QUADTO:
                    if (!open) {
                        sb.append('M').append(Html.num(cx)).append(' ').append(Html.num(cy));
                        open = true;
                    }
                    sb.append('Q').append(Html.num(c[0])).append(' ').append(Html.num(c[1])).append(' ')
                            .append(Html.num(c[2])).append(' ').append(Html.num(c[3]));
                    cx = c[2];
                    cy = c[3];
                    any = true;
                    break;
                case PathIterator.SEG_CUBICTO:
                    if (!open) {
                        sb.append('M').append(Html.num(cx)).append(' ').append(Html.num(cy));
                        open = true;
                    }
                    sb.append('C').append(Html.num(c[0])).append(' ').append(Html.num(c[1])).append(' ')
                            .append(Html.num(c[2])).append(' ').append(Html.num(c[3])).append(' ')
                            .append(Html.num(c[4])).append(' ').append(Html.num(c[5]));
                    cx = c[4];
                    cy = c[5];
                    any = true;
                    break;
                case PathIterator.SEG_CLOSE:
                    if (open) {
                        sb.append('Z');
                    }
                    break;
                default:
                    break;
            }
            it.next();
        }
        return any ? sb.toString() : null;
    }

    /** 변환 행렬 → transform 속성 (단위 행렬이면 생략) */
    private static void transformAttr(StringBuilder sb, AffineTransform t) {
        if (t == null || t.isIdentity()) {
            return;
        }
        if (t.getType() == AffineTransform.TYPE_TRANSLATION) {
            sb.append(" transform=\"translate(").append(num3(t.getTranslateX())).append(' ')
                    .append(num3(t.getTranslateY())).append(")\"");
            return;
        }
        sb.append(" transform=\"matrix(").append(num5(t.getScaleX())).append(' ').append(num5(t.getShearY()))
                .append(' ').append(num5(t.getShearX())).append(' ').append(num5(t.getScaleY())).append(' ')
                .append(num3(t.getTranslateX())).append(' ').append(num3(t.getTranslateY())).append(")\"");
    }

    private static String num3(double v) {
        return fmt(v, 1000);
    }

    private static String num5(double v) {
        return fmt(v, 100000);
    }

    private static String fmt(double v, double k) {
        double r = Math.round(v * k) / k;
        if (r == 0) {
            return "0";
        }
        String s = java.math.BigDecimal.valueOf(r).stripTrailingZeros().toPlainString();
        return s.equals("-0") ? "0" : s;
    }

    // ------------------------------------------------------------------ 그라데이션·무늬

    /** SVG 그라데이션으로 나타낼 수 있는 칠인지 */
    private static boolean gradient(Paint p) {
        if (!(p instanceof LinearGradientPaint) && !(p instanceof RadialGradientPaint)) {
            return false;
        }
        MultipleGradientPaint m = (MultipleGradientPaint) p;
        if (m.getColorSpace() != MultipleGradientPaint.ColorSpaceType.SRGB) {
            return false;
        }
        try {
            m.getTransform().createInverse();
        } catch (java.awt.geom.NoninvertibleTransformException e) {
            return false;
        }
        return true;
    }

    /** 선형·원형 그라데이션 정의 (defs, 사용자 좌표 기준) */
    private String gradientDef(MultipleGradientPaint p) {
        String id = sink.res.id("g");
        StringBuilder d = sink.defs;
        if (p instanceof LinearGradientPaint) {
            LinearGradientPaint lp = (LinearGradientPaint) p;
            Point2D a = lp.getStartPoint();
            Point2D b = lp.getEndPoint();
            d.append("<linearGradient id=\"").append(id).append("\" gradientUnits=\"userSpaceOnUse\" x1=\"")
                    .append(num3(a.getX())).append("\" y1=\"").append(num3(a.getY())).append("\" x2=\"")
                    .append(num3(b.getX())).append("\" y2=\"").append(num3(b.getY())).append('"');
        } else {
            RadialGradientPaint rp = (RadialGradientPaint) p;
            Point2D c = rp.getCenterPoint();
            Point2D f = rp.getFocusPoint();
            d.append("<radialGradient id=\"").append(id).append("\" gradientUnits=\"userSpaceOnUse\" cx=\"")
                    .append(num3(c.getX())).append("\" cy=\"").append(num3(c.getY())).append("\" r=\"")
                    .append(num3(rp.getRadius())).append("\" fx=\"").append(num3(f.getX())).append("\" fy=\"")
                    .append(num3(f.getY())).append('"');
        }
        if (p.getCycleMethod() == MultipleGradientPaint.CycleMethod.REFLECT) {
            d.append(" spreadMethod=\"reflect\"");
        } else if (p.getCycleMethod() == MultipleGradientPaint.CycleMethod.REPEAT) {
            d.append(" spreadMethod=\"repeat\"");
        }
        AffineTransform gt = p.getTransform();
        if (gt != null && !gt.isIdentity()) {
            StringBuilder t = new StringBuilder();
            transformAttr(t, gt);
            d.append(t.toString().replace(" transform=", " gradientTransform="));
        }
        d.append('>');
        float[] fr = p.getFractions();
        Color[] cs = p.getColors();
        for (int i = 0; i < fr.length; i++) {
            d.append("<stop offset=\"").append(fmt(fr[i], 10000)).append("\" stop-color=\"")
                    .append(Html.color(cs[i])).append('"');
            if (cs[i].getAlpha() != 255) {
                d.append(" stop-opacity=\"").append(Html.num(cs[i].getAlpha() / 255.0)).append('"');
            }
            d.append("/>");
        }
        d.append(p instanceof LinearGradientPaint ? "</linearGradient>" : "</radialGradient>");
        return id;
    }

    private static boolean tilable(TexturePaint tp) {
        Rectangle2D a = tp.getAnchorRect();
        BufferedImage img = tp.getImage();
        return img != null && img.getWidth() > 0 && img.getHeight() > 0 && a.getWidth() > 0.01
                && a.getHeight() > 0.01 && (long) img.getWidth() * img.getHeight() <= 16_000_000L;
    }

    /** 타일 그림 무늬 정의 */
    private String patternDef(TexturePaint tp) {
        BufferedImage img = tp.getImage();
        String src = imageId(img, null, null);
        Rectangle2D a = tp.getAnchorRect();
        String id = sink.res.id("p");
        sink.defs.append("<pattern id=\"").append(id).append("\" patternUnits=\"userSpaceOnUse\" x=\"")
                .append(num3(a.getX())).append("\" y=\"").append(num3(a.getY())).append("\" width=\"")
                .append(num3(a.getWidth())).append("\" height=\"").append(num3(a.getHeight())).append("\">")
                .append("<use href=\"#").append(src).append("\" transform=\"scale(")
                .append(num5(a.getWidth() / img.getWidth())).append(' ').append(num5(a.getHeight() / img.getHeight()))
                .append(")\"");
        if (img.getWidth() <= 16 && img.getHeight() <= 16) {
            sink.defs.append(" style=\"image-rendering:pixelated\"");   // 작은 무늬: 번지지 않게
        }
        sink.defs.append("/></pattern>");
        return id;
    }

    // ------------------------------------------------------------------ 그림으로 채우기

    /** SVG로 나타낼 수 없는 칠(경로 그라데이션 등): 보이는 영역만 그림으로 그려 도형 모양으로 잘라 넣음 (화소 수 상한) */
    private void raster(Shape shape, Paint p) {
        Shape dev = transform.createTransformedShape(shape);
        Rectangle2D b = dev.getBounds2D();
        if (clip != null) {
            b = b.createIntersection(clip.getBounds2D());
        }
        b = b.createIntersection(new Rectangle2D.Float(0, 0, sink.width, sink.height));
        if (b.getWidth() <= 0 || b.getHeight() <= 0) {
            return;
        }
        float scale = RASTER_SCALE;
        double px = b.getWidth() * b.getHeight() * scale * scale;
        if (px > RASTER_MAX_PIXELS) {
            scale = (float) Math.sqrt(RASTER_MAX_PIXELS / (b.getWidth() * b.getHeight()));
        }
        int w = Math.max(1, (int) Math.ceil(b.getWidth() * scale));
        int h = Math.max(1, (int) Math.ceil(b.getHeight() * scale));
        BufferedImage img = new BufferedImage(w, h, BufferedImage.TYPE_INT_ARGB);
        Graphics2D g = img.createGraphics();
        try {
            g.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
            g.setRenderingHint(RenderingHints.KEY_RENDERING, RenderingHints.VALUE_RENDER_QUALITY);
            g.setRenderingHint(RenderingHints.KEY_INTERPOLATION, RenderingHints.VALUE_INTERPOLATION_BICUBIC);
            g.scale(scale, scale);
            g.translate(-b.getX(), -b.getY());
            if (clip != null) {
                g.clip(clip);
            }
            g.transform(transform);
            g.setPaint(p);
            g.setComposite(composite);
            g.fill(shape);
        } catch (RuntimeException e) {
            return;   // 그릴 수 없는 채우기: 생략
        } finally {
            g.dispose();
        }
        AffineTransform at = AffineTransform.getTranslateInstance(b.getX(), b.getY());
        at.scale(1 / scale, 1 / scale);
        String id = imageId(img, null, null);
        if (id == null) {
            return;
        }
        sink.flush();
        StringBuilder sb = sink.body;   // 자르기·투명도는 그림에 이미 반영됨
        sb.append("<use href=\"#").append(id).append('"');
        transformAttr(sb, at);
        sb.append("/>");
    }

    // ------------------------------------------------------------------ 그림

    /** 그림 → &lt;image&gt; (같은 그림은 한 번만 정의하고 &lt;use&gt;로 재사용) */
    @Override
    protected void doImage(BufferedImage img, byte[] encoded, String contentType, int w, int h, AffineTransform at) {
        if (clippedOut() || w <= 0 || h <= 0) {
            return;
        }
        String id = imageId(img, encoded, contentType);
        if (id == null) {
            return;
        }
        AffineTransform m = new AffineTransform(transform);
        m.concatenate(at);
        // 그림 정의는 원본 화소 크기. 다른 크기로 해독한 그림이 오면 배율로 맞춤
        int[] size = imageSize(id);
        if (size != null && (size[0] != w || size[1] != h) && size[0] > 0 && size[1] > 0) {
            m.scale(w / (double) size[0], h / (double) size[1]);
        }
        float a = alpha();
        StringBuilder sb = open();
        sb.append("<use href=\"#").append(id).append('"');
        transformAttr(sb, m);
        if (a < 0.999f) {
            sb.append(" opacity=\"").append(Html.num(a)).append('"');
        }
        sb.append("/>");
        close();
    }

    private int[] imageSize(String id) {
        return sink.res.sizes.get(id);
    }

    /** 그림을 문서에 한 번만 정의하고 id 반환 */
    private String imageId(BufferedImage img, byte[] encoded, String contentType) {
        Resources r = sink.res;
        Map<String, int[]> sz = r.sizes;
        String mime = null;
        byte[] data = null;
        String key = null;
        if (encoded != null) {
            key = PdfGraphics2D.digest(encoded);
            String id = r.images.get(key);
            if (id != null) {
                return id;
            }
            String ct = contentType == null ? "" : contentType.toLowerCase(Locale.ROOT);
            if (ct.contains("jpeg") || ct.contains("jpg")) {
                mime = "image/jpeg";
                data = encoded;
            } else if (ct.contains("png")) {
                mime = "image/png";
                data = encoded;
            }
            if (img == null || data != null) {
                int[] dim = dimensions(encoded);
                if (dim == null && img == null) {
                    try {
                        img = ImageIO.read(new java.io.ByteArrayInputStream(encoded));
                    } catch (IOException | RuntimeException e) {
                        img = null;
                    }
                }
                if (data != null && dim != null) {
                    return define(key, null, mime, data, dim[0], dim[1], sz);
                }
            }
        } else if (img != null) {
            String id = r.decoded.get(img);
            if (id != null) {
                return id;
            }
        }
        if (img == null) {
            return null;
        }
        ByteArrayOutputStream png = new ByteArrayOutputStream();
        try {
            if (!ImageIO.write(img, "png", png)) {
                return null;
            }
        } catch (IOException | RuntimeException e) {
            return null;
        }
        return define(key, img, "image/png", png.toByteArray(), img.getWidth(), img.getHeight(), sz);
    }

    /** 그림 정의 추가 (JPEG·PNG 원본은 그대로 data URI, 해독한 그림은 PNG로) */
    private String define(String key, BufferedImage img, String mime, byte[] data, int w, int h,
            Map<String, int[]> sz) {
        Resources r = sink.res;
        String id = r.id("i");
        sink.defs.append("<image id=\"").append(id).append("\" width=\"").append(w).append("\" height=\"").append(h)
                .append("\" preserveAspectRatio=\"none\" href=\"data:").append(mime).append(";base64,")
                .append(Base64.getEncoder().encodeToString(data)).append("\"/>");
        if (key != null) {
            r.images.put(key, id);
        }
        if (img != null) {
            r.decoded.put(img, id);
        }
        sz.put(id, new int[] {w, h});
        return id;
    }

    /** 그림 머리에서 화소 크기 읽기 (해독하지 않음) */
    private static int[] dimensions(byte[] data) {
        try (javax.imageio.stream.ImageInputStream in =
                ImageIO.createImageInputStream(new java.io.ByteArrayInputStream(data))) {
            java.util.Iterator<javax.imageio.ImageReader> it = ImageIO.getImageReaders(in);
            if (!it.hasNext()) {
                return null;
            }
            javax.imageio.ImageReader rd = it.next();
            try {
                rd.setInput(in);
                return new int[] {rd.getWidth(0), rd.getHeight(0)};
            } finally {
                rd.dispose();
            }
        } catch (IOException | RuntimeException e) {
            return null;
        }
    }

    // ------------------------------------------------------------------ 글자

    /** 글자 → &lt;text&gt;/&lt;tspan&gt; (글꼴 클래스, 위치, textLength로 폭 맞춤, 링크는 &lt;a&gt;) */
    @Override
    public void doText(TextPiece p) {
        if (clippedOut()) {
            return;
        }
        Color color = p.paint instanceof Color ? (Color) p.paint : representative(p.paint);
        float a = alpha() * color.getAlpha() / 255f;
        boolean link = p.href != null && OoxmlSanitizer.isSafeHyperlink(p.href) && p.width > 0;
        boolean visible = !p.text.isEmpty() && a > 0.001f;
        if (!visible && !link) {
            return;
        }
        if (visible && !link && p.width > 0) {
            plainText(p, color, a);
            return;
        }
        StringBuilder sb = open();
        if (link) {
            sb.append("<a href=\"");
            Html.attr(sb, p.href);
            sb.append("\" target=\"_blank\" rel=\"noopener noreferrer\">");
            if (!visible) {
                // 공백만 있는 링크: 누를 수 있는 투명 영역
                sb.append("<rect x=\"").append(num3(p.x)).append("\" y=\"").append(num3(p.baseline - p.ascent))
                        .append("\" width=\"").append(num3(p.width)).append("\" height=\"")
                        .append(num3(p.ascent + p.descent)).append("\" fill=\"transparent\"");
                transformAttr(sb, transform);
                sb.append("/>");
            }
        }
        if (visible) {
            String cls = fontClass(p);
            sb.append("<text class=\"").append(cls).append("\" x=\"").append(num3(p.x)).append("\" y=\"")
                    .append(num3(p.baseline)).append("\" font-size=\"").append(num3(p.size)).append('"');
            if (!Color.BLACK.equals(new Color(color.getRGB() & 0xFFFFFF))) {
                sb.append(" fill=\"").append(Html.color(color)).append('"');
            }
            if (a < 0.999f) {
                sb.append(" fill-opacity=\"").append(Html.num(a)).append('"');
            }
            if (p.width > 0) {
                // 브라우저 글꼴 폭이 달라도 레이아웃 폭 유지
                sb.append(" textLength=\"").append(num3(p.width)).append("\" lengthAdjust=\"spacingAndGlyphs\"");
            }
            transformAttr(sb, transform);
            locAttr(sb, p.loc);
            sb.append('>');
            Html.text(sb, noBreak(p.text));
            sb.append("</text>");
        }
        if (link) {
            sb.append("</a>");
        }
        close();
    }

    /** 문서 위치 속성 (화면에서 고른 글자의 좌표를 알 수 있게) */
    private static void locAttr(StringBuilder sb, String loc) {
        if (loc != null) {
            sb.append(" data-loc=\"");
            Html.attr(sb, loc);
            sb.append('"');
        }
    }

    /** 링크 없는 글자: 같은 서식으로 바로 이어지면 text 요소 하나로 합침 */
    private void plainText(TextPiece p, Color color, float a) {
        String cls = fontClass(p);
        StringBuilder head = new StringBuilder();
        head.append("<text y=\"")
                .append(num3(p.baseline)).append("\" font-size=\"").append(num3(p.size)).append('"');
        StringBuilder tail = new StringBuilder();
        if (!Color.BLACK.equals(new Color(color.getRGB() & 0xFFFFFF))) {
            tail.append(" fill=\"").append(Html.color(color)).append('"');
        }
        if (a < 0.999f) {
            tail.append(" fill-opacity=\"").append(Html.num(a)).append('"');
        }
        transformAttr(tail, transform);
        locAttr(tail, p.loc);   // 위치가 다르면 key가 달라 다른 text 요소가 됨
        String clipId = clipId();
        String key = num3(p.baseline) + '|' + num3(p.size) + '|' + tail + '|' + clipId;
        Sink k = sink;
        if (key.equals(k.pendKey) && p.x >= k.pendX + k.pendWidth - 0.05f) {
            if (!p.word && !k.pendWord && cls.equals(k.pendClass) && p.x - (k.pendX + k.pendWidth) < 0.05f) {
                // 바로 이어짐: 같은 tspan
                k.pendWidth = p.x + p.width - k.pendX;
                k.pendText.append(noBreak(p.text));
                return;
            }
            // 같은 줄의 다음 조각: 위치를 지정한 새 tspan
            k.closeSpan();
            k.pendClass = cls;
            k.pendX = p.x;
            k.pendWidth = p.width;
            k.pendWord = p.word;
            k.pendText.append(noBreak(p.text));
            return;
        }
        k.flush();
        k.pendWord = p.word;
        k.pendClass = cls;
        k.pendKey = key;
        k.pendHead = head.toString();
        k.pendTail = tail.toString();
        k.pendClip = clipId;
        k.pendX = p.x;
        k.pendWidth = p.width;
        k.pendText.append(noBreak(p.text));
    }

    /** 글꼴 CSS 클래스 (같은 글꼴·굵기·기울임은 같은 클래스) */
    private String fontClass(TextPiece p) {
        StringBuilder decl = new StringBuilder("font-family:").append(Html.fontFamily(p.family));
        if (p.bold) {
            decl.append(";font-weight:bold");
        }
        if (p.italic) {
            decl.append(";font-style:italic");
        }
        return sink.res.fonts.of(decl.toString());
    }

    /** 줄바꿈 문자는 공백으로 (SVG text는 한 줄) */
    private static String noBreak(String s) {
        return s.indexOf('\n') < 0 && s.indexOf('\t') < 0 ? s : s.replace('\n', ' ').replace('\t', ' ');
    }

    /** 칠의 대표 색 (그라데이션이면 첫 색) */
    private static Color representative(Paint p) {
        if (p instanceof MultipleGradientPaint) {
            return ((MultipleGradientPaint) p).getColors()[0];
        }
        if (p instanceof GradientPaint) {
            return ((GradientPaint) p).getColor1();
        }
        return Color.BLACK;
    }
}
