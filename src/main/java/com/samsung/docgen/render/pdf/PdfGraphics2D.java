package com.samsung.docgen.render.pdf;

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
import java.awt.geom.AffineTransform;
import java.awt.geom.PathIterator;
import java.awt.geom.Point2D;
import java.awt.geom.Rectangle2D;
import java.awt.image.BufferedImage;
import java.io.IOException;
import java.io.UncheckedIOException;
import java.security.MessageDigest;
import java.security.NoSuchAlgorithmException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.IdentityHashMap;
import java.util.List;
import java.util.Map;

import org.apache.pdfbox.cos.COSArray;
import org.apache.pdfbox.cos.COSBoolean;
import org.apache.pdfbox.cos.COSDictionary;
import org.apache.pdfbox.cos.COSFloat;
import org.apache.pdfbox.cos.COSInteger;
import org.apache.pdfbox.cos.COSName;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.pdfbox.pdmodel.common.function.PDFunction;
import org.apache.pdfbox.pdmodel.common.function.PDFunctionType2;
import org.apache.pdfbox.pdmodel.common.function.PDFunctionType3;
import org.apache.pdfbox.pdmodel.graphics.color.PDDeviceRGB;
import org.apache.pdfbox.pdmodel.graphics.image.JPEGFactory;
import org.apache.pdfbox.pdmodel.graphics.image.LosslessFactory;
import org.apache.pdfbox.pdmodel.graphics.image.PDImageXObject;
import org.apache.pdfbox.pdmodel.graphics.shading.PDShading;
import org.apache.pdfbox.pdmodel.graphics.shading.PDShadingType2;
import org.apache.pdfbox.pdmodel.graphics.shading.PDShadingType3;
import org.apache.pdfbox.pdmodel.graphics.state.PDExtendedGraphicsState;
import org.apache.pdfbox.pdmodel.graphics.state.RenderingMode;
import org.apache.pdfbox.pdmodel.interactive.action.PDActionURI;
import org.apache.pdfbox.pdmodel.interactive.annotation.PDAnnotationLink;
import org.apache.pdfbox.pdmodel.interactive.annotation.PDBorderStyleDictionary;
import org.apache.pdfbox.util.Matrix;
import com.samsung.docgen.security.OoxmlSanitizer;

/**
 * PDF 쪽 하나에 그리는 Graphics2D (PDFBox). 좌표는 왼쪽 위 원점, pt 단위.
 *
 * <ul>
 * <li>그리기마다 q … Q로 감싸 자르기·변환·투명도를 적용 (도형 하나가 실패해도 나머지에 영향 없음)</li>
 * <li>선형·원형 그라데이션은 PDF 셰이딩, 그 밖의 채우기(무늬·경로 그라데이션 등)는 도형 영역만 그림으로</li>
 * <li>글자는 문서 글꼴(DocFonts)로 삽입하고, 글꼴 폭이 레이아웃과 다르면 가로 배율로 맞춤</li>
 * <li>JPEG 그림은 다시 압축하지 않고 넣으며, 같은 그림은 한 번만 저장</li>
 * </ul>
 */
public final class PdfGraphics2D extends VectorGraphics2D {

    /** 래스터로 그릴 때의 해상도 (pt → px) */
    private static final float RASTER_SCALE = 2f;
    private static final long RASTER_MAX_PIXELS = 6_000_000L;

    /** 쪽 하나의 출력 대상 (복사본끼리 공유) */
    public static final class Sink {
        final PDDocument doc;
        final PDPage page;
        final PDPageContentStream cs;
        final float pageHeight;
        final DocFonts fonts;
        final Resources res;
        final List<PDAnnotationLink> links = new ArrayList<PDAnnotationLink>();

        /** 쪽 하나의 출력 대상 (내용 스트림을 열어 둠) */
        public Sink(PDDocument doc, PDPage page, DocFonts fonts, Resources res) throws IOException {
            this.doc = doc;
            this.page = page;
            this.fonts = fonts;
            this.res = res;
            this.pageHeight = page.getMediaBox().getHeight();
            this.cs = new PDPageContentStream(doc, page, PDPageContentStream.AppendMode.APPEND, true, true);
            // 왼쪽 위 원점, 아래로 증가하는 좌표계
            cs.transform(new Matrix(1, 0, 0, -1, 0, pageHeight));
        }

        public void finish() throws IOException {
            cs.close();
            if (!links.isEmpty()) {
                page.getAnnotations().addAll(links);
            }
        }
    }

    /** 문서 전체에서 다시 쓰는 그림·투명도 객체 */
    public static final class Resources {
        final Map<String, PDImageXObject> images = new HashMap<String, PDImageXObject>();
        final Map<BufferedImage, PDImageXObject> decoded = new IdentityHashMap<BufferedImage, PDImageXObject>();
        final Map<String, PDExtendedGraphicsState> alphas = new HashMap<String, PDExtendedGraphicsState>();
    }

    private final Sink sink;
    private final PDPageContentStream cs;

    public PdfGraphics2D(Sink sink) {
        this.sink = sink;
        this.cs = sink.cs;
    }

    private PdfGraphics2D(PdfGraphics2D o) {
        super(o);
        this.sink = o.sink;
        this.cs = o.cs;
    }

    @Override
    protected VectorGraphics2D copy() {
        return new PdfGraphics2D(this);
    }

    // ------------------------------------------------------------------ 채우기·선

    /** 채우기 (단색, 그라데이션은 PDF 음영, 무늬·그 밖은 그림으로) */
    @Override
    protected void doFill(Shape shape) {
        if (clippedOut()) {
            return;
        }
        Paint p = paint;
        if (p instanceof GradientPaint) {
            GradientPaint gp = (GradientPaint) p;
            if (!gp.isCyclic()) {
                p = new LinearGradientPaint(gp.getPoint1(), gp.getPoint2(), new float[] {0f, 1f},
                        new Color[] {gp.getColor1(), gp.getColor2()});
            }
        }
        try {
            if (p instanceof Color) {
                Color c = (Color) p;
                float a = alpha() * c.getAlpha() / 255f;
                if (a <= 0) {
                    return;
                }
                begin();
                cs.transform(new Matrix(transform));
                alpha(a, 1f);
                cs.setNonStrokingColor(opaque(c));
                if (path(shape)) {
                    if (evenOdd(shape)) {
                        cs.fillEvenOdd();
                    } else {
                        cs.fill();
                    }
                }
                end();
            } else if (shadable(p)) {
                begin();
                cs.transform(new Matrix(transform));
                alpha(alpha(), 1f);
                if (path(shape)) {
                    if (evenOdd(shape)) {
                        cs.clipEvenOdd();   // W* n
                    } else {
                        cs.clip();          // W n
                    }
                    MultipleGradientPaint mg = (MultipleGradientPaint) p;
                    cs.transform(new Matrix(mg.getTransform()));
                    cs.shadingFill(shading(mg));
                }
                end();
            } else if (p != null && p.getClass() == java.awt.TexturePaint.class && tilable((java.awt.TexturePaint) p)) {
                begin();
                cs.transform(new Matrix(transform));
                alpha(alpha(), 1f);
                cs.setNonStrokingColor(tiling((java.awt.TexturePaint) p));
                if (path(shape)) {
                    if (evenOdd(shape)) {
                        cs.fillEvenOdd();
                    } else {
                        cs.fill();
                    }
                }
                end();
            } else {
                raster(shape, p);
            }
        } catch (IOException e) {
            throw new UncheckedIOException(e);
        }
    }

    private static boolean tilable(java.awt.TexturePaint tp) {
        java.awt.geom.Rectangle2D a = tp.getAnchorRect();
        BufferedImage img = tp.getImage();
        return img != null && img.getWidth() > 0 && img.getHeight() > 0 && a.getWidth() > 0.01
                && a.getHeight() > 0.01 && (long) img.getWidth() * img.getHeight() <= 16_000_000L;
    }

    /** 바둑판 무늬(PDF tiling pattern): 그림 한 장을 기준 사각형에 맞춰 반복 */
    private org.apache.pdfbox.pdmodel.graphics.color.PDColor tiling(java.awt.TexturePaint tp) throws IOException {
        BufferedImage img = tp.getImage();
        PDImageXObject x = sink.res.decoded.get(img);
        if (x == null) {
            x = LosslessFactory.createFromImage(sink.doc, img);
            sink.res.decoded.put(img, x);
        }
        int iw = img.getWidth();
        int ih = img.getHeight();
        java.awt.geom.Rectangle2D a = tp.getAnchorRect();
        // 무늬 공간 → 쪽 기본 좌표: 쪽 뒤집기 × 현재 변환 × 기준 사각형
        AffineTransform m = new AffineTransform(1, 0, 0, -1, 0, sink.pageHeight);
        m.concatenate(transform);
        m.translate(a.getX(), a.getY());
        m.scale(a.getWidth() / iw, a.getHeight() / ih);
        org.apache.pdfbox.pdmodel.graphics.pattern.PDTilingPattern pat =
                new org.apache.pdfbox.pdmodel.graphics.pattern.PDTilingPattern();
        pat.setPaintType(org.apache.pdfbox.pdmodel.graphics.pattern.PDTilingPattern.PAINT_COLORED);
        pat.setTilingType(org.apache.pdfbox.pdmodel.graphics.pattern.PDTilingPattern.TILING_CONSTANT_SPACING);
        pat.setBBox(new org.apache.pdfbox.pdmodel.common.PDRectangle(0, 0, iw, ih));
        pat.setXStep(iw);
        pat.setYStep(ih);
        pat.setMatrix(m);
        org.apache.pdfbox.pdmodel.PDResources r = new org.apache.pdfbox.pdmodel.PDResources();
        org.apache.pdfbox.cos.COSName im = r.add(x);
        pat.setResources(r);
        String content = "q " + iw + " 0 0 " + (-ih) + " 0 " + ih + " cm /" + im.getName() + " Do Q";
        try (java.io.OutputStream os = ((org.apache.pdfbox.cos.COSStream) pat.getCOSObject()).createOutputStream()) {
            os.write(content.getBytes(java.nio.charset.StandardCharsets.US_ASCII));
        }
        org.apache.pdfbox.cos.COSName name = sink.page.getResources().add(pat);
        return new org.apache.pdfbox.pdmodel.graphics.color.PDColor(name,
                new org.apache.pdfbox.pdmodel.graphics.color.PDPattern(null));
    }

    /** 선 그리기 (굵기·끝 모양·이음·점선) */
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
        if (a <= 0) {
            return;
        }
        try {
            begin();
            cs.transform(new Matrix(transform));
            alpha(1f, a);
            cs.setStrokingColor(opaque(c));
            cs.setLineWidth(s.getLineWidth());
            cs.setLineCapStyle(s.getEndCap() == BasicStroke.CAP_BUTT ? 0 : s.getEndCap() == BasicStroke.CAP_ROUND ? 1 : 2);
            cs.setLineJoinStyle(s.getLineJoin() == BasicStroke.JOIN_MITER ? 0
                    : s.getLineJoin() == BasicStroke.JOIN_ROUND ? 1 : 2);
            cs.setMiterLimit(Math.max(1f, s.getMiterLimit()));
            float[] dash = s.getDashArray();
            if (dash != null && dash.length > 0 && positive(dash)) {
                cs.setLineDashPattern(dash, s.getDashPhase());
            }
            if (path(shape)) {
                cs.stroke();
            }
            end();
        } catch (IOException e) {
            throw new UncheckedIOException(e);
        }
    }

    /** 점선 무늬에 길이가 있는지 */
    private static boolean positive(float[] dash) {
        float sum = 0;
        for (float d : dash) {
            if (d < 0) {
                return false;
            }
            sum += d;
        }
        return sum > 0;
    }

    /** 그래픽 상태 저장 + 자르기 적용 (그리기 하나마다 begin/end로 감쌈) */
    private void begin() throws IOException {
        cs.saveGraphicsState();
        if (clip != null) {
            if (writePath(clip, null)) {
                if (evenOdd(clip)) {
                    cs.clipEvenOdd();
                } else {
                    cs.clip();
                }
            }
        }
    }

    private void end() throws IOException {
        cs.restoreGraphicsState();
    }

    private static Color opaque(Color c) {
        return c.getAlpha() == 255 ? c : new Color(c.getRed(), c.getGreen(), c.getBlue());
    }

    /** 투명도 (불투명이면 생략, 같은 값의 그래픽 상태는 재사용) */
    private void alpha(float fill, float strokeAlpha) throws IOException {
        if (fill >= 0.999f && strokeAlpha >= 0.999f) {
            return;
        }
        String k = Math.round(fill * 1000) + "/" + Math.round(strokeAlpha * 1000);
        PDExtendedGraphicsState gs = sink.res.alphas.get(k);
        if (gs == null) {
            gs = new PDExtendedGraphicsState();
            gs.setNonStrokingAlphaConstant(Math.max(0f, Math.min(1f, fill)));
            gs.setStrokingAlphaConstant(Math.max(0f, Math.min(1f, strokeAlpha)));
            sink.res.alphas.put(k, gs);
        }
        cs.setGraphicsStateParameters(gs);
    }

    private static boolean evenOdd(Shape s) {
        return s.getPathIterator(null).getWindingRule() == PathIterator.WIND_EVEN_ODD;
    }

    /** 사용자 좌표 경로 출력. 세그먼트가 없으면 false */
    private boolean path(Shape s) throws IOException {
        return writePath(s, null);
    }

    /** 도형 경로를 PDF 좌표(y 뒤집기)로 씀. 그릴 것이 없으면 false */
    private boolean writePath(Shape s, AffineTransform at) throws IOException {
        if (!drawable(s, at)) {
            return false;   // 그릴 선분이 없는 경로는 쓰지 않음 (열린 경로가 남지 않게)
        }
        PathIterator it = s.getPathIterator(at);
        float[] c = new float[6];
        float cx = 0;
        float cy = 0;
        boolean any = false;
        boolean open = false;
        while (!it.isDone()) {
            int t = it.currentSegment(c);
            switch (t) {
                case PathIterator.SEG_MOVETO:
                    cs.moveTo(c[0], c[1]);
                    cx = c[0];
                    cy = c[1];
                    open = true;
                    break;
                case PathIterator.SEG_LINETO:
                    if (!open) {
                        cs.moveTo(cx, cy);
                        open = true;
                    }
                    cs.lineTo(c[0], c[1]);
                    cx = c[0];
                    cy = c[1];
                    any = true;
                    break;
                case PathIterator.SEG_QUADTO:
                    if (!open) {
                        cs.moveTo(cx, cy);
                        open = true;
                    }
                    cs.curveTo(cx + 2f / 3 * (c[0] - cx), cy + 2f / 3 * (c[1] - cy), c[2] + 2f / 3 * (c[0] - c[2]),
                            c[3] + 2f / 3 * (c[1] - c[3]), c[2], c[3]);
                    cx = c[2];
                    cy = c[3];
                    any = true;
                    break;
                case PathIterator.SEG_CUBICTO:
                    if (!open) {
                        cs.moveTo(cx, cy);
                        open = true;
                    }
                    cs.curveTo(c[0], c[1], c[2], c[3], c[4], c[5]);
                    cx = c[4];
                    cy = c[5];
                    any = true;
                    break;
                case PathIterator.SEG_CLOSE:
                    if (open) {
                        cs.closePath();
                    }
                    break;
                default:
                    break;
            }
            it.next();
        }
        return any;
    }

    /** 선분이 하나 이상 있고 좌표가 모두 유한한지 */
    private static boolean drawable(Shape s, AffineTransform at) {
        PathIterator it = s.getPathIterator(at);
        float[] c = new float[6];
        boolean any = false;
        while (!it.isDone()) {
            int t = it.currentSegment(c);
            int n = t == PathIterator.SEG_CUBICTO ? 6 : t == PathIterator.SEG_QUADTO ? 4 : t == PathIterator.SEG_CLOSE ? 0 : 2;
            for (int i = 0; i < n; i++) {
                if (Float.isNaN(c[i]) || Float.isInfinite(c[i])) {
                    return false;
                }
            }
            if (t == PathIterator.SEG_LINETO || t == PathIterator.SEG_QUADTO || t == PathIterator.SEG_CUBICTO) {
                any = true;
            }
            it.next();
        }
        return any;
    }

    // ------------------------------------------------------------------ 그라데이션

    /** PDF 음영(shading)으로 나타낼 수 있는 그라데이션인지 */
    private static boolean shadable(Paint p) {
        if (!(p instanceof LinearGradientPaint) && !(p instanceof RadialGradientPaint)) {
            return false;
        }
        MultipleGradientPaint m = (MultipleGradientPaint) p;
        if (m.getCycleMethod() != MultipleGradientPaint.CycleMethod.NO_CYCLE
                || m.getColorSpace() != MultipleGradientPaint.ColorSpaceType.SRGB) {
            return false;
        }
        for (Color c : m.getColors()) {
            if (c.getAlpha() != 255) {
                return false;   // 반투명 색 단계: 그림으로
            }
        }
        try {
            m.getTransform().createInverse();
        } catch (java.awt.geom.NoninvertibleTransformException e) {
            return false;
        }
        return true;
    }

    /** 그라데이션 → PDF 음영 (양 끝 정지점 보충, 두 색은 Type 2 함수, 여러 색은 이어 붙인 Type 3 함수) */
    private static PDShading shading(MultipleGradientPaint p) throws IOException {
        float[] fr = p.getFractions();
        Color[] cols = p.getColors();
        List<Float> f = new ArrayList<Float>();
        List<Color> c = new ArrayList<Color>();
        if (fr[0] > 0) {
            f.add(0f);
            c.add(cols[0]);
        }
        for (int i = 0; i < fr.length; i++) {
            f.add(fr[i]);
            c.add(cols[i]);
        }
        if (fr[fr.length - 1] < 1) {
            f.add(1f);
            c.add(cols[cols.length - 1]);
        }
        PDFunction fn;
        if (f.size() == 2) {
            fn = type2(c.get(0), c.get(1));
        } else {
            COSDictionary d = new COSDictionary();
            d.setInt(COSName.FUNCTION_TYPE, 3);
            COSArray fns = new COSArray();
            COSArray bounds = new COSArray();
            COSArray encode = new COSArray();
            for (int i = 0; i + 1 < f.size(); i++) {
                fns.add(type2(c.get(i), c.get(i + 1)));
                encode.add(new COSFloat(0));
                encode.add(new COSFloat(1));
                if (i > 0) {
                    bounds.add(new COSFloat(f.get(i)));
                }
            }
            d.setItem(COSName.FUNCTIONS, fns);
            d.setItem(COSName.BOUNDS, bounds);
            d.setItem(COSName.ENCODE, encode);
            d.setItem(COSName.DOMAIN, range(0, 1));
            fn = new PDFunctionType3(d);
        }
        COSArray extend = new COSArray();
        extend.add(COSBoolean.TRUE);
        extend.add(COSBoolean.TRUE);
        if (p instanceof LinearGradientPaint) {
            LinearGradientPaint lp = (LinearGradientPaint) p;
            PDShadingType2 sh = new PDShadingType2(new COSDictionary());
            sh.setShadingType(PDShading.SHADING_TYPE2);
            sh.setColorSpace(PDDeviceRGB.INSTANCE);
            Point2D a = lp.getStartPoint();
            Point2D b = lp.getEndPoint();
            COSArray coords = new COSArray();
            coords.add(new COSFloat((float) a.getX()));
            coords.add(new COSFloat((float) a.getY()));
            coords.add(new COSFloat((float) b.getX()));
            coords.add(new COSFloat((float) b.getY()));
            sh.setCoords(coords);
            sh.setFunction(fn);
            sh.setExtend(extend);
            return sh;
        }
        RadialGradientPaint rp = (RadialGradientPaint) p;
        PDShadingType3 sh = new PDShadingType3(new COSDictionary());
        sh.setShadingType(PDShading.SHADING_TYPE3);
        sh.setColorSpace(PDDeviceRGB.INSTANCE);
        Point2D fo = rp.getFocusPoint();
        Point2D ce = rp.getCenterPoint();
        COSArray coords = new COSArray();
        coords.add(new COSFloat((float) fo.getX()));
        coords.add(new COSFloat((float) fo.getY()));
        coords.add(new COSFloat(0));
        coords.add(new COSFloat((float) ce.getX()));
        coords.add(new COSFloat((float) ce.getY()));
        coords.add(new COSFloat(rp.getRadius()));
        sh.setCoords(coords);
        sh.setFunction(fn);
        sh.setExtend(extend);
        return sh;
    }

    /** 두 색 사이 선형 보간 함수 */
    private static PDFunctionType2 type2(Color a, Color b) {
        COSDictionary d = new COSDictionary();
        d.setInt(COSName.FUNCTION_TYPE, 2);
        d.setItem(COSName.DOMAIN, range(0, 1));
        d.setItem(COSName.C0, rgb(a));
        d.setItem(COSName.C1, rgb(b));
        d.setItem(COSName.N, COSInteger.ONE);
        return new PDFunctionType2(d);
    }

    private static COSArray range(float a, float b) {
        COSArray r = new COSArray();
        r.add(new COSFloat(a));
        r.add(new COSFloat(b));
        return r;
    }

    private static COSArray rgb(Color c) {
        COSArray a = new COSArray();
        a.add(new COSFloat(c.getRed() / 255f));
        a.add(new COSFloat(c.getGreen() / 255f));
        a.add(new COSFloat(c.getBlue() / 255f));
        return a;
    }

    // ------------------------------------------------------------------ 그림으로 채우기

    /** PDF로 나타낼 수 없는 채우기: 도형이 차지하는 영역만 그림으로 그려 넣음 */
    private void raster(Shape shape, Paint p) throws IOException {
        Shape dev = transform.createTransformedShape(shape);
        Rectangle2D b = dev.getBounds2D();
        if (clip != null) {
            b = b.createIntersection(clip.getBounds2D());
        }
        PDRectangle mb = sink.page.getMediaBox();
        b = b.createIntersection(new Rectangle2D.Float(0, 0, mb.getWidth(), mb.getHeight()));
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
            // 그릴 수 없는 채우기: 생략
            return;
        } finally {
            g.dispose();
        }
        AffineTransform at = AffineTransform.getTranslateInstance(b.getX(), b.getY());
        at.scale(1 / scale, 1 / scale);
        cs.saveGraphicsState();
        placeImage(xobject(img, null, null), w, h, at);
        cs.restoreGraphicsState();
    }

    // ------------------------------------------------------------------ 그림

    /** 그림 그리기 (변환 행렬 적용) */
    @Override
    protected void doImage(BufferedImage img, byte[] encoded, String contentType, int w, int h, AffineTransform at) {
        if (clippedOut() || w <= 0 || h <= 0) {
            return;
        }
        try {
            PDImageXObject x = xobject(img, encoded, contentType);
            if (x == null) {
                return;
            }
            begin();
            cs.transform(new Matrix(transform));
            alpha(alpha(), 1f);
            placeImage(x, w, h, at);
            end();
        } catch (IOException e) {
            throw new UncheckedIOException(e);
        }
    }

    /** 현재 좌표계에서 그림 화소 좌표 → at 로 그림 배치 */
    private void placeImage(PDImageXObject x, int w, int h, AffineTransform at) throws IOException {
        AffineTransform m = new AffineTransform(at);
        m.scale(w, h);
        m.translate(0, 1);
        m.scale(1, -1);
        cs.transform(new Matrix(m));
        cs.drawImage(x, 0, 0, 1, 1);
    }

    /** PDF 그림 객체 (JPEG 원본은 그대로, 그 밖은 무손실. 같은 데이터는 SHA-256으로 찾아 재사용) */
    private PDImageXObject xobject(BufferedImage img, byte[] encoded, String contentType) throws IOException {
        Resources r = sink.res;
        if (encoded != null) {
            String key = digest(encoded);
            PDImageXObject x = r.images.get(key);
            if (x != null) {
                return x;
            }
            if (contentType != null && contentType.toLowerCase(java.util.Locale.ROOT).contains("jpeg")) {
                try {
                    x = JPEGFactory.createFromByteArray(sink.doc, encoded);
                } catch (IOException | RuntimeException e) {
                    x = null;   // 읽을 수 없는 JPEG: 풀어서 다시 저장
                }
            }
            if (x == null && img == null) {
                try {
                    img = javax.imageio.ImageIO.read(new java.io.ByteArrayInputStream(encoded));
                } catch (IOException | RuntimeException e) {
                    img = null;
                }
            }
            if (x == null && img != null) {
                x = LosslessFactory.createFromImage(sink.doc, rgbOrArgb(img));
            }
            if (x != null) {
                r.images.put(key, x);
            }
            return x;
        }
        if (img == null) {
            return null;
        }
        PDImageXObject x = r.decoded.get(img);
        if (x == null) {
            x = LosslessFactory.createFromImage(sink.doc, rgbOrArgb(img));
            r.decoded.put(img, x);
        }
        return x;
    }

    /** 색 공간이 특이한 그림(색인·회색 알파 등)을 RGB/ARGB로 */
    private static BufferedImage rgbOrArgb(BufferedImage img) {
        int t = img.getType();
        if (t == BufferedImage.TYPE_INT_RGB || t == BufferedImage.TYPE_INT_ARGB || t == BufferedImage.TYPE_3BYTE_BGR
                || t == BufferedImage.TYPE_BYTE_GRAY) {
            return img;
        }
        boolean alpha = img.getColorModel().hasAlpha();
        BufferedImage out = new BufferedImage(img.getWidth(), img.getHeight(),
                alpha ? BufferedImage.TYPE_INT_ARGB : BufferedImage.TYPE_INT_RGB);
        Graphics2D g = out.createGraphics();
        g.drawImage(img, 0, 0, null);
        g.dispose();
        return out;
    }

    /** 데이터의 SHA-256 16진수 문자열 (그림 재사용 키) */
    public static String digest(byte[] data) {
        try {
            MessageDigest md = MessageDigest.getInstance("SHA-256");
            byte[] d = md.digest(data);
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < 16; i++) {
                sb.append(Character.forDigit((d[i] >> 4) & 15, 16)).append(Character.forDigit(d[i] & 15, 16));
            }
            return sb.toString() + ":" + data.length;
        } catch (NoSuchAlgorithmException e) {
            throw new IllegalStateException(e);
        }
    }

    // ------------------------------------------------------------------ 글자

    /** 글자 출력 (글자 단위 글꼴 대체, 인위적 굵게·기울임, 링크) */
    @Override
    public void doText(TextPiece p) {
        if (clippedOut()) {
            return;
        }
        Color color = p.paint instanceof Color ? (Color) p.paint : representative(p.paint);
        float a = alpha() * color.getAlpha() / 255f;
        try {
            if (!p.text.isEmpty() && a > 0) {   // 공백도 글자로 (추출 때 단어 구분)
                DocFonts.Font[] chain = sink.fonts.chain(p.family, p.bold, p.italic);
                List<DocFonts.Segment> segs = DocFonts.segments(chain, p.text);
                float natural = 0;
                for (DocFonts.Segment s : segs) {
                    natural += s.width * p.size;
                }
                // 글꼴 폭이 레이아웃(POI 계산)과 다르면 가로 배율로 맞춰 줄 배치를 유지
                float hs = 1f;
                if (natural > 0 && p.width > 0 && Math.abs(natural - p.width) > Math.max(0.3f, p.width * 0.005f)) {
                    hs = Math.max(0.7f, Math.min(1.4f, p.width / natural));
                }
                begin();
                cs.transform(new Matrix(transform));
                alpha(a, a);
                float x = p.x;
                for (DocFonts.Segment s : segs) {
                    cs.beginText();
                    cs.setFont(s.font.pdf, p.size);
                    cs.setNonStrokingColor(opaque(color));
                    if (s.font.syntheticBold) {
                        cs.setRenderingMode(RenderingMode.FILL_STROKE);
                        cs.setStrokingColor(opaque(color));
                        cs.setLineWidth(p.size * 0.03f);
                    }
                    if (hs != 1f) {
                        cs.setHorizontalScaling(hs * 100f);
                    }
                    cs.setTextMatrix(new Matrix(1, 0, s.font.syntheticItalic ? 0.2f : 0f, -1, x, p.baseline));
                    try {
                        cs.showText(s.text);
                    } catch (IllegalArgumentException e) {
                        // 글꼴에서 인코딩할 수 없는 글자: 건너뜀
                    }
                    cs.endText();
                    x += s.width * p.size * hs;
                }
                end();
            }
            if (p.href != null && OoxmlSanitizer.isSafeHyperlink(p.href) && p.width > 0) {
                link(p);
            }
        } catch (IOException e) {
            throw new UncheckedIOException(e);
        }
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

    /** 글자 영역에 링크 주석 추가 */
    private void link(TextPiece p) {
        Rectangle2D r = transform.createTransformedShape(
                new Rectangle2D.Float(p.x, p.baseline - p.ascent, p.width, p.ascent + p.descent)).getBounds2D();
        PDAnnotationLink l = new PDAnnotationLink();
        l.setRectangle(new PDRectangle((float) r.getX(), (float) (sink.pageHeight - r.getMaxY()), (float) r.getWidth(),
                (float) r.getHeight()));
        PDBorderStyleDictionary border = new PDBorderStyleDictionary();
        border.setWidth(0);
        l.setBorderStyle(border);
        PDActionURI act = new PDActionURI();
        act.setURI(p.href);
        l.setAction(act);
        sink.links.add(l);
    }
}
