package com.example.export;

import java.awt.Color;
import java.awt.Dimension;
import java.awt.image.BufferedImage;
import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.Iterator;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.concurrent.Callable;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.Future;
import java.util.concurrent.ThreadFactory;
import java.util.concurrent.TimeUnit;
import java.util.concurrent.TimeoutException;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import javax.imageio.ImageIO;
import javax.imageio.ImageReader;
import javax.imageio.stream.ImageInputStream;

import org.apache.pdfbox.pdmodel.graphics.image.JPEGFactory;
import org.apache.pdfbox.pdmodel.graphics.image.LosslessFactory;
import org.apache.pdfbox.pdmodel.graphics.image.PDImageXObject;
import org.apache.poi.ooxml.POIXMLDocumentPart;
import org.apache.poi.xssf.usermodel.XSSFAnchor;
import org.apache.poi.xssf.usermodel.XSSFChart;
import org.apache.poi.xssf.usermodel.XSSFChildAnchor;
import org.apache.poi.xssf.usermodel.XSSFClientAnchor;
import org.apache.poi.xssf.usermodel.XSSFConnector;
import org.apache.poi.xssf.usermodel.XSSFDrawing;
import org.apache.poi.xssf.usermodel.XSSFGraphicFrame;
import org.apache.poi.xssf.usermodel.XSSFPicture;
import org.apache.poi.xssf.usermodel.XSSFPictureData;
import org.apache.poi.xssf.usermodel.XSSFShape;
import org.apache.poi.xssf.usermodel.XSSFShapeGroup;
import org.apache.poi.xssf.usermodel.XSSFSimpleShape;
import org.openxmlformats.schemas.drawingml.x2006.spreadsheetDrawing.CTMarker;

/** 시트 위의 그림, 도형, 차트 */
final class Drawings {

    private static final float EMU_PER_PT = 12700f;

    enum Kind { PICTURE, SHAPE, CONNECTOR, CHART }

    static final class Item {
        Kind kind;
        float x;
        float y;
        float w;
        float h;
        double rotation;
        boolean flipH;
        boolean flipV;
        Object obj;
        String xml; // 도형 XML (색·글자 해석용)
    }

    private final Context ctx;
    private final ChartPainter charts;
    private final Map<String, PDImageXObject> imageCache = new HashMap<String, PDImageXObject>();
    private ExecutorService vectorWorker;

    Drawings(Context ctx) {
        this.ctx = ctx;
        this.charts = new ChartPainter(ctx);
    }

    // ------------------------------------------------------------------ 수집

    List<Item> collect(SheetModel m) {
        List<Item> items = new ArrayList<Item>();
        XSSFDrawing drawing;
        try {
            drawing = m.sheet.getDrawingPatriarch();
        } catch (RuntimeException e) {
            return items;
        }
        if (drawing == null) {
            return items;
        }
        for (XSSFShape s : drawing.getShapes()) {
            try {
                XSSFAnchor a = s.getAnchor();
                if (!(a instanceof XSSFClientAnchor)) {
                    continue;
                }
                float[] rect = rect(m, (XSSFClientAnchor) a);
                if (rect == null) {
                    continue;
                }
                add(items, drawing, s, rect[0], rect[1], rect[2], rect[3]);
            } catch (RuntimeException | LinkageError e) {
                ctx.report.warn("그림/도형을 읽을 수 없음: " + m.sheet.getSheetName());
            }
        }
        return items;
    }

    private void add(List<Item> items, XSSFDrawing drawing, XSSFShape s, float x, float y, float w, float h) {
        Item it = new Item();
        it.x = x;
        it.y = y;
        it.w = w;
        it.h = h;
        it.obj = s;
        if (s instanceof XSSFPicture) {
            it.kind = Kind.PICTURE;
            it.xml = xml(((XSSFPicture) s).getCTPicture());
            transform(it);
            items.add(it);
        } else if (s instanceof XSSFGraphicFrame) {
            String xml = xml(((XSSFGraphicFrame) s).getCTGraphicalObjectFrame());
            Matcher mm = Pattern.compile("<c:chart\\b[^>]*\\bid=\"([^\"]+)\"").matcher(xml);
            if (mm.find()) {
                POIXMLDocumentPart part = drawing.getRelationById(mm.group(1));
                if (part instanceof XSSFChart) {
                    it.kind = Kind.CHART;
                    it.obj = part;
                    items.add(it);
                    return;
                }
            }
            ctx.report.warn("지원하지 않는 개체(차트 외 그래픽 프레임)");
        } else if (s instanceof XSSFSimpleShape) {
            it.kind = Kind.SHAPE;
            it.xml = xml(((XSSFSimpleShape) s).getCTShape());
            transform(it);
            items.add(it);
        } else if (s instanceof XSSFConnector) {
            it.kind = Kind.CONNECTOR;
            it.xml = xml(((XSSFConnector) s).getCTConnector());
            transform(it);
            items.add(it);
        } else if (s instanceof XSSFShapeGroup) {
            XSSFShapeGroup g = (XSSFShapeGroup) s;
            String xml = xml(g.getCTGroupShape().getGrpSpPr());
            double[] off = pair(xml, "off");
            double[] ext = pair(xml, "ext");
            double[] chOff = pair(xml, "chOff");
            double[] chExt = pair(xml, "chExt");
            if (ext == null || chExt == null || chExt[0] == 0 || chExt[1] == 0) {
                return;
            }
            double sx = w / chExt[0];
            double sy = h / chExt[1];
            Iterator<XSSFShape> children = g.iterator();
            while (children.hasNext()) {
                XSSFShape c = children.next();
                XSSFAnchor ca = c.getAnchor();
                if (ca instanceof XSSFChildAnchor) {
                    XSSFChildAnchor a = (XSSFChildAnchor) ca;
                    float cx = (float) (x + (a.getDx1() - chOff[0]) * sx);
                    float cy = (float) (y + (a.getDy1() - chOff[1]) * sy);
                    float cw = (float) ((a.getDx2() - a.getDx1()) * sx);
                    float ch = (float) ((a.getDy2() - a.getDy1()) * sy);
                    add(items, drawing, c, cx, cy, cw, ch);
                }
            }
        }
    }

    private static final org.apache.xmlbeans.XmlOptions PREFIXES = prefixes();

    /** 접두어를 xdr:, a:, c:, r:로 통일한 XML (파일마다 다른 접두어를 써도 같은 방식으로 해석) */
    static org.apache.xmlbeans.XmlOptions prefixes() {
        Map<String, String> m = new HashMap<String, String>();
        m.put("http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", "xdr");
        m.put("http://schemas.openxmlformats.org/drawingml/2006/main", "a");
        m.put("http://schemas.openxmlformats.org/drawingml/2006/chart", "c");
        m.put("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "r");
        m.put("http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", "x14");
        m.put("http://schemas.microsoft.com/office/excel/2006/main", "xm");
        org.apache.xmlbeans.XmlOptions o = new org.apache.xmlbeans.XmlOptions();
        o.setSaveSuggestedPrefixes(m);
        o.setSaveAggressiveNamespaces();
        return o;
    }

    static String xml(org.apache.xmlbeans.XmlObject o) {
        return o.xmlText(PREFIXES);
    }

    private static double[] pair(String xml, String tag) {
        Matcher m = Pattern.compile("<a:" + tag + "\\b([^>]*)/>").matcher(xml);
        if (!m.find()) {
            return null;
        }
        Matcher x = Pattern.compile("\\b(x|cx)=\"(-?\\d+)\"").matcher(m.group(1));
        Matcher y = Pattern.compile("\\b(y|cy)=\"(-?\\d+)\"").matcher(m.group(1));
        if (!x.find() || !y.find()) {
            return null;
        }
        return new double[] {Double.parseDouble(x.group(2)), Double.parseDouble(y.group(2))};
    }

    private static void transform(Item it) {
        Matcher m = Pattern.compile("<a:xfrm\\b([^>]*)>").matcher(it.xml);
        if (m.find()) {
            String a = m.group(1);
            Matcher r = Pattern.compile("\\brot=\"(-?\\d+)\"").matcher(a);
            if (r.find()) {
                it.rotation = Integer.parseInt(r.group(1)) / 60000.0;
            }
            it.flipH = a.contains("flipH=\"1\"");
            it.flipV = a.contains("flipV=\"1\"");
        }
    }

    /** 앵커 → 시트 좌표 사각형 {x, y, w, h} */
    private float[] rect(SheetModel m, XSSFClientAnchor a) {
        CTMarker from = a.getFrom();
        CTMarker to = a.getTo();
        if (from != null && to != null) {
            float x1 = markerX(m, from);
            float y1 = markerY(m, from);
            float x2 = markerX(m, to);
            float y2 = markerY(m, to);
            return new float[] {x1, y1, Math.max(0, x2 - x1), Math.max(0, y2 - y1)};
        }
        if (from != null && a.getSize() != null) {
            return new float[] {markerX(m, from), markerY(m, from), a.getSize().getCx() / EMU_PER_PT,
                a.getSize().getCy() / EMU_PER_PT};
        }
        if (a.getPosition() != null && a.getSize() != null) {
            return new float[] {a.getPosition().getX() / EMU_PER_PT, a.getPosition().getY() / EMU_PER_PT,
                a.getSize().getCx() / EMU_PER_PT, a.getSize().getCy() / EMU_PER_PT};
        }
        return null;
    }

    private static float markerX(SheetModel m, CTMarker k) {
        int c = k.getCol();
        return m.colX(c) + Math.min(m.colWidth(c), k.getColOff() / EMU_PER_PT);
    }

    private static float markerY(SheetModel m, CTMarker k) {
        int r = k.getRow();
        return m.rowY(r) + Math.min(m.rowHeight(r), k.getRowOff() / EMU_PER_PT);
    }

    // ------------------------------------------------------------------ 그리기

    /** (x, top): 쪽 좌표, scale: 인쇄 배율 */
    void draw(Canvas g, Item it, float x, float top, float scale) throws IOException {
        float w = it.w * scale;
        float h = it.h * scale;
        if (w <= 0.1f || h <= 0.1f) {
            return;
        }
        g.save();
        if (it.rotation != 0) {
            g.rotate(x + w / 2, top + h / 2, -it.rotation);
        }
        try {
            switch (it.kind) {
                case PICTURE:
                    picture(g, it, x, top, w, h);
                    break;
                case SHAPE:
                case CONNECTOR:
                    if (ctx.options.isRenderShapes()) {
                        Shapes.draw(g, ctx, it, x, top, w, h, scale);
                    }
                    break;
                case CHART:
                    if (ctx.options.isRenderCharts()) {
                        charts.draw(g, (XSSFChart) it.obj, x, top, w, h, scale);
                    }
                    break;
                default:
                    break;
            }
        } catch (RuntimeException | LinkageError e) {
            ctx.report.warn("개체를 그릴 수 없음 (" + it.kind + "): " + e.getClass().getSimpleName());
        } finally {
            g.restore();
        }
    }

    private void picture(Canvas g, Item it, float x, float top, float w, float h) throws IOException {
        XSSFPictureData pd = ((XSSFPicture) it.obj).getPictureData();
        if (pd == null) {
            return;
        }
        String key = pd.getPackagePart().getPartName().getName();
        PDImageXObject img;
        if (imageCache.containsKey(key)) {
            img = imageCache.get(key);
        } else {
            if (++ctx.imageCount > ctx.options.getMaxImages()) {
                throw new IllegalStateException("그림 수 제한 초과");
            }
            img = load(pd, w, h);
            imageCache.put(key, img);
        }
        if (img == null) {
            return;
        }
        // 자르기 (srcRect, 1/1000 %)
        float l = 0;
        float t = 0;
        float r = 0;
        float b = 0;
        Matcher m = Pattern.compile("<a:srcRect\\b([^>]*)/>").matcher(it.xml);
        if (m.find()) {
            l = attr(m.group(1), "l") / 100000f;
            t = attr(m.group(1), "t") / 100000f;
            r = attr(m.group(1), "r") / 100000f;
            b = attr(m.group(1), "b") / 100000f;
        }
        float fw = w / Math.max(0.01f, 1 - l - r);
        float fh = h / Math.max(0.01f, 1 - t - b);
        g.save();
        g.clip(x, top, w, h);
        if (it.flipH || it.flipV) {
            // 뒤집기: 중심 기준 반전
            g.rotate(x + w / 2, top + h / 2, it.flipH && it.flipV ? 180 : 0);
        }
        g.image(img, x - fw * l, top - fh * t, fw, fh);
        g.restore();
    }

    private static int attr(String attrs, String name) {
        Matcher m = Pattern.compile("\\b" + name + "=\"(-?\\d+)\"").matcher(attrs);
        return m.find() ? Integer.parseInt(m.group(1)) : 0;
    }

    private PDImageXObject load(XSSFPictureData pd, float w, float h) {
        byte[] data = pd.getData();
        String ext = pd.suggestFileExtension() == null ? "" : pd.suggestFileExtension().toLowerCase(Locale.ROOT);
        try {
            if (ext.equals("emf") || ext.equals("wmf")) {
                if (!ctx.options.isRenderVectorImages()) {
                    return null;
                }
                BufferedImage bi = rasterize(data, ext, w, h);
                return bi == null ? null : LosslessFactory.createFromImage(ctx.doc, bi);
            }
            int[] dim = dimensions(data);
            if (dim == null) {
                ctx.report.warn("읽을 수 없는 그림 형식: " + ext);
                return null;
            }
            if ((long) dim[0] * dim[1] > ctx.options.getMaxImagePixels()) {
                ctx.report.warn("그림이 너무 커서 생략: " + dim[0] + "x" + dim[1]);
                return null;
            }
            if (ext.equals("jpeg") || ext.equals("jpg")) {
                try {
                    return JPEGFactory.createFromByteArray(ctx.doc, data);
                } catch (IOException | RuntimeException e) {
                    // CMYK 등: 아래에서 다시 시도
                }
            }
            BufferedImage bi = ImageIO.read(new ByteArrayInputStream(data));
            if (bi == null) {
                ctx.report.warn("읽을 수 없는 그림 형식: " + ext);
                return null;
            }
            return LosslessFactory.createFromImage(ctx.doc, bi);
        } catch (IOException | RuntimeException | OutOfMemoryError e) {
            ctx.report.warn("그림을 읽을 수 없음: " + ext);
            return null;
        }
    }

    /** 헤더만 읽어 크기 확인 (디코딩 전 압축 폭탄 차단) */
    private static int[] dimensions(byte[] data) throws IOException {
        ImageInputStream in = ImageIO.createImageInputStream(new ByteArrayInputStream(data));
        if (in == null) {
            return null;
        }
        try {
            Iterator<ImageReader> readers = ImageIO.getImageReaders(in);
            if (!readers.hasNext()) {
                return null;
            }
            ImageReader r = readers.next();
            try {
                r.setInput(in, true, true);
                return new int[] {r.getWidth(0), r.getHeight(0)};
            } finally {
                r.dispose();
            }
        } finally {
            in.close();
        }
    }

    /** EMF/WMF → 이미지 (별도 스레드, 시간 제한) */
    private BufferedImage rasterize(final byte[] data, final String ext, float w, float h) {
        final int pw = (int) Math.max(1, Math.min(3000, w * 2));
        final int ph = (int) Math.max(1, Math.min(3000, h * 2));
        if (vectorWorker == null) {
            vectorWorker = Executors.newSingleThreadExecutor(new ThreadFactory() {
                @Override
                public Thread newThread(Runnable r) {
                    Thread t = new Thread(r, "xlsx2pdf-vector");
                    t.setDaemon(true);
                    return t;
                }
            });
        }
        Future<BufferedImage> f = vectorWorker.submit(new Callable<BufferedImage>() {
            @Override
            public BufferedImage call() throws Exception {
                return VectorImages.render(data, ext, new Dimension(pw, ph));
            }
        });
        try {
            return f.get(ctx.options.getVectorImageTimeoutMillis(), TimeUnit.MILLISECONDS);
        } catch (TimeoutException e) {
            f.cancel(true);
            vectorWorker.shutdownNow();
            vectorWorker = null;
            ctx.report.warn("EMF/WMF 그림 처리 시간 초과로 생략");
        } catch (Exception | LinkageError e) {
            ctx.report.warn("EMF/WMF 그림을 표시할 수 없음 (poi-scratchpad 필요)");
        }
        return null;
    }

    void close() {
        if (vectorWorker != null) {
            vectorWorker.shutdownNow();
        }
    }

    static Color white() {
        return Color.WHITE;
    }
}
