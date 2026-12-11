package com.samsung.docgen.convert.docx;

import java.awt.AlphaComposite;
import java.awt.BasicStroke;
import java.awt.Color;
import java.awt.Composite;
import java.awt.Dimension;
import java.awt.Shape;
import java.awt.geom.AffineTransform;
import java.awt.geom.Ellipse2D;
import java.awt.geom.GeneralPath;
import java.awt.geom.Line2D;
import java.awt.geom.Path2D;
import java.awt.geom.Rectangle2D;
import java.awt.image.BufferedImage;
import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.util.ArrayDeque;
import java.util.Deque;
import java.util.HashSet;
import java.util.IdentityHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.concurrent.Callable;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.Future;
import java.util.concurrent.ThreadFactory;
import java.util.concurrent.TimeUnit;
import java.util.concurrent.TimeoutException;

import javax.imageio.ImageIO;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.poi.sl.draw.geom.CustomGeometry;
import org.apache.poi.sl.draw.geom.Guide;
import org.apache.poi.sl.draw.geom.IAdjustableShape;
import org.apache.poi.sl.draw.geom.PresetGeometries;
import com.samsung.docgen.convert.xlsx.ChartPainter;
import com.samsung.docgen.render.pdf.Colors;
import com.samsung.docgen.convert.xlsx.Context;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.render.pdf.DocFonts;
import com.samsung.docgen.render.pdf.GraphicsCanvas;
import com.samsung.docgen.convert.pptx.SlideRenderer;
import com.samsung.docgen.convert.pptx.SlideText;
import com.samsung.docgen.render.html.SvgGraphics2D;
import com.samsung.docgen.render.pdf.VectorGraphics2D;
import com.samsung.docgen.render.pdf.VectorImages;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * Word 배치 결과(DocxLayout 명령)를 VectorGraphics2D(PDF·SVG)로 그립니다.
 * 순서: 머리글·바닥글 → 글 뒤 개체·음영 → 각주 → 본문 → 글 앞 개체.
 */
final class DocxPaint {

    private final XlsxToPdfConverter engine;
    private final ConversionOptions options;
    private final ConversionReport report;
    private final DocxModel doc;
    private final PDDocument pdf;
    private final DocFonts fonts;
    private final long deadline;
    private final Set<String> warned = new HashSet<String>();
    private final Map<DocxModel.Image, BufferedImage> decoded = new IdentityHashMap<DocxModel.Image, BufferedImage>();
    private ExecutorService worker;
    private Context chartContext;
    private org.apache.poi.xssf.usermodel.XSSFWorkbook chartBook;
    private VectorGraphics2D g;
    private final Deque<Shape> clips = new ArrayDeque<Shape>();

    /** @param deadline 변환 마감 시각 (그리기 중에도 시간 제한 검사) */
    DocxPaint(XlsxToPdfConverter engine, ConversionReport report, DocxModel doc, PDDocument pdf, DocFonts fonts,
            long deadline) {
        this.engine = engine;
        this.options = engine.options();
        this.report = report;
        this.doc = doc;
        this.pdf = pdf;
        this.fonts = fonts;
        this.deadline = deadline;
    }

    private void warnOnce(String message) {
        if (warned.add(message) && warned.size() < 200) {
            report.warn(message);
        }
    }

    private void check() throws ConversionLimitException {
        if (System.currentTimeMillis() > deadline) {
            throw new ConversionLimitException("변환 시간이 제한(" + options.getTimeoutSeconds() + "초)을 초과했습니다.");
        }
    }

    /** 쪽 하나 그리기 */
    void page(DocxLayout.Page pg, VectorGraphics2D graphics) throws ConversionLimitException {
        check();
        this.g = graphics;
        clips.clear();
        ops(pg.hfUnder);
        ops(pg.hf);
        ops(pg.hfOver);
        ops(pg.under);
        ops(pg.noteUnder);
        ops(pg.body);
        ops(pg.noteOps);
        ops(pg.over);
        while (!clips.isEmpty()) {
            g.setClip(clips.pop());
        }
    }

    /** EMF/WMF 변환 스레드 정리 */
    void close() {
        if (worker != null) {
            worker.shutdownNow();
            worker = null;
        }
        if (chartBook != null) {
            try {
                chartBook.close();
            } catch (IOException e) {
                // 무시
            }
            chartBook = null;
        }
    }

    /** 명령 목록 차례로 그리기 (일정 개수마다 시간 확인) */
    private void ops(List<DocxLayout.Op> list) throws ConversionLimitException {
        int n = 0;
        for (DocxLayout.Op o : list) {
            if ((++n & 1023) == 0) {
                check();
            }
            op(o);
        }
    }

    /** 명령 하나 (글자, 선, 사각형 채우기, 개체) */
    private void op(DocxLayout.Op o) throws ConversionLimitException {
        if (o instanceof DocxLayout.TextOp) {
            text((DocxLayout.TextOp) o);
        } else if (o instanceof DocxLayout.RectOp) {
            DocxLayout.RectOp r = (DocxLayout.RectOp) o;
            if (r.fill != null && r.w > 0 && r.h > 0) {
                g.setColor(r.fill);
                g.fill(new Rectangle2D.Float(r.x, r.y, r.w, r.h));
            }
        } else if (o instanceof DocxLayout.LineOp) {
            line((DocxLayout.LineOp) o);
        } else if (o instanceof DocxLayout.ClipOp) {
            DocxLayout.ClipOp c = (DocxLayout.ClipOp) o;
            if (c.begin) {
                clips.push(g.getClip());
                g.clip(new Rectangle2D.Float(c.x, c.y, c.w, c.h));
            } else if (!clips.isEmpty()) {
                g.setClip(clips.pop());
            }
        } else if (o instanceof DocxLayout.DrawOp) {
            draw((DocxLayout.DrawOp) o);
        }
    }

    // ------------------------------------------------------------------ 글자

    /** 글자 조각 (글꼴·크기·색·굵게·기울임, 링크. 투명한 글자는 생략하되 공백 한 칸은 내보내 글자 추출 시 단어가 붙지 않게) */
    private void text(DocxLayout.TextOp t) {
        if (t.text == null || t.text.isEmpty() || t.color == null || t.color.getAlpha() == 0 && !" ".equals(t.text)) {
            return;
        }
        VectorGraphics2D.TextPiece p = new VectorGraphics2D.TextPiece();
        p.text = t.text;
        p.x = t.x;
        p.baseline = t.y;
        p.family = t.family == null ? engine.getDefaultFontFamily() : t.family;
        p.bold = t.bold;
        p.italic = t.italic;
        p.size = t.size;
        p.paint = t.color;
        p.width = t.width;
        p.ascent = t.ascent;
        p.descent = t.descent;
        p.href = options.isHyperlinks() ? t.href : null;
        p.word = true;
        p.loc = t.loc;
        if (g instanceof SvgGraphics2D && symbolFont(p.family)) {
            // HTML 은 글꼴을 넣지 않으므로 기호 글꼴 안 코드(F0xx)는 비슷한 유니코드 글자로
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < p.text.length(); i++) {
                sb.append(DocxNumbering.symbol(p.text.charAt(i), p.family));
            }
            p.text = sb.toString();
            p.family = engine.getDefaultFontFamily();
        }
        g.doText(p);
    }

    private static boolean symbolFont(String family) {
        if (family == null) {
            return false;
        }
        String f = family.toLowerCase(java.util.Locale.ROOT);
        return f.startsWith("wingdings") || f.equals("symbol") || f.startsWith("webdings");
    }

    // ------------------------------------------------------------------ 선

    /** 선 (밑줄·취소선·테두리: 실선, 이중, 점선, 파선, 굵은 선, 물결) */
    private void line(DocxLayout.LineOp l) {
        if (l.color == null || l.width <= 0 || l.style == null) {
            return;
        }
        String st = l.style;
        if (st.equals("none") || st.equals("nil")) {
            return;
        }
        g.setColor(l.color);
        float w = l.width;
        if (st.equals("double") || st.startsWith("thinThick") || st.startsWith("thickThin")
                || st.equals("triple")) {
            // 두 줄: 전체 폭 안에 각 1/3
            float lw = Math.max(0.25f, w / 3f);
            float[] n = normal(l);
            float off = w / 3f;
            stroke(new Line2D.Float(l.x1 - n[0] * off, l.y1 - n[1] * off, l.x2 - n[0] * off, l.y2 - n[1] * off),
                    lw, null, BasicStroke.CAP_BUTT);
            stroke(new Line2D.Float(l.x1 + n[0] * off, l.y1 + n[1] * off, l.x2 + n[0] * off, l.y2 + n[1] * off),
                    lw, null, BasicStroke.CAP_BUTT);
            return;
        }
        if (st.equals("wave") || st.equals("wavy") || st.equals("wavyDouble")) {
            wave(l, w);
            return;
        }
        float[] dash = null;
        int cap = BasicStroke.CAP_BUTT;
        if (st.equals("dotted") || st.equals("dot")) {
            dash = new float[] {w, w * 1.5f};
        } else if (st.startsWith("dash") || st.equals("dashed")) {
            if (st.equals("dotDash")) {
                dash = new float[] {w * 4, w * 2, w, w * 2};
            } else if (st.equals("dotDotDash")) {
                dash = new float[] {w * 4, w * 2, w, w * 2, w, w * 2};
            } else if (st.equals("dashSmallGap")) {
                dash = new float[] {w * 3, w};
            } else {
                dash = new float[] {w * 3, w * 2};
            }
        } else if (st.equals("dotDash")) {
            dash = new float[] {w * 4, w * 2, w, w * 2};
        } else if (st.equals("dotDotDash")) {
            dash = new float[] {w * 4, w * 2, w, w * 2, w, w * 2};
        }
        if (dash != null) {
            for (int i = 0; i < dash.length; i++) {
                dash[i] = Math.max(0.5f, dash[i]);
            }
        }
        stroke(new Line2D.Float(l.x1, l.y1, l.x2, l.y2), w, dash, cap);
    }

    /** 선에 수직인 단위 벡터 (이중선 간격용) */
    private static float[] normal(DocxLayout.LineOp l) {
        float dx = l.x2 - l.x1;
        float dy = l.y2 - l.y1;
        float len = (float) Math.sqrt(dx * dx + dy * dy);
        if (len < 1e-4f) {
            return new float[] {0, 1};
        }
        return new float[] {-dy / len, dx / len};
    }

    private void stroke(Shape s, float w, float[] dash, int cap) {
        g.setStroke(new BasicStroke(w, cap, BasicStroke.JOIN_MITER, 10f, dash, 0f));
        g.draw(s);
    }

    /** 물결선 */
    private void wave(DocxLayout.LineOp l, float w) {
        float len = (float) Math.hypot(l.x2 - l.x1, l.y2 - l.y1);
        if (len < 0.5f) {
            return;
        }
        float amp = Math.max(0.6f, w * 1.2f);
        float period = amp * 4;
        GeneralPath p = new GeneralPath();
        p.moveTo(0, 0);
        int n = (int) Math.min(2000, Math.ceil(len / (period / 2)));
        for (int i = 0; i < n; i++) {
            float x0 = i * period / 2;
            float x1 = Math.min(len, x0 + period / 2);
            float sign = (i % 2 == 0) ? -1 : 1;
            p.quadTo((x0 + x1) / 2, sign * amp * 2, x1, 0);
        }
        AffineTransform at = new AffineTransform();
        at.translate(l.x1, l.y1);
        at.rotate(Math.atan2(l.y2 - l.y1, l.x2 - l.x1));
        stroke(at.createTransformedShape(p), Math.max(0.4f, w * 0.7f), null, BasicStroke.CAP_ROUND);
    }

    // ------------------------------------------------------------------ 그림·도형

    /** 개체 (그림·도형·차트·그룹, 회전·뒤집기 적용) */
    private void draw(DocxLayout.DrawOp op) throws ConversionLimitException {
        DocxModel.Drawing d = op.d;
        if (op.w <= 0 && op.h <= 0) {
            return;
        }
        AffineTransform saved = g.getTransform();
        Shape savedClip = g.getClip();
        try {
            float cx = op.x + op.w / 2;
            float cy = op.y + op.h / 2;
            if (d.rot != 0 || d.flipH || d.flipV) {
                g.translate(cx, cy);
                if (d.rot != 0) {
                    g.rotate(Math.toRadians(d.rot));
                }
                g.scale(d.flipH ? -1 : 1, d.flipV ? -1 : 1);
                g.translate(-cx, -cy);
            }
            Rectangle2D.Float box = new Rectangle2D.Float(op.x, op.y, Math.max(op.w, 0.01f), Math.max(op.h, 0.01f));
            if (d.shape != null) {
                shape(d.shape, box);
            }
            if (d.image != null) {
                image(d.image, box);
            }
            if (d.chart != null) {
                chart(d, box);
            }
            if (op.content != null) {
                if (d.flipH || d.flipV) {
                    // 글자는 뒤집지 않음
                    g.setTransform(saved);
                    if (d.rot != 0) {
                        g.rotate(Math.toRadians(d.rot), cx, cy);
                    }
                }
                for (DocxLayout.Op c : op.content) {
                    op(c);
                }
            }
        } finally {
            g.setTransform(saved);
            g.setClip(savedClip);
        }
    }

    /** 도형: 윤곽·채우기·선 (+ 글상자 글자는 배치 단계에서 따로 명령으로 나옴) */
    private void shape(DocxModel.Shape s, Rectangle2D.Float box) {
        Shape outline = geometry(s, box);
        Composite old = g.getComposite();
        if (s.alpha < 1f) {
            g.setComposite(AlphaComposite.getInstance(AlphaComposite.SRC_OVER, Math.max(0f, Math.min(1f, s.alpha))));
        }
        boolean open = isLine(s.geom);
        if (s.fill != null && !open) {
            g.setColor(s.fill);
            g.fill(outline);
        }
        g.setComposite(old);
        if (s.line != null && s.lineW > 0) {
            g.setColor(s.line);
            float w = s.lineW;
            float[] dash = null;
            if (s.dash != null && !s.dash.equals("solid")) {
                if (s.dash.contains("sysDot") || s.dash.equals("dot")) {
                    dash = new float[] {w, w};
                } else if (s.dash.contains("Dot")) {
                    dash = new float[] {w * 4, w * 3, w, w * 3};
                } else {
                    dash = new float[] {w * 4, w * 3};
                }
            }
            // 화살촉 크기: 선 두께(최소 2pt) × 배수, 끝점이 촉 끝 (Word 측정)
            float we = Math.max(2f, w);
            Shape body = outline;
            if (open && outline instanceof Line2D && (s.headEnd || s.tailEnd)) {
                // 곧은 선은 촉 가운데에서 멈춤 (선 끝이 뾰족한 촉 끝 밖으로 나오지 않게)
                Line2D l = (Line2D) outline;
                double len = l.getP1().distance(l.getP2());
                if (len > 0.01) {
                    double ux = (l.getX2() - l.getX1()) / len;
                    double uy = (l.getY2() - l.getY1()) / len;
                    double cutT = s.tailEnd && pointed(s.tailType) ? Math.min(len / 2, we * s.tailLen / 2) : 0;
                    double cutH = s.headEnd && pointed(s.headType) ? Math.min(len / 2, we * s.headLen / 2) : 0;
                    body = new Line2D.Double(l.getX1() + ux * cutH, l.getY1() + uy * cutH, l.getX2() - ux * cutT,
                            l.getY2() - uy * cutT);
                }
            }
            stroke(body, w, dash, BasicStroke.CAP_BUTT);
            if (open && (s.headEnd || s.tailEnd)) {
                float x1 = box.x;
                float y1 = box.y;
                float x2 = box.x + box.width;
                float y2 = box.y + box.height;
                if (s.tailEnd) {
                    arrow(x1, y1, x2, y2, w, we * s.tailW, we * s.tailLen, s.tailType);
                }
                if (s.headEnd) {
                    arrow(x2, y2, x1, y1, w, we * s.headW, we * s.headLen, s.headType);
                }
            }
        }
    }

    private static boolean pointed(String type) {
        return type == null || type.equals("triangle") || type.equals("stealth");
    }

    /** (x2, y2) 끝의 화살촉: 폭 width, 길이 len */
    private void arrow(float x1, float y1, float x2, float y2, float lineW, float width, float len, String type) {
        double a = Math.atan2(y2 - y1, x2 - x1);
        double c = Math.cos(a);
        double sn = Math.sin(a);
        float half = width / 2;
        // 촉 끝에서 뒤로 d, 옆으로 e 만큼 떨어진 점
        float[][] pts;
        String t = type == null ? "triangle" : type;
        switch (t) {
            case "stealth":
                pts = new float[][] {{0, 0}, {len, -half}, {len * 0.6f, 0}, {len, half}};
                break;
            case "diamond":
                pts = new float[][] {{-len / 2, 0}, {0, -half}, {len / 2, 0}, {0, half}};
                break;
            case "oval": {
                AffineTransform at = new AffineTransform();
                at.translate(x2, y2);
                at.rotate(a);
                g.fill(at.createTransformedShape(new Ellipse2D.Float(-len / 2, -half, len, width)));
                return;
            }
            case "arrow": {
                GeneralPath v = new GeneralPath();
                v.moveTo((float) (x2 - len * c + half * sn), (float) (y2 - len * sn - half * c));
                v.lineTo(x2, y2);
                v.lineTo((float) (x2 - len * c - half * sn), (float) (y2 - len * sn + half * c));
                stroke(v, lineW, null, BasicStroke.CAP_BUTT);
                return;
            }
            default:
                pts = new float[][] {{0, 0}, {len, -half}, {len, half}};
                break;
        }
        GeneralPath p = new GeneralPath();
        for (int i = 0; i < pts.length; i++) {
            float px = (float) (x2 - pts[i][0] * c - pts[i][1] * sn);
            float py = (float) (y2 - pts[i][0] * sn + pts[i][1] * c);
            if (i == 0) {
                p.moveTo(px, py);
            } else {
                p.lineTo(px, py);
            }
        }
        p.closePath();
        g.fill(p);
    }

    private static boolean isLine(String geom) {
        return geom != null && (geom.equals("line") || geom.equals("straightConnector1") || geom.startsWith("bentConnector")
                || geom.startsWith("curvedConnector"));
    }

    /** 미리 정의된 도형 모양 (POI 도형 정의 사용, 실패하면 사각형) */
    private Shape geometry(final DocxModel.Shape s, Rectangle2D.Float box) {
        String name = s.geom == null ? "rect" : s.geom;
        if (name.equals("rect")) {
            return box;
        }
        if (name.equals("ellipse")) {
            return new Ellipse2D.Float(box.x, box.y, box.width, box.height);
        }
        if (name.equals("line") || name.equals("straightConnector1")) {
            return new Line2D.Float(box.x, box.y, box.x + box.width, box.y + box.height);
        }
        try {
            CustomGeometry geom = PresetGeometries.getInstance().get(name);
            if (geom == null) {
                warnOnce("지원하지 않는 도형 모양은 사각형으로 표시함 (" + name + ")");
                return box;
            }
            IAdjustableShape adj = new IAdjustableShape() {
                @Override
                public Guide getAdjustValue(String n) {
                    if (s.adj == null) {
                        return null;
                    }
                    int idx;
                    if (n.equals("adj")) {
                        idx = 0;
                    } else if (n.startsWith("adj")) {
                        try {
                            idx = Integer.parseInt(n.substring(3)) - 1;
                        } catch (NumberFormatException e) {
                            return null;
                        }
                    } else {
                        return null;
                    }
                    if (idx < 0 || idx >= s.adj.length || Float.isNaN(s.adj[idx])) {
                        return null;
                    }
                    return new Guide(n, "val " + (long) s.adj[idx]);
                }
            };
            Path2D.Double all = new Path2D.Double();
            for (org.apache.poi.sl.draw.geom.Path p : geom) {
                long pw = p.getW();
                long ph = p.getH();
                // 미리 정한 도형 수식은 원점(0,0) 기준 (roundRect 의 y="x1" 등): 원점에서 계산한 뒤 옮김
                // 경로에 고유 크기(w, h)가 있으면 그 단위로 계산 (POI DrawSimpleShape 와 같음)
                org.apache.poi.sl.draw.geom.Context ctx = new org.apache.poi.sl.draw.geom.Context(geom,
                        new Rectangle2D.Double(0, 0, pw > 0 ? pw : box.width, ph > 0 ? ph : box.height), adj);
                Path2D.Double one = p.getPath(ctx);
                if (one == null) {
                    continue;
                }
                AffineTransform at = new AffineTransform();
                at.translate(box.x, box.y);
                if (pw > 0 || ph > 0) {
                    // 경로 고유 좌표계
                    at.scale(pw > 0 ? box.width / pw : 1, ph > 0 ? box.height / ph : 1);
                }
                all.append(at.createTransformedShape(one), false);
            }
            return all;
        } catch (RuntimeException | LinkageError e) {
            warnOnce("도형 모양을 계산할 수 없어 사각형으로 표시함 (" + name + ")");
            return box;
        }
    }

    /** 그림 (JPEG·PNG는 원본 데이터 그대로, EMF/WMF는 시간 제한 변환) */
    private void image(DocxModel.Image im, Rectangle2D.Float box) {
        if (im.data == null || im.kind == null) {
            return;
        }
        float cw = 1 - im.cropL - im.cropR;
        float ch = 1 - im.cropT - im.cropB;
        if (cw <= 0.001f || ch <= 0.001f) {
            return;
        }
        BufferedImage bi = null;
        byte[] encoded = null;
        String ct = null;
        int iw;
        int ih;
        if (im.kind.equals("emf") || im.kind.equals("wmf")) {
            double sc = Math.sqrt(Math.abs(g.getTransform().getDeterminant()));
            int pw = (int) Math.max(1, Math.min(4000, Math.ceil(box.width / cw * sc * 2)));
            int ph = (int) Math.max(1, Math.min(4000, Math.ceil(box.height / ch * sc * 2)));
            bi = vector(im, pw, ph);
            if (bi == null) {
                return;
            }
            iw = bi.getWidth();
            ih = bi.getHeight();
        } else {
            iw = im.pw;
            ih = im.ph;
            if (im.kind.equals("jpeg") || im.kind.equals("png")) {
                encoded = im.data;
                ct = "image/" + im.kind;
            } else {
                bi = decode(im);
                if (bi == null) {
                    return;
                }
                iw = bi.getWidth();
                ih = bi.getHeight();
            }
        }
        if (iw <= 0 || ih <= 0) {
            return;
        }
        double sx = box.width / (iw * cw);
        double sy = box.height / (ih * ch);
        double tx = box.x - iw * sx * im.cropL;
        double ty = box.y - ih * sy * im.cropT;
        AffineTransform at = new AffineTransform(sx, 0, 0, sy, tx, ty);
        boolean clipped = im.cropL != 0 || im.cropT != 0 || im.cropR != 0 || im.cropB != 0;
        Shape old = g.getClip();
        if (clipped) {
            g.clip(box);
        }
        try {
            g.drawImageData(bi, encoded, ct, iw, ih, at);
        } catch (RuntimeException e) {
            warnOnce("그림을 그릴 수 없어 생략함");
        } finally {
            if (clipped) {
                g.setClip(old);
            }
        }
    }

    /** 그림 해독 (캐시, 실패하면 null) */
    private BufferedImage decode(DocxModel.Image im) {
        if (decoded.containsKey(im)) {
            return decoded.get(im);
        }
        BufferedImage bi;
        try {
            bi = ImageIO.read(new ByteArrayInputStream(im.data));
        } catch (IOException | RuntimeException e) {
            bi = null;
        }
        if (bi == null) {
            warnOnce("그림을 해독할 수 없어 생략함 (" + im.kind + ")");
        }
        decoded.put(im, bi);
        return bi;
    }

    /** EMF/WMF → 그림 (별도 스레드, 시간 제한) */
    private BufferedImage vector(DocxModel.Image im, final int pw, final int ph) {
        final byte[] bytes = im.data;
        final String ext = im.kind;
        if (worker == null) {
            worker = Executors.newSingleThreadExecutor(new ThreadFactory() {
                @Override
                public Thread newThread(Runnable r) {
                    Thread t = new Thread(r, "docx2pdf-vector");
                    t.setDaemon(true);
                    return t;
                }
            });
        }
        Future<BufferedImage> f = worker.submit(new Callable<BufferedImage>() {
            @Override
            public BufferedImage call() throws Exception {
                return VectorImages.render(bytes, ext, new Dimension(Math.max(1, pw), Math.max(1, ph)));
            }
        });
        try {
            return f.get(options.getVectorImageTimeoutMillis(), TimeUnit.MILLISECONDS);
        } catch (TimeoutException e) {
            f.cancel(true);
            worker.shutdownNow();
            worker = null;
            warnOnce("EMF/WMF 그림 처리 시간 초과로 생략");
        } catch (Exception | LinkageError e) {
            warnOnce("EMF/WMF 그림을 표시할 수 없음");
        }
        return null;
    }

    // ------------------------------------------------------------------ 차트

    /** 차트 (ChartPainter를 GraphicsCanvas로 감싸 그림, 설정에 따라 생략) */
    private void chart(DocxModel.Drawing d, Rectangle2D.Float box) {
        if (!options.isRenderCharts()) {
            return;
        }
        if (chartContext == null) {
            Colors colors = doc.colors;
            boolean korean = options.getLocale() == null || "ko".equals(options.getLocale().getLanguage());
            String minor = doc.styles == null ? null : doc.styles.minorFont(korean);
            if (minor == null) {
                minor = engine.getDefaultFontFamily();
            }
            chartBook = new org.apache.poi.xssf.usermodel.XSSFWorkbook();
            chartBook.getFontAt(0).setFontName(minor);
            chartContext = colors == null ? new Context(options, report, chartBook, pdf, fonts)
                    : new Context(options, report, chartBook, pdf, fonts, colors);
        }
        SlideText.Fonts tf = new SlideText.Fonts() {
            @Override
            public String map(String typeface) {
                String f = typeface == null ? engine.getDefaultFontFamily() : typeface;
                SlideRenderer.AwtFonts.ensure(engine.fontRegistry(), f);
                return f;
            }

            @Override
            public String fallback() {
                String f = engine.getDefaultFontFamily();
                SlideRenderer.AwtFonts.ensure(engine.fontRegistry(), f);
                return f;
            }
        };
        GraphicsCanvas cv = new GraphicsCanvas(g, tf);
        try {
            new ChartPainter(chartContext).draw(cv, d.chart, box.x, box.y, box.width, box.height, 1f);
        } catch (IOException | RuntimeException e) {
            warnOnce("차트를 그릴 수 없어 생략함");
        } finally {
            cv.restoreAll();
        }
    }
}
