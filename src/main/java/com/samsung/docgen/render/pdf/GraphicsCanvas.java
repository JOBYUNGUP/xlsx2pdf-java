package com.samsung.docgen.render.pdf;

import java.awt.AlphaComposite;
import java.awt.BasicStroke;
import java.awt.Color;
import java.awt.Composite;
import java.awt.Graphics2D;
import java.awt.LinearGradientPaint;
import java.awt.Paint;
import java.awt.Shape;
import java.awt.Stroke;
import java.awt.font.TextAttribute;
import java.awt.font.TextLayout;
import java.awt.geom.AffineTransform;
import java.awt.geom.Ellipse2D;
import java.awt.geom.Line2D;
import java.awt.geom.Path2D;
import java.awt.geom.Point2D;
import java.awt.geom.Rectangle2D;
import java.awt.geom.RoundRectangle2D;
import java.text.AttributedString;
import java.util.ArrayDeque;
import java.util.Deque;
import java.util.List;

import org.apache.pdfbox.pdmodel.graphics.image.PDImageXObject;
import com.samsung.docgen.convert.xlsx.ChartPainter;
import com.samsung.docgen.convert.pptx.SlideText;
import com.samsung.docgen.convert.xlsx.TextStyle;

/**
 * Canvas 호출을 Graphics2D로 그립니다 (pptx 슬라이드 안의 차트처럼 PDF 쪽이 아닌 곳에 차트를 그릴 때).
  * <p>{@link ChartPainter}는 Canvas 메서드만 쓰므로, 이 클래스로 바꿔 넣으면 같은 차트 코드로
  * pptx 슬라이드·docx 문서({@link VectorGraphics2D}: PDF 또는 SVG)에 차트를 그릴 수 있습니다.
  * Graphics2D는 y가 아래로 증가하므로 좌표 뒤집기를 하지 않습니다({@link #y(float)}).
  * 글자는 {@link SlideText.Fonts}로 글꼴을 골라 AttributedString으로 그립니다.
 * 좌표는 Canvas와 같이 왼쪽 위 기준 pt.
 */
public final class GraphicsCanvas extends Canvas {

    /** 실제로 그리는 대상 */
    private final Graphics2D g;
    private final SlideText.Fonts fonts;
    /** save()로 저장한 상태 {변환, 자르기, 합성, 칠, 선} (Graphics2D에는 상태 스택이 없어 직접 관리) */
    private final Deque<Object[]> states = new ArrayDeque<Object[]>();

    public GraphicsCanvas(Graphics2D g, SlideText.Fonts fonts) {
        super(0f);
        this.g = g;
        this.fonts = fonts;
    }

    @Override
    float y(float top) {
        return top;
    }

    @Override
    public void save() {
        states.push(new Object[] {g.getTransform(), g.getClip(), g.getComposite(), g.getPaint(), g.getStroke()});
    }

    /** 저장한 그래픽 상태로 되돌림 */
    @Override
    public void restore() {
        Object[] s = states.poll();
        if (s != null) {
            g.setTransform((AffineTransform) s[0]);
            g.setClip((Shape) s[1]);
            g.setComposite((Composite) s[2]);
            g.setPaint((Paint) s[3]);
            g.setStroke((Stroke) s[4]);
        }
    }

    /** 남은 상태를 모두 되돌림 (차트를 다 그린 뒤) */
    public void restoreAll() {
        while (!states.isEmpty()) {
            restore();
        }
    }

    @Override
    public void clip(float x, float top, float w, float h) {
        g.clip(new Rectangle2D.Float(x, top, w, h));
    }

    @Override
    public void fillRect(float x, float top, float w, float h, Color c) {
        if (c == null || w <= 0 || h <= 0) {
            return;
        }
        g.setPaint(c);
        g.fill(new Rectangle2D.Float(x, top, w, h));
    }

    @Override
    public void strokeRect(float x, float top, float w, float h, Color c, float lineWidth) {
        if (c == null) {
            return;
        }
        g.setPaint(c);
        g.setStroke(new BasicStroke(lineWidth));
        g.draw(new Rectangle2D.Float(x, top, w, h));
    }

    @Override
    void alpha(float a) {
        g.setComposite(AlphaComposite.getInstance(AlphaComposite.SRC_OVER, Math.max(0f, Math.min(1f, a))));
    }

    /** 선 (dash가 있으면 점선) */
    @Override
    public void line(float x1, float top1, float x2, float top2, Color c, float width, float[] dash) {
        if (c == null) {
            return;
        }
        g.setPaint(c);
        boolean dashed = dash != null && dash.length > 0;
        g.setStroke(new BasicStroke(width, BasicStroke.CAP_BUTT, BasicStroke.JOIN_MITER, 10f, dashed ? dash : null, 0f));
        g.draw(new Line2D.Float(x1, top1, x2, top2));
    }

    /** 꺾은선 (close면 닫음) */
    @Override
    public void polyline(float[] xs, float[] tops, Color c, float width, boolean close) {
        if (xs.length < 2 || c == null) {
            return;
        }
        Path2D.Float p = new Path2D.Float();
        p.moveTo(xs[0], tops[0]);
        for (int i = 1; i < xs.length; i++) {
            p.lineTo(xs[i], tops[i]);
        }
        if (close) {
            p.closePath();
        }
        g.setPaint(c);
        g.setStroke(new BasicStroke(width, BasicStroke.CAP_BUTT, BasicStroke.JOIN_ROUND));
        g.draw(p);
    }

    /** 점들을 지나는 부드러운 곡선 (차트 꺾은선 "부드럽게") */
    @Override
    public void curve(float[] xs, float[] tops, Color c, float width) {
        int n = xs.length;
        if (n < 3) {
            polyline(xs, tops, c, width, false);
            return;
        }
        if (c == null) {
            return;
        }
        Path2D.Float p = new Path2D.Float();
        p.moveTo(xs[0], tops[0]);
        for (int i = 0; i < n - 1; i++) {
            float x0 = xs[Math.max(0, i - 1)];
            float y0 = tops[Math.max(0, i - 1)];
            float x1 = xs[i];
            float y1 = tops[i];
            float x2 = xs[i + 1];
            float y2 = tops[i + 1];
            float x3 = xs[Math.min(n - 1, i + 2)];
            float y3 = tops[Math.min(n - 1, i + 2)];
            float t = 1f / 6;
            p.curveTo(x1 + (x2 - x0) * t, y1 + (y2 - y0) * t, x2 - (x3 - x1) * t, y2 - (y3 - y1) * t, x2, y2);
        }
        g.setPaint(c);
        g.setStroke(new BasicStroke(width, BasicStroke.CAP_BUTT, BasicStroke.JOIN_ROUND));
        g.draw(p);
    }

    /** 다각형 채우기 */
    @Override
    public void fillPolygon(float[] xs, float[] tops, Color c) {
        if (xs.length < 3 || c == null) {
            return;
        }
        Path2D.Float p = new Path2D.Float();
        p.moveTo(xs[0], tops[0]);
        for (int i = 1; i < xs.length; i++) {
            p.lineTo(xs[i], tops[i]);
        }
        p.closePath();
        g.setPaint(c);
        g.fill(p);
    }

    @Override
    public void ellipse(float x, float top, float w, float h, Color fill, Color stroke, float lineWidth) {
        paint(new Ellipse2D.Float(x, top, w, h), fill, stroke, lineWidth);
    }

    /** 원형 차트 조각 (부채꼴 채우기 + 테두리) */
    @Override
    public void pieSlice(float cx, float cyTop, float r, double startDeg, double sweepDeg, Color fill, Color stroke,
            float lineWidth, float innerRatio) {
        // 각도: 12시 방향 0도, 시계 방향 (Canvas와 같음)
        int steps = Math.max(2, (int) Math.ceil(Math.abs(sweepDeg) / 5));
        Path2D.Double p = new Path2D.Double();
        if (innerRatio <= 0) {
            p.moveTo(cx, cyTop);
        }
        for (int i = 0; i <= steps; i++) {
            double a = Math.toRadians(startDeg + sweepDeg * i / steps);
            double px = cx + r * Math.sin(a);
            double py = cyTop - r * Math.cos(a);
            if (i == 0 && innerRatio > 0) {
                p.moveTo(px, py);
            } else {
                p.lineTo(px, py);
            }
        }
        if (innerRatio > 0) {
            float ir = r * innerRatio;
            for (int i = steps; i >= 0; i--) {
                double a = Math.toRadians(startDeg + sweepDeg * i / steps);
                p.lineTo(cx + ir * Math.sin(a), cyTop - ir * Math.cos(a));
            }
        }
        p.closePath();
        paint(p, fill, stroke, lineWidth);
    }

    @Override
    public void roundRect(float x, float top, float w, float h, float r, Color fill, Color stroke, float lineWidth) {
        float rr = Math.min(r, Math.min(w, h) / 2);
        paint(new RoundRectangle2D.Float(x, top, w, h, rr * 2, rr * 2), fill, stroke, lineWidth);
    }

    /** 도형을 채우기·선 색에 따라 칠함 */
    private void paint(Shape s, Color fill, Color stroke, float lineWidth) {
        if (fill != null) {
            g.setPaint(fill);
            g.fill(s);
        }
        if (stroke != null) {
            g.setPaint(stroke);
            g.setStroke(new BasicStroke(lineWidth));
            g.draw(s);
        }
    }

    /** 두 색 선형 그라데이션 사각형 (각도는 도) */
    @Override
    public void gradientRect(float x, float top, float w, float h, Color c0, Color c1, double angleDeg) {
        if (w <= 0 || h <= 0 || c0 == null || c1 == null) {
            return;
        }
        double a = Math.toRadians(angleDeg);
        float cx = x + w / 2;
        float cy = top + h / 2;
        float dx = (float) (Math.cos(a) * w / 2);
        float dy = (float) (Math.sin(a) * h / 2);
        if (Math.abs(dx) < 1e-3 && Math.abs(dy) < 1e-3) {
            fillRect(x, top, w, h, c0);
            return;
        }
        g.setPaint(new LinearGradientPaint(new Point2D.Float(cx - dx, cy - dy), new Point2D.Float(cx + dx, cy + dy),
                new float[] {0f, 1f}, new Color[] {c0, c1}));
        g.fill(new Rectangle2D.Float(x, top, w, h));
    }

    @Override
    public void image(PDImageXObject img, float x, float top, float w, float h) {
        // 차트에서는 쓰지 않음
    }

    @Override
    public void rotate(float px, float ptop, double deg) {
        // Canvas: PDF 좌표(위로 증가)에서 반시계 회전 = 아래로 증가하는 좌표에서 시계 반대 방향
        g.rotate(-Math.toRadians(deg), px, ptop);
    }

    /**
     * 글자 그리기: 조각을 하나의 문자열로 이어 Java 글꼴로 그리고, 차트 배치에 쓴 폭(PDF 글꼴 기준)과
     * 다르면 가로로 늘이거나 줄여 맞춤 (글자가 축 이름·범례 칸을 넘지 않게). 반환값은 그린 폭(pt).
     */
    @Override
    public float text(List<DocFonts.Segment> segs, float x, float baseline, TextStyle st, float size) {
        float shift = 0;
        float fsize = size;
        if (st.offset == 1) {
            fsize = size * 0.65f;
            shift = -size * 0.33f;
        } else if (st.offset == 2) {
            fsize = size * 0.65f;
            shift = size * 0.14f;
        }
        StringBuilder sb = new StringBuilder();
        float w = 0;
        for (DocFonts.Segment s : segs) {
            sb.append(s.text);
            w += s.width * fsize;
        }
        if (st.hidden || sb.length() == 0 || fsize <= 0) {
            return w;
        }
        String family = fonts.map(st.family);
        AttributedString as = new AttributedString(sb.toString());
        as.addAttribute(TextAttribute.FAMILY, family);
        as.addAttribute(TextAttribute.SIZE, fsize);
        as.addAttribute(TextAttribute.FOREGROUND, st.color == null ? Color.BLACK : st.color);
        if (st.bold) {
            as.addAttribute(TextAttribute.WEIGHT, TextAttribute.WEIGHT_BOLD);
        }
        if (st.italic) {
            as.addAttribute(TextAttribute.POSTURE, TextAttribute.POSTURE_OBLIQUE);
        }
        if (st.underline != 0) {
            as.addAttribute(TextAttribute.UNDERLINE, TextAttribute.UNDERLINE_ON);
        }
        if (st.strike) {
            as.addAttribute(TextAttribute.STRIKETHROUGH, TextAttribute.STRIKETHROUGH_ON);
        }
        TextLayout tl = new TextLayout(as.getIterator(), SlideText.FRC);
        float adv = tl.getAdvance();
        AffineTransform t = g.getTransform();
        g.translate(x, baseline + shift);
        if (adv > 0 && w > 0 && Math.abs(adv - w) > 0.01f) {
            g.scale(w / adv, 1);   // 차트 배치에 쓴 폭에 맞춤
        }
        if (g instanceof VectorGraphics2D) {
            ((VectorGraphics2D) g).drawTextLayout(tl, as.getIterator(), 0f, 0f);
        } else {
            tl.draw(g, 0f, 0f);
        }
        g.setTransform(t);
        return w;
    }

    @Override
    public void close() {
        restoreAll();
    }
}
