package com.samsung.docgen.render.pdf;

import java.awt.AlphaComposite;
import java.awt.BasicStroke;
import java.awt.Color;
import java.awt.Composite;
import java.awt.Font;
import java.awt.FontMetrics;
import java.awt.Graphics;
import java.awt.Graphics2D;
import java.awt.GraphicsConfiguration;
import java.awt.Image;
import java.awt.Paint;
import java.awt.Rectangle;
import java.awt.RenderingHints;
import java.awt.Shape;
import java.awt.Stroke;
import java.awt.font.FontRenderContext;
import java.awt.font.GlyphVector;
import java.awt.font.LineMetrics;
import java.awt.font.TextAttribute;
import java.awt.font.TextHitInfo;
import java.awt.font.TextLayout;
import java.awt.geom.AffineTransform;
import java.awt.geom.Arc2D;
import java.awt.geom.Area;
import java.awt.geom.Ellipse2D;
import java.awt.geom.Line2D;
import java.awt.geom.NoninvertibleTransformException;
import java.awt.geom.Path2D;
import java.awt.geom.Rectangle2D;
import java.awt.geom.RoundRectangle2D;
import java.awt.image.BufferedImage;
import java.awt.image.BufferedImageOp;
import java.awt.image.ImageObserver;
import java.awt.image.RenderedImage;
import java.awt.image.renderable.RenderableImage;
import java.text.AttributedCharacterIterator;
import java.text.AttributedString;
import java.text.CharacterIterator;
import java.util.HashMap;
import java.util.Map;
import com.samsung.docgen.template.FieldLocator;

/**
 * 벡터 출력(PDF, SVG)용 Graphics2D 공통 부분. POI의 슬라이드 그리기가 이 객체에 그립니다.
 *
 * <ul>
 * <li>상태(변환·자르기·채우기·선·투명도·글꼴·힌트)를 관리하고, 그리기를 채우기·선·그림·글자 네 가지로 모읍니다.</li>
 * <li>글자는 TextLayout의 글자 위치를 그대로 써서 줄 단위 배치(양쪽 맞춤 포함)가 POI 계산과 같게 나옵니다.
 * 밑줄·취소선은 선으로 그리고, 링크 영역을 함께 넘깁니다.</li>
 * <li>좌표 단위는 pt, 원점은 왼쪽 위입니다 (슬라이드 좌표 그대로).</li>
 * </ul>
 */
public abstract class VectorGraphics2D extends Graphics2D {

    /** 링크 주소 속성 (POI DrawTextParagraph.HYPERLINK_HREF) */
    static AttributedCharacterIterator.Attribute hrefAttribute;

    static {
        try {
            hrefAttribute = org.apache.poi.sl.draw.DrawTextParagraph.HYPERLINK_HREF;
        } catch (LinkageError e) {
            hrefAttribute = null;
        }
    }

    private static final BufferedImage SCRATCH = new BufferedImage(1, 1, BufferedImage.TYPE_INT_ARGB);
    static final FontRenderContext FRC = new FontRenderContext(null, true, true);

    /** 그릴 글자 조각 (사용자 좌표) */
    public static final class TextPiece {
        public String text;
        public float x;
        public float baseline;
        public String family;
        public boolean bold;
        public boolean italic;
        /** 실제 글자 크기 (위/아래 첨자 반영) */
        public float size;
        public Paint paint;
        /** TextLayout 기준 폭 */
        public float width;
        public float ascent;
        public float descent;
        public String href;
        /** 단어별 배치(양쪽 맞춤 등)로 나눈 조각: 위치를 그대로 지켜야 함 */
        public boolean word;
        /** 글자가 나온 문서 위치 ({@link FieldLocator} 문자열, HTML의 data-loc. 없으면 null) */
        public String loc;
    }

    protected AffineTransform transform = new AffineTransform();
    /** 장치 좌표의 자르기 영역 (null이면 없음) */
    protected Shape clip;
    public Paint paint = Color.BLACK;
    protected Color background = Color.WHITE;
    protected Stroke stroke = new BasicStroke(1f);
    protected Composite composite = AlphaComposite.SrcOver;
    protected Font font = new Font(Font.SANS_SERIF, Font.PLAIN, 12);
    protected RenderingHints hints = new RenderingHints(null);
    /** 지금 그리는 내용의 문서 위치 (SVG 출력에서 data-loc으로 표시, PDF 출력은 무시) */
    public String locator;

    protected VectorGraphics2D() {
        hints.put(RenderingHints.KEY_FRACTIONALMETRICS, RenderingHints.VALUE_FRACTIONALMETRICS_ON);
        hints.put(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
        hints.put(RenderingHints.KEY_TEXT_ANTIALIASING, RenderingHints.VALUE_TEXT_ANTIALIAS_ON);
    }

    /** 상태 복사 (create 용) */
    protected VectorGraphics2D(VectorGraphics2D o) {
        transform = new AffineTransform(o.transform);
        clip = o.clip;
        paint = o.paint;
        background = o.background;
        stroke = o.stroke;
        composite = o.composite;
        font = o.font;
        hints = (RenderingHints) o.hints.clone();
        locator = o.locator;
    }

    /** 이후 그리는 글자의 문서 위치 ({@link FieldLocator} 문자열, null이면 없음). create한 복사본에 이어짐 */
    public void setLocator(String loc) {
        this.locator = loc;
    }

    // ------------------------------------------------------------------ 출력 (하위 클래스)

    /** 현재 상태로 도형 채우기 (shape는 사용자 좌표) */
    protected abstract void doFill(Shape shape);

    /** 현재 상태(BasicStroke)로 도형 선 그리기 */
    protected abstract void doStroke(Shape shape, BasicStroke s);

    /**
     * 그림: 그림 화소 좌표(0..w, 0..h)를 사용자 좌표로 옮기는 변환 at.
     * encoded는 원본 JPEG/PNG (없으면 null), img는 해독한 그림 (encoded가 있으면 null일 수 있음)
     */
    protected abstract void doImage(BufferedImage img, byte[] encoded, String contentType, int w, int h,
            AffineTransform at);

    /** 글자 조각 */
    public abstract void doText(TextPiece p);

    /** 현재 투명도 (AlphaComposite) */
    protected float alpha() {
        if (composite instanceof AlphaComposite) {
            AlphaComposite ac = (AlphaComposite) composite;
            if (ac.getRule() == AlphaComposite.SRC_OVER || ac.getRule() == AlphaComposite.SRC_ATOP
                    || ac.getRule() == AlphaComposite.SRC) {
                return ac.getAlpha();
            }
        }
        return 1f;
    }

    /** 원본 그림 바이트로 그리기 (그림 렌더러에서 호출: JPEG은 다시 압축하지 않음) */
    public void drawImageData(BufferedImage decoded, byte[] data, String contentType, int w, int h, AffineTransform at) {
        if (w > 0 && h > 0 && (decoded != null || data != null)) {
            doImage(decoded, data, contentType, w, h, at);
        }
    }

    // ------------------------------------------------------------------ 도형

    /** 도형 선 그리기 (BasicStroke가 아니면 선 모양을 채우기 도형으로 바꿔 채움) */
    @Override
    public void draw(Shape s) {
        if (s == null) {
            return;
        }
        if (stroke instanceof BasicStroke) {
            doStroke(s, (BasicStroke) stroke);
        } else {
            doFill(stroke.createStrokedShape(s));
        }
    }

    /** 도형 채우기 (그림 채우기 같은 사용자 정의 칠은 CustomFill에 맡김) */
    @Override
    public void fill(Shape s) {
        if (s == null) {
            return;
        }
        if (paint instanceof CustomFill) {
            ((CustomFill) paint).fill(this, s);
        } else {
            doFill(s);
        }
    }

    /** 스스로 그리는 칠 (예: 도형으로 자른 그림) */
    public interface CustomFill {
        void fill(VectorGraphics2D g, Shape s);
    }

    @Override
    public void drawLine(int x1, int y1, int x2, int y2) {
        draw(new Line2D.Float(x1, y1, x2, y2));
    }

    @Override
    public void fillRect(int x, int y, int width, int height) {
        fill(new Rectangle(x, y, width, height));
    }

    @Override
    public void drawRect(int x, int y, int width, int height) {
        draw(new Rectangle(x, y, width, height));
    }

    /** 배경색으로 사각형 채우기 */
    @Override
    public void clearRect(int x, int y, int width, int height) {
        Paint p = paint;
        Composite c = composite;
        paint = background;
        composite = AlphaComposite.SrcOver;
        fill(new Rectangle(x, y, width, height));
        paint = p;
        composite = c;
    }

    @Override
    public void drawRoundRect(int x, int y, int width, int height, int arcWidth, int arcHeight) {
        draw(new RoundRectangle2D.Float(x, y, width, height, arcWidth, arcHeight));
    }

    @Override
    public void fillRoundRect(int x, int y, int width, int height, int arcWidth, int arcHeight) {
        fill(new RoundRectangle2D.Float(x, y, width, height, arcWidth, arcHeight));
    }

    @Override
    public void drawOval(int x, int y, int width, int height) {
        draw(new Ellipse2D.Float(x, y, width, height));
    }

    @Override
    public void fillOval(int x, int y, int width, int height) {
        fill(new Ellipse2D.Float(x, y, width, height));
    }

    @Override
    public void drawArc(int x, int y, int width, int height, int startAngle, int arcAngle) {
        draw(new Arc2D.Float(x, y, width, height, startAngle, arcAngle, Arc2D.OPEN));
    }

    @Override
    public void fillArc(int x, int y, int width, int height, int startAngle, int arcAngle) {
        fill(new Arc2D.Float(x, y, width, height, startAngle, arcAngle, Arc2D.PIE));
    }

    @Override
    public void drawPolyline(int[] xPoints, int[] yPoints, int nPoints) {
        draw(poly(xPoints, yPoints, nPoints, false));
    }

    @Override
    public void drawPolygon(int[] xPoints, int[] yPoints, int nPoints) {
        draw(poly(xPoints, yPoints, nPoints, true));
    }

    @Override
    public void fillPolygon(int[] xPoints, int[] yPoints, int nPoints) {
        fill(poly(xPoints, yPoints, nPoints, true));
    }

    /** 정수 좌표 목록 → 경로 (close면 닫음) */
    private static Shape poly(int[] xs, int[] ys, int n, boolean close) {
        Path2D.Float p = new Path2D.Float();
        for (int i = 0; i < n; i++) {
            if (i == 0) {
                p.moveTo(xs[i], ys[i]);
            } else {
                p.lineTo(xs[i], ys[i]);
            }
        }
        if (close && n > 0) {
            p.closePath();
        }
        return p;
    }

    @Override
    public boolean hit(Rectangle rect, Shape s, boolean onStroke) {
        Shape t = transform.createTransformedShape(onStroke ? stroke.createStrokedShape(s) : s);
        return t.intersects(rect);
    }

    @Override
    public void copyArea(int x, int y, int width, int height, int dx, int dy) {
        // 벡터 출력에서는 지원하지 않음
    }

    // ------------------------------------------------------------------ 그림

    @Override
    public void drawRenderedImage(RenderedImage img, AffineTransform xform) {
        BufferedImage bi = toBuffered(img);
        if (bi != null) {
            doImage(bi, null, null, bi.getWidth(), bi.getHeight(), xform == null ? new AffineTransform() : xform);
        }
    }

    @Override
    public void drawRenderableImage(RenderableImage img, AffineTransform xform) {
        drawRenderedImage(img.createDefaultRendering(), xform);
    }

    @Override
    public boolean drawImage(Image img, AffineTransform xform, ImageObserver obs) {
        BufferedImage bi = toBuffered(img);
        if (bi != null) {
            doImage(bi, null, null, bi.getWidth(), bi.getHeight(), xform == null ? new AffineTransform() : xform);
        }
        return true;
    }

    @Override
    public void drawImage(BufferedImage img, BufferedImageOp op, int x, int y) {
        BufferedImage bi = op == null ? img : op.filter(img, null);
        drawImage(bi, x, y, null);
    }

    @Override
    public boolean drawImage(Image img, int x, int y, ImageObserver observer) {
        return drawImage(img, AffineTransform.getTranslateInstance(x, y), observer);
    }

    /** 그림을 사각형에 맞춰 그림 */
    @Override
    public boolean drawImage(Image img, int x, int y, int width, int height, ImageObserver observer) {
        BufferedImage bi = toBuffered(img);
        if (bi == null || bi.getWidth() <= 0 || bi.getHeight() <= 0) {
            return true;
        }
        AffineTransform at = AffineTransform.getTranslateInstance(x, y);
        at.scale(width / (double) bi.getWidth(), height / (double) bi.getHeight());
        doImage(bi, null, null, bi.getWidth(), bi.getHeight(), at);
        return true;
    }

    @Override
    public boolean drawImage(Image img, int x, int y, Color bgcolor, ImageObserver observer) {
        return drawImage(img, x, y, observer);
    }

    @Override
    public boolean drawImage(Image img, int x, int y, int width, int height, Color bgcolor, ImageObserver observer) {
        return drawImage(img, x, y, width, height, observer);
    }

    /** 그림의 일부(sx1..sx2, sy1..sy2)를 대상 사각형에 그림 */
    @Override
    public boolean drawImage(Image img, int dx1, int dy1, int dx2, int dy2, int sx1, int sy1, int sx2, int sy2,
            ImageObserver observer) {
        BufferedImage bi = toBuffered(img);
        if (bi == null) {
            return true;
        }
        int sx = Math.max(0, Math.min(sx1, sx2));
        int sy = Math.max(0, Math.min(sy1, sy2));
        int sw = Math.min(bi.getWidth() - sx, Math.abs(sx2 - sx1));
        int sh = Math.min(bi.getHeight() - sy, Math.abs(sy2 - sy1));
        if (sw <= 0 || sh <= 0) {
            return true;
        }
        BufferedImage sub = bi.getSubimage(sx, sy, sw, sh);
        AffineTransform at = AffineTransform.getTranslateInstance(dx1, dy1);
        at.scale((dx2 - dx1) / (double) sw, (dy2 - dy1) / (double) sh);
        doImage(sub, null, null, sw, sh, at);
        return true;
    }

    @Override
    public boolean drawImage(Image img, int dx1, int dy1, int dx2, int dy2, int sx1, int sy1, int sx2, int sy2,
            Color bgcolor, ImageObserver observer) {
        return drawImage(img, dx1, dy1, dx2, dy2, sx1, sy1, sx2, sy2, observer);
    }

    /** AWT 그림 → BufferedImage (이미 그렇다면 그대로) */
    static BufferedImage toBuffered(Object img) {
        if (img instanceof BufferedImage) {
            return (BufferedImage) img;
        }
        if (img instanceof Image) {
            Image im = (Image) img;
            int w = im.getWidth(null);
            int h = im.getHeight(null);
            if (w <= 0 || h <= 0) {
                return null;
            }
            BufferedImage bi = new BufferedImage(w, h, BufferedImage.TYPE_INT_ARGB);
            Graphics2D g = bi.createGraphics();
            g.drawImage(im, 0, 0, null);
            g.dispose();
            return bi;
        }
        if (img instanceof RenderedImage) {
            RenderedImage ri = (RenderedImage) img;
            BufferedImage bi = new BufferedImage(ri.getWidth(), ri.getHeight(), BufferedImage.TYPE_INT_ARGB);
            Graphics2D g = bi.createGraphics();
            g.drawRenderedImage(ri, new AffineTransform());
            g.dispose();
            return bi;
        }
        return null;
    }

    // ------------------------------------------------------------------ 글자

    @Override
    public void drawString(String str, int x, int y) {
        drawString(str, (float) x, (float) y);
    }

    /** 문자열을 현재 글꼴·색으로 (AttributedString 경로로 통일) */
    @Override
    public void drawString(String str, float x, float y) {
        if (str == null || str.isEmpty()) {
            return;
        }
        AttributedString as = new AttributedString(str);
        as.addAttribute(TextAttribute.FONT, font);
        as.addAttribute(TextAttribute.FOREGROUND, paint);
        drawString(as.getIterator(), x, y);
    }

    @Override
    public void drawString(AttributedCharacterIterator iterator, int x, int y) {
        drawString(iterator, (float) x, (float) y);
    }

    @Override
    public void drawString(AttributedCharacterIterator iterator, float x, float y) {
        if (iterator == null || iterator.getEndIndex() <= iterator.getBeginIndex()) {
            return;
        }
        TextLayout tl = new TextLayout(iterator, getFontRenderContext());
        drawTextLayout(tl, iterator, x, y);
    }

    @Override
    public void drawGlyphVector(GlyphVector g, float x, float y) {
        fill(g.getOutline(x, y));
    }

    /**
     * TextLayout(POI가 계산한 줄)과 같은 글자로 만든 속성 문자열을 받아 조각으로 나눠 출력합니다.
     *
     * @param y 기준선
     */
    public void drawTextLayout(TextLayout tl, AttributedCharacterIterator it, float x, float y) {
        int begin = it.getBeginIndex();
        int end = it.getEndIndex();
        if (end <= begin) {
            return;
        }
        StringBuilder all = new StringBuilder(end - begin);
        for (char c = it.first(); c != CharacterIterator.DONE; c = it.next()) {
            all.append(c);
        }
        String text = all.toString();
        if (!tl.isLeftToRight() || hasRtl(text) || tl.getCharacterCount() != text.length()) {
            tl.draw(this, x, y);   // 오른쪽→왼쪽 글자 등: 글자 모양(외곽선)으로
            return;
        }
        int i = begin;
        while (i < end) {
            it.setIndex(i);
            int limit = Math.min(end, it.getRunLimit());
            Map<AttributedCharacterIterator.Attribute, Object> attrs = it.getAttributes();
            run(tl, text, i - begin, limit - begin, attrs, x, y);
            i = limit;
        }
    }

    /** 오른쪽→왼쪽 글자(아랍어·히브리어)가 있는지 (있으면 글자 대신 글자 모양(외곽선)으로 그림) */
    private static boolean hasRtl(String s) {
        for (int i = 0; i < s.length(); i++) {
            byte d = Character.getDirectionality(s.charAt(i));
            if (d == Character.DIRECTIONALITY_RIGHT_TO_LEFT || d == Character.DIRECTIONALITY_RIGHT_TO_LEFT_ARABIC) {
                return true;
            }
        }
        return false;
    }

    /** 같은 서식 구간 하나를 글자 조각으로 (글꼴·크기·굵게·색·밑줄·취소선·링크 해석) */
    private void run(TextLayout tl, String text, int s, int e, Map<AttributedCharacterIterator.Attribute, Object> attrs,
            float x, float y) {
        Font f = fontOf(attrs);
        AffineTransform ft = f.getTransform();
        float size = f.getSize2D() * (float) (ft.isIdentity() ? 1 : Math.abs(ft.getScaleY()));
        float dy = (float) ft.getTranslateY();
        Object fg = attrs.get(TextAttribute.FOREGROUND);
        Paint p = fg instanceof Paint ? (Paint) fg : paint;
        Object wt = attrs.get(TextAttribute.WEIGHT);
        Object ps = attrs.get(TextAttribute.POSTURE);
        boolean bold = f.isBold() || (wt instanceof Number && ((Number) wt).floatValue() >= TextAttribute.WEIGHT_BOLD);
        boolean italic = f.isItalic()
                || (ps instanceof Number && ((Number) ps).floatValue() >= TextAttribute.POSTURE_OBLIQUE);
        String href = null;
        if (hrefAttribute != null) {
            Object h = attrs.get(hrefAttribute);
            href = h == null ? null : h.toString();
        }
        LineMetrics lm = f.getLineMetrics(text, s, e, FRC);
        float x0 = caret(tl, s);
        float x1 = caret(tl, e);

        // 단어 위치가 자연스러운 폭과 다르면(양쪽 맞춤) 단어마다 따로 배치
        String seg = text.substring(s, e);
        boolean perWord = false;
        Font measure = f.deriveFont(new AffineTransform());
        if (seg.indexOf(' ') >= 0) {
            for (int k = s + 1; k < e && !perWord; k++) {
                if (text.charAt(k - 1) == ' ' && text.charAt(k) != ' ') {
                    float natural = (float) measure.getStringBounds(text, s, k, FRC).getWidth() * size / f.getSize2D();
                    perWord = Math.abs(caret(tl, k) - x0 - natural) > 0.3f;
                }
            }
        }
        float ascent = lm.getAscent() * size / f.getSize2D();
        float descent = lm.getDescent() * size / f.getSize2D();
        if (perWord) {
            int k = s;
            while (k < e) {
                while (k < e && text.charAt(k) == ' ') {
                    k++;
                }
                int w = k;
                while (w < e && text.charAt(w) != ' ') {
                    w++;
                }
                // 뒤따르는 공백은 따로 (글자 추출·복사 때 단어 사이 공백 유지.
                // 양쪽 맞춤으로 넓어진 공백 폭을 단어에 넣으면 글자가 늘어나므로 분리)
                int ws = w;
                while (ws < e && text.charAt(ws) == ' ') {
                    ws++;
                }
                if (w > k) {
                    emittingWord = true;
                    try {
                        emit(text.substring(k, w), x + caret(tl, k), y + dy, f, bold, italic, size, p,
                                caret(tl, w) - caret(tl, k), ascent, descent, href);
                        if (ws > w) {
                            emit(text.substring(w, ws), x + caret(tl, w), y + dy, f, bold, italic, size, p,
                                    caret(tl, ws) - caret(tl, w), ascent, descent, href);
                        }
                    } finally {
                        emittingWord = false;
                    }
                }
                k = ws;
            }
        } else if (!seg.isEmpty()) {   // 공백만 있는 조각도 (글자 추출·검색 때 단어 사이 공백)
            emit(seg, x + x0, y + dy, f, bold, italic, size, p, x1 - x0, ascent, descent, href);
        } else if (href != null) {
            emit(seg, x + x0, y + dy, f, bold, italic, size, p, x1 - x0, ascent, descent, href);
        }

        // 밑줄·취소선 (공백 포함 전체 폭)
        Object u = attrs.get(TextAttribute.UNDERLINE);
        Object st = attrs.get(TextAttribute.STRIKETHROUGH);
        Object imu = attrs.get(TextAttribute.INPUT_METHOD_UNDERLINE);
        boolean underline = u != null && !Integer.valueOf(-1).equals(u);
        boolean dbl = imu != null && !Integer.valueOf(-1).equals(imu);
        if ((underline || dbl || Boolean.TRUE.equals(st)) && x1 > x0) {
            Paint old = paint;
            Composite oc = composite;
            paint = p;
            float scale = size / f.getSize2D();
            float th = Math.max(0.5f, lm.getUnderlineThickness() * scale);
            if (underline || dbl) {
                float uy = y + dy + lm.getUnderlineOffset() * scale;
                fill(new Rectangle2D.Float(x + x0, uy, x1 - x0, th));
                if (dbl) {
                    fill(new Rectangle2D.Float(x + x0, uy + th * 2, x1 - x0, th));
                }
            }
            if (Boolean.TRUE.equals(st)) {
                float sy = y + dy + lm.getStrikethroughOffset() * scale;
                fill(new Rectangle2D.Float(x + x0, sy, x1 - x0, Math.max(0.5f, lm.getStrikethroughThickness() * scale)));
            }
            paint = old;
            composite = oc;
        }
    }

    /** 글자 조각을 하위 클래스로 넘김 (현재 변환·자르기·투명도 포함) */
    private void emit(String s, float x, float base, Font f, boolean bold, boolean italic, float size, Paint p,
            float width, float ascent, float descent, String href) {
        TextPiece t = new TextPiece();
        t.text = s;
        t.x = x;
        t.baseline = base;
        t.family = f.getFamily();
        if (f.getName() != null && !f.getName().equals(f.getFamily()) && f.getFamily().equals(Font.DIALOG)) {
            t.family = f.getName();   // 시스템에 없는 글꼴: 요청한 이름
        }
        t.bold = bold;
        t.italic = italic;
        t.size = size;
        t.paint = p;
        t.width = width;
        t.ascent = ascent;
        t.descent = descent;
        t.href = href;
        t.word = emittingWord;
        t.loc = locator;
        doText(t);
    }

    /** 단어별 조각을 내보내는 중 */
    private boolean emittingWord;

    /** 줄 안 i번째 글자의 x 위치 */
    private static float caret(TextLayout tl, int i) {
        if (i <= 0) {
            return tl.getCaretInfo(TextHitInfo.leading(0))[0];
        }
        if (i >= tl.getCharacterCount()) {
            return tl.getCaretInfo(TextHitInfo.trailing(tl.getCharacterCount() - 1))[0];
        }
        return tl.getCaretInfo(TextHitInfo.leading(i))[0];
    }

    /** 속성 → 글꼴. FAMILY 이름은 시스템에 없더라도 그대로 보존 */
    private Font fontOf(Map<AttributedCharacterIterator.Attribute, Object> attrs) {
        Object fo = attrs.get(TextAttribute.FONT);
        if (fo instanceof Font) {
            return (Font) fo;
        }
        Map<TextAttribute, Object> m = new HashMap<TextAttribute, Object>();
        for (Map.Entry<AttributedCharacterIterator.Attribute, Object> en : attrs.entrySet()) {
            if (en.getKey() instanceof TextAttribute) {
                m.put((TextAttribute) en.getKey(), en.getValue());
            }
        }
        if (!m.containsKey(TextAttribute.FAMILY)) {
            m.put(TextAttribute.FAMILY, font.getFamily());
        }
        if (!m.containsKey(TextAttribute.SIZE)) {
            m.put(TextAttribute.SIZE, font.getSize2D());
        }
        Font f = Font.getFont(m);
        Object fam = m.get(TextAttribute.FAMILY);
        if (fam instanceof String && !fam.equals(f.getFamily())) {
            return new NamedFont(f, (String) fam);
        }
        return f;
    }

    /** 시스템에 없는 글꼴 이름을 보존하는 글꼴 (PDF·SVG에는 원래 이름으로 출력) */
    private static final class NamedFont extends Font {
        private static final long serialVersionUID = 1L;
        private final String requested;

        NamedFont(Font f, String requested) {
            super(f);
            this.requested = requested;
        }

        @Override
        public String getFamily() {
            return requested;
        }

        @Override
        public String getName() {
            return requested;
        }
    }

    @Override
    public FontRenderContext getFontRenderContext() {
        return FRC;
    }

    /** 글꼴 치수 (임시 그림의 Graphics에서 얻음) */
    @Override
    public FontMetrics getFontMetrics(Font f) {
        Graphics2D g = SCRATCH.createGraphics();
        try {
            g.setRenderingHint(RenderingHints.KEY_FRACTIONALMETRICS, RenderingHints.VALUE_FRACTIONALMETRICS_ON);
            return g.getFontMetrics(f);
        } finally {
            g.dispose();
        }
    }

    @Override
    public Font getFont() {
        return font;
    }

    @Override
    public void setFont(Font font) {
        if (font != null) {
            this.font = font;
        }
    }

    // ------------------------------------------------------------------ 상태

    @Override
    public void setComposite(Composite comp) {
        if (comp != null) {
            composite = comp;
        }
    }

    @Override
    public Composite getComposite() {
        return composite;
    }

    @Override
    public void setPaint(Paint paint) {
        if (paint != null) {
            this.paint = paint;
        }
    }

    @Override
    public Paint getPaint() {
        return paint;
    }

    @Override
    public void setColor(Color c) {
        if (c != null) {
            paint = c;
        }
    }

    @Override
    public Color getColor() {
        return paint instanceof Color ? (Color) paint : Color.BLACK;
    }

    @Override
    public void setStroke(Stroke s) {
        if (s != null) {
            stroke = s;
        }
    }

    @Override
    public Stroke getStroke() {
        return stroke;
    }

    @Override
    public void setBackground(Color color) {
        background = color;
    }

    @Override
    public Color getBackground() {
        return background;
    }

    @Override
    public void setPaintMode() {
        composite = AlphaComposite.SrcOver;
    }

    @Override
    public void setXORMode(Color c1) {
        // 지원하지 않음
    }

    @Override
    public void setRenderingHint(RenderingHints.Key hintKey, Object hintValue) {
        if (hintValue == null) {
            hints.remove(hintKey);
        } else {
            hints.put(hintKey, hintValue);
        }
    }

    @Override
    public Object getRenderingHint(RenderingHints.Key hintKey) {
        return hints.get(hintKey);
    }

    @Override
    public void setRenderingHints(Map<?, ?> h) {
        hints.clear();
        hints.putAll(h);
    }

    @Override
    public void addRenderingHints(Map<?, ?> h) {
        hints.putAll(h);
    }

    @Override
    public RenderingHints getRenderingHints() {
        return (RenderingHints) hints.clone();
    }

    @Override
    public GraphicsConfiguration getDeviceConfiguration() {
        Graphics2D g = SCRATCH.createGraphics();
        try {
            return g.getDeviceConfiguration();
        } finally {
            g.dispose();
        }
    }

    // ------------------------------------------------------------------ 변환

    @Override
    public void translate(int x, int y) {
        transform.translate(x, y);
    }

    @Override
    public void translate(double tx, double ty) {
        transform.translate(tx, ty);
    }

    @Override
    public void rotate(double theta) {
        transform.rotate(theta);
    }

    @Override
    public void rotate(double theta, double x, double y) {
        transform.rotate(theta, x, y);
    }

    @Override
    public void scale(double sx, double sy) {
        transform.scale(sx, sy);
    }

    @Override
    public void shear(double shx, double shy) {
        transform.shear(shx, shy);
    }

    @Override
    public void transform(AffineTransform tx) {
        transform.concatenate(tx);
    }

    @Override
    public void setTransform(AffineTransform tx) {
        transform = new AffineTransform(tx);
    }

    @Override
    public AffineTransform getTransform() {
        return new AffineTransform(transform);
    }

    // ------------------------------------------------------------------ 자르기

    /** 현재 자르기 영역 (사용자 좌표로 되돌려 줌) */
    @Override
    public Shape getClip() {
        if (clip == null) {
            return null;
        }
        try {
            return transform.createInverse().createTransformedShape(clip);
        } catch (NoninvertibleTransformException e) {
            return null;
        }
    }

    @Override
    public Rectangle getClipBounds() {
        Shape c = getClip();
        return c == null ? null : c.getBounds();
    }

    @Override
    public void clipRect(int x, int y, int width, int height) {
        clip(new Rectangle(x, y, width, height));
    }

    @Override
    public void setClip(int x, int y, int width, int height) {
        setClip(new Rectangle(x, y, width, height));
    }

    @Override
    public void setClip(Shape s) {
        clip = s == null ? null : transform.createTransformedShape(s);
    }

    /** 자르기 영역을 교집합으로 줄임 (둘 다 사각형이면 사각형 교집합으로 빠르게) */
    @Override
    public void clip(Shape s) {
        if (s == null) {
            clip = null;
            return;
        }
        Shape dev = transform.createTransformedShape(s);
        if (clip == null) {
            clip = dev;
        } else if (clip instanceof Rectangle2D && isRect(dev)) {
            clip = ((Rectangle2D) clip).createIntersection(dev.getBounds2D());
        } else {
            Area a = new Area(clip);
            a.intersect(new Area(dev));
            clip = a;
        }
    }

    private static boolean isRect(Shape s) {
        if (s instanceof Rectangle2D) {
            return true;
        }
        Area a = new Area(s);
        return a.isRectangular();
    }

    /** 장치 좌표 자르기 영역이 비어 있는지 (그릴 필요 없음) */
    protected boolean clippedOut() {
        if (clip == null) {
            return false;
        }
        Rectangle2D b = clip.getBounds2D();
        return b.getWidth() <= 0 || b.getHeight() <= 0;
    }

    @Override
    public Graphics create() {
        return copy();
    }

    /** 같은 출력 대상을 쓰는 복사본 */
    protected abstract VectorGraphics2D copy();

    @Override
    public void dispose() {
        // 출력 대상은 만든 쪽에서 닫음
    }
}
