package com.samsung.docgen.convert.pptx;

import java.awt.Color;
import java.awt.Font;
import java.awt.Graphics2D;
import java.awt.Paint;
import java.awt.font.FontRenderContext;
import java.awt.font.LineBreakMeasurer;
import java.awt.font.LineMetrics;
import java.awt.font.TextAttribute;
import java.awt.font.TextHitInfo;
import java.awt.font.TextLayout;
import java.awt.geom.AffineTransform;
import java.awt.geom.Rectangle2D;
import java.text.AttributedCharacterIterator;
import java.text.AttributedString;
import java.text.BreakIterator;
import java.text.CharacterIterator;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;

import org.apache.poi.common.usermodel.fonts.FontGroup;
import org.apache.poi.common.usermodel.fonts.FontInfo;
import org.apache.poi.sl.draw.DrawShape;
import org.apache.poi.sl.draw.DrawTextParagraph;
import org.apache.poi.sl.draw.Drawable;
import org.apache.poi.sl.usermodel.AutoNumberingScheme;
import org.apache.poi.sl.usermodel.Hyperlink;
import org.apache.poi.sl.usermodel.Insets2D;
import org.apache.poi.sl.usermodel.PaintStyle;
import org.apache.poi.sl.usermodel.PlaceableShape;
import org.apache.poi.sl.usermodel.ShapeContainer;
import org.apache.poi.sl.usermodel.Slide;
import org.apache.poi.sl.usermodel.TextParagraph;
import org.apache.poi.sl.usermodel.TextParagraph.BulletStyle;
import org.apache.poi.sl.usermodel.TextParagraph.TextAlign;
import org.apache.poi.sl.usermodel.TextRun;
import org.apache.poi.sl.usermodel.TextShape;
import org.apache.poi.sl.usermodel.VerticalAlignment;
import org.apache.poi.xslf.usermodel.XSLFSheet;
import org.apache.poi.xslf.usermodel.XSLFTextParagraph;
import org.apache.poi.xslf.usermodel.XSLFTextRun;
import org.apache.poi.xslf.usermodel.XSLFTextShape;
import org.openxmlformats.schemas.drawingml.x2006.main.CTColor;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextBodyProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextCharacterProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextParagraphProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableStyleTextStyle;
import org.openxmlformats.schemas.drawingml.x2006.main.STOnOffStyleType;
import org.openxmlformats.schemas.drawingml.x2006.main.STTextVerticalType;
import com.samsung.docgen.render.pdf.VectorGraphics2D;

/**
 * 도형 안 글자 배치 (PowerPoint 규칙).
 *
 * POI의 문단 배치는 줄 높이·글머리 기호 위치·한글 줄 바꿈이 PowerPoint와 달라 직접 배치합니다.
 * PowerPoint "PDF로 저장" 결과를 재어 얻은 규칙:
 * <ul>
 * <li>줄 높이 = 1.2 × 줄의 가장 큰 글자 크기 × 줄 간격(%) (고정 줄 간격이면 그 값)</li>
 * <li>기준선: 줄 간격 100% 이하이면 줄 아래에서 1.2 × 크기 × (하강 비율), 그보다 크거나 고정이면 줄 높이의 75%</li>
 * <li>첫 문단의 "단락 앞 간격"은 적용하지 않음</li>
 * <li>한글·한자·가나는 글자 사이 어디서나 줄을 바꿈 (닫는 문장 부호 앞 제외)</li>
 * </ul>
 */
public final class SlideText {

    /** 글꼴 이름 대응 (설정된 글꼴 폴더 기준) */
    public interface Fonts {
        /** 문서의 글꼴 이름 → 사용할 글꼴 이름 (AWT에 등록됨) */
        String map(String typeface);

        /** 기본 글꼴 */
        String fallback();
    }

    public static final FontRenderContext FRC = new FontRenderContext(null, true, true);

    private final Fonts fonts;
    private final Map<String, Float> ratios = new HashMap<String, Float>();
    private final Map<String, Font> awt = new HashMap<String, Font>();

    /** 하이퍼링크를 링크로 출력할지 (끄면 모양만 유지) */
    private final boolean links;

    SlideText(Fonts fonts) {
        this(fonts, true);
    }

    SlideText(Fonts fonts, boolean links) {
        this.fonts = fonts;
        this.links = links;
    }

    /** 표 셀 → 표 스타일 글자 서식 */
    private final Map<TextShape<?, ?>, CTTableStyleTextStyle> cellStyles =
            new java.util.IdentityHashMap<TextShape<?, ?>, CTTableStyleTextStyle>();

    void setCellStyle(TextShape<?, ?> cell, CTTableStyleTextStyle st) {
        if (st == null) {
            cellStyles.remove(cell);
        } else {
            cellStyles.put(cell, st);
        }
    }

    /** 글자 높이 + 위아래 여백 (표 행 높이 계산용, 가로 쓰기 기준) */
    public double height(Graphics2D g, TextShape<?, ?> s, double boxWidth) {
        if (s.getTextParagraphs() == null || s.getTextParagraphs().isEmpty()) {
            return 0;
        }
        Insets2D ins = s.getInsets();
        List<Para> paras = layout(g, s, Math.max(1, boxWidth - ins.left - ins.right), s.getWordWrap());
        return total(paras) + ins.top + ins.bottom;
    }

    /** 모든 문단의 높이 합계 (단락 앞뒤 간격 포함, 첫 문단 앞 간격 제외: 세로 맞춤 계산용) */
    private static double total(List<Para> paras) {
        double total = 0;
        for (int i = 0; i < paras.size(); i++) {
            Para p = paras.get(i);
            if (i > 0) {
                total += p.before;
            }
            for (Line l : p.lines) {
                total += l.h;
            }
            if (i < paras.size() - 1) {
                total += p.after;
            }
        }
        return total;
    }

    // ================================================================== 그리기

    /** DrawTextShape.drawContent 대신 호출 */
    void draw(Graphics2D g, TextShape<?, ?> s) {
        Rectangle2D anchor = DrawShape.getAnchor(g, s);
        if (anchor == null || s.getTextParagraphs() == null || s.getTextParagraphs().isEmpty()) {
            return;
        }
        Insets2D ins = s.getInsets();
        AffineTransform saved = g.getTransform();
        try {
            // 뒤집힌 도형의 글자는 뒤집지 않음 (POI DrawTextShape와 같은 처리)
            boolean vertFlip = s.getFlipVertical();
            boolean horzFlip = s.getFlipHorizontal();
            ShapeContainer<?, ?> sc = s.getParent();
            while (sc instanceof PlaceableShape) {
                PlaceableShape<?, ?> ps = (PlaceableShape<?, ?>) sc;
                vertFlip ^= ps.getFlipVertical();
                horzFlip ^= ps.getFlipHorizontal();
                sc = ps.getParent();
            }
            if (horzFlip ^ vertFlip) {
                g.translate(anchor.getX() + anchor.getWidth(), anchor.getY());
                g.scale(-1, 1);
                g.translate(-anchor.getX(), -anchor.getY());
            }
            Double rot = s.getTextRotation();
            if (rot != null && rot != 0) {
                g.rotate(Math.toRadians(rot), anchor.getCenterX(), anchor.getCenterY());
            }

            // 글자 방향: 세로이면 좌표계를 돌려 가로처럼 배치
            int vert = vertical(s);
            double bw;
            double bh;
            double li;
            double ri;
            double ti;
            double bi;
            if (vert == 0) {
                g.translate(anchor.getX(), anchor.getY());
                bw = anchor.getWidth();
                bh = anchor.getHeight();
                li = ins.left;
                ri = ins.right;
                ti = ins.top;
                bi = ins.bottom;
            } else if (vert == 270) {
                g.translate(anchor.getX(), anchor.getY() + anchor.getHeight());
                g.rotate(-Math.PI / 2);
                bw = anchor.getHeight();
                bh = anchor.getWidth();
                li = ins.bottom;
                ri = ins.top;
                ti = ins.left;
                bi = ins.right;
            } else {
                g.translate(anchor.getX() + anchor.getWidth(), anchor.getY());
                g.rotate(Math.PI / 2);
                bw = anchor.getHeight();
                bh = anchor.getWidth();
                li = ins.top;
                ri = ins.bottom;
                ti = ins.right;
                bi = ins.left;
            }
            boolean upright = vert == 1 || vert == 2;   // 동아시아 세로 쓰기: 한글·한자는 세운 채로
            boolean allUpright = vert == 2;

            double width = Math.max(1, bw - li - ri);
            boolean wrap = s.getWordWrap();
            List<Para> paras = layout(g, s, width, wrap);
            if (paras.isEmpty()) {
                return;
            }
            double total = total(paras);
            VerticalAlignment va = s.getVerticalAlignment();
            double y;
            if (va == VerticalAlignment.MIDDLE) {
                y = ti + (bh - ti - bi - total) / 2;
            } else if (va == VerticalAlignment.BOTTOM) {
                y = bh - bi - total;
            } else {
                y = ti;
            }
            for (int i = 0; i < paras.size(); i++) {
                Para p = paras.get(i);
                if (i > 0) {
                    y += p.before;
                }
                boolean first = true;
                for (Line l : p.lines) {
                    double base = y + l.base;
                    if (first && p.bullet != null) {
                        drawLayout(g, p.bullet, p.bulletText.getIterator(), li + p.bulletX, base, upright, allUpright);
                    }
                    if (l.layout != null) {
                        drawLayout(g, l.layout, p.str.getIterator(null, l.start, l.end), li + l.x, base, upright,
                                allUpright);
                    }
                    y += l.h;
                    first = false;
                }
                y += p.after;
            }
        } finally {
            g.setTransform(saved);
        }
    }

    /** 0 가로, 90 세로(글자 눕힘), 270, 1 동아시아 세로, 2 글자마다 세움 */
    private static int vertical(TextShape<?, ?> s) {
        if (s instanceof XSLFTextShape) {
            try {
                CTTextBodyProperties pr = bodyPr(s);
                if (pr != null && pr.isSetVert()) {
                    switch (pr.getVert().intValue()) {
                        case STTextVerticalType.INT_VERT:
                            return 90;
                        case STTextVerticalType.INT_VERT_270:
                            return 270;
                        case STTextVerticalType.INT_EA_VERT:
                        case STTextVerticalType.INT_MONGOLIAN_VERT:
                            return 1;
                        case STTextVerticalType.INT_WORD_ART_VERT:
                        case STTextVerticalType.INT_WORD_ART_VERT_RTL:
                            return 2;
                        default:
                            return 0;
                    }
                }
            } catch (RuntimeException e) {
                return 0;
            }
            return 0;
        }
        switch (s.getTextDirection()) {
            case VERTICAL:
                return 90;
            case VERTICAL_270:
                return 270;
            case STACKED:
                return 2;
            default:
                return 0;
        }
    }

    /** 글상자 속성 (a:bodyPr) */
    private static CTTextBodyProperties bodyPr(TextShape<?, ?> s) {
        if (!(s instanceof XSLFTextShape)) {
            return null;
        }
        org.apache.xmlbeans.XmlObject r = SlidePaint.first(((XSLFTextShape) s).getXmlObject(), "./*/a:bodyPr");
        return r instanceof CTTextBodyProperties ? (CTTextBodyProperties) r : null;
    }

    /** 줄 하나 그리기 (upright: 세로 쓰기에서 동아시아 글자를 세움) */
    private static void drawLayout(Graphics2D g, TextLayout tl, AttributedCharacterIterator it, double x, double y,
            boolean upright, boolean allUpright) {
        if (!upright) {
            drawPlain(g, tl, it, x, y);
            return;
        }
        // 세로 쓰기: 동아시아 글자는 한 글자씩 세워서, 나머지는 눕힌 채로
        int begin = it.getBeginIndex();
        int end = it.getEndIndex();
        int n = tl.getCharacterCount();
        if (n != end - begin) {
            drawPlain(g, tl, it, x, y);
            return;
        }
        AttributedString all = new AttributedString(it);
        int i = 0;
        while (i < n) {
            it.setIndex(begin + i);
            boolean ea = allUpright || isEastAsian(it.current());
            int j = i + 1;
            while (j < n) {
                it.setIndex(begin + j);
                if ((allUpright || isEastAsian(it.current())) != ea || ea) {
                    break;
                }
                j++;
            }
            double x0 = caret(tl, i);
            double x1 = caret(tl, j);
            AttributedCharacterIterator sub = all.getIterator(null, i, j);
            TextLayout part = new TextLayout(sub, FRC);
            if (!ea) {
                drawPlain(g, part, all.getIterator(null, i, j), x + x0, y);
            } else {
                Object sz = all.getIterator(null, i, j).getAttribute(TextAttribute.SIZE);
                double size = sz instanceof Number ? ((Number) sz).doubleValue() : 12;
                double cx = x + (x0 + x1) / 2;
                double cy = y - 0.38 * size;
                AffineTransform t = g.getTransform();
                g.rotate(-Math.PI / 2, cx, cy);
                drawPlain(g, part, all.getIterator(null, i, j), cx - part.getAdvance() / 2, cy + 0.38 * size);
                g.setTransform(t);
            }
            i = j;
        }
    }

    /** 글자 그리기 (벡터 출력이면 글자 그대로 내보내 검색·선택 가능) */
    private static void drawPlain(Graphics2D g, TextLayout tl, AttributedCharacterIterator it, double x, double y) {
        if (g instanceof VectorGraphics2D) {
            ((VectorGraphics2D) g).drawTextLayout(tl, it, (float) x, (float) y);
        } else {
            tl.draw(g, (float) x, (float) y);
        }
    }

    /** 줄 안 i번째 글자의 x 위치 */
    private static double caret(TextLayout tl, int i) {
        int n = tl.getCharacterCount();
        if (i <= 0) {
            return tl.getCaretInfo(TextHitInfo.leading(0))[0];
        }
        if (i >= n) {
            return tl.getCaretInfo(TextHitInfo.trailing(n - 1))[0];
        }
        return tl.getCaretInfo(TextHitInfo.leading(i))[0];
    }

    // ================================================================== 배치

    private static final class Line {
        TextLayout layout;
        int start;
        int end;
        double x;
        double h;
        double base;
    }

    /** 문단 하나: 글자·서식, 배치된 줄들, 간격, 글머리 기호 */
    private static final class Para {
        AttributedString str;
        String text;
        final List<Line> lines = new ArrayList<Line>();
        double before;
        double after;
        TextLayout bullet;
        AttributedString bulletText;
        double bulletX;
    }

    /** 도형의 모든 문단 배치 (자동 번호 카운터는 수준별로 이어 셈) */
    private List<Para> layout(Graphics2D g, TextShape<?, ?> s, double width, boolean wrap) {
        List<Para> out = new ArrayList<Para>();
        int[] counter = new int[10];
        AutoNumberingScheme[] scheme = new AutoNumberingScheme[10];
        Paint link = hyperlinkColor(s);
        for (TextParagraph<?, ?, ?> tp : s.getTextParagraphs()) {
            Para p = new Para();
            StringBuilder sb = new StringBuilder();
            p.str = text(g, s, tp, sb, link);
            p.text = sb.toString();
            boolean empty = p.text.trim().isEmpty();
            int lvl = Math.max(0, Math.min(9, tp.getIndentLevel()));

            // 글머리 기호·번호 (문단 자체 설정이 우선: POI는 자동 번호만 있는 문단을 글머리 기호 없음으로 봄)
            Bullet bdef = bulletOf(tp);
            String bu = null;
            AutoNumberingScheme ans = bdef == null ? null : bdef.scheme;
            if (!empty) {
                if (ans != null) {
                    if (counter[lvl] == 0 || scheme[lvl] != ans) {
                        counter[lvl] = bdef.startAt;
                    } else {
                        counter[lvl]++;
                    }
                    scheme[lvl] = ans;
                    for (int k = lvl + 1; k < counter.length; k++) {
                        counter[k] = 0;
                    }
                    bu = ans.format(counter[lvl]);
                } else {
                    for (int k = lvl; k < counter.length; k++) {
                        counter[k] = 0;
                    }
                    if (bdef != null) {
                        bu = bdef.character;
                    }
                }
            }

            Double ml = tp.getLeftMargin();
            Double ind = tp.getIndent();
            Double mr = tp.getRightMargin();
            double marL = ml == null ? lvl * 36 : ml;
            double indent = ind == null ? 0 : ind;
            double marR = mr == null ? 0 : mr;
            double firstX;
            double restX = marL;
            if (bu != null && !bu.isEmpty()) {
                bullet(g, s, p, bdef, bu);
            }
            if (p.bullet != null) {
                double bx = Math.max(0, marL + indent);
                double tx = indent < 0 ? Math.max(marL, bx - indent) : marL;
                double bwid = p.bullet.getAdvance();
                if (tx < bx + bwid) {
                    Double tab = tp.getDefaultTabSize();
                    double t = tab == null || tab <= 0 ? 72 : tab;
                    tx = Math.ceil((bx + bwid) / t) * t;
                }
                p.bulletX = bx;
                firstX = tx;
            } else {
                firstX = Math.max(0, marL + indent);
            }

            TextAlign align = tp.getTextAlign();
            if (align == null) {
                align = TextAlign.LEFT;
            }
            Double ls = null;
            try {
                ls = tp.getLineSpacing();
            } catch (RuntimeException e) {
                ls = null;
            }
            double spacing = ls == null || ls == 0 ? 100 : ls;

            breakLines(p, width, firstX, restX, marR, wrap, align, spacing);

            p.before = paraSpace(safe(tp, true), p.lines.isEmpty() ? 0 : firstSize(p, p.lines.get(0)));
            p.after = paraSpace(safe(tp, false),
                    p.lines.isEmpty() ? 0 : firstSize(p, p.lines.get(p.lines.size() - 1)));
            out.add(p);
        }
        return out;
    }

    private static Double safe(TextParagraph<?, ?, ?> tp, boolean before) {
        try {
            return before ? tp.getSpaceBefore() : tp.getSpaceAfter();
        } catch (RuntimeException e) {
            return null;
        }
    }

    private static double paraSpace(Double v, double size) {
        if (v == null || v == 0) {
            return 0;
        }
        return v > 0 ? v / 100 * 1.2 * size : -v;
    }

    private float firstSize(Para p, Line l) {
        return maxSize(p.str, l.start, Math.max(l.start + 1, l.end), p.text.length());
    }

    /** 문단을 줄로 나눔 (첫 줄·나머지 줄 들여쓰기, 오른쪽 여백, 맞춤, 줄 간격) */
    private void breakLines(Para p, double width, double firstX, double restX, double marR, boolean wrap,
            TextAlign align, double spacing) {
        String text = p.text;
        int len = text.length();
        AttributedCharacterIterator it = p.str.getIterator();
        LineBreakMeasurer m = new LineBreakMeasurer(it, new Breaks(), FRC);
        boolean justify = align == TextAlign.JUSTIFY || align == TextAlign.JUSTIFY_LOW;
        boolean dist = align == TextAlign.DIST || align == TextAlign.THAI_DIST;
        int pos = 0;
        boolean first = true;
        while (pos < len) {
            int nl = text.indexOf('\n', pos);
            int limit = nl < 0 ? len : nl;
            double startX = first ? firstX : restX;
            double avail = Math.max(1, width - startX - marR);
            if (pos == limit) {   // 빈 줄 (연속 줄 바꿈)
                add(p, null, pos, pos, startX, avail, align, spacing);
                pos = limit + 1;
                if (pos < len) {
                    m.setPosition(pos);
                }
                first = false;
                continue;
            }
            m.setPosition(pos);
            float ww = wrap ? (float) (avail + 0.5) : 1e7f;
            TextLayout tl = m.nextLayout(ww, limit, true);
            if (tl == null) {
                tl = m.nextLayout(ww, limit, false);
            }
            if (tl == null) {
                break;
            }
            int end = m.getPosition();
            boolean hard = end == limit;   // 문단 끝 또는 줄 바꿈 문자
            if ((justify && !hard) || (dist && len > 0)) {
                try {
                    tl = tl.getJustifiedLayout((float) avail);
                } catch (RuntimeException e) {
                    // 양쪽 맞춤 실패: 왼쪽 정렬
                }
            }
            add(p, tl, pos, end, startX, avail, align, spacing);
            pos = end;
            if (end == limit && nl >= 0) {
                pos = limit + 1;
                if (pos == len) {   // 문단 끝의 줄 바꿈: 빈 줄 하나
                    add(p, null, len, len, restX, avail, align, spacing);
                }
            }
            first = false;
        }
        if (p.lines.isEmpty()) {
            add(p, null, 0, 0, firstX, width, align, spacing);
        }
    }

    /** 배치된 줄 추가 (맞춤에 따른 x 위치, 줄 높이·기준선 계산) */
    private void add(Para p, TextLayout tl, int start, int end, double startX, double avail, TextAlign align,
            double spacing) {
        Line l = new Line();
        l.layout = tl;
        l.start = start;
        l.end = end;
        int len = p.text.length();
        int a = Math.min(start, Math.max(0, len - 1));
        int b = end > start ? end : a + 1;
        float size = maxSize(p.str, a, Math.min(b, len), len);
        float ratio = ratioAt(p.str, a, Math.min(b, len), size);
        if (spacing > 0) {
            l.h = 1.2 * size * spacing / 100;
            l.base = spacing <= 100 ? l.h - 1.2 * size * (1 - ratio) : 0.75 * l.h;
        } else {
            l.h = -spacing;
            l.base = 0.75 * l.h;
        }
        double x = startX;
        if (tl != null) {
            double w = tl.getVisibleAdvance();
            if (align == TextAlign.CENTER) {
                x += (avail - w) / 2;
            } else if (align == TextAlign.RIGHT) {
                x += avail - w;
            }
        }
        l.x = x;
        p.lines.add(l);
    }

    /** [a, b) 구간의 가장 큰 글자 크기 (빈 문단이면 첫 글자 서식 크기) */
    private static float maxSize(AttributedString str, int a, int b, int len) {
        if (len == 0) {
            AttributedCharacterIterator it = str.getIterator();
            Object v = it.getAttribute(TextAttribute.SIZE);
            return v instanceof Number ? ((Number) v).floatValue() : 18f;
        }
        AttributedCharacterIterator it = str.getIterator(new AttributedCharacterIterator.Attribute[] {TextAttribute.SIZE},
                a, Math.max(a + 1, b));
        float max = 0;
        for (char c = it.first(); c != CharacterIterator.DONE; c = it.setIndex(it.getRunLimit())) {
            Object v = it.getAttribute(TextAttribute.SIZE);
            if (v instanceof Number) {
                max = Math.max(max, ((Number) v).floatValue());
            }
            if (it.getRunLimit() >= it.getEndIndex()) {
                break;
            }
        }
        return max > 0 ? max : 18f;
    }

    /** 줄에서 가장 큰 글자의 글꼴: 상승/(상승+하강) */
    private float ratioAt(AttributedString str, int a, int b, float size) {
        AttributedCharacterIterator it = str.getIterator(null, a, Math.max(a + 1, b));
        String family = null;
        boolean bold = false;
        boolean italic = false;
        for (char c = it.first(); c != CharacterIterator.DONE; c = it.setIndex(it.getRunLimit())) {
            Object v = it.getAttribute(TextAttribute.SIZE);
            if (v instanceof Number && ((Number) v).floatValue() >= size - 0.01f) {
                Object f = it.getAttribute(TextAttribute.FAMILY);
                family = f == null ? null : f.toString();
                bold = TextAttribute.WEIGHT_BOLD.equals(it.getAttribute(TextAttribute.WEIGHT));
                italic = it.getAttribute(TextAttribute.POSTURE) != null;
                break;
            }
            if (it.getRunLimit() >= it.getEndIndex()) {
                break;
            }
        }
        if (family == null) {
            family = fonts.fallback();
        }
        String key = family + (bold ? "|b" : "") + (italic ? "|i" : "");
        Float r = ratios.get(key);
        if (r == null) {
            Font f = font(family, bold, italic);
            LineMetrics lm = f.getLineMetrics("가Ag", FRC);
            float asc = lm.getAscent();
            float desc = lm.getDescent();
            r = asc + desc > 0 ? asc / (asc + desc) : 0.8f;
            r = Math.max(0.6f, Math.min(0.95f, r));
            ratios.put(key, r);
        }
        return r;
    }

    /** AWT 글꼴 (캐시) */
    private Font font(String family, boolean bold, boolean italic) {
        String key = family + (bold ? "|b" : "") + (italic ? "|i" : "");
        Font f = awt.get(key);
        if (f == null) {
            f = new Font(family, (bold ? Font.BOLD : 0) | (italic ? Font.ITALIC : 0), 1000);
            awt.put(key, f);
        }
        return f;
    }

    // ================================================================== 글자 속성

    /** 문단 → 서식 있는 문자열 (글꼴, 크기, 색, 굵게·기울임·밑줄·취소선, 위/아래 첨자, 링크 색) */
    private AttributedString text(Graphics2D g, TextShape<?, ?> s, TextParagraph<?, ?, ?> tp, StringBuilder sb,
            Paint link) {
        List<Object[]> attrs = new ArrayList<Object[]>();
        org.apache.poi.sl.draw.DrawPaint dp = new SlidePaint(s);
        CTTableStyleTextStyle cellStyle = cellStyles.get(s);
        Paint cellColor = cellStyle == null ? null : cellColor(g, s, cellStyle, dp);
        double firstSize = -1;
        for (TextRun r : tp) {
            String t;
            try {
                t = runText(g, r, tp);
            } catch (RuntimeException e) {
                t = null;
            }
            if (t == null || t.isEmpty()) {
                continue;
            }
            int b = sb.length();
            sb.append(t);
            int e = sb.length();
            Double sz = r.getFontSize();
            if (sz == null) {
                sz = tp.getDefaultFontSize();
            }
            float size = sz == null || sz <= 0 ? 18f : (float) Math.min(4000, sz.doubleValue());
            if (firstSize < 0) {
                firstSize = size;
            }
            attrs.add(new Object[] {TextAttribute.SIZE, size, b, e});
            CTTextCharacterProperties own = ownProps(r);
            Paint fg = null;
            if (cellColor != null && (own == null || !(own.isSetSolidFill() || own.isSetGradFill() || own.isSetNoFill()))) {
                fg = cellColor;
            } else {
                try {
                    PaintStyle ps = r.getFontColor();
                    fg = ps == null ? Color.BLACK : dp.getPaint(g, ps);
                } catch (RuntimeException ex) {
                    fg = Color.BLACK;
                }
            }
            boolean bold = r.isBold();
            boolean italic = r.isItalic();
            if (cellStyle != null) {
                if (cellStyle.isSetB() && (own == null || !own.isSetB())) {
                    bold = cellStyle.getB().intValue() == STOnOffStyleType.INT_ON;
                }
                if (cellStyle.isSetI() && (own == null || !own.isSetI())) {
                    italic = cellStyle.getI().intValue() == STOnOffStyleType.INT_ON;
                }
            }
            Hyperlink<?, ?> hl = null;
            try {
                hl = r.getHyperlink();
            } catch (RuntimeException ex) {
                hl = null;
            }
            if (hl != null && hl.getAddress() != null) {
                if (links) {
                    attrs.add(new Object[] {DrawTextParagraph.HYPERLINK_HREF, hl.getAddress(), b, e});
                }
                if (link != null) {
                    fg = link;
                }
                attrs.add(new Object[] {TextAttribute.UNDERLINE, TextAttribute.UNDERLINE_ON, b, e});
            }
            attrs.add(new Object[] {TextAttribute.FOREGROUND, fg == null ? new Color(0, 0, 0, 0) : fg, b, e});
            if (bold) {
                attrs.add(new Object[] {TextAttribute.WEIGHT, TextAttribute.WEIGHT_BOLD, b, e});
            }
            if (italic) {
                attrs.add(new Object[] {TextAttribute.POSTURE, TextAttribute.POSTURE_OBLIQUE, b, e});
            }
            if (r.isUnderlined()) {
                attrs.add(new Object[] {TextAttribute.UNDERLINE, TextAttribute.UNDERLINE_ON, b, e});
            }
            if (r.isStrikethrough()) {
                attrs.add(new Object[] {TextAttribute.STRIKETHROUGH, TextAttribute.STRIKETHROUGH_ON, b, e});
            }
            if (r.isSubscript()) {
                attrs.add(new Object[] {TextAttribute.SUPERSCRIPT, TextAttribute.SUPERSCRIPT_SUB, b, e});
            } else if (r.isSuperscript()) {
                attrs.add(new Object[] {TextAttribute.SUPERSCRIPT, TextAttribute.SUPERSCRIPT_SUPER, b, e});
            }
            Double spc = null;
            try {
                spc = r instanceof XSLFTextRun ? ((XSLFTextRun) r).getCharacterSpacing() : null;
            } catch (RuntimeException ex) {
                spc = null;
            }
            if (spc != null && spc != 0 && size > 0) {
                attrs.add(new Object[] {TextAttribute.TRACKING, (float) Math.max(-0.5, Math.min(2, spc / size)), b, e});
            }
            families(r, t, b, attrs, bold, italic);
        }
        if (sb.length() == 0) {
            // 빈 문단: 문단 끝 글자 크기로 높이 계산
            sb.append(' ');
            float size = (float) endSize(s, tp);
            attrs.add(new Object[] {TextAttribute.SIZE, size, 0, 1});
            attrs.add(new Object[] {TextAttribute.FAMILY, fonts.fallback(), 0, 1});
        }
        AttributedString str = new AttributedString(sb.toString());
        for (Object[] a : attrs) {
            int b = (Integer) a[2];
            int e = (Integer) a[3];
            if (e > b) {
                str.addAttribute((AttributedCharacterIterator.Attribute) a[0], a[1], b, e);
            }
        }
        return str;
    }

    /** 글자 조각에 직접 지정된 속성 (a:rPr) */
    private static CTTextCharacterProperties ownProps(TextRun r) {
        if (!(r instanceof XSLFTextRun)) {
            return null;
        }
        try {
            org.apache.xmlbeans.XmlObject x = SlidePaint.first(((XSLFTextRun) r).getXmlObject(), "./a:rPr");
            return x instanceof CTTextCharacterProperties ? (CTTextCharacterProperties) x : null;
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** 표 스타일 글자 색 */
    private static Paint cellColor(Graphics2D g, TextShape<?, ?> s, CTTableStyleTextStyle st,
            org.apache.poi.sl.draw.DrawPaint dp) {
        try {
            if (!(s.getSheet() instanceof XSLFSheet)) {
                return null;
            }
            XSLFSheet sheet = (XSLFSheet) s.getSheet();
            org.openxmlformats.schemas.drawingml.x2006.main.CTSchemeColor ph =
                    st.isSetFontRef() ? st.getFontRef().getSchemeClr() : null;
            if (!(st.isSetSchemeClr() || st.isSetSrgbClr() || st.isSetPrstClr() || st.isSetSysClr()
                    || st.isSetHslClr() || st.isSetScrgbClr())) {
                if (ph == null) {
                    return null;
                }
            }
            org.apache.poi.xslf.usermodel.XSLFColor c = new org.apache.poi.xslf.usermodel.XSLFColor(
                    st.isSetSchemeClr() || st.isSetSrgbClr() || st.isSetPrstClr() || st.isSetSysClr()
                            || st.isSetHslClr() || st.isSetScrgbClr() ? st : st.getFontRef(),
                    sheet.getTheme(), ph, sheet);
            if (c.getColor() == null) {
                return null;
            }
            return dp.getPaint(g, org.apache.poi.sl.draw.DrawPaint.createSolidPaint(c.getColorStyle()));
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** 빈 문단의 글자 크기 (문단 끝 서식 endParaRPr, 자동 맞춤 축소 반영) */
    private static double endSize(TextShape<?, ?> s, TextParagraph<?, ?, ?> tp) {
        if (tp instanceof XSLFTextParagraph) {
            try {
                CTTextCharacterProperties pr = ((XSLFTextParagraph) tp).getXmlObject().getEndParaRPr();
                if (pr != null && pr.isSetSz()) {
                    double scale = 1;
                    if (s instanceof XSLFTextShape) {
                        CTTextBodyProperties bp = bodyPr(s);
                        if (bp != null && bp.getNormAutofit() != null && bp.getNormAutofit().isSetFontScale()) {
                            scale = bp.getNormAutofit().getFontScale() / 100000.0;
                        }
                    }
                    return pr.getSz() / 100.0 * scale;
                }
            } catch (RuntimeException e) {
                // 기본 크기
            }
        }
        Double d = tp.getDefaultFontSize();
        return d == null || d <= 0 ? 18 : d;
    }

    /** 글자 종류(라틴·동아시아·기호)별 글꼴. 글꼴에 없는 글자는 기본 글꼴로 */
    private void families(TextRun r, String t, int b, List<Object[]> attrs, boolean bold, boolean italic) {
        int pos = 0;
        for (FontGroup.FontGroupRange gr : FontGroup.getFontGroupRanges(t)) {
            int len = gr.getLength();
            FontInfo fi = null;
            try {
                fi = r.getFontInfo(gr.getFontGroup());
                if (fi == null || fi.getTypeface() == null || fi.getTypeface().isEmpty()) {
                    fi = r.getFontInfo(FontGroup.LATIN);
                }
            } catch (RuntimeException e) {
                fi = null;
            }
            String fam = fonts.map(fi == null ? null : fi.getTypeface());
            Font f = font(fam, bold, italic);
            String fb = fonts.fallback();
            int i = pos;
            int end = Math.min(t.length(), pos + len);
            while (i < end) {
                int cp = t.codePointAt(i);
                int j = i + Character.charCount(cp);
                boolean ok = f.canDisplay(cp) || Character.isWhitespace(cp) || cp == '\n';
                while (j < end) {
                    int c2 = t.codePointAt(j);
                    boolean ok2 = f.canDisplay(c2) || Character.isWhitespace(c2) || c2 == '\n';
                    if (ok2 != ok) {
                        break;
                    }
                    j += Character.charCount(c2);
                }
                attrs.add(new Object[] {TextAttribute.FAMILY, ok ? fam : fb, b + i, b + j});
                i = j;
            }
            pos = end;
        }
    }

    /** 조각 글자 (슬라이드 번호 필드는 실제 번호, 대문자 표시 반영) */
    private static String runText(Graphics2D g, TextRun r, TextParagraph<?, ?, ?> tp) {
        String t;
        if (r.getFieldType() == TextRun.FieldType.SLIDE_NUMBER) {
            Object slide = g.getRenderingHint(Drawable.CURRENT_SLIDE);
            t = slide instanceof Slide ? Integer.toString(((Slide<?, ?>) slide).getSlideNumber()) : r.getRawText();
        } else {
            t = r.getRawText();
        }
        if (t == null) {
            return null;
        }
        if (t.indexOf('\t') >= 0) {
            t = t.replace("\t", "    ");
        }
        t = t.replace('\u000b', '\n').replace('\r', '\n');
        TextRun.TextCap cap = r.getTextCap();
        if (cap == TextRun.TextCap.ALL || cap == TextRun.TextCap.SMALL) {
            t = t.toUpperCase(Locale.ROOT);
        }
        return t;
    }

    /** 글머리 기호 정의 */
    private static final class Bullet {
        String character;
        AutoNumberingScheme scheme;
        int startAt = 1;
        String font;
        Double size;
        public PaintStyle color;
    }

    /** 문단의 글머리 기호 설정 (글자·번호·색·크기·글꼴) */
    private static Bullet bulletOf(TextParagraph<?, ?, ?> tp) {
        try {
            Bullet b = new Bullet();
            if (tp instanceof XSLFTextParagraph) {
                XSLFTextParagraph xp = (XSLFTextParagraph) tp;
                CTTextParagraphProperties own = xp.getXmlObject().getPPr();
                if (own != null && own.isSetBuNone()) {
                    return null;
                }
                if (own != null && own.isSetBuAutoNum()) {
                    b.scheme = AutoNumberingScheme.forOoxmlID(own.getBuAutoNum().getType().intValue());
                    if (own.getBuAutoNum().isSetStartAt()) {
                        b.startAt = own.getBuAutoNum().getStartAt();
                    }
                    if (b.scheme == null) {
                        return null;
                    }
                } else if (own != null && own.isSetBuChar()) {
                    b.character = own.getBuChar().getChar();
                } else if (xp.isBullet()) {
                    b.scheme = xp.getAutoNumberingScheme();
                    Integer st = xp.getAutoNumberingStartAt();
                    if (st != null) {
                        b.startAt = st;
                    }
                    b.character = xp.getBulletCharacter();
                } else {
                    return null;
                }
                b.font = xp.getBulletFont();
                b.size = xp.getBulletFontSize();
                b.color = xp.getBulletFontColor();
            } else {
                BulletStyle bs = tp.getBulletStyle();
                if (bs == null) {
                    return null;
                }
                b.scheme = bs.getAutoNumberingScheme();
                Integer st = bs.getAutoNumberingStartAt();
                if (st != null) {
                    b.startAt = st;
                }
                b.character = bs.getBulletCharacter();
                b.font = bs.getBulletFont();
                b.size = bs.getBulletFontSize();
                b.color = bs.getBulletFontColor();
            }
            b.startAt = Math.max(0, Math.min(32767, b.startAt));
            return b.scheme == null && (b.character == null || b.character.isEmpty()) ? null : b;
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** 글머리 기호 그리기 (첫 줄 기준선에 맞춤) */
    private void bullet(Graphics2D g, TextShape<?, ?> s, Para p, Bullet bs, String bu) {
        AttributedCharacterIterator first = p.str.getIterator();
        first.first();
        Object sz = first.getAttribute(TextAttribute.SIZE);
        float size = sz instanceof Number ? ((Number) sz).floatValue() : 18f;
        Double bsz = bs.size;
        if (bsz != null && bsz > 0) {
            size = (float) (size * bsz / 100);
        } else if (bsz != null && bsz < 0) {
            size = (float) -bsz;
        }
        Paint fg = null;
        try {
            PaintStyle ps = bs.color;
            if (ps != null) {
                fg = new SlidePaint(s).getPaint(g, ps);
            }
        } catch (RuntimeException e) {
            fg = null;
        }
        if (fg == null) {
            Object f = first.getAttribute(TextAttribute.FOREGROUND);
            fg = f instanceof Paint ? (Paint) f : Color.BLACK;
        }
        String typeface = bs.font;
        Object firstFamily = first.getAttribute(TextAttribute.FAMILY);
        String fam;
        String ch = bu;
        if (typeface != null && isSymbolFont(typeface) && !fonts.map(typeface).equalsIgnoreCase(typeface)) {
            ch = symbol(typeface, bu);
            fam = firstFamily == null ? fonts.fallback() : firstFamily.toString();
        } else if (typeface != null && !typeface.isEmpty() && !typeface.startsWith("+")) {
            fam = fonts.map(typeface);
        } else {
            fam = firstFamily == null ? fonts.fallback() : firstFamily.toString();
        }
        if (!font(fam, false, false).canDisplay(ch.codePointAt(0))) {
            fam = fonts.fallback();
        }
        AttributedString a = new AttributedString(ch);
        a.addAttribute(TextAttribute.FAMILY, fam);
        a.addAttribute(TextAttribute.SIZE, size);
        a.addAttribute(TextAttribute.FOREGROUND, fg);
        p.bulletText = a;
        p.bullet = new TextLayout(a.getIterator(), FRC);
    }

    private static boolean isSymbolFont(String t) {
        String s = t.toLowerCase(Locale.ROOT);
        return s.startsWith("wingdings") || s.equals("symbol") || s.startsWith("webdings");
    }

    /** 기호 글꼴(Wingdings·Symbol)의 자주 쓰는 글머리 기호 → 유니코드 */
    static String symbol(String typeface, String s) {
        if (s == null || s.isEmpty()) {
            return "•";
        }
        int c = s.charAt(0);
        if (c >= 0xF000 && c <= 0xF0FF) {
            c -= 0xF000;
        }
        String f = typeface.toLowerCase(Locale.ROOT);
        if (f.equals("symbol")) {
            switch (c) {
                case 0xB7:
                    return "•";
                case 0x2D:
                    return "−";
                case 0xAE:
                    return "→";
                case 0xDE:
                    return "⇒";
                default:
                    return c < 0x80 ? String.valueOf((char) c) : "•";
            }
        }
        switch (c) {
            case 0xA7:
                return "▪";
            case 0xD8:
                return "➢";
            case 0xFC:
                return "✔";
            case 0xFB:
                return "✘";
            case 0x76:
                return "❖";
            case 0x71:
                return "❑";
            case 0x6E:
                return "■";
            case 0x6C:
                return "●";
            case 0x6F:
                return "□";
            case 0xA8:
                return "◻";
            case 0x9F:
                return "•";
            case 0xE0:
                return "➔";
            case 0xE8:
                return "➔";
            case 0xF0:
                return "⇨";
            case 0x77:
                return "⬥";
            case 0x75:
                return "◆";
            default:
                return "•";
        }
    }

    /** 테마의 하이퍼링크 색 */
    private static Paint hyperlinkColor(TextShape<?, ?> s) {
        try {
            if (s.getSheet() instanceof XSLFSheet) {
                CTColor c = ((XSLFSheet) s.getSheet()).getTheme().getCTColor("hlink");
                if (c != null) {
                    if (c.isSetSrgbClr()) {
                        byte[] v = c.getSrgbClr().getVal();
                        return new Color(v[0] & 0xFF, v[1] & 0xFF, v[2] & 0xFF);
                    }
                    if (c.isSetSysClr() && c.getSysClr().isSetLastClr()) {
                        byte[] v = c.getSysClr().getLastClr();
                        return new Color(v[0] & 0xFF, v[1] & 0xFF, v[2] & 0xFF);
                    }
                }
            }
        } catch (RuntimeException e) {
            return null;
        }
        return null;
    }

    // ================================================================== 줄 바꿈 위치

    static boolean isEastAsian(int c) {
        return (c >= 0x1100 && c <= 0x11FF) || (c >= 0x2E80 && c <= 0x9FFF) || (c >= 0xA960 && c <= 0xA97F)
                || (c >= 0xAC00 && c <= 0xD7FF) || (c >= 0xF900 && c <= 0xFAFF) || (c >= 0xFE30 && c <= 0xFE4F)
                || (c >= 0xFF00 && c <= 0xFFEF);
    }

    private static final String NO_START = ")]}>,.!?:;%、。》」』】〕〉"
            + "’”…·・），．！？：；｝っッー";
    private static final String NO_END = "([{<$〈《「『【〔‘“（｛";

    /** 줄을 바꿀 수 있는 위치: 공백 뒤, 동아시아 글자 사이 (금칙 처리), 단어 안 하이픈 뒤 */
    static final class Breaks extends BreakIterator {
        private CharacterIterator text;
        private int[] bounds = new int[] {0};
        private int idx;

        /** 줄 바꿈 가능 위치를 미리 모두 계산 */
        @Override
        public void setText(CharacterIterator t) {
            text = t;
            int begin = t.getBeginIndex();
            int end = t.getEndIndex();
            char[] cs = new char[end - begin];
            int k = 0;
            for (char c = t.first(); c != CharacterIterator.DONE; c = t.next()) {
                cs[k++] = c;
            }
            int[] b = new int[cs.length + 2];
            int n = 0;
            b[n++] = begin;
            for (int i = 1; i < cs.length; i++) {
                char a = cs[i - 1];
                char c = cs[i];
                boolean brk;
                if (Character.isWhitespace(c) && c != '\n') {
                    brk = false;
                } else if (Character.isWhitespace(a) || a == '\n') {
                    brk = a != ' ';
                } else if (isEastAsian(a) || isEastAsian(c)) {
                    brk = NO_START.indexOf(c) < 0 && NO_END.indexOf(a) < 0;
                } else if ((a == '-' || a == '‐' || a == '–') && i >= 2
                        && Character.isLetterOrDigit(cs[i - 2]) && Character.isLetterOrDigit(c)) {
                    brk = true;
                } else {
                    brk = false;
                }
                if (brk) {
                    b[n++] = begin + i;
                }
            }
            if (cs.length > 0) {
                b[n++] = end;
            }
            bounds = Arrays.copyOf(b, n);
            idx = 0;
        }

        @Override
        public CharacterIterator getText() {
            return text;
        }

        @Override
        public int first() {
            idx = 0;
            return bounds[0];
        }

        @Override
        public int last() {
            idx = bounds.length - 1;
            return bounds[idx];
        }

        @Override
        public int next(int n) {
            int r = current();
            for (int i = 0; i < Math.abs(n) && r != DONE; i++) {
                r = n > 0 ? next() : previous();
            }
            return r;
        }

        @Override
        public int next() {
            if (idx >= bounds.length - 1) {
                return DONE;
            }
            return bounds[++idx];
        }

        @Override
        public int previous() {
            if (idx <= 0) {
                return DONE;
            }
            return bounds[--idx];
        }

        /** offset 다음 경계 */
        @Override
        public int following(int offset) {
            for (int i = 0; i < bounds.length; i++) {
                if (bounds[i] > offset) {
                    idx = i;
                    return bounds[i];
                }
            }
            idx = bounds.length - 1;
            return DONE;
        }

        /** offset 이전 경계 */
        @Override
        public int preceding(int offset) {
            for (int i = bounds.length - 1; i >= 0; i--) {
                if (bounds[i] < offset) {
                    idx = i;
                    return bounds[i];
                }
            }
            idx = 0;
            return DONE;
        }

        /** offset이 경계인지 */
        @Override
        public boolean isBoundary(int offset) {
            for (int b : bounds) {
                if (b == offset) {
                    idx = Arrays.binarySearch(bounds, offset);
                    return true;
                }
            }
            following(offset);
            return false;
        }

        @Override
        public int current() {
            return bounds[idx];
        }
    }
}
