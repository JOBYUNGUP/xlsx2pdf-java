package com.samsung.docgen.convert.xlsx;

import java.awt.Color;
import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

import javax.xml.parsers.DocumentBuilder;
import javax.xml.parsers.DocumentBuilderFactory;

import org.apache.poi.xssf.usermodel.XSSFChart;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;
import com.samsung.docgen.render.pdf.Canvas;
import com.samsung.docgen.render.pdf.Colors;
import com.samsung.docgen.render.pdf.DocFonts;

/**
 * 차트 그리기 (차트 XML에 저장된 계산값 사용).
  * <p>차트 XML(chartN.xml)은 POI 경량 스키마에 없는 요소가 많아 DOM으로 직접 읽습니다(DOCTYPE 금지 파서).
  * 값은 차트가 참조하는 시트 셀에서 먼저 읽고, 읽을 수 없으면 XML에 저장된 캐시 값을 씁니다(Excel과 같은 동작).
  * <p>배치 순서: 제목 → 범례 → 그림 영역(축 눈금 글자 폭만큼 안쪽) → 계열 그리기 → 데이터 레이블.
  * 색은 계열 서식(spPr)이 없으면 테마 강조색 1~6을 차례로(7번째부터 어둡게·밝게 변형) 씁니다.
  * Canvas에만 그리므로 PDF 쪽과 pptx/docx(GraphicsCanvas) 모두에 쓰입니다. 세부 배치는 Excel과 조금 다를 수 있습니다.
 * 지원: 세로/가로 막대(묶은·누적·100% 누적), 꺾은선, 영역, 원형, 도넛, 분산형. 3차원 차트는 2차원으로 그림.
 */
public final class ChartPainter {

    /** 차트 글자 기본 색 (Office 기본 차트 스타일의 회색) */
    private static final Color TEXT = new Color(0x59, 0x59, 0x59);
    /** 눈금선 색 */
    private static final Color GRID = new Color(0xD9, 0xD9, 0xD9);

    private final Context ctx;
    /** 차트 기본 글자 서식 (차트마다 txPr에서 정함) */
    private TextStyle base;

    /** @param ctx 변환 문맥 (색 해석, 글꼴, 셀 값 읽기) */
    public ChartPainter(Context ctx) {
        this.ctx = ctx;
    }

    // ------------------------------------------------------------------ 모델

    /** 계열 하나: 이름, 항목·값(분산형은 x값도), 서식, 데이터 레이블 표시 여부 */
    private static final class Series {
        String name;
        List<String> cats = new ArrayList<String>();
        List<Double> vals = new ArrayList<Double>();
        List<Double> xs = new ArrayList<Double>();
        String format;
        Color fill;
        Color line;
        Float lineWidth;
        boolean noFill;
        boolean noLine;
        boolean marker = true;
        boolean smooth;
        Color[] pointColors;
        boolean showVal;
        boolean showPct;
        boolean showCat;
    }

    /** 같은 종류의 계열 묶음 (barChart, lineChart … 요소 하나) */
    private static final class Group {
        String type; // bar, line, area, pie, doughnut, scatter
        boolean horizontal;
        String grouping = "clustered";
        int gapWidth = 150;
        int overlap;
        boolean varyColors;
        int firstSliceAngle;
        int holeSize = 50;
        boolean showVal;
        boolean showPct;
        boolean showCat;
        final List<Series> series = new ArrayList<Series>();
    }

    /** 값 축 설정 (삭제, 눈금선, 최소·최대·주 단위, 거꾸로, 제목) */
    private static final class Axis {
        boolean deleted;
        boolean gridlines;
        String format;
        Double min;
        Double max;
        Double majorUnit;
        boolean reverse;
        String title;
    }

    // ------------------------------------------------------------------ 그리기

    /** 엑셀 시트의 차트 그리기 (x, top, w, h: 쪽 좌표 사각형, scale: 인쇄 배율) */
    public void draw(Canvas g, XSSFChart chart, float x, float top, float w, float h, float scale) throws IOException {
        draw(g, chart.getPackagePart(), x, top, w, h, scale);
    }

    /** 차트 부분(chartN.xml)을 그림 (xlsx·pptx 공통) */
    public void draw(Canvas g, org.apache.poi.openxml4j.opc.PackagePart part, float x, float top, float w, float h,
            float scale) throws IOException {
        Document doc;
        try (InputStream in = part.getInputStream()) {
            doc = parse(in);
        }
        Element space = doc.getDocumentElement();
        Element ch = child(space, "chart");
        if (ch == null) {
            return;
        }
        Element styleTitle = styleTitle(part);
        Colors colors = ctx.colors;
        TextStyle def = new TextStyle();
        def.family = ctx.defaultFont.family;
        def.size = 10;
        def.color = Color.BLACK;
        base = styleFrom(child(space, "txPr"), def);

        // 차트 영역
        Element spPr = child(space, "spPr");
        Color bg = fill(spPr);
        Color border = lineColor(spPr);
        boolean rounded = true;
        Element rc = child(space, "roundedCorners");
        if (rc != null && "0".equals(rc.getAttribute("val"))) {
            rounded = false;
        }
        Color areaFill = bg == null ? Color.WHITE : bg == Dml.NONE ? null : bg;
        Color areaLine = border == null ? GRID : border == Dml.NONE ? null : border;
        if (rounded) {
            g.roundRect(x, top, w, h, 6 * scale, areaFill, areaLine, 0.75f * scale);
        } else {
            if (areaFill != null) {
                g.fillRect(x, top, w, h, areaFill);
            }
            if (areaLine != null) {
                g.strokeRect(x, top, w, h, areaLine, 0.75f * scale);
            }
        }

        Element plot = child(ch, "plotArea");
        if (plot == null) {
            return;
        }
        List<Group> groups = new ArrayList<Group>();
        int seriesIndex = 0;
        for (Element e : children(plot)) {
            String n = e.getLocalName();
            if (!n.endsWith("Chart")) {
                continue;
            }
            Group gr = group(e, n);
            if (gr == null) {
                ctx.report.warn("지원하지 않는 차트 종류: " + n);
                continue;
            }
            for (Series s : gr.series) {
                if (s.fill == null && !s.noFill) {
                    s.fill = seriesColor(seriesIndex);
                }
                if (s.line == null && !s.noLine && (gr.type.equals("line") || gr.type.equals("scatter"))) {
                    s.line = seriesColor(seriesIndex);
                }
                seriesIndex++;
            }
            groups.add(gr);
        }
        if (groups.isEmpty()) {
            return;
        }

        float pad = 7 * scale;
        float cx = x + pad;
        float cy = top + pad;
        float cw = w - 2 * pad;
        float chh = h - 2 * pad;

        // 제목
        String title = title(ch, groups);
        if (title != null && !title.isEmpty()) {
            TextStyle tdef = base.copy();
            tdef.size = base.size * 1.8f;
            tdef.bold = true;
            if (styleTitle != null) {
                // Office 2013 이후 차트: 차트 스타일 부분(cs:title)의 글자 서식이 기본값
                Element d = child(styleTitle, "defRPr");
                if (d != null && d.hasAttribute("sz")) {
                    Double sz = dbl(d.getAttribute("sz"));
                    if (sz != null && sz > 0 && sz < 40000) {
                        tdef.size = (float) (sz / 100);
                    }
                }
                if (d != null && d.hasAttribute("b")) {
                    tdef.bold = "1".equals(d.getAttribute("b")) || "true".equals(d.getAttribute("b"));
                }
                Element fr = child(styleTitle, "fontRef");
                Color fc = fr == null ? null : elementColor(fr);
                if (fc != null && fc != Dml.NONE) {
                    tdef.color = fc;
                }
            }
            TextStyle ts = styleFrom(child(ch, "title"), tdef);
            float size = ts.size * scale;
            float tw = textWidth(title, ts) * scale;
            text(g, title, ts, cx + (cw - tw) / 2, cy + size, scale);
            cy += size * 1.6f;
            chh -= size * 1.6f;
        }

        // 범례
        Element legend = child(ch, "legend");
        boolean pieLike = groups.get(0).type.equals("pie") || groups.get(0).type.equals("doughnut");
        if (legend != null) {
            Element pos = child(legend, "legendPos");
            String p = pos == null ? "r" : pos.getAttribute("val");
            TextStyle ls = styleFrom(legend, base);
            List<String> labels = new ArrayList<String>();
            List<Color> marks = new ArrayList<Color>();
            List<Boolean> lineMarks = new ArrayList<Boolean>();
            if (pieLike || (groups.size() == 1 && groups.get(0).varyColors && groups.get(0).series.size() == 1)) {
                Series s = groups.get(0).series.isEmpty() ? null : groups.get(0).series.get(0);
                if (s != null) {
                    for (int i = 0; i < s.cats.size(); i++) {
                        labels.add(s.cats.get(i));
                        marks.add(pointColor(s, i, true));
                        lineMarks.add(false);
                    }
                }
            } else {
                for (Group gr : groups) {
                    for (Series s : gr.series) {
                        labels.add(s.name == null ? "계열" + (labels.size() + 1) : s.name);
                        marks.add(gr.type.equals("line") || gr.type.equals("scatter") ? s.line : s.fill);
                        lineMarks.add(gr.type.equals("line") || gr.type.equals("scatter"));
                    }
                }
            }
            float size = ls.size * scale;
            float box = size * 0.75f;
            if (p.equals("b") || p.equals("t")) {
                float total = 0;
                for (String l : labels) {
                    total += box + size * 0.4f + textWidth(l, ls) * scale + size;
                }
                float lx = cx + Math.max(0, (cw - total) / 2);
                float ly = p.equals("b") ? cy + chh - size * 1.2f : cy;
                for (int i = 0; i < labels.size(); i++) {
                    legendMark(g, lx, ly + size * 0.15f, box, marks.get(i), lineMarks.get(i), scale);
                    lx += box + size * 0.4f;
                    lx += text(g, labels.get(i), ls, lx, ly + size * 0.85f, scale) + size;
                }
                if (p.equals("b")) {
                    chh -= size * 2f;
                } else {
                    cy += size * 2f;
                    chh -= size * 2f;
                }
            } else {
                float maxW = 0;
                for (String l : labels) {
                    maxW = Math.max(maxW, textWidth(l, ls) * scale);
                }
                float lw = box + size * 0.4f + maxW;
                float lx = p.equals("l") ? cx : cx + cw - lw;
                float lh = labels.size() * size * 1.5f;
                float ly = cy + (chh - lh) / 2;
                for (int i = 0; i < labels.size(); i++) {
                    legendMark(g, lx, ly + size * 0.15f, box, marks.get(i), lineMarks.get(i), scale);
                    text(g, labels.get(i), ls, lx + box + size * 0.4f, ly + size * 0.85f, scale);
                    ly += size * 1.5f;
                }
                if (p.equals("l")) {
                    cx += lw + size;
                }
                cw -= lw + size;
            }
        }

        if (pieLike) {
            pie(g, groups.get(0), cx, cy, cw, chh, scale);
            return;
        }
        axes(g, plot, groups, cx, cy, cw, chh, scale);
    }

    // ------------------------------------------------------------------ 원형

    /** 원형·도넛 (첫 조각 각도, 구멍 크기, 조각별 색, 값/백분율/항목 레이블) */
    private void pie(Canvas g, Group gr, float x, float top, float w, float h, float scale) throws IOException {
        if (gr.series.isEmpty()) {
            return;
        }
        Series s = gr.series.get(0);
        double total = 0;
        for (Double v : s.vals) {
            if (v != null && v > 0) {
                total += v;
            }
        }
        if (total <= 0) {
            return;
        }
        float r = Math.min(w, h) / 2 * 0.9f;
        float cx = x + w / 2;
        float cy = top + h / 2;
        float inner = gr.type.equals("doughnut") ? gr.holeSize / 100f : 0;
        double angle = gr.firstSliceAngle;
        TextStyle ls = labelStyle();
        for (int i = 0; i < s.vals.size(); i++) {
            Double v = s.vals.get(i);
            if (v == null || v <= 0) {
                continue;
            }
            double sweep = v / total * 360;
            g.pieSlice(cx, cy, r, angle, sweep, pointColor(s, i, gr.varyColors), Color.WHITE, 0.75f * scale, inner);
            if (s.showVal || s.showPct || s.showCat || gr.showVal || gr.showPct || gr.showCat) {
                StringBuilder lb = new StringBuilder();
                if ((s.showCat || gr.showCat) && i < s.cats.size()) {
                    lb.append(s.cats.get(i));
                }
                if (s.showVal || gr.showVal) {
                    lb.append(lb.length() > 0 ? "; " : "").append(fmt(v, s.format));
                }
                if (s.showPct || gr.showPct) {
                    lb.append(lb.length() > 0 ? "; " : "").append(Math.round(v / total * 100)).append('%');
                }
                double mid = Math.toRadians(angle + sweep / 2);
                float lr = r * (inner > 0 ? (1 + inner) / 2 : 0.65f);
                float lx = (float) (cx + lr * Math.sin(mid));
                float ly = (float) (cy - lr * Math.cos(mid));
                float tw = textWidth(lb.toString(), ls) * scale;
                text(g, lb.toString(), ls, lx - tw / 2, ly + ls.size * scale * 0.35f, scale);
            }
            angle += sweep;
        }
    }

    // ------------------------------------------------------------------ 축 차트

    /**
     * 축이 있는 차트: 값 범위 계산(누적이면 합계, 100% 누적이면 0~100%) → 보기 좋은 눈금 → 축·눈금선·눈금 글자 →
     * 그룹별 막대/꺾은선/영역/분산형 그리기 → 축 제목.
     */
    private void axes(Canvas g, Element plot, List<Group> groups, float x, float top, float w, float h, float scale)
            throws IOException {
        Axis valAx = axis(first(plot, "valAx"));
        Axis catAx = axis(first(plot, "catAx") != null ? first(plot, "catAx") : first(plot, "dateAx"));
        boolean scatter = groups.get(0).type.equals("scatter");
        Axis xValAx = null;
        if (scatter) {
            List<Element> vals = all(plot, "valAx");
            xValAx = axis(vals.isEmpty() ? null : vals.get(0));
            valAx = axis(vals.size() > 1 ? vals.get(1) : null);
        }
        boolean horizontal = groups.get(0).horizontal;

        // 값 범위
        double vmin = Double.MAX_VALUE;
        double vmax = -Double.MAX_VALUE;
        int catCount = 0;
        List<String> cats = new ArrayList<String>();
        String valFormat = null;
        for (Group gr : groups) {
            boolean stacked = gr.grouping.equals("stacked") || gr.grouping.equals("percentStacked");
            int n = 0;
            for (Series s : gr.series) {
                n = Math.max(n, s.vals.size());
                if (s.cats.size() > cats.size()) {
                    cats = s.cats;
                }
                if (valFormat == null) {
                    valFormat = s.format;
                }
            }
            catCount = Math.max(catCount, n);
            if (gr.grouping.equals("percentStacked")) {
                vmin = Math.min(vmin, 0);
                vmax = Math.max(vmax, 1);
                valFormat = "0%";
                continue;
            }
            for (int i = 0; i < n; i++) {
                double pos = 0;
                double neg = 0;
                for (Series s : gr.series) {
                    Double v = i < s.vals.size() ? s.vals.get(i) : null;
                    if (v == null) {
                        continue;
                    }
                    if (stacked) {
                        if (v >= 0) {
                            pos += v;
                        } else {
                            neg += v;
                        }
                    } else {
                        vmin = Math.min(vmin, v);
                        vmax = Math.max(vmax, v);
                    }
                }
                if (stacked) {
                    vmin = Math.min(vmin, neg);
                    vmax = Math.max(vmax, pos);
                }
            }
        }
        if (vmin == Double.MAX_VALUE) {
            vmin = 0;
            vmax = 1;
        }
        boolean hasBars = false;
        for (Group gr : groups) {
            hasBars |= gr.type.equals("bar") || gr.type.equals("area");
        }
        if (hasBars || vmin > 0 && vmin < vmax * 0.83) {
            vmin = Math.min(0, vmin);
        }
        double[] scaleV = niceScale(vmin, vmax, valAx);
        double lo = scaleV[0];
        double hi = scaleV[1];
        double step = scaleV[2];
        if (valAx.format != null && !"General".equalsIgnoreCase(valAx.format)) {
            valFormat = valAx.format;
        }

        double xlo = 0;
        double xhi = 1;
        double xstep = 1;
        if (scatter) {
            double a = Double.MAX_VALUE;
            double b = -Double.MAX_VALUE;
            for (Series s : groups.get(0).series) {
                for (Double v : s.xs) {
                    if (v != null) {
                        a = Math.min(a, v);
                        b = Math.max(b, v);
                    }
                }
            }
            if (a == Double.MAX_VALUE) {
                a = 0;
                b = 1;
            }
            double[] sx = niceScale(Math.min(0, a), b, xValAx);
            xlo = sx[0];
            xhi = sx[1];
            xstep = sx[2];
        }

        Element valEl = scatter ? (all(plot, "valAx").size() > 1 ? all(plot, "valAx").get(1) : null) : first(plot, "valAx");
        TextStyle ls = styleFrom(child(valEl, "txPr"), labelStyle());
        float fs = ls.size * scale;
        // 축 제목
        Element catEl = first(plot, "catAx") != null ? first(plot, "catAx") : first(plot, "dateAx");
        if (scatter) {
            catEl = all(plot, "valAx").isEmpty() ? null : all(plot, "valAx").get(0);
        }
        String vTitle = axisTitle(valEl);
        String cTitle = axisTitle(catEl);
        TextStyle ats = base.copy();
        ats.bold = true;
        float afs = ats.size * scale;
        if (vTitle != null) {
            String vt = vTitle;
            Element ve = valEl;
            TextStyle vs = styleFrom(child(ve, "title"), ats);
            float tw = textWidth(vt, vs) * scale;
            float cx0 = horizontal ? x + (w - tw) / 2 : x + afs * 0.9f;
            if (horizontal) {
                text(g, vt, vs, cx0, top + h - afs * 0.3f, scale);
                h -= afs * 1.5f;
            } else {
                g.save();
                g.rotate(x + afs * 0.6f, top + h / 2, 90);
                text(g, vt, vs, x + afs * 0.6f - tw / 2, top + h / 2 + afs * 0.35f, scale);
                g.restore();
                x += afs * 1.5f;
                w -= afs * 1.5f;
            }
        }
        if (cTitle != null) {
            TextStyle cs = styleFrom(child(catEl, "title"), ats);
            float tw = textWidth(cTitle, cs) * scale;
            if (!horizontal) {
                text(g, cTitle, cs, x + (w - tw) / 2, top + h - afs * 0.3f, scale);
                h -= afs * 1.5f;
            } else {
                g.save();
                g.rotate(x + afs * 0.6f, top + h / 2, 90);
                text(g, cTitle, cs, x + afs * 0.6f - tw / 2, top + h / 2 + afs * 0.35f, scale);
                g.restore();
                x += afs * 1.5f;
                w -= afs * 1.5f;
            }
        }

        // 축 레이블 공간
        float valLabelW = 0;
        List<String> valLabels = new ArrayList<String>();
        for (double v = lo; v <= hi + step / 1e6; v += step) {
            String s = fmt(v, valFormat);
            valLabels.add(s);
            valLabelW = Math.max(valLabelW, textWidth(s, ls) * scale);
        }
        float catLabelW = 0;
        for (String c : cats) {
            catLabelW = Math.max(catLabelW, textWidth(c, ls) * scale);
        }
        float px;
        float pw;
        float pt = top + fs * 0.6f;
        float ph;
        if (!horizontal) {
            px = x + (valAx.deleted ? 0 : valLabelW + fs * 0.6f);
            pw = x + w - px - fs * 0.5f;
            ph = top + h - pt - (catAx.deleted && !scatter ? 0 : fs * 1.8f);
        } else {
            px = x + (catAx.deleted ? 0 : Math.min(w * 0.35f, catLabelW + fs * 0.6f));
            pw = x + w - px - fs * 0.5f;
            ph = top + h - pt - (valAx.deleted ? 0 : fs * 1.8f);
        }
        if (pw <= 5 || ph <= 5) {
            return;
        }

        // 눈금선과 값 축 레이블
        int k = 0;
        for (double v = lo; v <= hi + step / 1e6; v += step, k++) {
            float f = (float) ((v - lo) / (hi - lo));
            String label = k < valLabels.size() ? valLabels.get(k) : fmt(v, valFormat);
            float tw = textWidth(label, ls) * scale;
            if (!horizontal) {
                float yy = pt + ph - f * ph;
                if (valAx.gridlines) {
                    g.line(px, yy, px + pw, yy, GRID, 0.75f * scale, null);
                }
                if (!valAx.deleted) {
                    text(g, label, ls, px - tw - fs * 0.4f, yy + fs * 0.35f, scale);
                }
            } else {
                float xx = px + f * pw;
                if (valAx.gridlines) {
                    g.line(xx, pt, xx, pt + ph, GRID, 0.75f * scale, null);
                }
                if (!valAx.deleted) {
                    text(g, label, ls, xx - tw / 2, pt + ph + fs * 1.3f, scale);
                }
            }
        }
        // 기준선 (0 또는 최소값)
        double base = lo <= 0 && hi >= 0 ? 0 : lo;
        float bf = (float) ((base - lo) / (hi - lo));
        if (!horizontal) {
            g.line(px, pt + ph - bf * ph, px + pw, pt + ph - bf * ph, GRID, 0.75f * scale, null);
        } else {
            g.line(px + bf * pw, pt, px + bf * pw, pt + ph, GRID, 0.75f * scale, null);
        }

        if (scatter) {
            for (double v = xlo; v <= xhi + xstep / 1e6; v += xstep) {
                float f = (float) ((v - xlo) / (xhi - xlo));
                String label = fmt(v, null);
                float tw = textWidth(label, ls) * scale;
                text(g, label, ls, px + f * pw - tw / 2, pt + ph + fs * 1.3f, scale);
            }
        } else if (catCount > 0 && !catAx.deleted) {
            // 항목 레이블 (겹치면 건너뜀)
            float slot = (horizontal ? ph : pw) / catCount;
            int skip = 1;
            if (!horizontal) {
                while (skip < catCount && catLabelW + fs * 0.5f > slot * skip) {
                    skip++;
                }
            } else {
                while (skip < catCount && fs * 1.1f > slot * skip) {
                    skip++;
                }
            }
            for (int i = 0; i < catCount; i += skip) {
                String c = i < cats.size() ? cats.get(i) : String.valueOf(i + 1);
                float tw = textWidth(c, ls) * scale;
                if (!horizontal) {
                    float cxm = px + slot * (i + 0.5f);
                    text(g, c, ls, cxm - tw / 2, pt + ph + fs * 1.3f, scale);
                } else {
                    int idx = catAx.reverse ? i : catCount - 1 - i;
                    float cym = pt + slot * (idx + 0.5f);
                    text(g, c, ls, px - tw - fs * 0.4f, cym + fs * 0.35f, scale);
                }
            }
        }

        // 계열
        for (Group gr : groups) {
            if (gr.type.equals("bar")) {
                bars(g, gr, catCount, lo, hi, px, pt, pw, ph, scale, catAx.reverse);
            } else if (gr.type.equals("line") || gr.type.equals("area")) {
                lines(g, gr, catCount, lo, hi, px, pt, pw, ph, scale);
            } else if (gr.type.equals("scatter")) {
                scatter(g, gr, lo, hi, xlo, xhi, px, pt, pw, ph, scale);
            }
        }
    }

    /** 막대 (간격 너비 gapWidth, 겹치기 overlap, 묶은/누적/100% 누적, 가로 막대) */
    private void bars(Canvas g, Group gr, int n, double lo, double hi, float px, float pt, float pw, float ph,
            float scale, boolean reverse) throws IOException {
        if (n == 0 || gr.series.isEmpty()) {
            return;
        }
        boolean stacked = !gr.grouping.equals("clustered") && !gr.grouping.equals("standard");
        boolean pct = gr.grouping.equals("percentStacked");
        int sc = stacked ? 1 : gr.series.size();
        float slot = (gr.horizontal ? ph : pw) / n;
        float gap = gr.gapWidth / 100f;
        float overlap = stacked ? 1 : gr.overlap / 100f;
        // 막대 폭: slot = bw * (sc - (sc-1)*overlap) + bw * gap
        float bw = slot / (sc - (sc - 1) * overlap + gap);
        double range = hi - lo;
        double base = lo <= 0 && hi >= 0 ? 0 : lo;
        TextStyle ls = labelStyle();
        for (int i = 0; i < n; i++) {
            double pos = 0;
            double neg = 0;
            double total = 0;
            if (pct) {
                for (Series s : gr.series) {
                    Double v = i < s.vals.size() ? s.vals.get(i) : null;
                    total += v == null ? 0 : Math.abs(v);
                }
            }
            for (int si = 0; si < gr.series.size(); si++) {
                Series s = gr.series.get(si);
                Double v0 = i < s.vals.size() ? s.vals.get(i) : null;
                if (v0 == null) {
                    continue;
                }
                double v = pct ? (total == 0 ? 0 : v0 / total) : v0;
                double from;
                double to;
                if (stacked) {
                    if (v >= 0) {
                        from = pos;
                        pos += v;
                        to = pos;
                    } else {
                        from = neg;
                        neg += v;
                        to = neg;
                    }
                } else {
                    from = base;
                    to = v;
                }
                float f1 = (float) ((Math.max(lo, Math.min(hi, from)) - lo) / range);
                float f2 = (float) ((Math.max(lo, Math.min(hi, to)) - lo) / range);
                int slotIdx = stacked ? 0 : si;
                float offset = slot * i + bw * gap / 2 + slotIdx * bw * (1 - overlap);
                Color c = pointColor(s, i, gr.varyColors && gr.series.size() == 1);
                if (!gr.horizontal) {
                    float bx = px + offset;
                    float y1 = pt + ph - Math.max(f1, f2) * ph;
                    float y2 = pt + ph - Math.min(f1, f2) * ph;
                    g.fillRect(bx, y1, bw, y2 - y1, c);
                    if (s.line != null && !s.noLine) {
                        g.strokeRect(bx, y1, bw, y2 - y1, s.line, 0.75f * scale);
                    }
                    if (s.showVal || gr.showVal) {
                        String lb = fmt(v0, s.format);
                        float tw = textWidth(lb, ls) * scale;
                        text(g, lb, ls, bx + (bw - tw) / 2, stacked ? (y1 + y2) / 2 + 3 * scale : y1 - 2 * scale, scale);
                    }
                } else {
                    int ii = reverse ? i : n - 1 - i;
                    float off = slot * ii + bw * gap / 2 + (sc - 1 - slotIdx) * bw * (1 - overlap);
                    float by = pt + off;
                    float x1 = px + Math.min(f1, f2) * pw;
                    float x2 = px + Math.max(f1, f2) * pw;
                    g.fillRect(x1, by, x2 - x1, bw, c);
                    if (s.line != null && !s.noLine) {
                        g.strokeRect(x1, by, x2 - x1, bw, s.line, 0.75f * scale);
                    }
                    if (s.showVal || gr.showVal) {
                        String lb = fmt(v0, s.format);
                        text(g, lb, ls, x2 + 2 * scale, by + bw / 2 + 3 * scale, scale);
                    }
                }
            }
        }
    }

    /** 꺾은선·영역 (누적, 부드러운 선, 표식) */
    private void lines(Canvas g, Group gr, int n, double lo, double hi, float px, float pt, float pw, float ph,
            float scale) throws IOException {
        if (n == 0) {
            return;
        }
        boolean stacked = gr.grouping.equals("stacked") || gr.grouping.equals("percentStacked");
        boolean pct = gr.grouping.equals("percentStacked");
        boolean area = gr.type.equals("area");
        float slot = pw / n;
        double[] cum = new double[n];
        double[] totals = new double[n];
        if (pct) {
            for (Series s : gr.series) {
                for (int i = 0; i < n && i < s.vals.size(); i++) {
                    totals[i] += s.vals.get(i) == null ? 0 : Math.abs(s.vals.get(i));
                }
            }
        }
        TextStyle ls = labelStyle();
        for (Series s : gr.series) {
            List<float[]> pts = new ArrayList<float[]>();
            float[] baseY = new float[n];
            for (int i = 0; i < n; i++) {
                Double v0 = i < s.vals.size() ? s.vals.get(i) : null;
                double prev = cum[i];
                baseY[i] = (float) (pt + ph - (Math.max(lo, Math.min(hi, stacked ? prev : Math.max(lo, 0))) - lo) / (hi - lo) * ph);
                if (v0 == null) {
                    pts.add(null);
                    continue;
                }
                double v = pct ? (totals[i] == 0 ? 0 : v0 / totals[i]) : v0;
                if (stacked) {
                    cum[i] += v;
                    v = cum[i];
                }
                float xx = area ? px + (n == 1 ? pw / 2 : pw * i / (n - 1)) : px + slot * (i + 0.5f);
                float yy = (float) (pt + ph - (Math.max(lo, Math.min(hi, v)) - lo) / (hi - lo) * ph);
                pts.add(new float[] {xx, yy});
                if (s.showVal || gr.showVal) {
                    String lb = fmt(v0, s.format);
                    float tw = textWidth(lb, ls) * scale;
                    text(g, lb, ls, xx - tw / 2, yy - 4 * scale, scale);
                }
            }
            if (area) {
                List<Float> xs = new ArrayList<Float>();
                List<Float> ys = new ArrayList<Float>();
                for (int i = 0; i < n; i++) {
                    float[] p = pts.get(i);
                    if (p != null) {
                        xs.add(p[0]);
                        ys.add(p[1]);
                    }
                }
                for (int i = n - 1; i >= 0; i--) {
                    float[] p = pts.get(i);
                    if (p != null) {
                        xs.add(p[0]);
                        ys.add(baseY[i]);
                    }
                }
                g.fillPolygon(toArray(xs), toArray(ys), s.fill);
                continue;
            }
            Color c = s.line != null ? s.line : s.fill;
            float lw = (s.lineWidth == null ? 2.25f : s.lineWidth) * scale;
            List<Float> xs = new ArrayList<Float>();
            List<Float> ys = new ArrayList<Float>();
            for (float[] p : pts) {
                if (p == null) {
                    if (xs.size() > 1 && !s.noLine) {
                        stroke(g, xs, ys, c, lw, s.smooth);
                    }
                    xs.clear();
                    ys.clear();
                    continue;
                }
                xs.add(p[0]);
                ys.add(p[1]);
            }
            if (xs.size() > 1 && !s.noLine) {
                stroke(g, xs, ys, c, lw, s.smooth);
            }
            if (s.marker) {
                float mr = 2.5f * scale;
                for (float[] p : pts) {
                    if (p != null) {
                        g.ellipse(p[0] - mr, p[1] - mr, mr * 2, mr * 2, c, Color.WHITE, 0.5f * scale);
                    }
                }
            }
        }
    }

    /** 점들을 잇는 선 (smooth면 곡선) */
    private static void stroke(Canvas g, List<Float> xs, List<Float> ys, Color c, float lw, boolean smooth)
            throws IOException {
        if (smooth) {
            g.curve(toArray(xs), toArray(ys), c, lw);
        } else {
            g.polyline(toArray(xs), toArray(ys), c, lw, false);
        }
    }

    /** 분산형 (x값·y값 모두 수치 축) */
    private void scatter(Canvas g, Group gr, double lo, double hi, double xlo, double xhi, float px, float pt,
            float pw, float ph, float scale) throws IOException {
        for (Series s : gr.series) {
            List<Float> xs = new ArrayList<Float>();
            List<Float> ys = new ArrayList<Float>();
            for (int i = 0; i < s.vals.size(); i++) {
                Double v = s.vals.get(i);
                Double xv = i < s.xs.size() ? s.xs.get(i) : Double.valueOf(i + 1);
                if (v == null || xv == null) {
                    continue;
                }
                xs.add((float) (px + (xv - xlo) / (xhi - xlo) * pw));
                ys.add((float) (pt + ph - (v - lo) / (hi - lo) * ph));
            }
            Color c = s.line != null ? s.line : s.fill;
            if (!s.noLine && s.lineWidth != null && xs.size() > 1) {
                g.polyline(toArray(xs), toArray(ys), c, s.lineWidth * scale, false);
            }
            float mr = 2.5f * scale;
            for (int i = 0; i < xs.size(); i++) {
                g.ellipse(xs.get(i) - mr, ys.get(i) - mr, mr * 2, mr * 2, c, null, 0);
            }
        }
    }

    // ------------------------------------------------------------------ 읽기

    /** 차트 종류 요소 하나 → 그룹 (계열 이름·항목·값·서식·레이블 설정 읽기) */
    private Group group(Element e, String n) {
        Group g = new Group();
        if (n.equals("barChart") || n.equals("bar3DChart")) {
            g.type = "bar";
            Element dir = child(e, "barDir");
            g.horizontal = dir != null && "bar".equals(dir.getAttribute("val"));
            Element gw = child(e, "gapWidth");
            if (gw != null) {
                g.gapWidth = intVal(gw, 150);
            }
            Element ov = child(e, "overlap");
            if (ov != null) {
                g.overlap = intVal(ov, 0);
            }
        } else if (n.equals("lineChart") || n.equals("line3DChart")) {
            g.type = "line";
            g.grouping = "standard";
        } else if (n.equals("areaChart") || n.equals("area3DChart")) {
            g.type = "area";
            g.grouping = "standard";
        } else if (n.equals("pieChart") || n.equals("pie3DChart") || n.equals("ofPieChart")) {
            g.type = "pie";
            g.varyColors = true;
        } else if (n.equals("doughnutChart")) {
            g.type = "doughnut";
            g.varyColors = true;
            Element hs = child(e, "holeSize");
            if (hs != null) {
                g.holeSize = intVal(hs, 50);
            }
        } else if (n.equals("scatterChart")) {
            g.type = "scatter";
        } else {
            return null;
        }
        Element grouping = child(e, "grouping");
        if (grouping != null) {
            g.grouping = grouping.getAttribute("val");
        }
        Element vary = child(e, "varyColors");
        if (vary != null) {
            g.varyColors = !"0".equals(vary.getAttribute("val")) && !"false".equals(vary.getAttribute("val"));
        }
        Element fsa = child(e, "firstSliceAng");
        if (fsa != null) {
            g.firstSliceAngle = intVal(fsa, 0);
        }
        Element dl = child(e, "dLbls");
        if (dl != null) {
            g.showVal = flag(dl, "showVal");
            g.showPct = flag(dl, "showPercent");
            g.showCat = flag(dl, "showCatName");
        }
        boolean defaultMarker = true;
        Element mk = child(e, "marker");
        if (mk != null && "0".equals(mk.getAttribute("val"))) {
            defaultMarker = false;
        }
        for (Element se : children(e)) {
            if (!se.getLocalName().equals("ser")) {
                continue;
            }
            Series s = new Series();
            Element tx = child(se, "tx");
            if (tx != null) {
                List<String> v = strings(tx);
                s.name = v.isEmpty() ? null : v.get(0);
            }
            Element cat = child(se, "cat");
            if (cat == null) {
                cat = child(se, "xVal");
            }
            if (cat != null) {
                s.cats = strings(cat);
            }
            Element val = child(se, "val");
            if (val == null) {
                val = child(se, "yVal");
            }
            if (val != null) {
                s.vals = numbers(val);
                Element fc = descendant(val, "formatCode");
                s.format = fc == null ? null : fc.getTextContent();
            }
            Element xv = child(se, "xVal");
            if (xv != null) {
                s.xs = numbers(xv);
            }
            Element sp = child(se, "spPr");
            Color f = fill(sp);
            if (f == Dml.NONE) {
                s.noFill = true;
            } else {
                s.fill = f;
            }
            Color l = lineColor(sp);
            if (l == Dml.NONE) {
                s.noLine = true;
            } else {
                s.line = l;
            }
            s.lineWidth = lineWidth(sp);
            Element smk = child(se, "marker");
            s.marker = defaultMarker && g.type.equals("line");
            if (smk != null) {
                Element sym = child(smk, "symbol");
                s.marker = sym == null || !"none".equals(sym.getAttribute("val"));
            }
            if (g.type.equals("scatter")) {
                s.marker = true;
            }
            Element sm = child(se, "smooth");
            s.smooth = sm != null && !"0".equals(sm.getAttribute("val")) && !"false".equals(sm.getAttribute("val"));
            Element sdl = child(se, "dLbls");
            if (sdl != null) {
                s.showVal = flag(sdl, "showVal");
                s.showPct = flag(sdl, "showPercent");
                s.showCat = flag(sdl, "showCatName");
            }
            // 데이터 요소별 색
            List<Element> dpts = new ArrayList<Element>();
            for (Element d : children(se)) {
                if (d.getLocalName().equals("dPt")) {
                    dpts.add(d);
                }
            }
            if (!dpts.isEmpty()) {
                s.pointColors = new Color[Math.max(s.vals.size(), 1)];
                for (Element d : dpts) {
                    Element idx = child(d, "idx");
                    int i = idx == null ? -1 : intVal(idx, -1);
                    Color c = fill(child(d, "spPr"));
                    if (i >= 0 && i < s.pointColors.length && c != null && c != Dml.NONE) {
                        s.pointColors[i] = c;
                    }
                }
            }
            g.series.add(s);
        }
        return g;
    }

    /** 값 축 요소 → 설정 */
    private Axis axis(Element e) {
        Axis a = new Axis();
        if (e == null) {
            a.deleted = true;
            return a;
        }
        Element d = child(e, "delete");
        a.deleted = d != null && ("1".equals(d.getAttribute("val")) || "true".equals(d.getAttribute("val")));
        a.gridlines = child(e, "majorGridlines") != null;
        Element nf = child(e, "numFmt");
        if (nf != null && !"1".equals(nf.getAttribute("sourceLinked"))) {
            a.format = nf.getAttribute("formatCode");
        }
        Element sc = child(e, "scaling");
        if (sc != null) {
            Element mn = child(sc, "min");
            Element mx = child(sc, "max");
            Element or = child(sc, "orientation");
            a.min = mn == null ? null : dbl(mn.getAttribute("val"));
            a.max = mx == null ? null : dbl(mx.getAttribute("val"));
            a.reverse = or != null && "maxMin".equals(or.getAttribute("val"));
        }
        Element mu = child(e, "majorUnit");
        if (mu != null) {
            a.majorUnit = dbl(mu.getAttribute("val"));
        }
        return a;
    }

    /** 차트 제목 (글자가 없고 자동 제목이면 계열이 하나일 때 계열 이름) */
    private String title(Element ch, List<Group> groups) {
        Element t = child(ch, "title");
        Element atd = child(ch, "autoTitleDeleted");
        boolean autoDeleted = atd != null && ("1".equals(atd.getAttribute("val")) || "true".equals(atd.getAttribute("val")));
        int seriesCount = 0;
        String only = null;
        for (Group g : groups) {
            for (Series s : g.series) {
                seriesCount++;
                only = s.name;
            }
        }
        if (t != null) {
            Element tx = child(t, "tx");
            if (tx != null) {
                StringBuilder sb = new StringBuilder();
                Element rich = child(tx, "rich");
                if (rich != null) {
                    for (Element p : children(rich)) {
                        if (!p.getLocalName().equals("p")) {
                            continue;
                        }
                        if (sb.length() > 0) {
                            sb.append(' ');
                        }
                        NodeList ts = p.getElementsByTagNameNS("*", "t");
                        for (int i = 0; i < ts.getLength(); i++) {
                            sb.append(ts.item(i).getTextContent());
                        }
                    }
                    return sb.toString();
                }
                List<String> v = strings(tx);
                return v.isEmpty() ? null : v.get(0);
            }
            return seriesCount == 1 && only != null ? only : "차트 제목";
        }
        if (!autoDeleted && seriesCount == 1 && only != null) {
            return only;
        }
        return null;
    }

    /** 축 제목 글자 */
    private String axisTitle(Element ax) {
        Element t = child(ax, "title");
        if (t == null) {
            return null;
        }
        Element tx = child(t, "tx");
        if (tx == null) {
            return null;
        }
        StringBuilder sb = new StringBuilder();
        NodeList ts = tx.getElementsByTagNameNS("*", "t");
        for (int i = 0; i < ts.getLength(); i++) {
            sb.append(ts.item(i).getTextContent());
        }
        if (sb.length() == 0) {
            List<String> v = strings(tx);
            return v.isEmpty() ? null : v.get(0);
        }
        return sb.toString();
    }

    /** txPr의 글자 서식(크기·굵게·색)을 기본 서식에 덮어씀 */
    private TextStyle styleFrom(Element holder, TextStyle def) {
        TextStyle s = def.copy();
        if (holder == null) {
            return s;
        }
        Element rpr = descendant(holder, "defRPr");
        Element r = descendant(holder, "rPr");
        for (Element e : new Element[] {rpr, r}) {
            if (e == null) {
                continue;
            }
            if (e.hasAttribute("sz")) {
                s.size = Integer.parseInt(e.getAttribute("sz")) / 100f;
            }
            if (e.hasAttribute("b")) {
                s.bold = "1".equals(e.getAttribute("b"));
            }
            Element sf = child(e, "solidFill");
            if (sf != null) {
                Color c = elementColor(sf);
                if (c != null) {
                    s.color = c;
                }
            }
        }
        return s;
    }

    // ------------------------------------------------------------------ 도우미

    /** 눈금·레이블 글자 서식 */
    private TextStyle labelStyle() {
        return base.copy();
    }

    /** i번째 계열 기본 색 (강조색 1~6, 7번째부터는 한 바퀴마다 어둡게·밝게 번갈아 변형) */
    private Color seriesColor(int i) {
        Color base = Dml.accent(i % 6, ctx.colors);
        int cycle = i / 6;
        if (cycle == 0) {
            return base;
        }
        return cycle % 2 == 1 ? Colors.mix(base, Color.BLACK, 0.4f) : Colors.mix(base, Color.WHITE, 0.4f);
    }

    /** 점(항목)별 색 (요소마다 다른 색 varyColors, 직접 지정 dPt) */
    private Color pointColor(Series s, int i, boolean vary) {
        if (s.pointColors != null && i < s.pointColors.length && s.pointColors[i] != null) {
            return s.pointColors[i];
        }
        if (vary) {
            return seriesColor(i);
        }
        return s.fill != null ? s.fill : seriesColor(0);
    }

    /** 범례 표식 (꺾은선은 짧은 선, 그 밖은 사각형) */
    private void legendMark(Canvas g, float x, float top, float size, Color c, boolean line, float scale)
            throws IOException {
        if (c == null) {
            return;
        }
        if (line) {
            g.line(x, top + size / 2, x + size, top + size / 2, c, 2 * scale, null);
        } else {
            g.fillRect(x, top, size, size, c);
        }
    }

    /** 글자 폭 (pt, 배율 전) */
    private float textWidth(String s, TextStyle st) {
        return ctx.layout.width(s, st, 1f);
    }

    /** 글자 그리기, 그린 폭을 돌려줌 */
    private float text(Canvas g, String s, TextStyle st, float x, float baseline, float scale) throws IOException {
        if (s == null || s.isEmpty()) {
            return 0;
        }
        DocFonts.Font[] chain = ctx.layout.chain(st);
        return g.text(DocFonts.segments(chain, s), x, baseline, st, st.size * scale);
    }

    /** 값 → 표시 문자열 (계열·축의 표시 형식, 없으면 일반) */
    private String fmt(double v, String format) {
        String f = format == null || format.isEmpty() ? "General" : format;
        String s = ctx.values.formatNumber(v, 0, f);
        if ("General".equals(f) && s.length() > 12) {
            String g = CellValues.fitGeneral(v, 11);
            return g == null ? s : g;
        }
        return s;
    }

    /** 차트 스타일 부분(style1.xml)의 cs:title. 없거나 읽을 수 없으면 null */
    private static Element styleTitle(org.apache.poi.openxml4j.opc.PackagePart part) {
        try {
            for (org.apache.poi.openxml4j.opc.PackageRelationship r : part.getRelationshipsByType(
                    "http://schemas.microsoft.com/office/2011/relationships/chartStyle")) {
                org.apache.poi.openxml4j.opc.PackagePart sp = part.getRelatedPart(r);
                if (sp == null || sp.getSize() > 2_000_000) {
                    continue;
                }
                try (InputStream in = sp.getInputStream()) {
                    Element t = child(parse(in).getDocumentElement(), "title");
                    if (t != null) {
                        return t;
                    }
                }
            }
        } catch (IOException | RuntimeException | org.apache.poi.openxml4j.exceptions.InvalidFormatException e) {
            return null;
        }
        return null;
    }

    /**
     * 축 범위와 눈금 간격: 대략 5칸이 되도록 1·2·5×10^n 단위로 정하고, 값 범위에 5% 여유를 둔 뒤 눈금 단위로 내림·올림.
     * 축에 최소·최대·주 단위가 지정되어 있으면 그 값을 씀. 반환 {최소, 최대, 간격}
     */
    private static double[] niceScale(double min, double max, Axis ax) {
        if (ax != null && ax.min != null) {
            min = ax.min;
        }
        if (ax != null && ax.max != null) {
            max = ax.max;
        }
        if (max <= min) {
            max = min + 1;
        }
        double range = max - min;
        double rough = range / 5;
        double mag = Math.pow(10, Math.floor(Math.log10(rough)));
        double norm = rough / mag;
        double step = (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 5 ? 5 : 10) * mag;
        if (ax != null && ax.majorUnit != null && ax.majorUnit > 0) {
            step = ax.majorUnit;
        }
        // Excel·PowerPoint 자동 범위: 값 범위의 5%만큼 여유를 둔 뒤 눈금 단위로 올림
        // (최대값 5, 눈금 1 → 6. PowerPoint 결과로 확인)
        double lo = ax != null && ax.min != null ? min
                : Math.floor((min < 0 ? min - range * 0.05 : min) / step) * step;
        double hi = ax != null && ax.max != null ? max
                : Math.ceil((max > 0 ? max + range * 0.05 : max) / step - 1e-9) * step;
        if (hi <= lo) {
            hi = lo + step;
        }
        if ((hi - lo) / step > 50) {
            step = (hi - lo) / 10;
        }
        return new double[] {lo, hi, step};
    }

    /** 서식의 채우기 색 (없으면 null, 채우기 없음이면 Dml.NONE) */
    private Color fill(Element spPr) {
        if (spPr == null) {
            return null;
        }
        for (Element e : children(spPr)) {
            String n = e.getLocalName();
            if (n.equals("noFill")) {
                return Dml.NONE;
            }
            if (n.equals("solidFill") || n.equals("gradFill") || n.equals("pattFill")) {
                Element c = n.equals("solidFill") ? e : descendantColorHolder(e);
                return c == null ? null : elementColor(c);
            }
        }
        return null;
    }

    /** 서식의 선 색 */
    private Color lineColor(Element spPr) {
        Element ln = spPr == null ? null : child(spPr, "ln");
        if (ln == null) {
            return null;
        }
        if (child(ln, "noFill") != null) {
            return Dml.NONE;
        }
        Element sf = child(ln, "solidFill");
        return sf == null ? null : elementColor(sf);
    }

    /** 서식의 선 굵기 (pt) */
    private static Float lineWidth(Element spPr) {
        Element ln = spPr == null ? null : child(spPr, "ln");
        if (ln == null || !ln.hasAttribute("w")) {
            return null;
        }
        try {
            return Integer.parseInt(ln.getAttribute("w")) / 12700f;
        } catch (NumberFormatException e) {
            return null;
        }
    }

    /** 색을 담은 요소 (그라데이션이면 첫 정지점) */
    private Element descendantColorHolder(Element e) {
        Element gs = descendant(e, "gs");
        return gs != null ? gs : e;
    }

    /** 색 요소를 감싼 요소 → 색 */
    private Color elementColor(Element holder) {
        for (Element c : children(holder)) {
            String n = c.getLocalName();
            if (n.endsWith("Clr")) {
                StringBuilder sb = new StringBuilder("<a:").append(n);
                for (String a : new String[] {"val", "lastClr"}) {
                    if (c.hasAttribute(a)) {
                        sb.append(' ').append(a).append("=\"").append(c.getAttribute(a)).append('"');
                    }
                }
                sb.append('>');
                for (Element m : children(c)) {
                    sb.append("<a:").append(m.getLocalName()).append(" val=\"").append(m.getAttribute("val")).append("\"/>");
                }
                sb.append("</a:").append(n).append('>');
                return Dml.color(sb.toString(), ctx.colors);
            }
        }
        return null;
    }

    /** 항목 이름 목록 (시트 셀 → 없으면 strCache/numCache) */
    private List<String> strings(Element ref) {
        List<String> out = new ArrayList<String>();
        List<Object> live = resolve(ref, true);
        if (live != null) {
            for (Object o : live) {
                out.add(o == null ? "" : o.toString());
            }
            return out;
        }
        Element cache = descendant(ref, "strCache");
        if (cache == null) {
            cache = descendant(ref, "numCache");
        }
        if (cache == null) {
            cache = descendant(ref, "strLit");
        }
        if (cache == null) {
            cache = descendant(ref, "numLit");
        }
        if (cache == null) {
            Element v = child(ref, "v");
            if (v != null) {
                out.add(v.getTextContent());
            }
            return out;
        }
        Element cnt = child(cache, "ptCount");
        int n = cnt == null ? 0 : intVal(cnt, 0);
        String fc = null;
        Element f = child(cache, "formatCode");
        if (f != null) {
            fc = f.getTextContent();
        }
        String[] arr = new String[Math.min(n, 100000)];
        for (Element pt : children(cache)) {
            if (!pt.getLocalName().equals("pt")) {
                continue;
            }
            int idx = intAttr(pt, "idx");
            Element v = child(pt, "v");
            if (idx >= 0 && idx < arr.length && v != null) {
                arr[idx] = v.getTextContent();
            }
        }
        for (String s : arr) {
            out.add(s == null ? "" : s);
        }
        if (fc != null && !"General".equalsIgnoreCase(fc)) {
            // 날짜 등 숫자 항목은 원래 형식을 유지하지 않고 그대로 표시
            return out;
        }
        return out;
    }

    /** 값 목록 (시트 셀 → 없으면 numCache, 빈 값은 null) */
    private List<Double> numbers(Element ref) {
        List<Double> out = new ArrayList<Double>();
        List<Object> live = resolve(ref, false);
        if (live != null) {
            for (Object o : live) {
                out.add(o instanceof Double ? (Double) o : null);
            }
            return out;
        }
        Element cache = descendant(ref, "numCache");
        if (cache == null) {
            cache = descendant(ref, "numLit");
        }
        if (cache == null) {
            return out;
        }
        Element cnt = child(cache, "ptCount");
        int n = cnt == null ? 0 : Math.min(intVal(cnt, 0), 100000);
        Double[] arr = new Double[n];
        for (Element pt : children(cache)) {
            if (!pt.getLocalName().equals("pt")) {
                continue;
            }
            int idx = intAttr(pt, "idx");
            Element v = child(pt, "v");
            if (idx >= 0 && idx < n && v != null) {
                arr[idx] = dbl(v.getTextContent());
            }
        }
        for (Double d : arr) {
            out.add(d);
        }
        return out;
    }

    /**
     * 참조(c:f)를 통합 문서에서 직접 읽음 (Excel도 열 때 시트 값으로 다시 그림).
     * 읽을 수 없으면 null → 차트 XML에 저장된 값 사용
     */
    private List<Object> resolve(Element holder, boolean asText) {
        Element f = descendant(holder, "f");
        if (f == null) {
            return null;
        }
        String formula = f.getTextContent().trim();
        if (formula.startsWith("(") && formula.endsWith(")")) {
            formula = formula.substring(1, formula.length() - 1);
        }
        List<Object> out = new ArrayList<Object>();
        try {
            for (String part : formula.split(",(?=(?:[^']*'[^']*')*[^']*$)")) {
                org.apache.poi.ss.util.AreaReference area = new org.apache.poi.ss.util.AreaReference(part.trim(),
                        org.apache.poi.ss.SpreadsheetVersion.EXCEL2007);
                org.apache.poi.ss.util.CellReference first = area.getFirstCell();
                String sheetName = first.getSheetName();
                org.apache.poi.xssf.usermodel.XSSFSheet sheet = sheetName == null ? null : ctx.wb.getSheet(sheetName);
                if (sheet == null) {
                    return null;
                }
                org.apache.poi.ss.util.CellReference[] cells = area.getAllReferencedCells();
                if (cells.length > 100000) {
                    return null;
                }
                for (org.apache.poi.ss.util.CellReference cr : cells) {
                    org.apache.poi.xssf.usermodel.XSSFRow row = sheet.getRow(cr.getRow());
                    org.apache.poi.xssf.usermodel.XSSFCell cell = row == null ? null : row.getCell(cr.getCol());
                    Double d = asText ? null : ctx.values.numericValue(cell);
                    if (d != null) {
                        out.add(d);
                    } else {
                        CellValues.Content c = ctx.values.content(cell);
                        out.add(c.kind == CellValues.Kind.EMPTY ? null : c.text());
                    }
                }
            }
        } catch (RuntimeException e) {
            return null;
        }
        return out;
    }

    /** 수치 항목(날짜 등)을 항목 축 표시 형식으로 */
    private String fmtCat(Double v, Element ref) {
        Element fc = descendant(ref, "formatCode");
        return fmt(v, fc == null ? null : fc.getTextContent());
    }

    /** dLbls 안 표시 설정(showVal 등)이 켜져 있는지 */
    private static boolean flag(Element dl, String name) {
        Element e = child(dl, name);
        return e != null && ("1".equals(e.getAttribute("val")) || "true".equals(e.getAttribute("val")));
    }

    /** 숫자 문자열 → Double (틀리면 null) */
    private static Double dbl(String s) {
        try {
            return s == null || s.isEmpty() ? null : Double.valueOf(s.trim());
        } catch (NumberFormatException e) {
            return null;
        }
    }

    /** 요소의 val 속성 정수 */
    private static int intVal(Element e, int def) {
        return intAttr(e, "val", def);
    }

    /** 속성 정수 (없거나 틀리면 -1, "%"는 무시) */
    private static int intAttr(Element e, String name) {
        return intAttr(e, name, -1);
    }

    private static int intAttr(Element e, String name, int def) {
        try {
            String v = e.getAttribute(name);
            return v == null || v.isEmpty() ? def : Integer.parseInt(v.replace("%", "").trim());
        } catch (NumberFormatException ex) {
            return def;
        }
    }

    /** Float 목록 → 배열 */
    private static float[] toArray(List<Float> l) {
        float[] a = new float[l.size()];
        for (int i = 0; i < a.length; i++) {
            a[i] = l.get(i);
        }
        return a;
    }

    /** 이름(접두어 무시)이 같은 첫 자식 요소 */
    public static Element child(Element e, String local) {
        if (e == null) {
            return null;
        }
        for (Node n = e.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (n instanceof Element && local.equals(n.getLocalName())) {
                return (Element) n;
            }
        }
        return null;
    }

    /** 자식 요소 목록 */
    public static List<Element> children(Element e) {
        List<Element> out = new ArrayList<Element>();
        if (e == null) {
            return out;
        }
        for (Node n = e.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (n instanceof Element) {
                out.add((Element) n);
            }
        }
        return out;
    }

    /** 이름이 같은 첫 자식 요소 */
    private static Element first(Element e, String local) {
        return child(e, local);
    }

    /** 이름이 같은 모든 자식 요소 */
    private static List<Element> all(Element e, String local) {
        List<Element> out = new ArrayList<Element>();
        for (Element c : children(e)) {
            if (local.equals(c.getLocalName())) {
                out.add(c);
            }
        }
        return out;
    }

    /** 이름이 같은 첫 자손 요소 (깊이 우선) */
    public static Element descendant(Element e, String local) {
        if (e == null) {
            return null;
        }
        NodeList l = e.getElementsByTagNameNS("*", local);
        return l.getLength() == 0 ? null : (Element) l.item(0);
    }

    /** 안전한 XML 파싱 (DOCTYPE 금지, 외부 개체·XInclude 끔) */
    public static Document parse(InputStream in) throws IOException {
        try {
            DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
            f.setNamespaceAware(true);
            f.setFeature("http://javax.xml.XMLConstants/feature/secure-processing", true);
            f.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true);
            f.setFeature("http://xml.org/sax/features/external-general-entities", false);
            f.setFeature("http://xml.org/sax/features/external-parameter-entities", false);
            f.setXIncludeAware(false);
            f.setExpandEntityReferences(false);
            DocumentBuilder b = f.newDocumentBuilder();
            b.setErrorHandler(null);
            return b.parse(in);
        } catch (Exception e) {
            throw new IOException("차트 XML을 읽을 수 없음", e);
        }
    }

    /** 로캘과 무관한 소문자 */
    static String lower(String s) {
        return s.toLowerCase(Locale.ROOT);
    }
}
