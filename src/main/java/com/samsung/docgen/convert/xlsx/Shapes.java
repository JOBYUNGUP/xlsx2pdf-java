package com.samsung.docgen.convert.xlsx;

import java.awt.Color;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import com.samsung.docgen.render.pdf.Canvas;
import com.samsung.docgen.render.pdf.Colors;
import com.samsung.docgen.render.pdf.DocFonts;
import com.samsung.docgen.render.pdf.TextLayout;

/**
 * 엑셀 도형(사각형, 둥근 사각형, 타원, 삼각형, 마름모, 평행사변형, 육각형, 화살표, 선·연결선, 텍스트 상자) 그리기.
 * <p>도형 모양은 미리 정의된 이름(prstGeom prst)으로 저장되며, 자주 쓰는 모양만 직접 그립니다.
 * 모르는 모양은 사각형으로 근사합니다 (README "알려진 한계" 참고).
 * <p>채우기·선 색은 도형 서식(spPr)이 우선이고, 없으면 도형 스타일(style의 fillRef·lnRef·fontRef) 색을 씁니다.
 * 글자는 단락(a:p)·조각(a:r) 단위로 읽어 안쪽 여백(lIns 등)·세로 맞춤을 반영해 그립니다.
 */
/** 도형(사각형, 타원, 화살표, 선, 텍스트 상자) 그리기 */
public final class Shapes {

    /** 단락 (&lt;a:p&gt;…&lt;/a:p&gt; 또는 빈 단락) */
    private static final Pattern PARA = Pattern.compile("<a:p>(.*?)</a:p>|<a:p\\b[^>]*>(.*?)</a:p>|<a:p/>", Pattern.DOTALL);
    /** 글자 조각(a:r), 필드(a:fld, 쪽 번호 등), 줄 바꿈(a:br) */
    private static final Pattern RUN = Pattern.compile("<a:(r|fld)\\b[^>]*>(.*?)</a:\\1>|<a:br\\b[^>]*/?>(?:</a:br>)?",
            Pattern.DOTALL);
    /** 조각 안의 글자 */
    private static final Pattern TEXT = Pattern.compile("<a:t>(.*?)</a:t>|<a:t/>", Pattern.DOTALL);

    private Shapes() {
    }

    /**
     * 도형 하나 그리기.
     *
     * @param it    도형 (XML 포함)
     * @param x     쪽 좌표 사각형 (pt, 인쇄 배율 적용 후)
     * @param scale 인쇄 배율 (선 굵기·글자 크기·여백에 적용)
     */
    static void draw(Canvas g, Context ctx, Drawings.Item it, float x, float top, float w, float h, float scale)
            throws IOException {
        String xml = it.xml;
        String spPr = Dml.block(xml, "xdr:spPr");
        String style = Dml.block(xml, "xdr:style");
        Colors colors = ctx.colors;

        Color fill = Dml.fill(spPr, colors);
        if (fill == null && style != null) {
            String fr = Dml.block(style, "a:fillRef");
            if (fr != null && !"0".equals(Dml.attr(fr, "idx"))) {
                fill = Dml.color(fr, colors);
            }
        }
        if (it.kind == Drawings.Kind.CONNECTOR) {
            fill = null;
        }
        if (fill == Dml.NONE) {
            fill = null;
        }
        Object[] ln = Dml.line(spPr, colors);
        Color stroke = (Color) ln[0];
        float lw = ln[1] == null ? 0.75f : (Float) ln[1];
        if (stroke == null && style != null) {
            String lr = Dml.block(style, "a:lnRef");
            if (lr != null && !"0".equals(Dml.attr(lr, "idx"))) {
                stroke = Colors.mix(Dml.color(lr, colors) == null ? Color.BLACK : Dml.color(lr, colors), Color.BLACK, 0.25f);
            }
        }
        if (stroke == Dml.NONE) {
            stroke = null;
        }
        lw *= scale;

        String prst = "rect";
        Matcher pm = Pattern.compile("<a:prstGeom\\b[^>]*prst=\"([^\"]+)\"").matcher(xml);
        if (pm.find()) {
            prst = pm.group(1);
        }
        geometry(g, ctx, prst, x, top, w, h, fill, stroke, lw, it);

        if (it.kind == Drawings.Kind.SHAPE) {
            String tx = Dml.block(xml, "xdr:txBody");
            if (tx != null && tx.contains("<a:t>")) {
                Color fontColor = null;
                if (style != null) {
                    String fr = Dml.block(style, "a:fontRef");
                    fontColor = Dml.color(fr, colors);
                }
                text(g, ctx, tx, x, top, w, h, scale, fontColor);
            }
        }
    }

    /** 모양 이름에 따라 윤곽을 그림 (fill/stroke가 null이면 그 부분 생략) */
    private static void geometry(Canvas g, Context ctx, String prst, float x, float top, float w, float h, Color fill,
            Color stroke, float lw, Drawings.Item it) throws IOException {
        switch (prst) {
            case "rect":
            case "flowChartProcess":
                if (fill != null) {
                    g.fillRect(x, top, w, h, fill);
                }
                if (stroke != null) {
                    g.strokeRect(x, top, w, h, stroke, lw);
                }
                break;
            case "roundRect":
            case "flowChartAlternateProcess":
                g.roundRect(x, top, w, h, Math.min(w, h) * 0.1667f, fill, stroke, lw);
                break;
            case "ellipse":
            case "flowChartConnector":
                g.ellipse(x, top, w, h, fill, stroke, lw);
                break;
            case "line":
            case "straightConnector1":
            case "bentConnector3":
            case "curvedConnector3":
                Color c = stroke != null ? stroke : Color.BLACK;
                float x1 = it.flipH ? x + w : x;
                float x2 = it.flipH ? x : x + w;
                float y1 = it.flipV ? top + h : top;
                float y2 = it.flipV ? top : top + h;
                g.line(x1, y1, x2, y2, c, Math.max(0.5f, lw), null);
                if (it.xml.contains("<a:tailEnd") && !it.xml.matches("(?s).*<a:tailEnd[^>]*type=\"none\".*")) {
                    arrowHead(g, x1, y1, x2, y2, c, lw);
                }
                if (it.xml.contains("<a:headEnd") && !it.xml.matches("(?s).*<a:headEnd[^>]*type=\"none\".*")) {
                    arrowHead(g, x2, y2, x1, y1, c, lw);
                }
                break;
            case "triangle":
                poly(g, new float[] {x + w / 2, x + w, x}, new float[] {top, top + h, top + h}, fill, stroke, lw);
                break;
            case "rtTriangle":
                poly(g, new float[] {x, x + w, x}, new float[] {top, top + h, top + h}, fill, stroke, lw);
                break;
            case "diamond":
            case "flowChartDecision":
                poly(g, new float[] {x + w / 2, x + w, x + w / 2, x}, new float[] {top, top + h / 2, top + h, top + h / 2},
                        fill, stroke, lw);
                break;
            case "parallelogram":
            case "flowChartInputOutput":
                float o = Math.min(w, h) * 0.25f;
                poly(g, new float[] {x + o, x + w, x + w - o, x}, new float[] {top, top, top + h, top + h}, fill, stroke, lw);
                break;
            case "rightArrow":
                arrowShape(g, x, top, w, h, 0, fill, stroke, lw);
                break;
            case "leftArrow":
                arrowShape(g, x, top, w, h, 180, fill, stroke, lw);
                break;
            case "upArrow":
                arrowShape(g, x, top, w, h, 270, fill, stroke, lw);
                break;
            case "downArrow":
                arrowShape(g, x, top, w, h, 90, fill, stroke, lw);
                break;
            case "hexagon":
                float q = w * 0.25f;
                poly(g, new float[] {x + q, x + w - q, x + w, x + w - q, x + q, x},
                        new float[] {top, top, top + h / 2, top + h, top + h, top + h / 2}, fill, stroke, lw);
                break;
            default:
                ctx.report.warn("도형 모양을 사각형으로 대체: " + prst);
                if (fill != null) {
                    g.fillRect(x, top, w, h, fill);
                }
                if (stroke != null) {
                    g.strokeRect(x, top, w, h, stroke, lw);
                }
        }
    }

    /** 다각형 채우기 + 테두리 */
    private static void poly(Canvas g, float[] xs, float[] ys, Color fill, Color stroke, float lw) throws IOException {
        if (fill != null) {
            g.fillPolygon(xs, ys, fill);
        }
        if (stroke != null) {
            g.polyline(xs, ys, stroke, lw, true);
        }
    }

    /** 블록 화살표 (dir: 0 오른쪽, 180 왼쪽, 90 아래, 270 위) */
    private static void arrowShape(Canvas g, float x, float top, float w, float h, int dir, Color fill, Color stroke,
            float lw) throws IOException {
        float[] xs;
        float[] ys;
        if (dir == 0 || dir == 180) {
            float head = Math.min(w * 0.5f, h);
            float shaft = h * 0.25f;
            float[] px = {0, w - head, w - head, w, w - head, w - head, 0};
            float[] py = {shaft, shaft, 0, h / 2, h, h - shaft, h - shaft};
            xs = new float[7];
            ys = new float[7];
            for (int i = 0; i < 7; i++) {
                xs[i] = dir == 0 ? x + px[i] : x + w - px[i];
                ys[i] = top + py[i];
            }
        } else {
            float head = Math.min(h * 0.5f, w);
            float shaft = w * 0.25f;
            float[] px = {shaft, shaft, 0, w / 2, w, w - shaft, w - shaft};
            float[] py = {0, h - head, h - head, h, h - head, h - head, 0};
            xs = new float[7];
            ys = new float[7];
            for (int i = 0; i < 7; i++) {
                xs[i] = x + px[i];
                ys[i] = dir == 90 ? top + py[i] : top + h - py[i];
            }
        }
        poly(g, xs, ys, fill, stroke, lw);
    }

    /** 선 끝 화살촉 ((x1,y1) → (x2,y2) 방향, 끝점에 삼각형) */
    private static void arrowHead(Canvas g, float x1, float y1, float x2, float y2, Color c, float lw) throws IOException {
        double a = Math.atan2(y2 - y1, x2 - x1);
        float len = Math.max(4, lw * 4);
        float[] xs = {x2, (float) (x2 - len * Math.cos(a - 0.4)), (float) (x2 - len * Math.cos(a + 0.4))};
        float[] ys = {y2, (float) (y2 - len * Math.sin(a - 0.4)), (float) (y2 - len * Math.sin(a + 0.4))};
        g.fillPolygon(xs, ys, c);
    }

    // ------------------------------------------------------------------ 글자

    /** 글자 조각 하나 (br이면 줄 바꿈) */
    private static final class TRun {
        String text;
        TextStyle style;
        boolean br;
    }

    /** 도형 안 글자: 단락별 맞춤, 자동 줄 바꿈, 세로 맞춤(anchor) 반영 */
    private static void text(Canvas g, Context ctx, String tx, float x, float top, float w, float h, float scale,
            Color defaultColor) throws IOException {
        String bodyPr = Dml.block(tx, "a:bodyPr");
        float l = ins(bodyPr, "lIns", 91440) * scale;
        float r = ins(bodyPr, "rIns", 91440) * scale;
        float t = ins(bodyPr, "tIns", 45720) * scale;
        float b = ins(bodyPr, "bIns", 45720) * scale;
        String anchor = bodyPr == null ? null : Dml.attr(bodyPr, "anchor");
        boolean wrap = bodyPr == null || !"none".equals(Dml.attr(bodyPr, "wrap"));
        float innerW = Math.max(1, w - l - r);

        List<List<TextLayout.Line>> paras = new ArrayList<List<TextLayout.Line>>();
        List<String> aligns = new ArrayList<String>();
        float total = 0;
        Matcher pm = PARA.matcher(tx);
        while (pm.find()) {
            String p = pm.group(1) != null ? pm.group(1) : pm.group(2) != null ? pm.group(2) : "";
            String pPr = Dml.block(p, "a:pPr");
            aligns.add(pPr == null ? null : Dml.attr(pPr, "algn"));
            String endPr = Dml.block(p, "a:endParaRPr");
            List<CellValues.Run> runs = new ArrayList<CellValues.Run>();
            Matcher rm = RUN.matcher(p);
            TextStyle last = style(ctx, endPr, defaultColor);
            while (rm.find()) {
                if (rm.group(1) == null) {
                    runs.add(new CellValues.Run("\n", last));
                    continue;
                }
                String body = rm.group(2);
                TextStyle st = style(ctx, Dml.block(body, "a:rPr"), defaultColor);
                StringBuilder sb = new StringBuilder();
                Matcher tm = TEXT.matcher(body);
                while (tm.find()) {
                    if (tm.group(1) != null) {
                        sb.append(Dml.unescape(tm.group(1)));
                    }
                }
                runs.add(new CellValues.Run(sb.toString(), st));
                last = st;
            }
            if (runs.isEmpty()) {
                runs.add(new CellValues.Run(" ", last));
            }
            List<TextLayout.Line> lines = ctx.layout.layout(runs, last, wrap ? innerW / scale : 0, 1f);
            paras.add(lines);
            for (TextLayout.Line line : lines) {
                total += Math.max(line.height(), last.size) * 1.0f * scale;
            }
        }
        float cy = top + t;
        if ("ctr".equals(anchor)) {
            cy = top + (h - total) / 2;
        } else if ("b".equals(anchor)) {
            cy = top + h - b - total;
        }
        g.save();
        g.clip(x, top, w, h);
        for (int i = 0; i < paras.size(); i++) {
            String al = aligns.get(i);
            for (TextLayout.Line line : paras.get(i)) {
                float lw = line.width * scale;
                float lx = "ctr".equals(al) ? x + l + (innerW - lw) / 2 : "r".equals(al) ? x + w - r - lw : x + l;
                float base = cy + line.ascent * scale;
                float px = lx;
                for (TextLayout.Piece piece : line.pieces) {
                    float size = piece.style.size * scale;
                    px += g.text(DocFonts.segments(piece.chain, piece.text), px, base, piece.style, size);
                }
                cy += Math.max(line.height(), 1) * scale;
            }
        }
        g.restore();
    }

    /** 조각 서식(rPr: 크기 sz 1/100pt, 굵게 b, 기울임 i, 색, 글꼴 latin/ea) → 글자 서식 */
    private static TextStyle style(Context ctx, String rPr, Color defaultColor) {
        TextStyle s = ctx.defaultFont.copy();
        s.color = defaultColor != null ? defaultColor : Color.BLACK;
        if (rPr == null) {
            return s;
        }
        String open = rPr.substring(0, rPr.indexOf('>') + 1);
        String sz = Dml.attr(open, "sz");
        if (sz != null) {
            s.size = Integer.parseInt(sz) / 100f;
        }
        s.bold = "1".equals(Dml.attr(open, "b"));
        s.italic = "1".equals(Dml.attr(open, "i"));
        String u = Dml.attr(open, "u");
        s.underline = u == null || "none".equals(u) ? 0 : "dbl".equals(u) ? 2 : 1;
        s.strike = Dml.attr(open, "strike") != null && !"noStrike".equals(Dml.attr(open, "strike"));
        String solid = Dml.block(rPr, "a:solidFill");
        if (solid != null) {
            Color c = Dml.color(solid, ctx.colors);
            if (c != null) {
                s.color = c;
            }
        }
        Matcher ea = Pattern.compile("<a:(ea|latin)\\b[^>]*typeface=\"([^\"+][^\"]*)\"").matcher(rPr);
        if (ea.find()) {
            s.family = ea.group(2);
        }
        return s;
    }

    /** 글상자 안쪽 여백 (EMU → pt, 지정이 없으면 기본값) */
    private static float ins(String bodyPr, String name, int def) {
        String v = bodyPr == null ? null : Dml.attr(bodyPr.substring(0, bodyPr.indexOf('>') + 1), name);
        try {
            return (v == null ? def : Integer.parseInt(v)) / 12700f;
        } catch (NumberFormatException e) {
            return def / 12700f;
        }
    }
}
