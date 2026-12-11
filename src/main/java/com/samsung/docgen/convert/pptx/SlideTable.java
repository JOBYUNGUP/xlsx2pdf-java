package com.samsung.docgen.convert.pptx;

import java.awt.BasicStroke;
import java.awt.Graphics2D;
import java.awt.Paint;
import java.awt.geom.Line2D;
import java.awt.geom.Rectangle2D;

import org.apache.poi.sl.draw.DrawFactory;
import org.apache.poi.sl.draw.DrawPaint;
import org.apache.poi.sl.draw.DrawTextShape;
import org.apache.poi.sl.usermodel.PaintStyle;
import org.apache.poi.sl.usermodel.StrokeStyle;
import org.apache.poi.sl.usermodel.TableCell.BorderEdge;
import org.apache.poi.xslf.usermodel.XSLFColor;
import org.apache.poi.xslf.usermodel.XSLFSheet;

import org.apache.poi.xslf.usermodel.XSLFTable;
import org.apache.poi.xslf.usermodel.XSLFTableCell;
import org.apache.poi.xslf.usermodel.XSLFTableStyle;
import org.openxmlformats.schemas.drawingml.x2006.main.CTLineProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTable;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTablePartStyle;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableStyle;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableStyleTextStyle;
import com.samsung.docgen.render.pdf.VectorGraphics2D;

/**
 * 표 배치: 셀 위치·행 높이를 PowerPoint처럼 계산합니다.
 *
 * POI는 행 사이에 1pt씩 더하고 POI 글자 배치로 행 높이를 재므로 직접 계산합니다.
 * 행 높이 = max(지정 높이, 셀 글자 높이). 표 스타일의 글자 서식(머리글 행 굵게·흰색 등)도 여기서 셀에 연결합니다.
 */
final class SlideTable {

    private SlideTable() {
    }

    /** 표 그리기: 채우기 → 테두리(셀 지정 > 표 스타일) → 글자 */
    static void draw(Graphics2D g, XSLFTable t, SlideText text) {
        int[] rc = layout(g, t, text);
        if (rc == null) {
            return;
        }
        int rows = rc[0];
        int cols = rc[1];
        DrawPaint dp = DrawFactory.getInstance(g).getPaint(t);
        for (int r = 0; r < rows; r++) {
            for (int c = 0; c < cols; c++) {
                XSLFTableCell tc = t.getCell(r, c);
                if (tc == null || tc.isMerged()) {
                    continue;
                }
                try {
                    PaintStyle ps = tc.getFillStyle() == null ? null : tc.getFillStyle().getPaint();
                    Paint p = ps == null ? null : dp.getPaint(g, ps);
                    if (p != null) {
                        g.setPaint(p);
                        g.fill(tc.getAnchor());
                    }
                } catch (RuntimeException e) {
                    // 채우기 생략
                }
            }
        }
        CTTableStyle st = style(t);
        CTTableProperties pr = t.getCTTable().getTblPr();
        boolean firstRow = pr != null && pr.isSetFirstRow() && pr.getFirstRow();
        boolean lastRow = pr != null && pr.isSetLastRow() && pr.getLastRow();
        boolean firstCol = pr != null && pr.isSetFirstCol() && pr.getFirstCol();
        boolean lastCol = pr != null && pr.isSetLastCol() && pr.getLastCol();
        // 가로 선: 행 경계 i, 열 c
        for (int i = 0; i <= rows; i++) {
            for (int c = 0; c < cols; c++) {
                XSLFTableCell above = i > 0 ? t.getCell(i - 1, c) : null;
                XSLFTableCell below = i < rows ? t.getCell(i, c) : null;
                if (below != null && i > 0 && below.isMerged() && vMerge(below)) {
                    continue;   // 세로로 합친 셀 내부
                }
                XSLFTableCell ref = below != null ? below : above;
                if (ref == null) {
                    continue;
                }
                Rectangle2D a = ref.getAnchor();
                double y = below != null ? a.getY() : a.getMaxY();
                double x0 = a.getX();
                double x1 = x0 + cellWidth(t, c);
                Object own = ownEdge(below, BorderEdge.top, above, BorderEdge.bottom);
                CTLineProperties ls = null;
                if (own == null && st != null) {
                    if (firstRow && i == 1) {
                        ls = edge(st.getFirstRow(), "bottom");
                    } else if (firstRow && i == 0) {
                        ls = edge(st.getFirstRow(), "top");
                    }
                    if (ls == null && lastRow && i == rows - 1) {
                        ls = edge(st.getLastRow(), "top");
                    } else if (ls == null && lastRow && i == rows) {
                        ls = edge(st.getLastRow(), "bottom");
                    }
                    if (ls == null) {
                        ls = edge(st.getWholeTbl(), i == 0 ? "top" : i == rows ? "bottom" : "insideH");
                    }
                }
                line(g, t, dp, own, ls, x0, y, x1, y);
            }
        }
        // 세로 선: 열 경계 j, 행 r
        for (int j = 0; j <= cols; j++) {
            for (int r = 0; r < rows; r++) {
                XSLFTableCell left = j > 0 ? t.getCell(r, j - 1) : null;
                XSLFTableCell right = j < cols ? t.getCell(r, j) : null;
                if (right != null && j > 0 && right.isMerged() && hMerge(right)) {
                    continue;   // 가로로 합친 셀 내부
                }
                XSLFTableCell ref = right != null ? right : left;
                if (ref == null) {
                    continue;
                }
                Rectangle2D a = ref.getAnchor();
                double x = right != null ? a.getX() : a.getMaxX();
                double y0 = a.getY();
                double y1 = y0 + rowHeight(t, r, ref);
                Object own = ownEdge(right, BorderEdge.left, left, BorderEdge.right);
                CTLineProperties ls = null;
                if (own == null && st != null) {
                    if (firstCol && j == 1) {
                        ls = edge(st.getFirstCol(), "right");
                    } else if (firstCol && j == 0) {
                        ls = edge(st.getFirstCol(), "left");
                    }
                    if (ls == null && lastCol && j == cols - 1) {
                        ls = edge(st.getLastCol(), "left");
                    } else if (ls == null && lastCol && j == cols) {
                        ls = edge(st.getLastCol(), "right");
                    }
                    if (ls == null) {
                        ls = edge(st.getWholeTbl(), j == 0 ? "left" : j == cols ? "right" : "insideV");
                    }
                }
                line(g, t, dp, own, ls, x, y0, x, y1);
            }
        }
        // 글자
        DrawFactory df = DrawFactory.getInstance(g);
        for (int r = 0; r < rows; r++) {
            for (int c = 0; c < cols; c++) {
                XSLFTableCell tc = t.getCell(r, c);
                if (tc != null && !tc.isMerged()) {
                    String base = g instanceof VectorGraphics2D ? ((VectorGraphics2D) g).locator : null;
                    if (base != null && base.startsWith("pptx:")) {
                        // 표 도형 위치 + 행·칸 (HTML data-loc)
                        ((VectorGraphics2D) g).setLocator(base + "/row[" + (r + 1) + "]/cell[" + (c + 1) + "]");
                    }
                    try {
                        DrawTextShape d = df.getDrawable(tc);
                        d.drawContent(g);
                    } finally {
                        if (base != null) {
                            ((VectorGraphics2D) g).setLocator(base);
                        }
                    }
                }
            }
        }
    }

    private static boolean vMerge(XSLFTableCell c) {
        org.openxmlformats.schemas.drawingml.x2006.main.CTTableCell x =
                (org.openxmlformats.schemas.drawingml.x2006.main.CTTableCell) c.getXmlObject();
        return x.isSetVMerge() && x.getVMerge();
    }

    private static boolean hMerge(XSLFTableCell c) {
        org.openxmlformats.schemas.drawingml.x2006.main.CTTableCell x =
                (org.openxmlformats.schemas.drawingml.x2006.main.CTTableCell) c.getXmlObject();
        return x.isSetHMerge() && x.getHMerge();
    }

    private static double cellWidth(XSLFTable t, int c) {
        return t.getColumnWidth(c);
    }

    /** 행 높이 (배치된 셀 위치에서 읽음) */
    private static double rowHeight(XSLFTable t, int r, XSLFTableCell ref) {
        // 행 높이는 배치 결과(셀 위치)에서: 같은 행의 한 칸짜리 셀
        for (int c = 0; c < t.getNumberOfColumns(); c++) {
            XSLFTableCell tc = t.getCell(r, c);
            if (tc != null && !tc.isMerged() && tc.getRowSpan() == 1) {
                return tc.getAnchor().getHeight();
            }
        }
        return ref.getAnchor().getHeight();
    }

    /** 셀에 직접 지정된 테두리 */
    private static Object ownEdge(XSLFTableCell a, BorderEdge ea, XSLFTableCell b, BorderEdge eb) {
        try {
            StrokeStyle s = a == null ? null : a.getBorderStyle(ea);
            if (s == null && b != null) {
                s = b.getBorderStyle(eb);
            }
            return s;
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** 표 스타일 부분의 테두리 선 (a:tcStyle/a:tcBdr/a:{which}/a:ln). 경량 스키마에 없는 형식은 XPath로 읽음 */
    private static CTLineProperties edge(CTTablePartStyle part, String which) {
        if (part == null) {
            return null;
        }
        try {
            org.apache.xmlbeans.XmlObject r = SlidePaint.first(part, "./a:tcStyle/a:tcBdr/a:" + which + "/a:ln");
            return r instanceof CTLineProperties ? (CTLineProperties) r : null;
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** 셀 테두리 한 변 (선 서식이 없거나 채우기 없음이면 그리지 않음) */
    private static void line(Graphics2D g, XSLFTable t, DrawPaint dp, Object own, CTLineProperties ls,
            double x0, double y0, double x1, double y1) {
        Paint p = null;
        double w = 0;
        try {
            if (own instanceof StrokeStyle) {
                StrokeStyle s = (StrokeStyle) own;
                p = s.getPaint() == null ? null : dp.getPaint(g, s.getPaint());
                w = s.getLineWidth();
            } else if (ls != null) {
                CTLineProperties ln = ls;
                if (ln.isSetNoFill() || !ln.isSetSolidFill()) {
                    return;
                }
                XSLFSheet sheet = t.getSheet();
                XSLFColor c = new XSLFColor(ln.getSolidFill(), sheet.getTheme(), null, sheet);
                if (c.getColor() == null) {
                    return;
                }
                p = dp.getPaint(g, DrawPaint.createSolidPaint(c.getColorStyle()));
                w = ln.isSetW() ? ln.getW() / 12700.0 : 0.75;
            }
        } catch (RuntimeException e) {
            return;
        }
        if (p == null || w <= 0) {
            return;
        }
        g.setPaint(p);
        g.setStroke(new BasicStroke((float) Math.min(w, 100), BasicStroke.CAP_SQUARE, BasicStroke.JOIN_MITER));
        g.draw(new Line2D.Double(x0, y0, x1, y1));
    }

    /** 표 배치: 셀 글자 높이에 맞춰 행 높이를 늘리고 셀 위치를 정함 (PowerPoint처럼 지정 높이보다 작아지지 않음) */
    static int[] layout(Graphics2D g, XSLFTable t, SlideText text) {
        int rows = t.getNumberOfRows();
        int cols = t.getNumberOfColumns();
        if (rows <= 0 || cols <= 0 || rows > 10000 || cols > 1000) {
            return null;
        }
        double[] cw = new double[cols];
        double[] rh = new double[rows];
        for (int c = 0; c < cols; c++) {
            cw[c] = Math.max(0, t.getColumnWidth(c));
        }
        for (int r = 0; r < rows; r++) {
            rh[r] = Math.max(0, t.getRowHeight(r));
        }
        CTTableStyle style = style(t);
        // 1. 셀 글자 서식 연결, 한 칸짜리 셀의 글자 높이로 행 높이 결정
        for (int r = 0; r < rows; r++) {
            for (int c = 0; c < cols; c++) {
                XSLFTableCell tc = t.getCell(r, c);
                if (tc == null) {
                    continue;
                }
                text.setCellStyle(tc, textStyle(t, style, r, c));
                if (tc.isMerged() || tc.getRowSpan() != 1) {
                    continue;
                }
                double w = span(cw, c, tc.getGridSpan());
                rh[r] = Math.max(rh[r], text.height(g, tc, w));
            }
        }
        // 2. 여러 행을 합친 셀: 부족하면 마지막 행을 늘림
        for (int r = 0; r < rows; r++) {
            for (int c = 0; c < cols; c++) {
                XSLFTableCell tc = t.getCell(r, c);
                if (tc == null || tc.isMerged() || tc.getRowSpan() <= 1) {
                    continue;
                }
                int rs = Math.min(tc.getRowSpan(), rows - r);
                double need = text.height(g, tc, span(cw, c, tc.getGridSpan()));
                double have = span(rh, r, rs);
                if (need > have) {
                    rh[r + rs - 1] += need - have;
                }
            }
        }
        // 3. 위치
        Rectangle2D a = t.getAnchor();
        double y = a.getY();
        for (int r = 0; r < rows; r++) {
            double x = a.getX();
            for (int c = 0; c < cols; c++) {
                XSLFTableCell tc = t.getCell(r, c);
                if (tc != null) {
                    double w = tc.isMerged() ? cw[c] : span(cw, c, tc.getGridSpan());
                    double h = tc.isMerged() ? rh[r] : span(rh, r, Math.min(Math.max(1, tc.getRowSpan()), rows - r));
                    tc.setAnchor(new Rectangle2D.Double(x, y, w, h));
                }
                x += cw[c];
            }
            y += rh[r];
        }
        return new int[] {rows, cols};
    }

    /** v[from]부터 n개 합 */
    private static double span(double[] v, int from, int n) {
        double s = 0;
        for (int i = from; i < Math.min(v.length, from + Math.max(1, n)); i++) {
            s += v[i];
        }
        return s;
    }

    /** 표에 지정된 표 스타일 (없으면 null) */
    private static CTTableStyle style(XSLFTable t) {
        try {
            CTTable ct = t.getCTTable();
            if (!ct.isSetTblPr() || !ct.getTblPr().isSetTableStyleId()) {
                return null;
            }
            String id = ct.getTblPr().getTableStyleId();
            for (XSLFTableStyle s : t.getSheet().getSlideShow().getTableStyles().getStyles()) {
                if (id.equals(s.getStyleId())) {
                    return s.getXmlObject();
                }
            }
        } catch (RuntimeException e) {
            return null;
        }
        return null;
    }

    /** 셀 위치에 맞는 표 스타일 글자 서식 (POI XSLFTableCell의 규칙과 같음) */
    private static CTTableStyleTextStyle textStyle(XSLFTable t, CTTableStyle st, int row, int col) {
        if (st == null) {
            return null;
        }
        CTTableProperties pr = t.getCTTable().getTblPr();
        boolean bandRow = pr.isSetBandRow() && pr.getBandRow();
        boolean firstRow = pr.isSetFirstRow() && pr.getFirstRow();
        boolean lastRow = pr.isSetLastRow() && pr.getLastRow();
        boolean bandCol = pr.isSetBandCol() && pr.getBandCol();
        boolean firstCol = pr.isSetFirstCol() && pr.getFirstCol();
        boolean lastCol = pr.isSetLastCol() && pr.getLastCol();
        CTTablePartStyle part;
        if (row == 0 && firstRow) {
            part = st.getFirstRow();
        } else if (row == t.getNumberOfRows() - 1 && lastRow) {
            part = st.getLastRow();
        } else if (col == 0 && firstCol) {
            part = st.getFirstCol();
        } else if (col == t.getNumberOfColumns() - 1 && lastCol) {
            part = st.getLastCol();
        } else {
            part = null;
            int br = row + (firstRow ? 1 : 0);
            int bc = col + (firstCol ? 1 : 0);
            if (bandRow && (br & 1) == 0) {
                part = st.getBand1H();
            } else if (bandCol && (bc & 1) == 0) {
                part = st.getBand1V();
            }
        }
        if (part != null && part.isSetTcTxStyle()) {
            return part.getTcTxStyle();
        }
        CTTablePartStyle whole = st.getWholeTbl();
        return whole != null && whole.isSetTcTxStyle() ? whole.getTcTxStyle() : null;
    }
}
