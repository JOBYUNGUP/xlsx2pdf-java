package com.samsung.docgen.convert.xlsx;

import java.awt.Color;
import java.io.IOException;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;

import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.pdfbox.pdmodel.interactive.action.PDActionURI;
import org.apache.pdfbox.pdmodel.interactive.annotation.PDAnnotationLink;
import org.apache.pdfbox.pdmodel.interactive.annotation.PDBorderStyleDictionary;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFHyperlink;
import com.samsung.docgen.render.pdf.Canvas;
import com.samsung.docgen.render.pdf.Colors;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.render.pdf.DocFonts;
import com.samsung.docgen.render.pdf.TextLayout;

/**
 * 엑셀 시트의 인쇄 쪽 하나 그리기.
 * <p>그리는 순서(Excel과 같은 겹침 순서): 행/열 머리글 → 채우기(배경·무늬·그라데이션·데이터 막대) → 눈금선 →
 * 테두리 → 글자(아이콘 포함) → 그림/도형/차트 → 머리글/바닥글. 마지막으로 하이퍼링크 영역을 PDF 주석으로 붙입니다.
 * <p>먼저 쪽에 나올 행·열로 "쪽 격자"를 만듭니다({@link #buildGrid}). 인쇄 제목 행·열이 있으면 격자 앞에 붙고,
 * 숨긴 행·열은 크기 0으로 남깁니다. 격자 칸마다 최종 서식({@link CellLook})과 표시 내용을 한 번만 계산해 둡니다.
 * <p>엑셀 규칙 재현의 핵심:
 * <ul>
 * <li>넘치는 글자: 줄 바꿈 없는 텍스트는 옆의 빈 셀까지 넘쳐 그림 (숫자는 넘치지 않고 ###, 일반 형식은 자릿수를 줄임)</li>
 * <li>겹치는 테두리: 이웃 셀의 선 중 더 굵은 선을 그림 ({@link CellLook.Line#weight()})</li>
 * <li>병합 셀: 영역 전체를 한 셀로 보고 왼쪽 위 셀의 값·서식으로 그림 (쪽 경계에 걸쳐도 이어서 그림)</li>
 * </ul>
 * 좌표는 쪽 왼쪽 위 기준 pt이며, 인쇄 배율 s를 곱한 값입니다.
 */
/** 쪽 하나 그리기: 채우기 → 눈금선 → 테두리 → 글자 → 그림/도형/차트 → 머리글/바닥글 */
public final class Page {

    /** 셀 좌우 여백 (Excel 2px) */
    public static final float PAD = 1.5f;
    /** 셀 위아래 여백 (1px) */
    private static final float VPAD = 0.75f;
    /** 눈금선 색 (Excel 인쇄 눈금선 회색) */
    private static final Color GRIDLINE = new Color(0x50, 0x50, 0x50);

    private final Context ctx;
    private final SheetModel m;
    private final PrintLayout pl;
    private final PrintLayout.PageSpec spec;
    private final float s; // 배율

    // 쪽 격자 (인쇄 순서: 인쇄 제목 → 본문)
    /** 격자 행·열 → 시트 행·열 번호 */
    private int[] rows;
    private int[] cols;
    /** 격자 행 위쪽·열 왼쪽 위치 (쪽 좌표, 끝 경계 포함 길이+1) */
    private float[] top;
    private float[] left;
    /** 격자 행 높이·열 너비 (배율 적용) */
    private float[] height;
    private float[] width;
    private int bodyRow0; // 본문이 시작하는 격자 번호
    private int bodyCol0;
    /** 시트 행·열 번호 → 격자 번호 (하이퍼링크·병합 위치 찾기) */
    private final Map<Integer, Integer> rowPos = new HashMap<Integer, Integer>();
    private final Map<Integer, Integer> colPos = new HashMap<Integer, Integer>();
    /** 격자 칸별 최종 서식·내용 캐시 (필요할 때 계산) */
    private CellLook[][] looks;
    private CellValues.Content[][] contents;
    /** 격자 바깥 경계 (쪽 좌표) */
    private float gridLeft;
    private float gridTop;
    private float gridRight;
    private float gridBottom;

    /** @param spec 이 쪽의 행·열 범위 */
    Page(Context ctx, SheetModel m, PrintLayout pl, PrintLayout.PageSpec spec) {
        this.ctx = ctx;
        this.m = m;
        this.pl = pl;
        this.spec = spec;
        this.s = pl.scale;
    }

    /**
     * 쪽을 PDF에 추가하고 그림.
     *
     * @param pageInSheet 시트 안 쪽 순번 (0부터)
     * @param pageNo      표시할 쪽 번호
     * @param total       총 쪽 수
     */
    void render(HeaderFooter hf, List<Drawings.Item> objects, Drawings drawings, int pageInSheet, int pageNo,
            int total) throws IOException {
        PDPage page = new PDPage(new PDRectangle(pl.paper.getWidth(), pl.paper.getHeight()));
        ctx.doc.addPage(page);
        buildGrid();
        Canvas g = new Canvas(ctx.doc, page);
        try {
            if (pl.headings) {
                headings(g);
            }
            fills(g);
            if (pl.gridlines) {
                gridlines(g);
            }
            borders(g);
            texts(g);
            objects(g, objects, drawings);
            if (hf != null) {
                hf.draw(g, pl, pageInSheet, pageNo, total);
            }
        } finally {
            g.close();
        }
        if (ctx.options.isHyperlinks()) {
            links(page);
        }
    }

    // ------------------------------------------------------------------ 격자

    /** 쪽 격자 만들기 (인쇄 제목 + 본문 행·열), 가운데 맞춤 반영, 셀 수 제한 검사 */
    private void buildGrid() throws ConversionLimitException {
        List<Integer> rl = new ArrayList<Integer>();
        List<Integer> cl = new ArrayList<Integer>();
        if (spec.titleRows) {
            for (int r = pl.titleRows.getFirstRow(); r <= pl.titleRows.getLastRow(); r++) {
                rl.add(r);
            }
        }
        bodyRow0 = rl.size();
        for (int r = spec.r1; r <= spec.r2; r++) {
            rl.add(r);
        }
        if (spec.titleCols) {
            for (int c = pl.titleCols.getFirstColumn(); c <= pl.titleCols.getLastColumn(); c++) {
                cl.add(c);
            }
        }
        bodyCol0 = cl.size();
        for (int c = spec.c1; c <= spec.c2; c++) {
            cl.add(c);
        }
        ctx.useCells((long) rl.size() * cl.size());
        ctx.check();

        rows = toArray(rl);
        cols = toArray(cl);
        height = new float[rows.length];
        width = new float[cols.length];
        top = new float[rows.length + 1];
        left = new float[cols.length + 1];
        float totalW = 0;
        float totalH = 0;
        for (int i = 0; i < cols.length; i++) {
            width[i] = m.colWidth(cols[i]) * s;
            totalW += width[i];
        }
        for (int i = 0; i < rows.length; i++) {
            height[i] = m.rowHeight(rows[i]) * s;
            totalH += height[i];
        }
        float x0 = pl.marginLeft + (pl.headings ? pl.headingWidth() * s : 0);
        float y0 = pl.marginTop + (pl.headings ? ctx.defaultRowHeightPt * s : 0);
        float availW = pl.paper.getWidth() - pl.marginLeft - pl.marginRight;
        float availH = pl.paper.getHeight() - pl.marginTop - pl.marginBottom;
        if (pl.centerH) {
            x0 += Math.max(0, (availW - totalW - (pl.headings ? pl.headingWidth() * s : 0)) / 2);
        }
        if (pl.centerV) {
            y0 += Math.max(0, (availH - totalH - (pl.headings ? ctx.defaultRowHeightPt * s : 0)) / 2);
        }
        left[0] = x0;
        for (int i = 0; i < cols.length; i++) {
            left[i + 1] = left[i] + width[i];
            colPos.put(cols[i], i);
        }
        top[0] = y0;
        for (int i = 0; i < rows.length; i++) {
            top[i + 1] = top[i] + height[i];
            rowPos.put(rows[i], i);
        }
        gridLeft = left[0];
        gridTop = top[0];
        gridRight = left[cols.length];
        gridBottom = top[rows.length];

        looks = new CellLook[rows.length][cols.length];
        contents = new CellValues.Content[rows.length][cols.length];
        for (int i = 0; i < rows.length; i++) {
            if (height[i] <= 0) {
                continue;
            }
            for (int j = 0; j < cols.length; j++) {
                if (width[j] <= 0) {
                    continue;
                }
                looks[i][j] = m.look(rows[i], cols[j]);
            }
            if ((i & 31) == 0) {
                ctx.check();
            }
        }
    }

    /** 격자 칸의 최종 서식 (셀 서식 + 표 스타일 + 조건부 서식) */
    private CellLook look(int i, int j) {
        CellLook l = looks[i][j];
        return l == null ? m.look(rows[i], cols[j]) : l;
    }

    /** 격자 칸의 표시 내용 */
    private CellValues.Content content(int i, int j) {
        if (contents[i][j] == null) {
            contents[i][j] = ctx.values.content(m.cell(rows[i], cols[j]));
        }
        return contents[i][j];
    }

    /** 시트 x(pt) → 쪽 x (본문 열 기준) */
    private float pageX(float sheetX) {
        return left[bodyCol0] + (sheetX - m.colX(cols[bodyCol0])) * s;
    }

    /** 시트 y(pt) → 쪽 y (본문 행 기준) */
    private float pageY(float sheetY) {
        return top[bodyRow0] + (sheetY - m.rowY(rows[bodyRow0])) * s;
    }

    /** 병합 영역의 쪽 좌표 {x, y, w, h} */
    private float[] regionRect(CellRangeAddress a, int i, int j) {
        boolean titleRow = i < bodyRow0;
        boolean titleCol = j < bodyCol0;
        float rx;
        float ry;
        float baseX = titleCol ? left[0] - (m.colX(cols[0]) - m.colX(a.getFirstColumn())) * s
                : pageX(m.colX(a.getFirstColumn()));
        float baseY = titleRow ? top[0] - (m.rowY(rows[0]) - m.rowY(a.getFirstRow())) * s
                : pageY(m.rowY(a.getFirstRow()));
        rx = baseX;
        ry = baseY;
        float rw = (m.colX(a.getLastColumn() + 1) - m.colX(a.getFirstColumn())) * s;
        float rh = (m.rowY(a.getLastRow() + 1) - m.rowY(a.getFirstRow())) * s;
        return new float[] {rx, ry, rw, rh};
    }

    // ------------------------------------------------------------------ 채우기

    /** 채우기: 셀(병합 영역은 한 번에) 배경, 무늬, 그라데이션, 색조, 데이터 막대 */
    private void fills(Canvas g) throws IOException {
        for (int i = 0; i < rows.length; i++) {
            if (height[i] <= 0) {
                continue;
            }
            for (int j = 0; j < cols.length; j++) {
                if (width[j] <= 0) {
                    continue;
                }
                CellRangeAddress mr = m.mergedAt(rows[i], cols[j]);
                CellLook l = mr == null ? look(i, j) : m.look(mr.getFirstRow(), mr.getFirstColumn());
                float x = left[j];
                float y = top[i];
                float w = width[j];
                float h = height[i];
                if (l.gradientEnd != null && l.fill != null) {
                    float[] rr = mr == null ? new float[] {x, y, w, h} : regionRect(mr, i, j);
                    g.save();
                    g.clip(x, y, w, h);
                    g.gradientRect(rr[0], rr[1], rr[2], rr[3], l.fill, l.gradientEnd, l.gradientAngle);
                    g.restore();
                } else if (l.pattern != null && l.pattern != FillPatternType.NO_FILL
                        && l.pattern != FillPatternType.SOLID_FOREGROUND) {
                    pattern(g, l, x, y, w, h);
                } else if (l.fill != null) {
                    // 인접 셀과 틈이 생기지 않도록 아주 조금 겹쳐 칠함
                    g.fillRect(x, y, w + 0.05f, h + 0.05f, l.fill);
                }
                if (l.dataBar != null && mr == null) {
                    dataBar(g, l.dataBar, x, y, w, h);
                }
            }
        }
    }

    /** 무늬 채우기 (바탕색 위에 무늬 색으로 점·줄·격자를 작은 간격으로 그림) */
    private void pattern(Canvas g, CellLook l, float x, float y, float w, float h) throws IOException {
        Color bg = l.fill == null ? Color.WHITE : l.fill;
        Color fg = l.patternColor == null ? Color.BLACK : l.patternColor;
        g.fillRect(x, y, w, h, bg);
        float step = 3 * s;
        float lw = 0.75f * s;
        float density;
        switch (l.pattern) {
            case FINE_DOTS:
                density = 0.5f;
                break;
            case ALT_BARS:
                density = 0.75f;
                break;
            case SPARSE_DOTS:
                density = 0.25f;
                break;
            case LESS_DOTS:
                density = 0.125f;
                break;
            case LEAST_DOTS:
                density = 0.0625f;
                break;
            default:
                density = -1;
        }
        if (density > 0) {
            g.fillRect(x, y, w, h, Colors.mix(bg, fg, density));
            return;
        }
        boolean thick = l.pattern == FillPatternType.THICK_HORZ_BANDS || l.pattern == FillPatternType.THICK_VERT_BANDS
                || l.pattern == FillPatternType.THICK_BACKWARD_DIAG || l.pattern == FillPatternType.THICK_FORWARD_DIAG
                || l.pattern == FillPatternType.BIG_SPOTS || l.pattern == FillPatternType.BRICKS;
        if (thick) {
            lw *= 2;
        }
        g.save();
        g.clip(x, y, w, h);
        boolean hor = l.pattern == FillPatternType.THICK_HORZ_BANDS || l.pattern == FillPatternType.THIN_HORZ_BANDS
                || l.pattern == FillPatternType.SQUARES || l.pattern == FillPatternType.BIG_SPOTS;
        boolean ver = l.pattern == FillPatternType.THICK_VERT_BANDS || l.pattern == FillPatternType.THIN_VERT_BANDS
                || l.pattern == FillPatternType.SQUARES || l.pattern == FillPatternType.BIG_SPOTS;
        boolean down = l.pattern == FillPatternType.THICK_BACKWARD_DIAG || l.pattern == FillPatternType.THIN_BACKWARD_DIAG
                || l.pattern == FillPatternType.DIAMONDS || l.pattern == FillPatternType.BRICKS;
        boolean up = l.pattern == FillPatternType.THICK_FORWARD_DIAG || l.pattern == FillPatternType.THIN_FORWARD_DIAG
                || l.pattern == FillPatternType.DIAMONDS || l.pattern == FillPatternType.BRICKS;
        if (hor) {
            for (float yy = y + step / 2; yy < y + h; yy += step) {
                g.line(x, yy, x + w, yy, fg, lw, null);
            }
        }
        if (ver) {
            for (float xx = x + step / 2; xx < x + w; xx += step) {
                g.line(xx, y, xx, y + h, fg, lw, null);
            }
        }
        if (down || up) {
            for (float d = -h; d < w + h; d += step) {
                if (down) {
                    g.line(x + d, y, x + d + h, y + h, fg, lw, null);
                }
                if (up) {
                    g.line(x + d, y + h, x + d + h, y, fg, lw, null);
                }
            }
        }
        g.restore();
    }

    /** 데이터 막대 (셀 안 여백 2px, 그라데이션이면 오른쪽으로 갈수록 흐려짐, 음수·축 반영) */
    private void dataBar(Canvas g, CellLook.DataBar d, float x, float y, float w, float h) throws IOException {
        float mx = 2 * 0.75f * s;
        float my = 2 * 0.75f * s;
        float iw = w - 2 * mx;
        float bx = x + mx + iw * d.start;
        float bw = iw * d.length;
        float by = y + my;
        float bh = h - 2 * my;
        if (bw <= 0 || bh <= 0) {
            return;
        }
        if (d.gradient) {
            Color end = Colors.mix(d.color, Color.WHITE, 0.9f);
            if (d.negative) {
                g.gradientRect(bx, by, bw, bh, end, d.color, 0);
            } else {
                g.gradientRect(bx, by, bw, bh, d.color, end, 0);
            }
        } else {
            g.fillRect(bx, by, bw, bh, d.color);
        }
        if (d.border != null) {
            g.strokeRect(bx, by, bw, bh, d.border, 0.5f * s);
        }
        if (d.axis > 0 && d.axis < 1) {
            float ax = x + mx + iw * d.axis;
            g.line(ax, y, ax, y + h, Color.BLACK, 0.5f * s, new float[] {1 * s, 1 * s});
        }
    }

    /** 눈금선 (채우기가 있는 셀의 경계·병합 영역 안은 그리지 않음) */
    private void gridlines(Canvas g) throws IOException {
        float lw = 0.25f;
        for (int i = 0; i <= rows.length; i++) {
            for (int j = 0; j < cols.length; j++) {
                if (width[j] <= 0) {
                    continue;
                }
                if (i > 0 && i < rows.length && sameMerge(i - 1, j, i, j)) {
                    continue;
                }
                // 채우기가 있는 셀은 눈금선을 덮음 (Excel 화면·인쇄와 동일)
                if ((i > 0 && filled(i - 1, j)) || (i < rows.length && filled(i, j))) {
                    continue;
                }
                g.line(left[j], top[i], left[j + 1], top[i], GRIDLINE, lw, null);
            }
        }
        for (int j = 0; j <= cols.length; j++) {
            for (int i = 0; i < rows.length; i++) {
                if (height[i] <= 0) {
                    continue;
                }
                if (j > 0 && j < cols.length && sameMerge(i, j - 1, i, j)) {
                    continue;
                }
                if ((j > 0 && filled(i, j - 1)) || (j < cols.length && filled(i, j))) {
                    continue;
                }
                g.line(left[j], top[i], left[j], top[i + 1], GRIDLINE, lw, null);
            }
        }
    }

    /** 칸에 채우기가 있는지 (병합 영역이면 왼쪽 위 셀 기준) */
    private boolean filled(int i, int j) {
        CellLook l = looks[i][j];
        if (l == null) {
            return false;
        }
        CellRangeAddress mr = m.mergedAt(rows[i], cols[j]);
        if (mr != null) {
            l = m.look(mr.getFirstRow(), mr.getFirstColumn());
        }
        return l.hasFill();
    }

    /** 두 칸이 같은 병합 영역인지 */
    private boolean sameMerge(int i1, int j1, int i2, int j2) {
        CellRangeAddress a = m.mergedAt(rows[i1], cols[j1]);
        return a != null && a == m.mergedAt(rows[i2], cols[j2]);
    }

    // ------------------------------------------------------------------ 테두리

    /** 테두리: 가로선·세로선을 경계마다 한 번만, 양쪽 셀의 선 중 굵은 선으로 (대각선 포함) */
    private void borders(Canvas g) throws IOException {
        // 가로선: i번째 행 위쪽 경계
        for (int i = 0; i <= rows.length; i++) {
            for (int j = 0; j < cols.length; j++) {
                if (width[j] <= 0) {
                    continue;
                }
                CellLook.Line upper;
                CellLook.Line lower;
                if (i == 0) {
                    upper = neighborRowBottom(rows[0], cols[j]);
                    lower = height[0] > 0 ? look(0, j).top : CellLook.NONE;
                } else if (i == rows.length) {
                    upper = look(i - 1, j).bottom;
                    lower = CellLook.NONE;
                } else {
                    if (sameMerge(i - 1, j, i, j)) {
                        continue;
                    }
                    upper = look(i - 1, j).bottom;
                    lower = look(i, j).top;
                }
                CellLook.Line l = upper.weight() >= lower.weight() ? upper : lower;
                if (l.visible()) {
                    edge(g, left[j], top[i], left[j + 1], top[i], l);
                }
            }
        }
        for (int j = 0; j <= cols.length; j++) {
            for (int i = 0; i < rows.length; i++) {
                if (height[i] <= 0) {
                    continue;
                }
                CellLook.Line a;
                CellLook.Line b;
                if (j == 0) {
                    a = neighborColRight(rows[i], cols[0]);
                    b = width[0] > 0 ? look(i, 0).left : CellLook.NONE;
                } else if (j == cols.length) {
                    a = look(i, j - 1).right;
                    b = CellLook.NONE;
                } else {
                    if (sameMerge(i, j - 1, i, j)) {
                        continue;
                    }
                    a = look(i, j - 1).right;
                    b = look(i, j).left;
                }
                CellLook.Line l = a.weight() >= b.weight() ? a : b;
                if (l.visible()) {
                    edge(g, left[j], top[i], left[j], top[i + 1], l);
                }
            }
        }
        // 대각선
        for (int i = 0; i < rows.length; i++) {
            for (int j = 0; j < cols.length; j++) {
                CellLook l = looks[i][j];
                if (l == null || !l.diagonal.visible()) {
                    continue;
                }
                if (l.diagonalDown) {
                    edge(g, left[j], top[i], left[j + 1], top[i + 1], l.diagonal);
                }
                if (l.diagonalUp) {
                    edge(g, left[j], top[i + 1], left[j + 1], top[i], l.diagonal);
                }
            }
        }
    }

    /** 쪽 밖 위쪽 행의 아래 테두리 (쪽 첫 행 위 경계를 정할 때) */
    private CellLook.Line neighborRowBottom(int r, int c) {
        if (r == 0 || m.rowHeight(r - 1) <= 0) {
            return CellLook.NONE;
        }
        return ctx.styles.base(cellStyle(r - 1, c)).bottom;
    }

    /** 쪽 밖 왼쪽 열의 오른쪽 테두리 */
    private CellLook.Line neighborColRight(int r, int c) {
        if (c == 0 || m.colWidth(c - 1) <= 0) {
            return CellLook.NONE;
        }
        return ctx.styles.base(cellStyle(r, c - 1)).right;
    }

    /** 셀 서식 (셀이 없으면 null = 기본 서식) */
    private org.apache.poi.xssf.usermodel.XSSFCellStyle cellStyle(int r, int c) {
        XSSFCell cell = m.cell(r, c);
        return cell == null ? null : cell.getCellStyle();
    }

    /** 테두리 선 하나 (모양별 굵기·점선 무늬, 이중선은 두 줄) */
    private void edge(Canvas g, float x1, float y1, float x2, float y2, CellLook.Line l) throws IOException {
        float w;
        float[] dash = null;
        float u = 0.75f; // 1px
        switch (l.style) {
            case HAIR:
                w = 0.25f;
                break;
            case THIN:
                w = 0.5f;
                break;
            case MEDIUM:
                w = 1.0f;
                break;
            case THICK:
                w = 1.5f;
                break;
            case DASHED:
                w = 0.5f;
                dash = new float[] {3 * u, u};
                break;
            case DOTTED:
                w = 0.5f;
                dash = new float[] {u, u};
                break;
            case DASH_DOT:
                w = 0.5f;
                dash = new float[] {3 * u, u, u, u};
                break;
            case DASH_DOT_DOT:
                w = 0.5f;
                dash = new float[] {3 * u, u, u, u, u, u};
                break;
            case MEDIUM_DASHED:
                w = 1.0f;
                dash = new float[] {9 * u, 3 * u};
                break;
            case MEDIUM_DASH_DOT:
                w = 1.0f;
                dash = new float[] {9 * u, 3 * u, 3 * u, 3 * u};
                break;
            case MEDIUM_DASH_DOT_DOT:
                w = 1.0f;
                dash = new float[] {9 * u, 3 * u, 3 * u, 3 * u, 3 * u, 3 * u};
                break;
            case SLANTED_DASH_DOT:
                w = 1.0f;
                dash = new float[] {9 * u, u, 3 * u, u};
                break;
            case DOUBLE:
                w = 0.5f;
                break;
            default:
                w = 0.5f;
        }
        if (l.style == BorderStyle.DOUBLE) {
            boolean horizontal = Math.abs(y1 - y2) < 0.01f;
            float o = 0.75f;
            if (horizontal) {
                g.line(x1, y1 - o, x2, y2 - o, l.color, w, null);
                g.line(x1, y1 + o, x2, y2 + o, l.color, w, null);
            } else {
                g.line(x1 - o, y1, x2 - o, y2, l.color, w, null);
                g.line(x1 + o, y1, x2 + o, y2, l.color, w, null);
            }
            return;
        }
        // 굵은 선은 모서리가 맞물리도록 양 끝을 반 굵기만큼 늘림
        if (dash == null && w >= 1 && (x1 == x2 || y1 == y2)) {
            float e = w / 2;
            if (x1 == x2) {
                y1 -= e;
                y2 += e;
            } else {
                x1 -= e;
                x2 += e;
            }
        }
        g.line(x1, y1, x2, y2, l.color, w, dash);
    }

    // ------------------------------------------------------------------ 글자

    /** 글자: 칸마다 (병합 영역은 한 번만) 내용 그리기 */
    private void texts(Canvas g) throws IOException {
        java.util.Set<CellRangeAddress> drawnMerges = new java.util.HashSet<CellRangeAddress>();
        for (int i = 0; i < rows.length; i++) {
            if (height[i] <= 0) {
                continue;
            }
            for (int j = 0; j < cols.length; j++) {
                if (width[j] <= 0) {
                    continue;
                }
                CellRangeAddress mr = m.mergedAt(rows[i], cols[j]);
                if (mr != null) {
                    boolean sameBlockRow = (i < bodyRow0) == (i < bodyRow0);
                    if (!drawnMerges.add(mr) || !sameBlockRow) {
                        continue;
                    }
                    mergedText(g, mr, i, j);
                    continue;
                }
                CellLook l = look(i, j);
                CellValues.Content c = content(i, j);
                if ((c.kind == CellValues.Kind.EMPTY || l.hideValue) && l.icon == null) {
                    continue;
                }
                cellText(g, i, j, l, c);
            }
            if ((i & 15) == 0) {
                ctx.check();
            }
        }
    }

    /** 병합 영역의 글자 (영역 전체를 배치 사각형으로) */
    private void mergedText(Canvas g, CellRangeAddress mr, int i, int j) throws IOException {
        XSSFCell cell = m.cell(mr.getFirstRow(), mr.getFirstColumn());
        CellValues.Content c = ctx.values.content(cell);
        CellLook l = m.look(mr.getFirstRow(), mr.getFirstColumn());
        if (c.kind == CellValues.Kind.EMPTY || l.hideValue) {
            return;
        }
        float[] r = regionRect(mr, i, j);
        // 이 쪽에 보이는 부분으로 자르기
        int i2 = i;
        while (i2 + 1 < rows.length && mr.isInRange(rows[i2 + 1], cols[j])) {
            i2++;
        }
        int j2 = j;
        while (j2 + 1 < cols.length && mr.isInRange(rows[i], cols[j2 + 1])) {
            j2++;
        }
        float cx = left[j];
        float cy = top[i];
        float cw = left[j2 + 1] - cx;
        float ch = top[i2 + 1] - cy;
        drawContent(g, l, c, r[0], r[1], r[2], r[3], cx, cy, cw, ch);
    }

    /**
     * 셀 하나의 글자. 줄 바꿈 없는 텍스트가 셀보다 넓으면 맞춤 방향의 빈 이웃 셀까지 영역을 넓힘
     * (왼쪽·일반 맞춤은 오른쪽으로, 오른쪽 맞춤은 왼쪽으로, 가운데는 양쪽으로). "선택 영역 가운데"는 이어진 칸 전체 기준.
     */
    private void cellText(Canvas g, int i, int j, CellLook l, CellValues.Content c) throws IOException {
        float x = left[j];
        float y = top[i];
        float w = width[j];
        float h = height[i];
        // 넘치는 텍스트: 옆의 빈 셀까지 사용
        float clipX = x;
        float clipW = w;
        HorizontalAlignment ha = effectiveAlign(l, c);
        if (c.kind == CellValues.Kind.TEXT && !l.wrap && !l.shrink && l.rotation == 0 && ha != HorizontalAlignment.FILL
                && ha != HorizontalAlignment.JUSTIFY && ha != HorizontalAlignment.DISTRIBUTED && !c.hasFill()) {
            float need = textWidth(c, l) + 2 * PAD * s + indent(l);
            if (ha == HorizontalAlignment.CENTER_SELECTION) {
                int j2 = j;
                while (j2 + 1 < cols.length && sameBlock(j, j2 + 1) && isEmpty(i, j2 + 1)
                        && look(i, j2 + 1).h == HorizontalAlignment.CENTER_SELECTION) {
                    j2++;
                }
                w = left[j2 + 1] - x;
                clipW = w;
            } else if (need > w) {
                int a = j;
                int b = j;
                float span = w;
                while (span < need) {
                    boolean grew = false;
                    if ((ha == HorizontalAlignment.LEFT || ha == HorizontalAlignment.GENERAL || ha == HorizontalAlignment.CENTER)
                            && b + 1 < cols.length && sameBlock(j, b + 1) && isEmpty(i, b + 1)) {
                        b++;
                        span += width[b];
                        grew = true;
                    }
                    if (span < need && (ha == HorizontalAlignment.RIGHT || ha == HorizontalAlignment.CENTER)
                            && a - 1 >= 0 && sameBlock(j, a - 1) && isEmpty(i, a - 1)) {
                        a--;
                        span += width[a];
                        grew = true;
                    }
                    if (!grew) {
                        break;
                    }
                }
                clipX = left[a];
                clipW = left[b + 1] - left[a];
                if (ha == HorizontalAlignment.CENTER) {
                    // 가운데 맞춤은 원래 셀 중심 기준
                    float center = x + w / 2;
                    float half = Math.min(center - clipX, clipX + clipW - center);
                    x = center - Math.max(w / 2, Math.min(half, need / 2));
                    w = 2 * (center - x);
                } else {
                    x = clipX;
                    w = clipW;
                    if (ha == HorizontalAlignment.RIGHT) {
                        x = left[j + 1] - w;
                    }
                }
            }
        }
        drawContent(g, l, c, x, y, w, h, clipX, y, clipW, h);
    }

    /** 두 격자 열이 같은 연속 구간인지 (인쇄 제목 열과 본문 열은 서로 넘치지 않음) */
    private boolean sameBlock(int j1, int j2) {
        return (j1 < bodyCol0) == (j2 < bodyCol0) && Math.abs(cols[j1] - cols[j2]) == Math.abs(j1 - j2);
    }

    /** 넘친 글자가 들어갈 수 있는 빈 칸인지 */
    private boolean isEmpty(int i, int j) {
        if (m.mergedAt(rows[i], cols[j]) != null) {
            return false;
        }
        CellValues.Content c = content(i, j);
        return c.kind == CellValues.Kind.EMPTY;
    }

    /** 실제 가로 맞춤 (일반 맞춤: 숫자·날짜 오른쪽, 논리값·오류 가운데, 텍스트 왼쪽) */
    private static HorizontalAlignment effectiveAlign(CellLook l, CellValues.Content c) {
        if (l.h != HorizontalAlignment.GENERAL) {
            return l.h;
        }
        switch (c.kind) {
            case NUMBER:
                return HorizontalAlignment.RIGHT;
            case BOOLEAN:
            case ERROR:
                return HorizontalAlignment.CENTER;
            default:
                return HorizontalAlignment.LEFT;
        }
    }

    /**
     * 회전한 글자의 일반 맞춤 (Excel 측정): 1~89도 왼쪽, 90도 오른쪽, -1~-89도 오른쪽, -90도 왼쪽, 세로 쓰기 가운데.
     * POI 회전 값: 1~90 위로, 91~180은 아래로 1~90도
     */
    public static HorizontalAlignment rotatedAlign(CellLook l, HorizontalAlignment ha) {
        if (l.rotation == 0 || l.h != HorizontalAlignment.GENERAL) {
            return ha;
        }
        if (l.rotation == 255) {
            return HorizontalAlignment.CENTER;
        }
        if (l.rotation < 90) {
            return HorizontalAlignment.LEFT;
        }
        if (l.rotation == 90 || l.rotation < 180) {
            return HorizontalAlignment.RIGHT;
        }
        return HorizontalAlignment.LEFT;
    }

    /** 들여쓰기 폭 (pt) */
    private float indent(CellLook l) {
        return l.indent * m.mdw * 1.286f * 0.75f * s;
    }

    /** 내용 글자 폭 (pt, 배율 적용) */
    private float textWidth(CellValues.Content c, CellLook l) {
        float w = 0;
        for (CellValues.Run r : c.displayRuns(l.font)) {
            TextStyle st = r.style == null ? l.font : TextLayout.merge(l.font, r.style);
            w += ctx.layout.width(r.text, st, s);
        }
        return w;
    }

    /**
     * 글자 그리기. (x,y,w,h): 배치 기준 사각형, (cx,cy,cw,ch): 잘라낼 사각형
     */
    private void drawContent(Canvas g, CellLook l, CellValues.Content c0, float x, float y, float w, float h, float cx,
            float cy, float cw, float ch) throws IOException {
        CellValues.Content c = c0;
        // 조건부 서식의 표시 형식
        if (l.numberFormat != null && c.kind == CellValues.Kind.NUMBER) {
            c = ctx.values.formatted(c.number, l.numberFormat);
        }
        TextStyle font = l.font;
        if (c.formatColor != null && !l.cfFontColor) {
            font = font.copy();
            font.color = c.formatColor;
        }
        HorizontalAlignment ha = rotatedAlign(l, effectiveAlign(l, c));
        float pad = PAD * s;
        float iconSize = 0;
        if (l.icon != null) {
            iconSize = Math.min(h - 2 * s, 12 * font.size / 11f * s);
            float iy = vAlignTop(l.v, y, h, iconSize);
            g.save();
            g.clip(cx, cy, cw, ch);
            Icons.draw(g, l.icon.set, l.icon.index, x + pad, iy, iconSize);
            g.restore();
            if (effectiveAlign(l, c) != HorizontalAlignment.RIGHT) {
                iconSize += 2 * s;
            }
        }
        if (l.hideValue || c.kind == CellValues.Kind.EMPTY) {
            return;
        }
        float ind = indent(l);
        float innerX = x + pad + (ha == HorizontalAlignment.LEFT || ha == HorizontalAlignment.GENERAL
                || ha == HorizontalAlignment.JUSTIFY || ha == HorizontalAlignment.DISTRIBUTED ? ind + iconSize : 0);
        float innerW = Math.max(0, w - 2 * pad - ind - iconSize);
        if (ha == HorizontalAlignment.RIGHT) {
            innerW = Math.max(0, w - 2 * pad - ind - iconSize);
        }

        List<CellValues.Run> runs = c.displayRuns(font);
        float scale = s;
        // 채움 문자(*x): 셀 너비만큼 반복 (줄바꿈·축소·회전·특수 맞춤에서는 쓰지 않음)
        boolean fill = c.hasFill() && !l.wrap && !l.shrink && l.rotation == 0 && ha != HorizontalAlignment.FILL
                && ha != HorizontalAlignment.JUSTIFY && ha != HorizontalAlignment.DISTRIBUTED;

        // 숫자가 칸보다 넓으면: 일반 형식은 자릿수 줄이기, 그 외는 ###
        if (c.kind == CellValues.Kind.NUMBER && (c.hashes || (l.rotation == 0 && !l.shrink))) {
            float tw = 0;
            for (CellValues.Run r : runs) {
                tw += ctx.layout.width(r.text, r.style == null ? font : TextLayout.merge(font, r.style), s);
            }
            // Excel은 화면 픽셀 너비(힌팅)로 판단해 정확히 같게 할 수 없음: 셀 전체 너비 + 1.5px까지는 숫자를 보여 줌
            if (c.hashes || tw > w - ind - iconSize + 1.125f * s) {
                fill = false;
                String fitted = null;
                if (c.general && !c.hashes) {
                    float digit = DocFonts.width(ctx.layout.chain(font), "0") * font.size * s;
                    fitted = CellValues.fitGeneral(c.number, (int) Math.floor(innerW / Math.max(0.1f, digit)));
                }
                if (fitted == null) {
                    float hw = DocFonts.width(ctx.layout.chain(font), "#") * font.size * s;
                    int n = Math.max(1, (int) Math.floor(innerW / Math.max(0.1f, hw)));
                    StringBuilder sb = new StringBuilder();
                    for (int k = 0; k < n; k++) {
                        sb.append('#');
                    }
                    fitted = sb.toString();
                }
                runs = new ArrayList<CellValues.Run>();
                runs.add(new CellValues.Run(fitted, null));
            }
        }

        g.save();
        g.clip(cx, cy, cw, ch);
        try {
            if (l.rotation != 0) {
                rotated(g, l, font, runs, x, y, w, h, ha);
                return;
            }
            if (fill) {
                drawWithFill(g, l, c, font, innerX, y, innerW, h);
                return;
            }
            if (ha == HorizontalAlignment.FILL) {
                String t = textOf(runs);
                if (t.isEmpty()) {
                    return;
                }
                float tw = ctx.layout.width(t, font, s);
                StringBuilder sb = new StringBuilder();
                float acc = 0;
                while (tw > 0 && acc + tw <= innerW + 0.01f) {
                    sb.append(t);
                    acc += tw;
                }
                runs = new ArrayList<CellValues.Run>();
                runs.add(new CellValues.Run(sb.length() == 0 ? t : sb.toString(), null));
                ha = HorizontalAlignment.LEFT;
            }
            if (l.shrink && !l.wrap) {
                float tw = 0;
                for (CellValues.Run r : runs) {
                    tw += ctx.layout.width(r.text, r.style == null ? font : TextLayout.merge(font, r.style), s);
                }
                if (tw > innerW && tw > 0) {
                    scale = s * innerW / tw;
                }
            }
            boolean wrap = l.wrap || ha == HorizontalAlignment.JUSTIFY || ha == HorizontalAlignment.DISTRIBUTED
                    || l.v == VerticalAlignment.JUSTIFY || l.v == VerticalAlignment.DISTRIBUTED;
            List<TextLayout.Line> lines = ctx.layout.layout(runs, font, wrap ? Math.max(1, innerW / s) : 0, scale / s);
            float blockH = 0;
            for (TextLayout.Line ln : lines) {
                blockH += ln.cellHeight() * s;
            }
            // 여러 줄이 셀보다 높으면 Excel은 세로 맞춤과 관계없이 윗줄부터 보여 줌 (화면·PDF 확인)
            float ty = lines.size() > 1 && blockH > h - 2 * VPAD * s ? y + VPAD * s : vAlignTop(l.v, y, h, blockH);
            for (int k = 0; k < lines.size(); k++) {
                TextLayout.Line ln = lines.get(k);
                float lw = ln.width * s;
                float lx;
                boolean justify = (ha == HorizontalAlignment.JUSTIFY || ha == HorizontalAlignment.DISTRIBUTED)
                        && k < lines.size() - 1 && lines.size() > 1;
                if (ha == HorizontalAlignment.RIGHT) {
                    lx = x + w - pad - ind - lw;
                } else if (ha == HorizontalAlignment.CENTER || ha == HorizontalAlignment.CENTER_SELECTION
                        || (ha == HorizontalAlignment.DISTRIBUTED && lines.size() == 1)) {
                    lx = x + (w - lw) / 2;
                } else {
                    lx = innerX;
                }
                float base = ty + ln.cellAscent() * s;
                if (ha == HorizontalAlignment.DISTRIBUTED) {
                    drawDistributed(g, ln, innerX, base, innerW);
                } else if (justify) {
                    drawJustified(g, ln, innerX, base, innerW);
                } else {
                    float px = lx;
                    for (TextLayout.Piece p : ln.pieces) {
                        px += g.text(DocFonts.segments(p.chain, p.text), px, base, p.style, p.style.size * s);
                    }
                }
                ty += ln.cellHeight() * s;
            }
        } finally {
            g.restore();
        }
    }

    /** 채움 문자가 있는 표시 형식: 앞 부분은 왼쪽, 뒤 부분은 오른쪽 끝, 사이를 채움 문자로 */
    private void drawWithFill(Canvas g, CellLook l, CellValues.Content c, TextStyle font, float innerX, float y,
            float innerW, float h) throws IOException {
        List<CellValues.Run> before = new ArrayList<CellValues.Run>(c.beforeFill(font));
        List<CellValues.Run> after = c.afterFill(font);
        float wb = runsWidth(before, font);
        float wa = runsWidth(after, font);
        float wf = ctx.layout.width(String.valueOf(c.fillChar), font, s);
        if (wf > 0) {
            int n = (int) Math.floor((innerW - wb - wa) / wf + 0.001f);
            if (n > 0) {
                StringBuilder sb = new StringBuilder();
                for (int k = 0; k < n && k < 32767; k++) {
                    sb.append(c.fillChar);
                }
                before.add(new CellValues.Run(sb.toString(), null));
            }
        }
        List<TextLayout.Line> lb = ctx.layout.layout(before, font, 0, 1f);
        List<TextLayout.Line> la = ctx.layout.layout(after, font, 0, 1f);
        float lh = 0;
        float asc = 0;
        for (List<TextLayout.Line> ls : Arrays.asList(lb, la)) {
            for (TextLayout.Line ln : ls) {
                lh = Math.max(lh, ln.cellHeight() * s);
                asc = Math.max(asc, ln.cellAscent() * s);
            }
        }
        float base = vAlignTop(l.v, y, h, lh) + asc;
        float px = innerX;
        for (TextLayout.Line ln : lb) {
            for (TextLayout.Piece p : ln.pieces) {
                px += g.text(DocFonts.segments(p.chain, p.text), px, base, p.style, p.style.size * s);
            }
        }
        px = innerX + innerW - wa;
        for (TextLayout.Line ln : la) {
            for (TextLayout.Piece p : ln.pieces) {
                px += g.text(DocFonts.segments(p.chain, p.text), px, base, p.style, p.style.size * s);
            }
        }
    }

    /** 조각들의 폭 합계 */
    private float runsWidth(List<CellValues.Run> runs, TextStyle font) {
        float w = 0;
        for (CellValues.Run r : runs) {
            w += ctx.layout.width(r.text, r.style == null ? font : TextLayout.merge(font, r.style), s);
        }
        return w;
    }

    /** 균등 분할: 단위(한글 글자, 영문 낱말) 사이를 같은 간격으로 칸 전체에 (한 단위면 가운데). 마지막 줄도 같음 */
    private void drawDistributed(Canvas g, TextLayout.Line ln, float x, float base, float width) throws IOException {
        List<TextLayout.Unit> us = TextLayout.units(ln);
        if (us.isEmpty()) {
            return;
        }
        float[] ws = new float[us.size()];
        float total = 0;
        for (int i = 0; i < us.size(); i++) {
            TextLayout.Piece p = us.get(i).piece;
            ws[i] = DocFonts.width(p.chain, us.get(i).text) * p.style.size * s;
            total += ws[i];
        }
        float gap = us.size() > 1 ? Math.max(0, (width - total) / (us.size() - 1)) : 0;
        float px = us.size() > 1 ? x : x + (width - total) / 2;
        for (int i = 0; i < us.size(); i++) {
            TextLayout.Piece p = us.get(i).piece;
            g.text(DocFonts.segments(p.chain, us.get(i).text), px, base, p.style, p.style.size * s);
            px += ws[i] + gap;
        }
    }

    /** 양쪽 맞춤 줄: 단어 사이 간격을 늘려 줄 폭을 채움 */
    private void drawJustified(Canvas g, TextLayout.Line ln, float x, float base, float width) throws IOException {
        List<String> words = new ArrayList<String>();
        List<TextLayout.Piece> owners = new ArrayList<TextLayout.Piece>();
        for (TextLayout.Piece p : ln.pieces) {
            for (String wd : p.text.split("(?<= )")) {
                if (!wd.isEmpty()) {
                    words.add(wd);
                    owners.add(p);
                }
            }
        }
        float total = 0;
        float[] ws = new float[words.size()];
        for (int i = 0; i < words.size(); i++) {
            TextLayout.Piece p = owners.get(i);
            ws[i] = DocFonts.width(p.chain, words.get(i).trim()) * p.style.size * s;
            total += ws[i];
        }
        float gap = words.size() > 1 ? (width - total) / (words.size() - 1) : 0;
        float px = x;
        for (int i = 0; i < words.size(); i++) {
            TextLayout.Piece p = owners.get(i);
            g.text(DocFonts.segments(p.chain, words.get(i).trim()), px, base, p.style, p.style.size * s);
            px += ws[i] + gap;
        }
    }

    /** 세로 맞춤에 따른 글자 묶음 위쪽 위치 */
    private float vAlignTop(VerticalAlignment v, float y, float h, float blockH) {
        float vp = VPAD * s;
        if (v == VerticalAlignment.TOP) {
            return y + vp;
        }
        if (v == VerticalAlignment.CENTER || v == VerticalAlignment.JUSTIFY || v == VerticalAlignment.DISTRIBUTED) {
            return y + (h - blockH) / 2;
        }
        return y + h - vp - blockH;
    }

    /** 회전한 글자 (각도 회전 또는 세로 쓰기 255: 한 글자씩 위에서 아래로) */
    private void rotated(Canvas g, CellLook l, TextStyle font, List<CellValues.Run> runs, float x, float y, float w,
            float h, HorizontalAlignment ha) throws IOException {
        String text = textOf(runs);
        DocFonts.Font[] chain = ctx.layout.chain(font);
        float size = font.size * s;
        float lh = ctx.layout.lineHeight(font) * s;
        float asc = chain.length == 0 ? size * 0.8f : chain[0].ascent * size;
        if (l.rotation == 255) {
            // 세로 쓰기: 글자를 한 줄에 하나씩
            float blockH = lh * text.codePointCount(0, text.length());
            float ty = vAlignTop(l.v, y, h, blockH);
            for (int i = 0; i < text.length(); ) {
                int cp = text.codePointAt(i);
                i += Character.charCount(cp);
                String ch = new String(Character.toChars(cp));
                float cw = DocFonts.width(chain, ch) * size;
                float cx = ha == HorizontalAlignment.LEFT ? x + PAD * s
                        : ha == HorizontalAlignment.RIGHT ? x + w - PAD * s - cw : x + (w - cw) / 2;
                g.text(DocFonts.segments(chain, ch), cx, ty + asc, font, size);
                ty += lh;
            }
            return;
        }
        double deg = l.rotation <= 90 ? l.rotation : -(l.rotation - 90);
        double a = Math.toRadians(Math.abs(deg));
        float tw = DocFonts.width(chain, text) * size;
        float bw = (float) (tw * Math.cos(a) + lh * Math.sin(a));
        float bh = (float) (tw * Math.sin(a) + lh * Math.cos(a));
        float pad = PAD * s;
        float bx;
        if (ha == HorizontalAlignment.CENTER || ha == HorizontalAlignment.CENTER_SELECTION) {
            bx = x + (w - bw) / 2;
        } else if (ha == HorizontalAlignment.RIGHT) {
            bx = x + w - pad - bw;
        } else {
            bx = x + pad;
        }
        float by = vAlignTop(l.v, y, h, bh);
        float ccx = bx + bw / 2;
        float ccy = by + bh / 2;
        g.save();
        g.rotate(ccx, ccy, deg);
        float base = ccy + asc - lh / 2;
        g.text(DocFonts.segments(chain, text), ccx - tw / 2, base, font, size);
        g.restore();
    }

    /** 조각들을 이은 문자열 */
    private static String textOf(List<CellValues.Run> runs) {
        StringBuilder sb = new StringBuilder();
        for (CellValues.Run r : runs) {
            sb.append(r.text);
        }
        return sb.toString();
    }

    // ------------------------------------------------------------------ 행·열 머리글

    /** 행·열 머리글 인쇄 (1, 2, 3 … / A, B, C …) */
    private void headings(Canvas g) throws IOException {
        TextStyle st = ctx.defaultFont.copy();
        st.color = Color.BLACK;
        float hw = pl.headingWidth() * s;
        float hh = ctx.defaultRowHeightPt * s;
        Color line = new Color(0x80, 0x80, 0x80);
        float x0 = left[0] - hw;
        float y0 = top[0] - hh;
        DocFonts.Font[] chain = ctx.layout.chain(st);
        for (int j = 0; j < cols.length; j++) {
            if (width[j] <= 0) {
                continue;
            }
            String name = CellReference.convertNumToColString(cols[j]);
            float tw = DocFonts.width(chain, name) * st.size * s;
            g.strokeRect(left[j], y0, width[j], hh, line, 0.3f);
            g.text(DocFonts.segments(chain, name), left[j] + (width[j] - tw) / 2, y0 + hh - VPAD * s
                    - (chain.length == 0 ? 0 : chain[0].descent * st.size * s), st, st.size * s);
        }
        for (int i = 0; i < rows.length; i++) {
            if (height[i] <= 0) {
                continue;
            }
            String name = String.valueOf(rows[i] + 1);
            float tw = DocFonts.width(chain, name) * st.size * s;
            g.strokeRect(x0, top[i], hw, height[i], line, 0.3f);
            g.text(DocFonts.segments(chain, name), x0 + (hw - tw) / 2, top[i + 1] - VPAD * s
                    - (chain.length == 0 ? 0 : chain[0].descent * st.size * s), st, st.size * s);
        }
        g.strokeRect(x0, y0, hw, hh, line, 0.3f);
    }

    // ------------------------------------------------------------------ 개체

    /** 쪽 범위와 겹치는 그림·도형·차트 그리기 (쪽 밖으로 나간 부분은 잘림) */
    private void objects(Canvas g, List<Drawings.Item> objects, Drawings drawings) throws IOException {
        if (objects.isEmpty()) {
            return;
        }
        float sx1 = m.colX(spec.c1);
        float sx2 = m.colX(spec.c2 + 1);
        float sy1 = m.rowY(spec.r1);
        float sy2 = m.rowY(spec.r2 + 1);
        for (Drawings.Item it : objects) {
            if (it.x >= sx2 || it.x + it.w <= sx1 || it.y >= sy2 || it.y + it.h <= sy1) {
                continue;
            }
            ctx.check();
            g.save();
            g.clip(left[bodyCol0], top[bodyRow0], gridRight - left[bodyCol0], gridBottom - top[bodyRow0]);
            drawings.draw(g, it, pageX(it.x), pageY(it.y), s);
            g.restore();
        }
    }

    // ------------------------------------------------------------------ 하이퍼링크

    /** 셀 하이퍼링크 → PDF 링크 주석 (http·https·mailto만, 쪽에 보이는 셀만) */
    private void links(PDPage page) {
        try {
            for (XSSFHyperlink link : m.sheet.getHyperlinkList()) {
                String addr = link.getAddress();
                if (addr == null) {
                    continue;
                }
                String lower = addr.trim().toLowerCase(Locale.ROOT);
                if (!(lower.startsWith("http://") || lower.startsWith("https://") || lower.startsWith("mailto:"))) {
                    continue;
                }
                Integer i = rowPos.get(link.getFirstRow());
                Integer j = colPos.get(link.getFirstColumn());
                if (i == null || j == null || width[j] <= 0 || height[i] <= 0) {
                    continue;
                }
                PDAnnotationLink a = new PDAnnotationLink();
                PDBorderStyleDictionary b = new PDBorderStyleDictionary();
                b.setWidth(0);
                a.setBorderStyle(b);
                float ph = pl.paper.getHeight();
                a.setRectangle(new PDRectangle(left[j], ph - top[i + 1], width[j], height[i]));
                PDActionURI act = new PDActionURI();
                act.setURI(addr.trim());
                a.setAction(act);
                page.getAnnotations().add(a);
            }
        } catch (IOException | RuntimeException e) {
            ctx.report.warn("하이퍼링크를 넣을 수 없음");
        }
    }

    /** 정수 목록 → 배열 */
    private static int[] toArray(List<Integer> l) {
        int[] a = new int[l.size()];
        for (int i = 0; i < a.length; i++) {
            a[i] = l.get(i);
        }
        return a;
    }

    /** 격자 왼쪽 끝 (쪽 좌표) */
    float gridLeft() {
        return gridLeft;
    }

    /** 격자 위쪽 끝 (쪽 좌표) */
    float gridTop() {
        return gridTop;
    }
}
