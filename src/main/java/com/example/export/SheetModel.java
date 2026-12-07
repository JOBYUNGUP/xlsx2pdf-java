package com.example.export;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCol;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTSheetFormatPr;

/**
 * 시트의 기하 정보 (열 너비, 행 높이, 병합, 사용 범위).
 * 크기는 모두 pt (Excel 화면 96dpi 픽셀 × 0.75).
 */
final class SheetModel {

    static final int MAX_COL = 16383;
    static final int MAX_ROW = 1048575;
    private static final float PX = 0.75f;

    final XSSFSheet sheet;
    final Context ctx;
    final TableStyles tables;
    final CondFormats condFormats;
    final float mdw; // 기본 글꼴의 최대 숫자 폭 (px)

    private final float[] colWidth = new float[MAX_COL + 1];
    private float[] colStart; // 누적
    private final Map<Integer, Float> rowHeight = new HashMap<Integer, Float>();
    private float[] rowStart = new float[0];
    private final float defaultRowHeight;
    private final boolean defaultRowsHidden;

    private final Map<Long, CellRangeAddress> merged = new HashMap<Long, CellRangeAddress>();
    private final List<CellRangeAddress> largeMerged = new ArrayList<CellRangeAddress>();

    SheetModel(XSSFSheet sheet, Context ctx) {
        this.sheet = sheet;
        this.ctx = ctx;
        this.tables = new TableStyles(sheet, ctx.styles, ctx.report);
        this.condFormats = new CondFormats(sheet, ctx.values, ctx.styles, ctx.report);
        this.mdw = ctx.maxDigitWidth;

        CTSheetFormatPr fmt = sheet.getCTWorksheet().getSheetFormatPr();
        // 열 너비
        float defaultWidthPx;
        if (fmt != null && fmt.isSetDefaultColWidth()) {
            defaultWidthPx = widthToPx(fmt.getDefaultColWidth());
        } else {
            long base = fmt != null && fmt.isSetBaseColWidth() ? fmt.getBaseColWidth() : 8;
            float px = base * mdw + 5;
            defaultWidthPx = (float) (Math.ceil(px / 8) * 8);
        }
        Arrays.fill(colWidth, defaultWidthPx * PX);
        for (org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCols cols : sheet.getCTWorksheet().getColsArray()) {
            for (CTCol col : cols.getColArray()) {
                int min = (int) Math.max(1, col.getMin()) - 1;
                int max = (int) Math.min(MAX_COL + 1, col.getMax()) - 1;
                float w = col.getHidden() ? 0
                        : col.isSetWidth() ? widthToPx(col.getWidth()) * PX : defaultWidthPx * PX;
                for (int c = min; c <= max; c++) {
                    colWidth[c] = w;
                }
            }
        }
        // 행 높이 기본값: 기본 글꼴 기준으로 계산 (사용자 지정 기본 높이가 있으면 그 값)
        float computed = ctx.defaultRowHeightPt;
        if (fmt != null && fmt.getCustomHeight() && fmt.getDefaultRowHeight() > 0) {
            computed = (float) fmt.getDefaultRowHeight();
        }
        this.defaultRowHeight = computed;
        this.defaultRowsHidden = fmt != null && fmt.getZeroHeight();

        for (CellRangeAddress m : sheet.getMergedRegions()) {
            long area = (long) (m.getLastRow() - m.getFirstRow() + 1) * (m.getLastColumn() - m.getFirstColumn() + 1);
            if (area > 20000) {
                largeMerged.add(m);
                continue;
            }
            for (int r = m.getFirstRow(); r <= m.getLastRow(); r++) {
                for (int c = m.getFirstColumn(); c <= m.getLastColumn(); c++) {
                    merged.put(key(r, c), m);
                }
            }
        }
    }

    /** Excel 열 너비(문자 수) → 픽셀 */
    private float widthToPx(double width) {
        double px = Math.floor(((256 * width + Math.floor(128 / mdw)) / 256) * mdw);
        return (float) Math.max(0, px);
    }

    static long key(int r, int c) {
        return ((long) r << 16) | c;
    }

    // ------------------------------------------------------------------ 열

    float colWidth(int c) {
        return c < 0 || c > MAX_COL ? 0 : colWidth[c];
    }

    /** 열 시작 위치 (시트 왼쪽 기준) */
    float colX(int c) {
        if (colStart == null) {
            colStart = new float[MAX_COL + 2];
            for (int i = 0; i <= MAX_COL; i++) {
                colStart[i + 1] = colStart[i] + colWidth[i];
            }
        }
        return colStart[Math.max(0, Math.min(MAX_COL + 1, c))];
    }

    // ------------------------------------------------------------------ 행

    float rowHeight(int r) {
        Float h = rowHeight.get(r);
        if (h != null) {
            return h;
        }
        float v = computeRowHeight(r);
        rowHeight.put(r, v);
        return v;
    }

    float rowY(int r) {
        if (r >= rowStart.length - 1) {
            int n = Math.min(MAX_ROW + 2, Math.max(r + 2, rowStart.length * 2));
            float[] a = Arrays.copyOf(rowStart, n);
            int from = Math.max(1, rowStart.length);
            if (rowStart.length == 0) {
                a[0] = 0;
            }
            for (int i = from; i < n; i++) {
                a[i] = a[i - 1] + rowHeight(i - 1);
            }
            rowStart = a;
        }
        return rowStart[Math.max(0, r)];
    }

    private float computeRowHeight(int r) {
        XSSFRow row = sheet.getRow(r);
        if (row == null) {
            return defaultRowsHidden ? 0 : defaultRowHeight;
        }
        if (row.getZeroHeight()) {
            return 0;
        }
        if (row.getCTRow().isSetHt()) {
            return (float) row.getCTRow().getHt();
        }
        // 높이가 저장되지 않은 행은 Excel처럼 내용에 맞춤
        float h = defaultRowHeight;
        for (int c = Math.max(0, row.getFirstCellNum()); c < row.getLastCellNum() && c <= MAX_COL; c++) {
            XSSFCell cell = row.getCell(c);
            if (cell == null || mergedAt(r, c) != null && isMergedMultiRow(r, c)) {
                continue;
            }
            CellLook look = ctx.styles.base(cell.getCellStyle());
            float lh = ctx.layout.lineHeight(look.font);
            float need = rowPx(lh);
            if (cell.getCellType() != CellType.BLANK && look.wrap && look.rotation == 0) {
                CellValues.Content content = ctx.values.content(cell);
                float width = colWidth(c) - 2 * Page.PAD - look.indent * 9 * PX;
                List<TextLayout.Line> lines = ctx.layout.layout(content.runs, look.font, Math.max(1, width), 1f);
                float total = 0;
                for (TextLayout.Line l : lines) {
                    total += l.height();
                }
                need = Math.max(need, rowPx(total));
            } else if (cell.getCellType() != CellType.BLANK && look.rotation != 0) {
                CellValues.Content content = ctx.values.content(cell);
                float w = ctx.layout.width(content.text(), look.font, 1f);
                if (look.rotation == 255) {
                    need = Math.max(need, rowPx(lh * content.text().length()));
                } else {
                    double a = Math.toRadians(look.rotation > 90 ? look.rotation - 90 : look.rotation);
                    need = Math.max(need, rowPx((float) (w * Math.sin(a) + lh * Math.cos(a))));
                }
            }
            if (cell.getCellType() != CellType.BLANK) {
                // 서식 있는 텍스트의 큰 글꼴
                CellValues.Content content = ctx.values.content(cell);
                for (CellValues.Run run : content.runs) {
                    if (run.style != null) {
                        need = Math.max(need, rowPx(ctx.layout.lineHeight(TextLayout.merge(look.font, run.style))));
                    }
                }
            }
            h = Math.max(h, need);
        }
        return Math.min(409.5f, h);
    }

    /** 글자 높이(pt) → Excel 행 높이(pt): 픽셀 올림 + 여백 2px */
    static float rowPx(float textPt) {
        float px = (float) Math.ceil(textPt / PX - 0.01f) + 2;
        return px * PX;
    }

    private boolean isMergedMultiRow(int r, int c) {
        CellRangeAddress m = mergedAt(r, c);
        return m != null && m.getFirstRow() != m.getLastRow();
    }

    // ------------------------------------------------------------------ 병합

    CellRangeAddress mergedAt(int r, int c) {
        CellRangeAddress m = merged.get(key(r, c));
        if (m != null || largeMerged.isEmpty()) {
            return m;
        }
        for (CellRangeAddress l : largeMerged) {
            if (l.isInRange(r, c)) {
                return l;
            }
        }
        return null;
    }

    XSSFCell cell(int r, int c) {
        XSSFRow row = sheet.getRow(r);
        return row == null ? null : row.getCell(c);
    }

    // ------------------------------------------------------------------ 서식

    /** 셀 최종 서식 (셀 서식 → 표 스타일 → 조건부 서식) */
    CellLook look(int r, int c) {
        XSSFCell cell = cell(r, c);
        org.apache.poi.xssf.usermodel.XSSFCellStyle style = cell != null ? cell.getCellStyle() : styleOfEmpty(r, c);
        CellLook base = ctx.styles.base(style);
        boolean needTable = !tables.isEmpty();
        boolean needCf = !condFormats.isEmpty();
        if (!needTable && !needCf) {
            return base;
        }
        CellLook l = base.copy();
        if (needTable) {
            boolean defaultFont = style == null || style.getFontIndexAsInt() == 0;
            tables.apply(l, r, c, base.hasFill(), defaultFont);
        }
        if (needCf) {
            condFormats.apply(l, r, c);
        }
        return l;
    }

    /** 값이 없는 셀: 행 또는 열 서식 */
    private org.apache.poi.xssf.usermodel.XSSFCellStyle styleOfEmpty(int r, int c) {
        XSSFRow row = sheet.getRow(r);
        if (row != null && row.isFormatted()) {
            return row.getRowStyle();
        }
        try {
            org.apache.poi.ss.usermodel.CellStyle cs = sheet.getColumnStyle(c);
            if (cs instanceof org.apache.poi.xssf.usermodel.XSSFCellStyle && cs.getIndex() != 0) {
                return (org.apache.poi.xssf.usermodel.XSSFCellStyle) cs;
            }
        } catch (RuntimeException ignore) {
            // 열 서식 없음
        }
        return null;
    }

    /** 인쇄 영역이 없을 때 출력할 범위: 값이나 눈에 보이는 서식이 있는 셀, 병합, 그림 */
    CellRangeAddress usedRange(List<Drawings.Item> objects) {
        int lastRow = -1;
        int lastCol = -1;
        for (org.apache.poi.ss.usermodel.Row row0 : sheet) {
            XSSFRow row = (XSSFRow) row0;
            for (org.apache.poi.ss.usermodel.Cell c0 : row) {
                XSSFCell cell = (XSSFCell) c0;
                boolean used = CellValues.hasValue(cell);
                if (!used) {
                    CellLook l = ctx.styles.base(cell.getCellStyle());
                    used = l.hasFill() || l.top.visible() || l.bottom.visible() || l.left.visible()
                            || l.right.visible() || l.diagonalUp || l.diagonalDown;
                }
                if (used) {
                    lastRow = Math.max(lastRow, cell.getRowIndex());
                    lastCol = Math.max(lastCol, cell.getColumnIndex());
                }
            }
        }
        for (CellRangeAddress m : sheet.getMergedRegions()) {
            if (m.getFirstRow() <= lastRow + 1 || lastRow < 0) {
                lastRow = Math.max(lastRow, m.getLastRow());
                lastCol = Math.max(lastCol, m.getLastColumn());
            }
        }
        if (objects != null) {
            for (Drawings.Item it : objects) {
                lastRow = Math.max(lastRow, rowAt(it.y + it.h - 0.01f));
                lastCol = Math.max(lastCol, colAt(it.x + it.w - 0.01f));
            }
        }
        if (lastRow < 0) {
            return null;
        }
        return new CellRangeAddress(0, Math.min(lastRow, MAX_ROW), 0, Math.min(lastCol, MAX_COL));
    }

    int colAt(float x) {
        int lo = 0;
        int hi = MAX_COL;
        while (lo < hi) {
            int mid = (lo + hi + 1) >>> 1;
            if (colX(mid) <= x) {
                lo = mid;
            } else {
                hi = mid - 1;
            }
        }
        return lo;
    }

    int rowAt(float y) {
        int r = 0;
        while (r < MAX_ROW && rowY(r + 1) <= y) {
            r++;
            if (r > 2000000) {
                break;
            }
        }
        return r;
    }
}
