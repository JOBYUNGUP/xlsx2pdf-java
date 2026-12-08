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
    /** 화면 열 너비 (자동 행 높이 계산용, 인쇄 모드에서도 Excel은 화면 기준으로 계산) */
    private final float[] screenColWidth;
    /** 인쇄 모드: Excel 인쇄처럼 열 너비·행 높이를 프린터 기준으로 다시 계산 */
    final boolean print;
    private float[] colStart; // 누적
    private final Map<Integer, Float> rowHeight = new HashMap<Integer, Float>();
    private float[] rowStart = new float[0];
    private final float defaultRowHeight;
    private final boolean defaultRowsHidden;

    private final Map<Long, CellRangeAddress> merged = new HashMap<Long, CellRangeAddress>();
    private final List<CellRangeAddress> largeMerged = new ArrayList<CellRangeAddress>();

    SheetModel(XSSFSheet sheet, Context ctx) {
        this(sheet, ctx, false);
    }

    SheetModel(XSSFSheet sheet, Context ctx, boolean print) {
        this.sheet = sheet;
        this.print = print;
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
        // 기본 열 너비(저장 단위 문자 수, 여백 포함): 화면 픽셀 / 최대 숫자 폭
        double defaultChars = defaultWidthPx / mdw;
        if (fmt != null && fmt.isSetDefaultColWidth()) {
            defaultChars = fmt.getDefaultColWidth();
        }
        screenColWidth = print ? new float[MAX_COL + 1] : colWidth;
        Arrays.fill(screenColWidth, defaultWidthPx * PX);
        if (print) {
            Arrays.fill(colWidth, printWidth(defaultChars));
        }
        for (org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCols cols : sheet.getCTWorksheet().getColsArray()) {
            for (CTCol col : cols.getColArray()) {
                int min = (int) Math.max(1, col.getMin()) - 1;
                int max = (int) Math.min(MAX_COL + 1, col.getMax()) - 1;
                float w = col.getHidden() ? 0
                        : col.isSetWidth() ? widthToPx(col.getWidth()) * PX : defaultWidthPx * PX;
                float pw = col.getHidden() ? 0
                        : printWidth(col.isSetWidth() ? col.getWidth() : defaultChars);
                for (int c = min; c <= max; c++) {
                    screenColWidth[c] = w;
                    if (print) {
                        colWidth[c] = pw;
                    }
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

    /** 인쇄 열 너비 (pt): 문자 수 × 인쇄 1자 픽셀(600dpi) */
    private float printWidth(double chars) {
        if (chars <= 0) {
            return 0;
        }
        return Math.round(chars * ctx.printCharPx600) * 72f / 600f;
    }

    /** 화면 열 너비 (pt) */
    float screenColWidth(int c) {
        return c < 0 || c > MAX_COL ? 0 : screenColWidth[c];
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
        if (print && v > 0) {
            // 인쇄 행 높이: 화면 높이 × (인쇄 기본 행 / 화면 기본 행), 600dpi 픽셀 단위로 버림 (Excel 측정)
            v = (float) Math.floor(v * 600f / 72f * ctx.printRowFactor + 1e-3) * 72f / 600f;
        }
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
            boolean blank = cell.getCellType() == CellType.BLANK;
            CellValues.Content content = blank ? null : ctx.values.content(cell);
            boolean cjk = content != null && TextLayout.hasCjk(content.runs);
            // Excel 자동 맞춤 행 높이 = 줄 수 × 줄 간격 (측정값)
            float lh = ctx.layout.cellLineHeight(look.font, cjk);
            float need = lh;
            if (!blank && look.wrap && look.rotation == 0) {
                float width = screenColWidth(c) - 2 * Page.PAD - look.indent * 9 * PX;
                List<TextLayout.Line> lines = ctx.layout.layout(content.runs, look.font, Math.max(1, width), 1f);
                float total = 0;
                for (TextLayout.Line l : lines) {
                    total += l.cellHeight();
                }
                need = Math.max(need, total);
            } else if (!blank && look.rotation != 0) {
                float w = ctx.layout.width(content.text(), look.font, 1f);
                float fh = ctx.layout.lineHeight(look.font);
                if (look.rotation == 255) {
                    need = Math.max(need, rowPx(fh * content.text().length()));
                } else {
                    double a = Math.toRadians(look.rotation > 90 ? look.rotation - 90 : look.rotation);
                    need = Math.max(need, rowPx((float) (w * Math.sin(a) + fh * Math.cos(a))));
                }
            } else if (!blank) {
                // 서식 있는 텍스트의 큰 글꼴
                for (CellValues.Run run : content.runs) {
                    if (run.style != null) {
                        need = Math.max(need, ctx.layout.cellLineHeight(TextLayout.merge(look.font, run.style), cjk));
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
