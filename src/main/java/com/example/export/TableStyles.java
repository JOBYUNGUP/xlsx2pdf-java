package com.example.export;

import java.util.ArrayList;
import java.util.List;

import org.apache.poi.ss.usermodel.DifferentialStyleProvider;
import org.apache.poi.ss.usermodel.TableStyle;
import org.apache.poi.ss.usermodel.TableStyleInfo;
import org.apache.poi.ss.usermodel.TableStyleType;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;

/** Excel 표(목록)의 스타일 (머리글 색, 줄무늬, 첫 열 강조 등) */
final class TableStyles {

    private static final class Entry {
        int r1;
        int c1;
        int r2;
        int c2;
        int header;
        int totals;
        TableStyle style;
        TableStyleInfo info;
    }

    private final List<Entry> tables = new ArrayList<Entry>();
    private final Styles styles;

    TableStyles(XSSFSheet sheet, Styles styles, ConversionReport report) {
        this.styles = styles;
        for (XSSFTable t : sheet.getTables()) {
            try {
                TableStyleInfo info = t.getStyle();
                if (info == null || info.getStyle() == null) {
                    continue;
                }
                AreaReference a = t.getArea();
                CellReference f = a.getFirstCell();
                CellReference l = a.getLastCell();
                Entry e = new Entry();
                e.r1 = f.getRow();
                e.c1 = f.getCol();
                e.r2 = l.getRow();
                e.c2 = l.getCol();
                e.header = t.getHeaderRowCount();
                e.totals = t.getTotalsRowCount();
                e.info = info;
                e.style = info.getStyle();
                tables.add(e);
            } catch (RuntimeException ex) {
                report.warn("표 스타일을 읽을 수 없음: " + t.getName());
            }
        }
    }

    boolean isEmpty() {
        return tables.isEmpty();
    }

    /** 표 안의 셀이면 표 스타일 적용 (셀에 직접 지정한 서식이 우선) */
    void apply(CellLook look, int r, int c, boolean cellHasFill, boolean cellHasDefaultFont) {
        for (Entry e : tables) {
            if (r < e.r1 || r > e.r2 || c < e.c1 || c > e.c2) {
                continue;
            }
            int dataFirst = e.r1 + e.header;
            int dataLast = e.r2 - e.totals;
            boolean header = r < dataFirst;
            boolean total = r > dataLast;

            List<TableStyleType> order = new ArrayList<TableStyleType>();
            order.add(TableStyleType.wholeTable);
            if (e.info.isShowColumnStripes() && !header && !total) {
                int size = stripe(e.style, TableStyleType.firstColumnStripe);
                int size2 = stripe(e.style, TableStyleType.secondColumnStripe);
                int pos = (c - e.c1) % (size + size2);
                order.add(pos < size ? TableStyleType.firstColumnStripe : TableStyleType.secondColumnStripe);
            }
            if (e.info.isShowRowStripes() && !header && !total) {
                int size = stripe(e.style, TableStyleType.firstRowStripe);
                int size2 = stripe(e.style, TableStyleType.secondRowStripe);
                int pos = (r - dataFirst) % (size + size2);
                order.add(pos < size ? TableStyleType.firstRowStripe : TableStyleType.secondRowStripe);
            }
            if (e.info.isShowLastColumn() && c == e.c2) {
                order.add(TableStyleType.lastColumn);
            }
            if (e.info.isShowFirstColumn() && c == e.c1) {
                order.add(TableStyleType.firstColumn);
            }
            if (header) {
                order.add(TableStyleType.headerRow);
                if (c == e.c1) {
                    order.add(TableStyleType.firstHeaderCell);
                }
                if (c == e.c2) {
                    order.add(TableStyleType.lastHeaderCell);
                }
            }
            if (total) {
                order.add(TableStyleType.totalRow);
                if (c == e.c1) {
                    order.add(TableStyleType.firstTotalCell);
                }
                if (c == e.c2) {
                    order.add(TableStyleType.lastTotalCell);
                }
            }

            CellLook layered = new CellLook();
            layered.font = look.font.copy();
            boolean anyFill = false;
            for (TableStyleType type : order) {
                DifferentialStyleProvider p;
                try {
                    p = e.style.getStyle(type);
                } catch (RuntimeException ex) {
                    p = null;
                }
                if (p == null) {
                    continue;
                }
                if (p.getPatternFormatting() != null) {
                    styles.applyFill(layered, p.getPatternFormatting());
                    anyFill = true;
                }
                // 영역 가장자리면 바깥 테두리, 안쪽이면 안쪽 가로/세로 테두리
                boolean whole = type == TableStyleType.wholeTable;
                int top = whole ? e.r1 : regionTop(type, e, r);
                int bottom = whole ? e.r2 : regionBottom(type, e, r);
                int left = whole ? e.c1 : regionLeft(type, e, c);
                int right = whole ? e.c2 : regionRight(type, e, c);
                styles.applyBorders(layered, p.getBorderFormatting(), r == top, r == bottom, c == left, c == right, false);
                if (cellHasDefaultFont) {
                    layered.font.apply(p.getFontFormatting(), styles.colors(), false);
                }
            }
            if (!cellHasFill && anyFill) {
                look.fill = layered.fill;
                look.pattern = layered.pattern;
                look.patternColor = layered.patternColor;
            }
            if (!look.top.visible()) {
                look.top = layered.top;
            }
            if (!look.bottom.visible()) {
                look.bottom = layered.bottom;
            }
            if (!look.left.visible()) {
                look.left = layered.left;
            }
            if (!look.right.visible()) {
                look.right = layered.right;
            }
            if (cellHasDefaultFont) {
                look.font = layered.font;
            }
            return;
        }
    }

    private static int stripe(TableStyle s, TableStyleType t) {
        try {
            DifferentialStyleProvider p = s.getStyle(t);
            return p == null || p.getStripeSize() < 1 ? 1 : p.getStripeSize();
        } catch (RuntimeException e) {
            return 1;
        }
    }

    private static int regionTop(TableStyleType t, Entry e, int r) {
        switch (t) {
            case headerRow:
            case firstHeaderCell:
            case lastHeaderCell:
                return e.r1;
            case totalRow:
            case firstTotalCell:
            case lastTotalCell:
                return e.r2 - e.totals + 1;
            case firstColumn:
            case lastColumn:
            case firstColumnStripe:
            case secondColumnStripe:
                return e.r1;
            default:
                return r; // 줄무늬 행: 행 단위
        }
    }

    private static int regionBottom(TableStyleType t, Entry e, int r) {
        switch (t) {
            case headerRow:
            case firstHeaderCell:
            case lastHeaderCell:
                return e.r1 + e.header - 1;
            case totalRow:
            case firstTotalCell:
            case lastTotalCell:
            case firstColumn:
            case lastColumn:
            case firstColumnStripe:
            case secondColumnStripe:
                return e.r2;
            default:
                return r;
        }
    }

    private static int regionLeft(TableStyleType t, Entry e, int c) {
        switch (t) {
            case firstColumn:
            case lastColumn:
            case firstColumnStripe:
            case secondColumnStripe:
            case firstHeaderCell:
            case lastHeaderCell:
            case firstTotalCell:
            case lastTotalCell:
                return c;
            default:
                return e.c1;
        }
    }

    private static int regionRight(TableStyleType t, Entry e, int c) {
        switch (t) {
            case firstColumn:
            case lastColumn:
            case firstColumnStripe:
            case secondColumnStripe:
            case firstHeaderCell:
            case lastHeaderCell:
            case firstTotalCell:
            case lastTotalCell:
                return c;
            default:
                return e.c2;
        }
    }
}
