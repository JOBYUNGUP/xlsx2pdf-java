package com.example.export;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashSet;
import java.util.List;
import java.util.Set;

import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.poi.ss.usermodel.PrintSetup;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTPageSetup;

/** 인쇄 설정과 쪽 나누기 (Excel의 인쇄 영역, 배율, 자동 맞춤, 인쇄 제목, 수동 나누기, 쪽 순서) */
final class PrintLayout {

    /** 쪽 하나에 들어갈 행·열 범위 */
    static final class PageSpec {
        int r1;
        int r2;
        int c1;
        int c2;
        boolean titleRows;
        boolean titleCols;
    }

    final PDRectangle paper;
    final float marginLeft;
    final float marginRight;
    final float marginTop;
    final float marginBottom;
    final float headerMargin;
    final float footerMargin;
    final boolean centerH;
    final boolean centerV;
    final boolean gridlines;
    final boolean headings;
    final float scale;
    final CellRangeAddress titleRows;
    final CellRangeAddress titleCols;
    final List<PageSpec> pages = new ArrayList<PageSpec>();
    final int firstPageNumber;

    private final SheetModel m;
    private final Set<Integer> rowBreaks = new HashSet<Integer>();
    private final Set<Integer> colBreaks = new HashSet<Integer>();

    PrintLayout(SheetModel m, List<CellRangeAddress> areas, boolean koreanDefault) throws ConversionLimitException {
        this.m = m;
        XSSFSheet s = m.sheet;
        PrintSetup ps = s.getPrintSetup();
        CTPageSetup cps = s.getCTWorksheet().isSetPageSetup() ? s.getCTWorksheet().getPageSetup() : null;

        PDRectangle p = paper(cps != null && cps.isSetPaperSize() ? ps.getPaperSize()
                : (koreanDefault ? PrintSetup.A4_PAPERSIZE : PrintSetup.LETTER_PAPERSIZE));
        this.paper = ps.getLandscape() ? new PDRectangle(p.getHeight(), p.getWidth()) : p;
        this.marginLeft = (float) (s.getMargin(Sheet.LeftMargin) * 72);
        this.marginRight = (float) (s.getMargin(Sheet.RightMargin) * 72);
        this.marginTop = (float) (s.getMargin(Sheet.TopMargin) * 72);
        this.marginBottom = (float) (s.getMargin(Sheet.BottomMargin) * 72);
        this.headerMargin = (float) (s.getMargin(Sheet.HeaderMargin) * 72);
        this.footerMargin = (float) (s.getMargin(Sheet.FooterMargin) * 72);
        this.centerH = s.getHorizontallyCenter();
        this.centerV = s.getVerticallyCenter();
        this.gridlines = s.isPrintGridlines();
        this.headings = s.isPrintRowAndColumnHeadings();
        this.firstPageNumber = cps != null && cps.isSetUseFirstPageNumber() && cps.getUseFirstPageNumber()
                ? (int) cps.getFirstPageNumber() : -1;

        for (int b : s.getRowBreaks()) {
            rowBreaks.add(b);
        }
        for (int b : s.getColumnBreaks()) {
            colBreaks.add(b);
        }
        this.titleRows = s.getRepeatingRows();
        this.titleCols = s.getRepeatingColumns();

        float availW = paper.getWidth() - marginLeft - marginRight - (headings ? headingWidth() : 0);
        float availH = paper.getHeight() - marginTop - marginBottom - (headings ? m.ctx.defaultRowHeightPt : 0);
        if (availW < 20 || availH < 20) {
            throw new ConversionLimitException("인쇄 여백이 너무 커서 내용을 배치할 수 없습니다: " + s.getSheetName());
        }

        boolean fit = s.getFitToPage();
        float sc;
        if (fit) {
            int fw = cps != null && cps.isSetFitToWidth() ? (int) cps.getFitToWidth() : 1;
            int fh = cps != null && cps.isSetFitToHeight() ? (int) cps.getFitToHeight() : 1;
            sc = fitScale(areas, availW, availH, fw, fh);
        } else {
            int pct = cps != null && cps.isSetScale() ? (int) cps.getScale() : 100;
            sc = Math.max(10, Math.min(400, pct)) / 100f;
        }
        this.scale = sc;

        boolean overThenDown = ps.getLeftToRight();
        for (CellRangeAddress a : areas) {
            List<int[]> rows = split(a.getFirstRow(), a.getLastRow(), availH / sc, true, !fit);
            List<int[]> cols = split(a.getFirstColumn(), a.getLastColumn(), availW / sc, false, !fit);
            if (overThenDown) {
                for (int[] r : rows) {
                    for (int[] c : cols) {
                        add(r, c);
                    }
                }
            } else {
                for (int[] c : cols) {
                    for (int[] r : rows) {
                        add(r, c);
                    }
                }
            }
        }
    }

    private void add(int[] r, int[] c) {
        PageSpec p = new PageSpec();
        p.r1 = r[0];
        p.r2 = r[1];
        p.c1 = c[0];
        p.c2 = c[1];
        p.titleRows = titleRows != null && r[0] > titleRows.getLastRow();
        p.titleCols = titleCols != null && c[0] > titleCols.getLastColumn();
        pages.add(p);
    }

    float headingWidth() {
        return m.ctx.layout.width("10000", m.ctx.defaultFont, 1f) + 6;
    }

    /** Excel 자동 맞춤: 지정한 쪽 수에 들어가는 가장 큰 정수 배율(10~100%) */
    private float fitScale(List<CellRangeAddress> areas, float availW, float availH, int fw, int fh) {
        int lo = 10;
        int hi = 100;
        while (lo < hi) {
            int mid = (lo + hi + 1) / 2;
            if (fits(areas, availW, availH, fw, fh, mid / 100f)) {
                lo = mid;
            } else {
                hi = mid - 1;
            }
        }
        return lo / 100f;
    }

    private boolean fits(List<CellRangeAddress> areas, float availW, float availH, int fw, int fh, float sc) {
        for (CellRangeAddress a : areas) {
            if (fw > 0 && split(a.getFirstColumn(), a.getLastColumn(), availW / sc, false, false).size() > fw) {
                return false;
            }
            if (fh > 0 && split(a.getFirstRow(), a.getLastRow(), availH / sc, true, false).size() > fh) {
                return false;
            }
        }
        return true;
    }

    /** 앞에서부터 채우는 방식으로 나눔 (인쇄 제목 공간, 수동 나누기 반영) */
    private List<int[]> split(int first, int last, float avail, boolean rows, boolean manualBreaks) {
        List<int[]> out = new ArrayList<int[]>();
        CellRangeAddress title = rows ? titleRows : titleCols;
        float titleSize = 0;
        if (title != null) {
            int t1 = rows ? title.getFirstRow() : title.getFirstColumn();
            int t2 = rows ? title.getLastRow() : title.getLastColumn();
            for (int i = t1; i <= t2; i++) {
                titleSize += rows ? m.rowHeight(i) : m.colWidth(i);
            }
        }
        int titleLast = title == null ? -1 : (rows ? title.getLastRow() : title.getLastColumn());
        int start = first;
        int guard = 0;
        while (start <= last) {
            if (++guard > 100000) {
                break;
            }
            float room = avail - (start > titleLast && title != null ? titleSize : 0);
            if (room < avail * 0.1f) {
                room = avail * 0.1f;
            }
            float acc = 0;
            int i = start;
            while (i <= last) {
                if (i > start && manualBreaks && (rows ? rowBreaks.contains(i) : colBreaks.contains(i))) {
                    break;
                }
                float sz = rows ? m.rowHeight(i) : m.colWidth(i);
                if (acc + sz > room + 0.01f && i > start) {
                    break;
                }
                acc += sz;
                i++;
            }
            out.add(new int[] {start, i - 1});
            start = i;
        }
        // 숨겨진 행·열만 있는 쪽 제거
        List<int[]> visible = new ArrayList<int[]>();
        for (int[] seg : out) {
            float sz = 0;
            for (int i = seg[0]; i <= seg[1]; i++) {
                sz += rows ? m.rowHeight(i) : m.colWidth(i);
            }
            if (sz > 0) {
                visible.add(seg);
            }
        }
        return visible.isEmpty() ? out : visible;
    }

    static PDRectangle paper(int code) {
        switch (code) {
            case PrintSetup.LETTER_PAPERSIZE:
            case PrintSetup.LETTER_SMALL_PAGESIZE:
                return new PDRectangle(612, 792);
            case 3: // Tabloid
                return new PDRectangle(792, 1224);
            case PrintSetup.LEGAL_PAPERSIZE:
                return new PDRectangle(612, 1008);
            case PrintSetup.EXECUTIVE_PAPERSIZE:
                return new PDRectangle(522, 756);
            case PrintSetup.A3_PAPERSIZE:
                return new PDRectangle(842, 1191);
            case PrintSetup.A4_PAPERSIZE:
            case PrintSetup.A4_SMALL_PAPERSIZE:
                return new PDRectangle(595.28f, 841.89f);
            case PrintSetup.A5_PAPERSIZE:
                return new PDRectangle(419.53f, 595.28f);
            case PrintSetup.B4_PAPERSIZE:
                return new PDRectangle(728.5f, 1031.8f);
            case PrintSetup.B5_PAPERSIZE:
                return new PDRectangle(515.9f, 728.5f);
            case 66: // A2
                return new PDRectangle(1190.55f, 1683.78f);
            default:
                return new PDRectangle(595.28f, 841.89f);
        }
    }

    static List<CellRangeAddress> areas(SheetModel m, List<Drawings.Item> objects) {
        String pa = m.sheet.getWorkbook().getPrintArea(m.sheet.getWorkbook().getSheetIndex(m.sheet));
        List<CellRangeAddress> out = new ArrayList<CellRangeAddress>();
        if (pa != null && !pa.contains("#REF")) {
            for (String part : splitAreas(pa)) {
                String ref = part.substring(part.lastIndexOf('!') + 1).replace("$", "").trim();
                try {
                    CellRangeAddress a;
                    if (ref.matches("[A-Za-z]+:[A-Za-z]+")) { // 열 전체
                        CellRangeAddress used = m.usedRange(objects);
                        int lr = used == null ? 0 : used.getLastRow();
                        String[] c = ref.split(":");
                        a = new CellRangeAddress(0, lr, colIndex(c[0]), colIndex(c[1]));
                    } else if (ref.matches("\\d+:\\d+")) { // 행 전체
                        CellRangeAddress used = m.usedRange(objects);
                        int lc = used == null ? 0 : used.getLastColumn();
                        String[] r = ref.split(":");
                        a = new CellRangeAddress(Integer.parseInt(r[0]) - 1, Integer.parseInt(r[1]) - 1, 0, lc);
                    } else {
                        a = CellRangeAddress.valueOf(ref);
                    }
                    out.add(a);
                } catch (RuntimeException ignore) {
                    // 잘못된 인쇄 영역
                }
            }
        }
        if (out.isEmpty()) {
            CellRangeAddress used = m.usedRange(objects);
            if (used != null) {
                out.add(used);
            }
        }
        return out;
    }

    private static List<String> splitAreas(String pa) {
        List<String> out = new ArrayList<String>();
        StringBuilder sb = new StringBuilder();
        boolean quote = false;
        for (char ch : pa.toCharArray()) {
            if (ch == '\'') {
                quote = !quote;
            }
            if (ch == ',' && !quote) {
                out.add(sb.toString());
                sb.setLength(0);
            } else {
                sb.append(ch);
            }
        }
        out.add(sb.toString());
        return out;
    }

    private static int colIndex(String letters) {
        int c = 0;
        for (char ch : letters.toUpperCase().toCharArray()) {
            c = c * 26 + (ch - 'A' + 1);
        }
        return c - 1;
    }

    static List<Integer> range(int a, int b) {
        Integer[] arr = new Integer[Math.max(0, b - a + 1)];
        for (int i = 0; i < arr.length; i++) {
            arr[i] = a + i;
        }
        return Arrays.asList(arr);
    }
}
