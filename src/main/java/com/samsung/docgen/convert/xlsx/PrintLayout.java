package com.samsung.docgen.convert.xlsx;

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
import com.samsung.docgen.core.ConversionLimitException;

/**
 * 시트 하나의 인쇄 설정과 쪽 나누기 (Excel 페이지 설정 대화 상자의 내용).
 * <p>처리하는 설정: 용지 크기·방향, 여백, 머리글/바닥글 여백, 가운데 맞춤, 눈금선·행/열 머리글 인쇄,
 * 배율(10~400%) 또는 "n쪽에 맞춤", 인쇄 영역(여러 개 가능), 인쇄 제목(반복할 행·열), 수동 쪽 나누기,
 * 쪽 순서(행 우선/열 우선), 시작 쪽 번호.
 * <p>쪽 나누기는 Excel처럼 앞에서부터 쪽을 채워 나가며, 들어가지 않는 행·열에서 다음 쪽으로 넘깁니다.
 * 크기는 {@link SheetModel}의 인쇄 기준 너비·높이를 쓰므로 Excel과 같은 위치에서 나뉩니다.
 */
final class PrintLayout {

    /** 쪽 하나에 들어갈 행·열 범위 */
    static final class PageSpec {
        /** 행 범위 (r1~r2), 열 범위 (c1~c2) */
        int r1;
        int r2;
        int c1;
        int c2;
        /** 이 쪽 위에 인쇄 제목 행을 반복해 그리는지 (제목 행 아래 영역의 쪽만) */
        boolean titleRows;
        /** 이 쪽 왼쪽에 인쇄 제목 열을 반복해 그리는지 */
        boolean titleCols;
    }

    /** 용지 크기 (가로 방향이면 너비·높이를 바꾼 값, pt) */
    final PDRectangle paper;
    /** 여백 (pt, 엑셀은 인치로 저장) */
    final float marginLeft;
    final float marginRight;
    final float marginTop;
    final float marginBottom;
    /** 용지 위쪽 끝 ~ 머리글 거리 (pt) */
    final float headerMargin;
    /** 용지 아래쪽 끝 ~ 바닥글 거리 (pt) */
    final float footerMargin;
    /** 인쇄 내용을 가로·세로 가운데 맞춤 */
    final boolean centerH;
    final boolean centerV;
    /** 눈금선 인쇄 */
    final boolean gridlines;
    /** 행·열 머리글(1, 2, … / A, B, …) 인쇄 */
    final boolean headings;
    /** 인쇄 배율 (1 = 100%) */
    final float scale;
    /** 인쇄 제목: 모든 쪽 위에 반복할 행 (없으면 null) */
    final CellRangeAddress titleRows;
    /** 인쇄 제목: 모든 쪽 왼쪽에 반복할 열 (없으면 null) */
    final CellRangeAddress titleCols;
    /** 쪽 목록 (인쇄 순서대로) */
    final List<PageSpec> pages = new ArrayList<PageSpec>();
    /** 시작 쪽 번호 (지정하지 않았으면 -1) */
    final int firstPageNumber;

    /** 시트 모델 (인쇄 기준 크기) */
    private final SheetModel m;
    /** 수동 쪽 나누기: 이 행 다음에서 나눔 */
    private final Set<Integer> rowBreaks = new HashSet<Integer>();
    /** 수동 쪽 나누기: 이 열 다음에서 나눔 */
    private final Set<Integer> colBreaks = new HashSet<Integer>();

    /**
     * @param areas         인쇄할 영역 ({@link #areas}로 구함)
     * @param koreanDefault 용지 크기가 지정되지 않았을 때 A4 사용 (아니면 Letter, 엑셀 지역 기본값과 같음)
     * @throws ConversionLimitException 여백이 너무 커서 내용을 배치할 수 없을 때
     */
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

        // "n쪽에 맞춤"이면 배율을 찾고 수동 나누기는 무시 (Excel 동작), 아니면 지정 배율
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

        // 쪽 순서: 행 우선(왼쪽→오른쪽 후 아래) 또는 열 우선(아래로 먼저, 엑셀 기본)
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

    /** 행 범위·열 범위 하나로 쪽 추가 */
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

    /** 행 머리글 열의 너비 (5자리 행 번호가 들어갈 폭 + 여백) */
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

    /** 배율 sc에서 모든 영역이 가로 fw쪽·세로 fh쪽 안에 들어가는지 (0이면 그 방향 제한 없음) */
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

    /** 엑셀 용지 번호 → 용지 크기 (pt, 세로 방향). 모르는 번호는 A4 */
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

    /**
     * 인쇄 영역: 정의된 인쇄 영역(쉼표로 여러 개 가능)이 있으면 그것을, 없으면 사용 범위(값·서식·그림이 있는 범위).
     * 빈 시트면 빈 목록.
     */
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

    /** 인쇄 영역 문자열을 쉼표로 나눔 (작은따옴표로 감싼 시트 이름 안의 쉼표는 무시) */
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

    /** 열 문자(A, AB, …) → 열 번호 (0부터) */
    private static int colIndex(String letters) {
        int c = 0;
        for (char ch : letters.toUpperCase().toCharArray()) {
            c = c * 26 + (ch - 'A' + 1);
        }
        return c - 1;
    }

    /** a부터 b까지 정수 목록 */
    static List<Integer> range(int a, int b) {
        Integer[] arr = new Integer[Math.max(0, b - a + 1)];
        for (int i = 0; i < arr.length; i++) {
            arr[i] = a + i;
        }
        return Arrays.asList(arr);
    }
}
