package com.samsung.docgen.convert.html;

import java.awt.Color;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFHyperlink;
import com.samsung.docgen.convert.xlsx.CellLook;
import com.samsung.docgen.convert.xlsx.CellValues;
import com.samsung.docgen.convert.xlsx.Context;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.template.FieldLocator;
import com.samsung.docgen.render.html.Html;
import com.samsung.docgen.convert.xlsx.Page;
import com.samsung.docgen.convert.xlsx.SheetModel;
import com.samsung.docgen.convert.xlsx.TextStyle;
import com.samsung.docgen.render.pdf.Colors;
import com.samsung.docgen.render.pdf.DocFonts;
import com.samsung.docgen.security.OoxmlSanitizer;
import com.samsung.docgen.render.pdf.TextLayout;

/**
 * 시트 하나를 Excel 화면 모양의 HTML 표로 씁니다.
 *
 * <ul>
 * <li>열 너비·행 높이는 Excel 화면 픽셀(96dpi) 그대로, 표는 고정 레이아웃(table-layout:fixed)</li>
 * <li>각 셀은 오른쪽·아래 경계만 그림(첫 행은 위, 첫 열은 왼쪽도). 겹치는 테두리는 PDF와 같은 규칙으로 하나만 고름</li>
 * <li>넘치는 텍스트, ###, 일반 형식 숫자 줄이기, 채우기 맞춤, 선택 영역 가운데 맞춤은 Page(PDF)와 같은 계산</li>
 * <li>셀 서식은 Html.Classes로 묶어 같은 서식은 같은 클래스 (기본 서식과 다른 속성만 기록)</li>
 * </ul>
 */
final class HtmlSheetWriter {

    /** 그림 한 장 (시트 좌표 pt) */
    static final class Image {
        float x;
        float y;
        float w;
        float h;
        String src;
    }

    /** 조건부 서식 아이콘 그림 (집합, 번호, 크기 px) → data URI */
    interface IconSource {
        String dataUri(String set, int index, float sizePx);
    }

    private static final float PAD = Page.PAD;        // 1.5pt = 2px
    private static final float VPAD = 0.75f;
    /** 경계 조각 표시: GRID 눈금선을 그림, CLEAR 아무것도 그리지 않음 (채우기가 있는 칸) */
    private static final Object GRID = new Object();
    private static final Object CLEAR = new Object();

    private final Context ctx;
    private final SheetModel m;
    private final Html.Classes cellClasses;
    private final Html.Classes fontClasses;
    private final Html.Classes iconClasses;
    private final IconSource icons;
    /** 왕복 변환용 data 속성(원래 값·형식·열 너비 등)을 함께 씀 */
    private final boolean roundTrip;
    /** 셀 위치 문자열 앞부분 "xlsx:시트!" (위치 출력을 끄거나 시트 이름이 위치 형식에 맞지 않으면 null) */
    private final String locPrefix;
    /** 통합 문서 기본 글꼴 (셀 글꼴이 이와 같으면 CSS를 생략) */
    private final TextStyle base;
    private final Color baseColor;
    private final float baseLineRatio;

    // 격자 (보이는 행·열만)
    private int[] rows;
    private int[] cols;
    private float[] left;   // pt
    private float[] top;
    private CellLook[][] looks;
    private CellValues.Content[][] contents;
    /** 다른 셀의 rowspan/colspan에 덮여 td를 쓰지 않는 칸 */
    private boolean[][] covered;
    private final Map<Long, int[]> spans = new HashMap<Long, int[]>();   // (i,j) → {rowspan, colspan, 원래 첫 행, 원래 첫 열}

    /**
     * @param cellClasses 셀 서식 CSS 클래스 모음 (문서 전체가 공유)
     * @param fontClasses 글꼴 조각 CSS 클래스 모음
     * @param icons       조건부 서식 아이콘 그림 공급자
     * @param roundTrip   왕복용 data 속성 출력 여부
     */
    HtmlSheetWriter(Context ctx, SheetModel m, Html.Classes cellClasses, Html.Classes fontClasses,
            Html.Classes iconClasses, IconSource icons, boolean roundTrip) {
        this.ctx = ctx;
        this.m = m;
        this.cellClasses = cellClasses;
        this.fontClasses = fontClasses;
        this.iconClasses = iconClasses;
        this.icons = icons;
        this.roundTrip = roundTrip;
        this.locPrefix = locPrefix(ctx, m);
        this.base = ctx.defaultFont;
        this.baseColor = base.color == null ? Color.BLACK : base.color;
        this.baseLineRatio = lineRatio(base);
    }

    /** 셀 위치 문자열 앞부분 (시트 이름은 FieldLocator 규칙으로 한 번만 검사) */
    private static String locPrefix(Context ctx, SheetModel m) {
        if (!ctx.options.isHtmlFieldLocators()) {
            return null;
        }
        try {
            String s = FieldLocator.cell(m.sheet.getSheetName(), "A1").toString();
            return s.substring(0, s.length() - 2);
        } catch (IllegalArgumentException e) {
            return null;
        }
    }

    /** CSS line-height (글자 크기 배수): Excel 줄 간격 */
    float lineRatio(TextStyle s) {
        return ctx.layout.cellLineHeight(s, false) / s.size;
    }

    /**
     * 표를 씁니다.
     *
     * @return {표 너비 px, 표 높이 px} (빈 시트면 null)
     */
    float[] write(StringBuilder sb, String tableClass, CellRangeAddress used, List<Image> images, float defaultRowPx)
            throws ConversionLimitException {
        if (used == null) {
            return null;
        }
        buildGrid(used);
        int n = rows.length;
        int k = cols.length;
        if (n == 0 || k == 0) {
            return null;
        }
        float widthPx = px(left[k]);
        float heightPx = px(top[n]);
        sb.append("<div class=\"xp\" style=\"width:").append(Html.num(widthPx)).append("px;height:")
                .append(Html.num(heightPx)).append("px\">\n");
        sb.append("<table class=\"xs ").append(tableClass).append("\" style=\"width:").append(Html.num(widthPx))
                .append("px\">\n<colgroup>");
        writeCols(sb);
        sb.append("</colgroup>\n");
        for (int i = 0; i < n; i++) {
            sb.append("<tr");
            float h = px(top[i + 1] - top[i]);
            if (Math.abs(h - defaultRowPx) > 0.004f) {
                sb.append(" style=\"height:").append(Html.num(h)).append("px\"");
            }
            if (roundTrip && rows[i] != (i == 0 ? 0 : rows[i - 1] + 1)) {
                sb.append(" data-r=\"").append(rows[i]).append('"');
            }
            sb.append('>');
            for (int j = 0; j < k; j++) {
                if (!covered[i][j]) {
                    cell(sb, i, j);
                }
            }
            sb.append("</tr>\n");
            if ((i & 31) == 0) {
                ctx.check();
            }
        }
        sb.append("</table>\n");
        for (Image im : images) {
            sb.append("<img src=\"").append(im.src).append("\" alt=\"\" style=\"left:").append(Html.px(im.x))
                    .append(";top:").append(Html.px(im.y)).append(";width:").append(Html.px(im.w)).append(";height:")
                    .append(Html.px(im.h)).append("\">\n");
        }
        sb.append("</div>\n");
        return new float[] {widthPx, heightPx};
    }

    /** pt → px (96dpi) */
    private static float px(float pt) {
        return pt / 0.75f;
    }

    // ================================================================== 격자

    /** 보이는 행·열로 격자를 만들고 병합 영역을 rowspan/colspan으로 바꿈 (셀 수 제한 검사) */
    private void buildGrid(CellRangeAddress used) throws ConversionLimitException {
        List<Integer> rl = new ArrayList<Integer>();
        for (int r = used.getFirstRow(); r <= used.getLastRow(); r++) {
            if (m.rowHeight(r) > 0) {
                rl.add(r);
            }
            if ((r & 1023) == 0) {
                ctx.check();
            }
        }
        List<Integer> cl = new ArrayList<Integer>();
        for (int c = used.getFirstColumn(); c <= used.getLastColumn(); c++) {
            if (m.colWidth(c) > 0) {
                cl.add(c);
            }
        }
        rows = toArray(rl);
        cols = toArray(cl);
        int n = rows.length;
        int k = cols.length;
        ctx.useCells((long) n * k);
        left = new float[k + 1];
        for (int j = 0; j < k; j++) {
            left[j + 1] = left[j] + m.colWidth(cols[j]);
        }
        top = new float[n + 1];
        for (int i = 0; i < n; i++) {
            top[i + 1] = top[i] + m.rowHeight(rows[i]);
        }
        looks = new CellLook[n][k];
        contents = new CellValues.Content[n][k];
        covered = new boolean[n][k];
        for (int i = 0; i < n; i++) {
            for (int j = 0; j < k; j++) {
                looks[i][j] = m.look(rows[i], cols[j]);
            }
            if ((i & 31) == 0) {
                ctx.check();
            }
        }
        // 병합: 보이는 첫 칸에 rowspan/colspan, 나머지는 덮임
        Map<Integer, Integer> rowPos = new HashMap<Integer, Integer>();
        for (int i = 0; i < n; i++) {
            rowPos.put(rows[i], i);
        }
        Map<Integer, Integer> colPos = new HashMap<Integer, Integer>();
        for (int j = 0; j < k; j++) {
            colPos.put(cols[j], j);
        }
        for (CellRangeAddress mr : m.sheet.getMergedRegions()) {
            int i0 = -1;
            int rs = 0;
            for (int r = mr.getFirstRow(); r <= Math.min(mr.getLastRow(), used.getLastRow()); r++) {
                Integer p = rowPos.get(r);
                if (p != null) {
                    if (i0 < 0) {
                        i0 = p;
                    }
                    rs++;
                }
            }
            int j0 = -1;
            int cs = 0;
            for (int c = mr.getFirstColumn(); c <= Math.min(mr.getLastColumn(), used.getLastColumn()); c++) {
                Integer p = colPos.get(c);
                if (p != null) {
                    if (j0 < 0) {
                        j0 = p;
                    }
                    cs++;
                }
            }
            if (i0 < 0 || j0 < 0 || (rs == 1 && cs == 1 && mr.getNumberOfCells() == 1)) {
                continue;
            }
            for (int i = i0; i < i0 + rs; i++) {
                for (int j = j0; j < j0 + cs; j++) {
                    covered[i][j] = !(i == i0 && j == j0);
                }
            }
            spans.put(key(i0, j0), new int[] {rs, cs, mr.getFirstRow(), mr.getFirstColumn(), mr.getLastRow(),
                mr.getLastColumn()});
        }
    }

    /** (격자 행, 열) → 맵 키 */
    private static long key(int i, int j) {
        return ((long) i << 20) | j;
    }

    /** &lt;colgroup&gt;: 열 너비 (같은 너비가 이어지면 span으로 묶음) */
    private void writeCols(StringBuilder sb) {
        int k = cols.length;
        int j = 0;
        while (j < k) {
            float w = px(left[j + 1] - left[j]);
            String dataW = roundTrip ? customWidth(cols[j]) : null;
            boolean gap = roundTrip && cols[j] != (j == 0 ? 0 : cols[j - 1] + 1);
            int e = j + 1;
            while (e < k && cols[e] == cols[e - 1] + 1 && Math.abs(px(left[e + 1] - left[e]) - w) < 0.004f
                    && eq(dataW, roundTrip ? customWidth(cols[e]) : null)) {
                e++;
            }
            sb.append("<col");
            if (e - j > 1) {
                sb.append(" span=\"").append(e - j).append('"');
            }
            if (gap) {
                sb.append(" data-c=\"").append(cols[j]).append('"');
            }
            if (dataW != null) {
                sb.append(" data-w=\"").append(dataW).append('"');
            }
            sb.append(" style=\"width:").append(Html.num(w)).append("px\">");
            j = e;
        }
    }

    /** 사용자 지정 열 너비 (Excel 문자 단위), 없으면 null */
    private String customWidth(int c) {
        for (org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCols cs : m.sheet.getCTWorksheet().getColsArray()) {
            for (org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCol col : cs.getColArray()) {
                if (col.getMin() - 1 <= c && c <= col.getMax() - 1 && col.isSetWidth()) {
                    return Html.raw(col.getWidth());
                }
            }
        }
        return null;
    }

    /** null을 허용하는 문자열 비교 */
    private static boolean eq(String a, String b) {
        return a == null ? b == null : a.equals(b);
    }

    /** 칸의 표시 내용 (캐시) */
    private CellValues.Content content(int i, int j) {
        if (contents[i][j] == null) {
            contents[i][j] = ctx.values.content(m.cell(rows[i], cols[j]));
        }
        return contents[i][j];
    }

    // ================================================================== 셀

    /** td 하나: 병합 범위, 서식 클래스, 경계선, 왕복용 값, 내용 */
    private void cell(StringBuilder sb, int i, int j) {
        int[] span = spans.get(key(i, j));
        int rs = span == null ? 1 : span[0];
        int cs = span == null ? 1 : span[1];
        int r0 = span == null ? rows[i] : span[2];
        int c0 = span == null ? cols[j] : span[3];
        CellLook l = span == null ? looks[i][j] : m.look(r0, c0);
        XSSFCell cell = m.cell(r0, c0);
        CellValues.Content c = span == null ? content(i, j) : ctx.values.content(cell);

        StringBuilder decl = new StringBuilder();
        StringBuilder style = new StringBuilder();
        StringBuilder body = new StringBuilder();
        boolean[] overflow = new boolean[1];
        cellBody(body, decl, style, l, c, cell, i, j, rs, cs, overflow);
        edges(decl, i, j, rs, cs, l, span);
        if (roundTrip && cell != null && c.kind != CellValues.Kind.EMPTY) {
            String f = ctx.values.formatString(cell.getCellStyle());   // 한국어 기본 형식 번호(27~36 등)도 실제 형식으로
            if (f != null && !f.isEmpty() && !"General".equalsIgnoreCase(f)) {
                decl.append("mso-number-format:").append(Html.cssString(f)).append(';');
                int id = cell.getCellStyle().getDataFormat();
                if (id > 0 && id < 164) {
                    // 기본 형식 번호 (엑셀 복원 시 그대로). 파일에 그 번호의 형식 문자열이 따로 있으면 "x" 표시
                    boolean explicit = cell.getSheet().getWorkbook().getStylesSource().getNumberFormatAt((short) id) != null;
                    decl.append("--nf:").append(id).append(explicit ? "x" : "").append(';');
                }
            }
        }
        String cls = cellClasses.of(trimDecl(decl));
        sb.append("<td");
        if (cls != null || overflow[0]) {
            sb.append(" class=\"");
            if (cls != null) {
                sb.append(cls);
            }
            if (overflow[0]) {
                sb.append(cls != null ? " xv" : "xv");
            }
            sb.append('"');
        }
        if (rs > 1) {
            sb.append(" rowspan=\"").append(rs).append('"');
        }
        if (cs > 1) {
            sb.append(" colspan=\"").append(cs).append('"');
        }
        if (roundTrip) {
            dataAttributes(sb, cell, c, body);
            if (span != null && (span[4] != rows[i + rs - 1] || span[5] != cols[j + cs - 1])) {
                sb.append(" data-m=\"").append(span[4]).append(',').append(span[5]).append('"');
            }
        }
        if (locPrefix != null) {
            // 화면에서 고른 셀을 좌표 기준정보로 저장할 때 쓰는 위치 (병합 셀은 첫 셀)
            sb.append(" data-loc=\"");
            Html.attr(sb, locPrefix + org.apache.poi.ss.util.CellReference.convertNumToColString(c0) + (r0 + 1));
            sb.append('"');
        }
        if (style.length() > 0) {
            sb.append(" style=\"");
            Html.attr(sb, trimDecl(style));
            sb.append('"');
        }
        sb.append('>').append(body).append("</td>");
    }

    /** 선언 끝의 ';' 제거 */
    private static String trimDecl(StringBuilder d) {
        int len = d.length();
        return len > 0 && d.charAt(len - 1) == ';' ? d.substring(0, len - 1) : d.toString();
    }

    /**
     * 원래 값·종류·수식 (HTML → 엑셀 복원용). 셀 HTML에서 읽히는 글자(HtmlCellText)가 원래 값과 다를 때만 값을 따로 넣음
     */
    private void dataAttributes(StringBuilder sb, XSSFCell cell, CellValues.Content c, CharSequence body) {
        if (cell == null) {
            return;
        }
        if (cell.getCellType() == CellType.FORMULA && !cell.isPartOfArrayFormulaGroup()) {
            String formula = null;
            try {
                formula = cell.getCellFormula();
            } catch (RuntimeException ignore) {
                // 해석할 수 없는 수식은 값만
            }
            if (formula != null && !formula.isEmpty()) {
                sb.append(" data-f=\"");
                Html.attr(sb, "=" + formula);
                sb.append('"');
            }
        }
        if (c.kind == CellValues.Kind.EMPTY) {
            return;
        }
        String shown = HtmlCellText.ofFragment(body.toString());
        switch (c.kind) {
            case NUMBER: {
                String raw = Html.raw(c.number);
                if (!raw.equals(shown)) {
                    sb.append(" data-v=\"").append(raw).append('"');
                }
                break;
            }
            case TEXT: {
                String stored = storedText(cell);
                if (stored == null) {
                    stored = c.text();
                }
                if (!stored.equals(shown)) {
                    sb.append(" data-s=\"");
                    Html.attr(sb, stored);
                    sb.append('"');
                } else if (shown.isEmpty() || HtmlTables.rawNumber(shown) != null) {
                    sb.append(" data-t=\"s\"");   // 빈 문자열 셀, 숫자처럼 보이는 글자
                }
                break;
            }
            case BOOLEAN: {
                sb.append(" data-t=\"b\"");
                Boolean b = storedBoolean(cell);
                if (b != null && !shown.equals(b ? "TRUE" : "FALSE")) {
                    sb.append(" data-v=\"").append(b ? 1 : 0).append('"');
                }
                break;
            }
            case ERROR: {
                sb.append(" data-t=\"e\"");
                String e = storedError(cell);
                if (e != null && !shown.equals(e)) {
                    sb.append(" data-v=\"");
                    Html.attr(sb, e);
                    sb.append('"');
                }
                break;
            }
            default:
                break;
        }
    }

    /** 셀에 저장된 논리값 (수식이면 계산값, 아니면 null) */
    private static Boolean storedBoolean(XSSFCell cell) {
        try {
            CellType t = cell.getCellType() == CellType.FORMULA ? cell.getCachedFormulaResultType() : cell.getCellType();
            return t == CellType.BOOLEAN ? Boolean.valueOf(cell.getBooleanCellValue()) : null;
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** 셀에 저장된 오류 값 문자열 */
    private static String storedError(XSSFCell cell) {
        try {
            CellType t = cell.getCellType() == CellType.FORMULA ? cell.getCachedFormulaResultType() : cell.getCellType();
            return t == CellType.ERROR ? cell.getErrorCellString() : null;
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** 셀에 저장된 문자열 */
    private static String storedText(XSSFCell cell) {
        try {
            CellType t = cell.getCellType() == CellType.FORMULA ? cell.getCachedFormulaResultType() : cell.getCellType();
            return t == CellType.STRING ? cell.getStringCellValue() : null;
        } catch (RuntimeException e) {
            return null;
        }
    }

    // ================================================================== 경계선

    /** 오른쪽·아래(첫 행이면 위, 첫 열이면 왼쪽) 경계 */
    private void edges(StringBuilder decl, int i, int j, int rs, int cs, CellLook own, int[] span) {
        int i2 = i + rs - 1;
        int j2 = j + cs - 1;
        if (i == 0) {
            Object e = pick(segmentsTop(j, j2));
            if (e == GRID) {
                decl.append("border-top:1px solid var(--g);");
            } else if (e == CLEAR) {
                decl.append("border-top:1px solid transparent;");
            } else {
                decl.append("border-top:").append(css((CellLook.Line) e)).append(';');
                lossy(decl, "--bt:", (CellLook.Line) e);
            }
        }
        if (j == 0) {
            Object e = pick(segmentsLeft(i, i2));
            if (e == GRID) {
                decl.append("border-left:1px solid var(--g);");
            } else if (e == CLEAR) {
                decl.append("border-left:1px solid transparent;");
            } else {
                decl.append("border-left:").append(css((CellLook.Line) e)).append(';');
                lossy(decl, "--bl:", (CellLook.Line) e);
            }
        }
        // 병합 영역이 숨긴 행·열까지 이어지면 실제 마지막 행·열의 테두리를 씀
        int lastRow = span != null && span[4] > rows[i2] ? span[4] : -1;
        int lastCol = span != null && span[5] > cols[j2] ? span[5] : -1;
        Object right = pick(segmentsRight(i, i2, j2, lastCol));
        if (right == CLEAR) {
            decl.append("border-right-color:transparent;");
        } else if (right != GRID) {
            decl.append("border-right:").append(css((CellLook.Line) right)).append(';');
            lossy(decl, "--br:", (CellLook.Line) right);
        }
        Object bottom = pick(segmentsBottom(i2, j, j2, lastRow));
        if (bottom == CLEAR) {
            decl.append("border-bottom-color:transparent;");
        } else if (bottom != GRID) {
            decl.append("border-bottom:").append(css((CellLook.Line) bottom)).append(';');
            lossy(decl, "--bb:", (CellLook.Line) bottom);
        }
        if (own.diagonal.visible() && (own.diagonalUp || own.diagonalDown)) {
            String c = Html.color(own.diagonal.color);
            if (roundTrip) {
                decl.append("--dg:").append(own.diagonalDown ? own.diagonalUp ? "du" : "d" : "u").append(' ')
                        .append(own.diagonal.style.name().toLowerCase(java.util.Locale.ROOT)).append(' ').append(c)
                        .append(';');
            }
            String w = own.diagonal.style == BorderStyle.MEDIUM || own.diagonal.style == BorderStyle.THICK ? "1px" : ".6px";
            decl.append("background-image:");
            if (own.diagonalDown) {
                decl.append("linear-gradient(to bottom left,transparent calc(50% - ").append(w).append("),").append(c)
                        .append(" 50%,transparent calc(50% + ").append(w).append("))");
            }
            if (own.diagonalUp) {
                if (own.diagonalDown) {
                    decl.append(',');
                }
                decl.append("linear-gradient(to top left,transparent calc(50% - ").append(w).append("),").append(c)
                        .append(" 50%,transparent calc(50% + ").append(w).append("))");
            }
            decl.append(';');
        }
    }

    /** 격자 행 i 아래 경계의 칸별 조각 (위아래 셀의 선 중 굵은 쪽, 없으면 눈금선/없음) */
    private List<Object> segmentsBottom(int i, int j1, int j2, int lastRow) {
        List<Object> out = new ArrayList<Object>();
        for (int j = j1; j <= j2; j++) {
            CellLook.Line upper = lastRow >= 0 ? m.look(lastRow, cols[j]).bottom : looks[i][j].bottom;
            CellLook.Line lower = i + 1 < rows.length ? looks[i + 1][j].top : CellLook.NONE;
            CellLook.Line l = upper.weight() >= lower.weight() ? upper : lower;
            out.add(l.visible() ? l : filled(i, j) || (i + 1 < rows.length && filled(i + 1, j)) ? CLEAR : GRID);
        }
        return out;
    }

    /** 격자 열 j 오른쪽 경계의 칸별 조각 */
    private List<Object> segmentsRight(int i1, int i2, int j, int lastCol) {
        List<Object> out = new ArrayList<Object>();
        for (int i = i1; i <= i2; i++) {
            CellLook.Line a = lastCol >= 0 ? m.look(rows[i], lastCol).right : looks[i][j].right;
            CellLook.Line b = j + 1 < cols.length ? looks[i][j + 1].left : CellLook.NONE;
            CellLook.Line l = a.weight() >= b.weight() ? a : b;
            out.add(l.visible() ? l : filled(i, j) || (j + 1 < cols.length && filled(i, j + 1)) ? CLEAR : GRID);
        }
        return out;
    }

    /** 표 맨 위 경계 조각 */
    private List<Object> segmentsTop(int j1, int j2) {
        List<Object> out = new ArrayList<Object>();
        for (int j = j1; j <= j2; j++) {
            CellLook.Line l = looks[0][j].top;
            out.add(l.visible() ? l : filled(0, j) ? CLEAR : GRID);
        }
        return out;
    }

    /** 표 맨 왼쪽 경계 조각 */
    private List<Object> segmentsLeft(int i1, int i2) {
        List<Object> out = new ArrayList<Object>();
        for (int i = i1; i <= i2; i++) {
            CellLook.Line l = looks[i][0].left;
            out.add(l.visible() ? l : filled(i, 0) ? CLEAR : GRID);
        }
        return out;
    }

    /** 여러 칸에 걸친 경계: 가장 굵은 선, 선이 없으면 눈금선(하나라도 눈금선이면) */
    private static Object pick(List<Object> segs) {
        CellLook.Line best = null;
        boolean grid = false;
        for (Object o : segs) {
            if (o instanceof CellLook.Line) {
                CellLook.Line l = (CellLook.Line) o;
                if (best == null || l.weight() > best.weight()) {
                    best = l;
                }
            } else if (o == GRID) {
                grid = true;
            }
        }
        return best != null ? best : grid ? GRID : CLEAR;
    }

    /** 칸에 채우기가 있는지 (병합 영역은 왼쪽 위 셀 기준) */
    private boolean filled(int i, int j) {
        CellRangeAddress mr = m.mergedAt(rows[i], cols[j]);
        CellLook l = mr == null ? looks[i][j] : m.look(mr.getFirstRow(), mr.getFirstColumn());
        return l.hasFill();
    }

    /** CSS로 구분되지 않는 테두리 종류는 원래 이름을 함께 기록 (HTML → 엑셀 복원용) */
    private void lossy(StringBuilder decl, String prop, CellLook.Line l) {
        if (!roundTrip) {
            return;
        }
        switch (l.style) {
            case HAIR:
            case DASH_DOT:
            case DASH_DOT_DOT:
            case MEDIUM_DASH_DOT:
            case MEDIUM_DASH_DOT_DOT:
            case SLANTED_DASH_DOT:
                decl.append(prop).append(l.style.name().toLowerCase(java.util.Locale.ROOT)).append(';');
                break;
            default:
                break;
        }
    }

    /** 테두리 선 → CSS border 값 (엑셀 선 모양을 가장 가까운 CSS 굵기·모양으로) */
    static String css(CellLook.Line l) {
        String c = Html.color(l.color);
        switch (l.style) {
            case HAIR:
            case DOTTED:
                return "1px dotted " + c;
            case DASHED:
            case DASH_DOT:
            case DASH_DOT_DOT:
                return "1px dashed " + c;
            case MEDIUM:
                return "2px solid " + c;
            case MEDIUM_DASHED:
            case MEDIUM_DASH_DOT:
            case MEDIUM_DASH_DOT_DOT:
            case SLANTED_DASH_DOT:
                return "2px dashed " + c;
            case THICK:
                return "3px solid " + c;
            case DOUBLE:
                return "3px double " + c;
            default:
                return "1px solid " + c;
        }
    }

    // ================================================================== 내용

    /**
     * 셀 내용과 서식 선언 만들기: 표시 형식, 맞춤, 줄 바꿈, 넘침, 축소 맞춤, 회전, 글꼴 조각, 아이콘, 데이터 막대.
     * PDF(Page)와 같은 규칙으로 계산해 화면 모양을 맞춤.
     *
     * @param overflow [0]에 글자가 이웃 칸으로 넘치는지 돌려줌 (td에 overflow:visible 클래스 xv를 붙임)
     */
    private void cellBody(StringBuilder body, StringBuilder decl, StringBuilder style, CellLook l, CellValues.Content c0,
            XSSFCell cell, int i, int j, int rs, int cs, boolean[] overflow) {
        CellValues.Content c = c0;
        if (l.numberFormat != null && c.kind == CellValues.Kind.NUMBER) {
            c = ctx.values.formatted(c.number, l.numberFormat);
        }
        TextStyle font = l.font;
        if (c.formatColor != null && !l.cfFontColor) {
            font = font.copy();
            font.color = c.formatColor;
        }
        HorizontalAlignment ha = Page.rotatedAlign(l, effectiveAlign(l, c));
        TextStyle tdFont = font.copy();
        tdFont.offset = 0;
        fontDecl(decl, tdFont, base, baseColor, baseLineRatio);
        fillDecl(decl, l);

        boolean wrap = l.wrap || ha == HorizontalAlignment.JUSTIFY || ha == HorizontalAlignment.DISTRIBUTED
                || l.v == VerticalAlignment.JUSTIFY || l.v == VerticalAlignment.DISTRIBUTED;
        float x = left[j];
        float w = left[j + cs] - x;
        float h = top[i + rs] - top[i];
        float ind = l.indent * m.mdw * 1.286f * 0.75f;

        // 가로 정렬
        switch (ha) {
            case RIGHT:
                decl.append("text-align:right;");
                break;
            case CENTER:
            case CENTER_SELECTION:
                decl.append("text-align:center;");
                break;
            case JUSTIFY:
                decl.append("text-align:justify;");
                break;
            default:
                break;
        }
        switch (l.v) {
            case TOP:
                decl.append("vertical-align:top;");
                break;
            case CENTER:
            case JUSTIFY:
            case DISTRIBUTED:
                decl.append("vertical-align:middle;");
                break;
            default:
                break;
        }
        if (wrap) {
            decl.append("white-space:pre-wrap;overflow-wrap:anywhere;");
            // 한글 없는 글꼴에 한글이 있으면 Excel은 맑은 고딕 줄 간격을 씀
            if (TextLayout.hasCjk(c.runs)) {
                float lr = ctx.layout.cellLineHeight(font, true) / font.size;
                if (Math.abs(lr - lineRatio(font)) > 0.001f) {
                    decl.append("line-height:").append(Html.num(lr)).append(';');
                }
            }
        }
        if (ind > 0) {
            if (ha == HorizontalAlignment.RIGHT) {
                decl.append("padding-right:").append(Html.px(PAD + ind)).append(';');
            } else if (ha == HorizontalAlignment.LEFT || ha == HorizontalAlignment.GENERAL
                    || ha == HorizontalAlignment.JUSTIFY || ha == HorizontalAlignment.DISTRIBUTED) {
                decl.append("padding-left:").append(Html.px(PAD + ind)).append(';');
            }
        }
        if (roundTrip) {
            if (l.rotation != 0) {
                decl.append("--rot:").append(l.rotation).append(';');
            }
            if (l.shrink) {
                decl.append("--sh:1;");
            }
            if (l.indent > 0) {
                decl.append("--ind:").append(l.indent).append(';');
            }
            if (l.h == HorizontalAlignment.FILL) {
                decl.append("--ha:fill;");
            } else if (l.h == HorizontalAlignment.DISTRIBUTED) {
                decl.append("--ha:dist;");
            } else if (l.h == HorizontalAlignment.CENTER_SELECTION) {
                decl.append("--ha:sel;");
            } else if (l.h == HorizontalAlignment.LEFT) {
                decl.append("--ha:left;");
            } else if (l.h == HorizontalAlignment.GENERAL && ha != HorizontalAlignment.LEFT
                    && ha != HorizontalAlignment.GENERAL) {
                decl.append("--ha:gen;");   // 일반 맞춤인데 값 종류·회전 때문에 오른쪽/가운데로 보이는 경우
            }
            if (l.v == VerticalAlignment.JUSTIFY) {
                decl.append("--va:just;");
            } else if (l.v == VerticalAlignment.DISTRIBUTED) {
                decl.append("--va:dist;");
            }
        }

        // 데이터 막대
        if (l.dataBar != null && rs == 1 && cs == 1) {
            dataBar(style, l.dataBar, w, h);
        }
        // 아이콘
        float iconSize = 0;
        if (l.icon != null) {
            iconSize = Math.min(h - 2 * 0.75f, 12 * font.size / 11f);
            if (iconSize > 1) {
                String src = icons.dataUri(l.icon.set, l.icon.index, iconSize / 0.75f);
                if (src != null) {
                    String ic = iconClasses.of("width:" + Html.px(iconSize) + ";height:" + Html.px(iconSize)
                            + ";background-image:url(" + src + ")");
                    body.append("<i class=\"").append(ic).append("\"></i>");
                }
                if (ha != HorizontalAlignment.RIGHT) {
                    iconSize += 2 * 0.75f;
                }
            }
        }
        if (l.hideValue || c.kind == CellValues.Kind.EMPTY) {
            return;
        }

        List<CellValues.Run> runs = c.displayRuns(font);
        float innerW = Math.max(0, w - 2 * PAD - ind - iconSize);
        // 채움 문자(*x): 셀 너비만큼 반복 (줄바꿈·축소·회전·특수 맞춤에서는 쓰지 않음)
        boolean fill = c.hasFill() && !wrap && !l.shrink && l.rotation == 0 && ha != HorizontalAlignment.FILL;

        // 숫자가 칸보다 넓으면: 일반 형식은 자릿수 줄이기, 그 외는 ###
        if (c.kind == CellValues.Kind.NUMBER && (c.hashes || (l.rotation == 0 && !l.shrink))) {
            float tw = textWidth(runs, font);
            // Excel은 화면 픽셀 너비(힌팅)로 판단해 정확히 같게 할 수 없음: 셀 전체 너비 + 1.5px까지는 숫자를 보여 줌
            if (c.hashes || tw > w - ind - iconSize + 1.125f) {
                fill = false;
                String fitted = null;
                if (c.general && !c.hashes) {
                    float digit = DocFonts.width(ctx.layout.chain(font), "0") * font.size;
                    fitted = CellValues.fitGeneral(c.number, (int) Math.floor(innerW / Math.max(0.1f, digit)));
                }
                if (fitted == null) {
                    float hw = DocFonts.width(ctx.layout.chain(font), "#") * font.size;
                    int cnt = Math.max(1, (int) Math.floor(innerW / Math.max(0.1f, hw)));
                    StringBuilder hs = new StringBuilder();
                    for (int q = 0; q < cnt; q++) {
                        hs.append('#');
                    }
                    fitted = hs.toString();
                }
                runs = single(fitted);
            }
        }
        // 채우기 맞춤: 칸이 찰 때까지 반복
        if (ha == HorizontalAlignment.FILL && l.rotation == 0) {
            String t = textOf(runs);
            float tw = ctx.layout.width(t, font, 1f);
            StringBuilder rep = new StringBuilder();
            float acc = 0;
            while (tw > 0 && acc + tw <= innerW + 0.01f && rep.length() < 32767) {
                rep.append(t);
                acc += tw;
            }
            runs = single(rep.length() == 0 ? t : rep.toString());
        }
        // 줄바꿈 없는 셀의 줄바꿈 문자는 Excel처럼 표시하지 않음
        if (!wrap) {
            List<CellValues.Run> flat = new ArrayList<CellValues.Run>();
            for (CellValues.Run r : runs) {
                flat.add(r.text.indexOf('\n') >= 0 || r.text.indexOf('\r') >= 0
                        ? new CellValues.Run(r.text.replace("\r", "").replace("\n", ""), r.style) : r);
            }
            runs = flat;
        }
        // 셀에 맞춤 (축소)
        float scale = 1f;
        if (l.shrink && !wrap && l.rotation == 0) {
            float tw = textWidth(runs, font);
            if (tw > innerW && tw > 0) {
                scale = innerW / tw;
                style.append("font-size:").append(Html.num(font.size * scale)).append("pt;");
            }
        }

        StringBuilder text = new StringBuilder();
        if (fill) {
            // 앞 부분 | 채움(남는 폭, 넘치면 잘림) | 뒤 부분(오른쪽 끝)
            List<CellValues.Run> before = c.beforeFill(font);
            List<CellValues.Run> after = c.afterFill(font);
            float wf = ctx.layout.width(String.valueOf(c.fillChar), font, 1f);
            int n = wf <= 0 ? 0
                    : (int) Math.floor((innerW - textWidth(before, font) - textWidth(after, font)) / wf + 0.001f);
            text.append("<span class=\"xf\"><span>");
            runsHtml(text, before, tdFont, font);
            text.append("</span><span class=\"xff\">");
            StringBuilder fs = new StringBuilder();
            for (int q = 0; q < n && q < 32767; q++) {
                fs.append(c.fillChar);
            }
            Html.text(text, fs.toString());
            text.append("</span><span>");
            runsHtml(text, after, tdFont, font);
            text.append("</span></span>");
        } else if (ha == HorizontalAlignment.DISTRIBUTED && l.rotation == 0) {
            // 균등 분할: 우리 줄바꿈 결과대로 줄마다 단위를 양 끝까지 벌림 (PDF와 같은 위치)
            for (TextLayout.Line ln : ctx.layout.layout(runs, font, Math.max(1, innerW), scale)) {
                List<TextLayout.Unit> us = TextLayout.units(ln);
                text.append(us.size() == 1 ? "<div class=\"xd xd1\">" : "<div class=\"xd\">");
                for (TextLayout.Unit u : us) {
                    text.append("<span>");
                    runsHtml(text, java.util.Collections.singletonList(new CellValues.Run(u.text, u.piece.style)), tdFont,
                            font);
                    text.append("</span>");
                }
                text.append("</div>");
            }
        } else {
            runsHtml(text, runs, tdFont, font);
        }
        String inner = link(cell, text.toString());

        // 회전: PDF(Page.rotated)와 같은 위치 계산, 고정 크기 상자 안에 절대 위치
        if (l.rotation != 0) {
            rotatedHtml(body, l, font, runs, cell, w, h, ha);
            return;
        }

        // 넘치는 텍스트 (Page.cellText와 같은 계산)
        float clipX = x;
        float clipW = w;
        float bx = x;
        float bw = w;
        boolean spill = false;
        if (c.kind == CellValues.Kind.TEXT && !l.wrap && !l.shrink && ha != HorizontalAlignment.FILL && !fill
                && ha != HorizontalAlignment.JUSTIFY && ha != HorizontalAlignment.DISTRIBUTED && rs == 1 && cs == 1) {
            float need = textWidth(runs, font) + 2 * PAD + ind;
            if (ha == HorizontalAlignment.CENTER_SELECTION) {
                int j2 = j;
                while (j2 + 1 < cols.length && isEmpty(i, j2 + 1)
                        && looks[i][j2 + 1].h == HorizontalAlignment.CENTER_SELECTION) {
                    j2++;
                }
                if (j2 > j) {
                    bw = left[j2 + 1] - x;
                    clipW = bw;
                    spill = true;
                }
            } else if (need > w) {
                int a = j;
                int b = j;
                float spanW = w;
                while (spanW < need) {
                    boolean grew = false;
                    if ((ha == HorizontalAlignment.LEFT || ha == HorizontalAlignment.GENERAL
                            || ha == HorizontalAlignment.CENTER) && b + 1 < cols.length && isEmpty(i, b + 1)) {
                        b++;
                        spanW += left[b + 1] - left[b];
                        grew = true;
                    }
                    if (spanW < need && (ha == HorizontalAlignment.RIGHT || ha == HorizontalAlignment.CENTER) && a - 1 >= 0
                            && isEmpty(i, a - 1)) {
                        a--;
                        spanW += left[a + 1] - left[a];
                        grew = true;
                    }
                    if (!grew) {
                        break;
                    }
                }
                if (a != j || b != j) {
                    clipX = left[a];
                    clipW = left[b + 1] - left[a];
                    spill = true;
                    if (ha == HorizontalAlignment.CENTER) {
                        float center = x + w / 2;
                        float half = Math.min(center - clipX, clipX + clipW - center);
                        bx = center - Math.max(w / 2, Math.min(half, need / 2));
                        bw = 2 * (center - bx);
                    } else {
                        bx = clipX;
                        bw = clipW;
                    }
                }
            }
        }
        if (spill) {
            overflow[0] = true;
            float padL = PAD + (ha == HorizontalAlignment.LEFT || ha == HorizontalAlignment.GENERAL ? ind : 0);
            float padR = PAD + (ha == HorizontalAlignment.RIGHT ? ind : 0);
            float contentLeft = x + padL;
            float contentRight = x + w - padR;
            float dl;
            float dw;
            if (ha == HorizontalAlignment.RIGHT) {
                dl = clipX - contentLeft;
                dw = contentRight - clipX;
            } else if (ha == HorizontalAlignment.CENTER || ha == HorizontalAlignment.CENTER_SELECTION) {
                dl = bx - contentLeft;
                dw = bw;
            } else {
                dl = 0;
                dw = clipX + clipW - contentLeft;
            }
            body.append("<div class=\"xo\" style=\"width:").append(Html.px(dw));
            if (Math.abs(dl) > 0.004f) {
                body.append(";margin-left:").append(Html.px(dl));
            }
            body.append("\">").append(inner).append("</div>");
            return;
        }

        // 글자가 행 높이보다 높으면 잘라냄 (행이 늘어나지 않도록)
        float blockH;
        boolean multiLine = false;
        if (wrap) {
            List<TextLayout.Line> lines = ctx.layout.layout(runs, font, Math.max(1, innerW), scale);
            multiLine = lines.size() > 1;
            blockH = 0;
            for (TextLayout.Line ln : lines) {
                blockH += ln.cellHeight();
            }
        } else {
            blockH = maxLineHeight(runs, font) * scale;
        }
        float avail = h - 1.5f * 0.75f;
        // 줄바꿈 셀은 브라우저의 줄바꿈 위치가 조금 달라도 행이 늘어나지 않도록 항상 고정 높이로 자름
        if (wrap || blockH > avail - 0.4f) {
            // 여러 줄이 셀보다 높으면 Excel은 세로 맞춤과 관계없이 윗줄부터 보여 줌
            boolean tall = wrap && multiLine && blockH > h - 2 * VPAD;
            String jc = l.v == VerticalAlignment.TOP || tall ? "flex-start"
                    : l.v == VerticalAlignment.BOTTOM ? "flex-end" : "center";
            body.append("<div class=\"xc\" style=\"height:").append(Html.px(Math.max(0, h - 0.75f)))
                    .append(";justify-content:").append(jc).append("\"><div>").append(inner).append("</div></div>");
            return;
        }
        body.append(inner);
    }

    /** 회전한 글자: 셀 크기의 상자 안에 CSS transform으로 회전 (세로 쓰기 255는 한 줄에 한 글자씩) */
    private void rotatedHtml(StringBuilder body, CellLook l, TextStyle font, List<CellValues.Run> runs, XSSFCell cell,
            float w, float h, HorizontalAlignment ha) {
        String text = textOf(runs).replace("\r", "").replace("\n", "");
        float lh = ctx.layout.lineHeight(font);
        float boxW = Math.max(0, w - 2 * PAD);
        float boxH = Math.max(0, h - 0.75f);
        body.append("<div class=\"xr\" style=\"width:").append(Html.px(boxW)).append(";height:")
                .append(Html.px(boxH)).append("\">");
        if (l.rotation == 255) {
            // 세로 쓰기: 한 줄에 한 글자
            StringBuilder v = new StringBuilder();
            int n = 0;
            for (int i = 0; i < text.length(); ) {
                int cp = text.codePointAt(i);
                i += Character.charCount(cp);
                if (n++ > 0) {
                    v.append('\n');
                }
                v.appendCodePoint(cp);
            }
            float bh = lh * n;
            float top = vTop(l.v, h, bh);
            String align = ha == HorizontalAlignment.LEFT ? "left" : ha == HorizontalAlignment.RIGHT ? "right" : "center";
            StringBuilder t = new StringBuilder();
            Html.text(t, v.toString());
            body.append("<div style=\"left:0;top:").append(Html.px(top)).append(";width:").append(Html.px(boxW))
                    .append(";line-height:").append(Html.px(lh)).append(";text-align:").append(align).append("\">")
                    .append(link(cell, t.toString())).append("</div></div>");
            return;
        }
        double deg = l.rotation <= 90 ? l.rotation : -(l.rotation - 90);
        double a = Math.toRadians(Math.abs(deg));
        float tw = ctx.layout.width(text, font, 1f);
        float bw = (float) (tw * Math.cos(a) + lh * Math.sin(a));
        float bh = (float) (tw * Math.sin(a) + lh * Math.cos(a));
        float bx;
        if (ha == HorizontalAlignment.CENTER || ha == HorizontalAlignment.CENTER_SELECTION) {
            bx = (boxW - bw) / 2;
        } else if (ha == HorizontalAlignment.RIGHT) {
            bx = boxW - bw;
        } else {
            bx = 0;
        }
        float by = vTop(l.v, h, bh);
        float cx = bx + bw / 2;
        float cy = by + bh / 2;
        StringBuilder t = new StringBuilder();
        runsHtml(t, single(text), font, font);
        body.append("<div style=\"left:").append(Html.px(cx - tw / 2)).append(";top:").append(Html.px(cy - lh / 2))
                .append(";width:").append(Html.px(tw)).append(";line-height:").append(Html.px(lh))
                .append(";transform:rotate(").append(Html.num((float) -deg)).append("deg)\">")
                .append(link(cell, t.toString())).append("</div></div>");
    }

    /** 세로 맞춤: 셀 윗변에서 글자 상자 윗변까지 (Page.vAlignTop과 같은 규칙) */
    private static float vTop(VerticalAlignment v, float h, float blockH) {
        if (v == VerticalAlignment.TOP) {
            return VPAD;
        }
        if (v == VerticalAlignment.CENTER || v == VerticalAlignment.JUSTIFY || v == VerticalAlignment.DISTRIBUTED) {
            return (h - blockH) / 2;
        }
        return h - VPAD - blockH;
    }

    /** 글자 하나짜리 조각 목록 */
    private static List<CellValues.Run> single(String s) {
        List<CellValues.Run> l = new ArrayList<CellValues.Run>();
        l.add(new CellValues.Run(s, null));
        return l;
    }

    /** 넘친 글자가 들어갈 수 있는 빈 칸인지 */
    private boolean isEmpty(int i, int j) {
        if (covered[i][j] || spans.containsKey(key(i, j)) || m.mergedAt(rows[i], cols[j]) != null) {
            return false;
        }
        return content(i, j).kind == CellValues.Kind.EMPTY;
    }

    /** 실제 가로 맞춤 (일반 맞춤: 숫자 오른쪽, 논리값·오류 가운데, 텍스트 왼쪽) */
    static HorizontalAlignment effectiveAlign(CellLook l, CellValues.Content c) {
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

    /** 조각들의 글자 폭 (pt) */
    private float textWidth(List<CellValues.Run> runs, TextStyle font) {
        float w = 0;
        for (CellValues.Run r : runs) {
            TextStyle st = r.style == null ? font : TextLayout.merge(font, r.style);
            w += ctx.layout.width(r.text, st, 1f);
        }
        return w;
    }

    /** 조각 중 가장 큰 줄 높이 (pt) */
    private float maxLineHeight(List<CellValues.Run> runs, TextStyle font) {
        boolean cjk = TextLayout.hasCjk(runs);
        float h = ctx.layout.cellLineHeight(font, cjk);
        for (CellValues.Run r : runs) {
            if (r.style != null) {
                h = Math.max(h, ctx.layout.cellLineHeight(TextLayout.merge(font, r.style), cjk));
            }
        }
        return h;
    }

    /** 조각들을 이은 문자열 */
    private static String textOf(List<CellValues.Run> runs) {
        StringBuilder sb = new StringBuilder();
        for (CellValues.Run r : runs) {
            sb.append(r.text);
        }
        return sb.toString();
    }

    /** 글자 묶음 → HTML (셀 글꼴과 다른 조각만 span) */
    private void runsHtml(StringBuilder out, List<CellValues.Run> runs, TextStyle tdFont, TextStyle cellFont) {
        for (CellValues.Run r : runs) {
            if (r.text.isEmpty()) {
                continue;
            }
            if (r.style != null && r.style.hidden) {
                // 표시 형식의 여백(_x): 같은 폭의 보이지 않는 글자
                out.append("<span class=\"xh\">");
                Html.text(out, r.text);
                out.append("</span>");
                continue;
            }
            TextStyle st = r.style == null ? cellFont : TextLayout.merge(cellFont, r.style);
            StringBuilder d = new StringBuilder();
            fontDecl(d, st, tdFont, tdFont.color == null ? Color.BLACK : tdFont.color, lineRatio(tdFont));
            String fc = fontClasses.of(trimDecl(d));
            if (fc != null) {
                out.append("<span class=\"").append(fc).append("\">");
                Html.text(out, r.text);
                out.append("</span>");
            } else {
                Html.text(out, r.text);
            }
        }
    }

    /** 셀 하이퍼링크로 감싸기 (안전한 주소만: http·https·mailto, 새 창 + noopener) */
    private String link(XSSFCell cell, String inner) {
        if (cell == null || !ctx.options.isHyperlinks()) {
            return inner;
        }
        XSSFHyperlink h;
        try {
            h = cell.getHyperlink();
        } catch (RuntimeException e) {
            return inner;
        }
        String addr = h == null ? null : h.getAddress();
        if (addr == null || !OoxmlSanitizer.isSafeHyperlink(addr.trim())) {
            return inner;
        }
        return "<a href=\"" + Html.attr(addr.trim()) + "\" target=\"_blank\" rel=\"noopener noreferrer\">" + inner + "</a>";
    }

    // ================================================================== 서식 선언

    /** 글꼴 차이 (기준 글꼴과 다른 속성만) */
    void fontDecl(StringBuilder d, TextStyle s, TextStyle ref, Color refColor, float refRatio) {
        String fam = s.family == null ? ref.family : s.family;
        if (fam != null && !fam.equals(ref.family)) {
            d.append("font-family:").append(Html.fontFamily(fam)).append(';');
            float ratio = lineRatio(s);
            if (Math.abs(ratio - refRatio) > 0.005f) {
                d.append("line-height:").append(Html.num(ratio)).append(';');
            }
        }
        if (Math.abs(s.size - ref.size) > 0.01f) {
            d.append("font-size:").append(Html.num(s.size)).append("pt;");
        }
        if (s.bold != ref.bold) {
            d.append(s.bold ? "font-weight:bold;" : "font-weight:normal;");
        }
        if (s.italic != ref.italic) {
            d.append(s.italic ? "font-style:italic;" : "font-style:normal;");
        }
        String deco = decoration(s);
        if (!deco.equals(decoration(ref))) {
            d.append("text-decoration:").append(deco).append(';');
        }
        Color c = s.color == null ? Color.BLACK : s.color;
        if (!c.equals(refColor)) {
            d.append("color:").append(Html.color(c)).append(';');
        }
        if (s.offset != ref.offset) {
            d.append(s.offset == 1 ? "vertical-align:super;font-size:.65em;"
                    : s.offset == 2 ? "vertical-align:sub;font-size:.65em;" : "vertical-align:baseline;");
        }
    }

    /** text-decoration 값 (밑줄, 취소선) */
    private static String decoration(TextStyle s) {
        StringBuilder sb = new StringBuilder();
        if (s.underline != 0) {
            sb.append("underline");
        }
        if (s.strike) {
            sb.append(sb.length() > 0 ? " " : "").append("line-through");
        }
        if (sb.length() == 0) {
            return "none";
        }
        if (s.underline == 2 || s.underline == 4) {
            sb.append(" double");
        }
        return sb.toString();
    }

    /** 채우기 CSS (단색, 선형 그라데이션, 무늬는 반복 그라데이션 무늬 또는 섞은 색, 왕복용 무늬 정보) */
    private void fillDecl(StringBuilder d, CellLook l) {
        if (l.gradientEnd != null && l.fill != null) {
            d.append("background:linear-gradient(").append(Html.num(90 + l.gradientAngle)).append("deg,")
                    .append(Html.color(l.fill)).append(',').append(Html.color(l.gradientEnd)).append(");");
            return;
        }
        if (l.pattern != null && l.pattern != FillPatternType.NO_FILL && l.pattern != FillPatternType.SOLID_FOREGROUND) {
            Color bg = l.fill == null ? Color.WHITE : l.fill;
            Color fg = l.patternColor == null ? Color.BLACK : l.patternColor;
            d.append("background:").append(pattern(l.pattern, bg, fg)).append(';');
            if (roundTrip) {
                d.append("--fp:").append(l.pattern.name().toLowerCase(java.util.Locale.ROOT)).append(";--fc:")
                        .append(Html.color(fg)).append(";--bc:").append(Html.color(bg)).append(';');
            }
            return;
        }
        if (l.fill != null) {
            d.append("background-color:").append(Html.color(l.fill)).append(';');
        }
    }

    /** Excel 무늬 채우기 → CSS (Page.pattern과 같은 모양: 3pt=4px 간격) */
    private static String pattern(FillPatternType p, Color bg, Color fg) {
        float density;
        switch (p) {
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
        String b = Html.color(bg);
        String f = Html.color(fg);
        if (density > 0) {
            return Html.color(Colors.mix(bg, fg, density));
        }
        boolean thick = p == FillPatternType.THICK_HORZ_BANDS || p == FillPatternType.THICK_VERT_BANDS
                || p == FillPatternType.THICK_BACKWARD_DIAG || p == FillPatternType.THICK_FORWARD_DIAG
                || p == FillPatternType.BIG_SPOTS || p == FillPatternType.BRICKS;
        String lw = thick ? "2px" : "1px";
        List<String> layers = new ArrayList<String>();
        boolean hor = p == FillPatternType.THICK_HORZ_BANDS || p == FillPatternType.THIN_HORZ_BANDS
                || p == FillPatternType.SQUARES || p == FillPatternType.BIG_SPOTS;
        boolean ver = p == FillPatternType.THICK_VERT_BANDS || p == FillPatternType.THIN_VERT_BANDS
                || p == FillPatternType.SQUARES || p == FillPatternType.BIG_SPOTS;
        boolean down = p == FillPatternType.THICK_BACKWARD_DIAG || p == FillPatternType.THIN_BACKWARD_DIAG
                || p == FillPatternType.DIAMONDS || p == FillPatternType.BRICKS;
        boolean up = p == FillPatternType.THICK_FORWARD_DIAG || p == FillPatternType.THIN_FORWARD_DIAG
                || p == FillPatternType.DIAMONDS || p == FillPatternType.BRICKS;
        if (hor) {
            layers.add("repeating-linear-gradient(0deg," + f + " 0 " + lw + ",transparent " + lw + " 4px)");
        }
        if (ver) {
            layers.add("repeating-linear-gradient(90deg," + f + " 0 " + lw + ",transparent " + lw + " 4px)");
        }
        if (down) {
            layers.add("repeating-linear-gradient(45deg," + f + " 0 " + lw + ",transparent " + lw + " 4px)");
        }
        if (up) {
            layers.add("repeating-linear-gradient(-45deg," + f + " 0 " + lw + ",transparent " + lw + " 4px)");
        }
        if (layers.isEmpty()) {
            return Html.color(Colors.mix(bg, fg, 0.5f));
        }
        StringBuilder sb = new StringBuilder();
        for (String s : layers) {
            sb.append(s).append(',');
        }
        return sb.append(b).toString();
    }

    /** 데이터 막대 → 배경 그라데이션 CSS */
    private static void dataBar(StringBuilder style, CellLook.DataBar d, float w, float h) {
        float mx = 2 * 0.75f;
        float my = 2 * 0.75f;
        float iw = w - 2 * mx;
        float bx = mx + iw * d.start;
        float bw = iw * d.length;
        float bh = h - 2 * my;
        if (bw <= 0 || bh <= 0 || d.color == null) {
            return;
        }
        Color end = d.gradient ? Colors.mix(d.color, Color.WHITE, 0.9f) : d.color;
        Color a = d.negative ? end : d.color;
        Color b = d.negative ? d.color : end;
        style.append("background-image:linear-gradient(90deg,").append(Html.color(a)).append(',').append(Html.color(b))
                .append(");background-repeat:no-repeat;background-position:").append(Html.px(bx)).append(' ')
                .append(Html.px(my)).append(";background-size:").append(Html.px(bw)).append(' ').append(Html.px(bh))
                .append(';');
    }

    /** 정수 목록 → 배열 */
    private static int[] toArray(List<Integer> l) {
        int[] a = new int[l.size()];
        for (int i = 0; i < a.length; i++) {
            a[i] = l.get(i);
        }
        return a;
    }
}
