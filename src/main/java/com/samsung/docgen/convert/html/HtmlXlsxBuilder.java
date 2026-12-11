package com.samsung.docgen.convert.html;

import java.awt.Color;
import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.util.ArrayList;
import java.util.Base64;
import java.util.BitSet;
import java.util.HashMap;
import java.util.HashSet;
import java.util.Iterator;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import javax.imageio.ImageIO;
import javax.imageio.ImageReader;
import javax.imageio.stream.ImageInputStream;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.FontScheme;
import org.apache.poi.ss.usermodel.FormulaError;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.WorkbookUtil;
import org.apache.poi.xssf.model.StylesTable;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFClientAnchor;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFDrawing;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFHyperlink;
import org.apache.poi.xssf.usermodel.XSSFRichTextString;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xssf.usermodel.extensions.XSSFCellBorder;
import org.apache.poi.xssf.usermodel.extensions.XSSFCellFill;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTBorder;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTBorderPr;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCell;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCellFormula;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTFill;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STBorderStyle;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STCellType;
import com.samsung.docgen.convert.xlsx.Context;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.render.pdf.DocFonts;
import com.samsung.docgen.render.html.Html;
import com.samsung.docgen.convert.xlsx.NumFmt;
import com.samsung.docgen.security.OoxmlSanitizer;
import com.samsung.docgen.convert.xlsx.SheetModel;
import com.samsung.docgen.convert.xlsx.TextStyle;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * 해석한 HTML 문서 → 엑셀 통합 문서.
 *
 * <ul>
 * <li>이 모듈이 만든 HTML(XlsxToHtmlConverter): 시트·셀 주소·값·수식·표시 형식·열 너비·숨긴 행/열·그림을 복원</li>
 * <li>일반 HTML 표: 표 하나를 시트 하나로. 병합(rowspan/colspan), 글꼴, 채우기, 테두리, 맞춤, 링크, 셀 안 그림(data URI)</li>
 * <li>외부 파일·네트워크는 읽지 않음 (그림은 data URI만). 셀 수·시간·그림 제한은 PDF 변환과 같음</li>
 * </ul>
 */
final class HtmlXlsxBuilder {

    private static final int EXCEL_ROWS = 1048576;
    private static final int EXCEL_COLS = 16384;
    /** 시트 수 상한 (표가 아주 많은 HTML 방어) */
    private static final int MAX_SHEETS = 1000;
    /** 셀 서식 수 상한 (Excel 한도 64000보다 여유 있게: 넘으면 기본 서식으로) */
    private static final int MAX_STYLES = 60000;
    private static final int MAX_FONTS = 1000;
    /** 셀 하나의 최대 글자 수 (Excel 한도) */
    private static final int MAX_TEXT = 32767;
    private static final int EMU_PER_PX = 9525;
    private static final String[] SIDES = {"top", "right", "bottom", "left"};
    /** 이 모듈이 만든 HTML의 테두리 원래 모양 표시용 CSS 변수 (위 오른쪽 아래 왼쪽) */
    private static final String[] MARKERS = {"--bt", "--br", "--bb", "--bl"};
    /** 날짜처럼 보이는 글자 (yyyy-mm-dd, yyyy/m/d) */
    private static final Pattern DATE = Pattern.compile("([0-9]{4})[-/]([0-9]{1,2})[-/]([0-9]{1,2})");
    /** 두 색 선형 그라데이션 (셀 그라데이션 채우기로 복원) */
    private static final Pattern GRADIENT = Pattern.compile(
            "(?<!repeating-)linear-gradient\\(\\s*(-?[0-9.]+)deg\\s*,\\s*([^,()]+(?:\\([^)]*\\))?)\\s*,\\s*([^,()]+(?:\\([^)]*\\))?)\\s*\\)");

    // ------------------------------------------------------------------ 자료 구조

    /** 글꼴 */
    static final class FontSpec {
        String family;
        double size;
        boolean bold;
        boolean italic;
        boolean strike;
        byte underline = Font.U_NONE;
        short offset = Font.SS_NONE;
        public Color color;

        /** 캐시 키 (같은 글꼴이면 같은 키) */
        String key() {
            return family + "|" + size + "|" + bold + italic + strike + "|" + underline + "|" + offset + "|"
                    + (color == null ? "" : Integer.toHexString(color.getRGB()));
        }
    }

    /** 테두리 선 하나 */
    static final class Line {
        public BorderStyle style = BorderStyle.NONE;
        public Color color;

        /** 캐시 키 */
        String key() {
            return style == BorderStyle.NONE ? "-" : style + (color == null ? "" : Integer.toHexString(color.getRGB()));
        }
    }

    /** 셀 서식 */
    static final class Spec {
        FontSpec font;
        Color fill;
        FillPatternType pattern;
        Color patternColor;
        Color gradientEnd;
        double gradientDegree;
        final Line[] border = {new Line(), new Line(), new Line(), new Line()};   // 위 오른쪽 아래 왼쪽
        Line diagonal = new Line();
        boolean diagonalUp;
        boolean diagonalDown;
        HorizontalAlignment h = HorizontalAlignment.GENERAL;
        VerticalAlignment v = VerticalAlignment.BOTTOM;
        boolean wrap;
        boolean shrink;
        int indent;
        int rotation;
        String numberFormat;
        /** 기본 형식 번호 (0이면 없음) */
        int builtinFormat;
        /** 원래 파일에 그 번호의 형식 문자열이 따로 있었는지 */
        boolean explicitFormat;

        /** 캐시 키 (같은 서식이면 같은 엑셀 셀 서식을 재사용) */
        String key() {
            StringBuilder sb = new StringBuilder(font.key());
            sb.append('#').append(fill == null ? "" : Integer.toHexString(fill.getRGB())).append(pattern)
                    .append(patternColor == null ? "" : Integer.toHexString(patternColor.getRGB()))
                    .append(gradientEnd == null ? "" : Integer.toHexString(gradientEnd.getRGB()) + gradientDegree);
            for (Line l : border) {
                sb.append('#').append(l.key());
            }
            sb.append('#').append(diagonalUp).append(diagonalDown).append(diagonal.key());
            sb.append('#').append(h).append(v).append(wrap).append(shrink).append(indent).append('/').append(rotation)
                    .append('#').append(numberFormat).append('#').append(builtinFormat).append(explicitFormat ? 'x' : ' ');
            return sb.toString();
        }
    }

    /** 표 격자의 셀 하나 (td/th) */
    static final class GridCell {
        HtmlDom.Node td;
        int i;
        int j;
        int rs;
        int cs;
        public HtmlCss.Style style;
        List<HtmlCellText.Segment> segments;
        public String text;
        Spec spec;
        /** 캡션처럼 표 밖에서 만든 셀 */
        boolean synthetic;
    }

    /** 시트 하나가 될 내용 */
    static final class Unit {
        String name;
        HtmlDom.Node section;
        HtmlDom.Node table;
        HtmlDom.Node textRoot;
        final List<HtmlDom.Node> images = new ArrayList<HtmlDom.Node>();
        boolean chartOnly;
    }

    // ------------------------------------------------------------------ 상태

    private final XlsxToPdfConverter engine;
    private final ConversionOptions o;
    private final ConversionReport report;
    /** 시간 제한 마감 시각 */
    private final long deadline;
    private long cellBudget;
    private int ops;

    private XSSFWorkbook wb;
    private HtmlCss css;
    /** 이 모듈이 만든 HTML인지 (그렇다면 data 속성으로 원래 값·형식을 정확히 복원) */
    private boolean own;
    private String defFamily;
    private float defSize;
    private PDDocument doc;
    private DocFonts docFonts;
    /** 글자 폭 측정용 변환 문맥 (열 너비 자동 맞춤) */
    private Context mctx;
    private float mdw;
    private float defColPx;
    private float defRowPt;
    private FontSpec defFont;
    private final Map<String, XSSFCellStyle> styleCache = new HashMap<String, XSSFCellStyle>();
    private final Map<String, XSSFFont> fontCache = new HashMap<String, XSSFFont>();
    private final Map<String, Short> formatCache = new HashMap<String, Short>();
    private final Set<String> sheetNames = new HashSet<String>();
    private boolean styleWarned;
    private boolean fontWarned;
    private HtmlCellText.Css textCss;

    /** @param engine 설정·글꼴을 공유할 변환기 */
    HtmlXlsxBuilder(XlsxToPdfConverter engine, ConversionReport report) {
        this.engine = engine;
        this.o = engine.options();
        this.report = report;
        this.deadline = System.currentTimeMillis() + o.getTimeoutSeconds() * 1000L;
        this.cellBudget = o.getMaxCells();
    }

    /** 시간 제한 검사 (256번에 한 번만 시계를 봄) */
    private void check() throws ConversionLimitException {
        if ((++ops & 255) == 0 && System.currentTimeMillis() > deadline) {
            throw new ConversionLimitException("변환 시간이 제한(" + o.getTimeoutSeconds() + "초)을 초과했습니다.");
        }
    }

    /** 셀 수 제한 검사 */
    private void useCells(long n) throws ConversionLimitException {
        cellBudget -= n;
        if (cellBudget < 0) {
            throw new ConversionLimitException("셀 수가 제한(" + o.getMaxCells() + "개)을 초과했습니다.");
        }
    }

    // ================================================================== 전체 흐름

    /**
     * 문서 → 통합 문서 저장.
     * &lt;style&gt; 읽기 → 이 모듈의 HTML인지 판단(meta generator) → 표(또는 글자뿐인 본문)를 시트 단위로 모음 →
     * 시트마다 셀·서식·병합·그림 채우기 → 저장. 표가 하나도 없으면 본문 글자를 한 열로 넣음.
     */
    void build(HtmlDom.Node root, OutputStream out) throws IOException {
        String fontMeta = meta(root, "xlsx-font");
        own = "xlsx2html".equals(meta(root, "generator")) && fontMeta != null;
        css = new HtmlCss(12f, 50000);
        List<HtmlDom.Node> styles = new ArrayList<HtmlDom.Node>();
        root.findAll("style", styles);
        long cssChars = 0;
        for (HtmlDom.Node st : styles) {
            String t = st.textContent();
            cssChars += t.length();
            if (cssChars > (32L << 20)) {
                report.warn("스타일시트가 너무 커서 일부를 무시함");
                break;
            }
            css.addStylesheet(t);
        }
        textCss = new HtmlCellText.Css() {
            @Override
            public boolean preserve(HtmlDom.Node el) {
                return HtmlCellText.preserves(css.style(el).get("white-space"));
            }

            @Override
            public boolean keepNewlines(HtmlDom.Node el) {
                return HtmlCellText.keepsNewlines(css.style(el).get("white-space"));
            }

            @Override
            public boolean hidden(HtmlDom.Node el) {
                String d = css.style(el).get("display");
                return d != null && d.trim().equalsIgnoreCase("none");
            }
        };

        List<Unit> units = units(root);
        if (units.size() > MAX_SHEETS) {
            throw new ConversionLimitException("시트(표) 수가 제한(" + MAX_SHEETS + "개)을 초과했습니다.");
        }
        // 기본 글꼴
        defFamily = o.getDefaultFontFamily();
        defSize = 11;
        if (own) {
            int semi = fontMeta.lastIndexOf(';');
            String fam = semi < 0 ? fontMeta : fontMeta.substring(0, semi);
            if (!fam.trim().isEmpty()) {
                defFamily = fam.trim();
            }
            if (semi >= 0) {
                try {
                    float s = Float.parseFloat(fontMeta.substring(semi + 1).trim());
                    if (s >= 1 && s <= 409) {
                        defSize = s;
                    }
                } catch (NumberFormatException ignore) {
                    // 기본값 사용
                }
            }
        } else {
            HtmlDom.Node first = null;
            for (Unit u : units) {
                if (u.table != null) {
                    first = u.table;
                    break;
                }
            }
            HtmlCss.Style st = css.style(first != null ? first : body(root));
            String fam = family(st == null ? null : st.get("font-family"));
            if (fam != null) {
                defFamily = fam;
            }
            if (st != null) {
                defSize = (float) roundSize(st.fontPt);
            }
        }

        wb = new XSSFWorkbook();
        try {
            XSSFFont f0 = wb.getFontAt(0);
            f0.setFontName(defFamily);
            f0.setFontHeight(defSize);
            f0.setScheme(FontScheme.NONE);   // 테마 글꼴이면 한글 Excel이 맑은 고딕으로 바꿔 보여 줌
            defFont = new FontSpec();
            defFont.family = defFamily;
            defFont.size = defSize;
            fontCache.put(defFont.key(), f0);

            doc = new PDDocument();
            docFonts = engine.newDocFonts(doc, report);
            mctx = new Context(o, report, wb, doc, docFonts);
            mdw = mctx.maxDigitWidth;
            defRowPt = mctx.defaultRowHeightPt;
            defColPx = (float) (Math.ceil((8 * mdw + 5) / 8) * 8);

            List<XSSFSheet> sheets = new ArrayList<XSSFSheet>();
            for (int i = 0; i < units.size(); i++) {
                sheets.add(wb.createSheet(sheetName(units.get(i).name, i)));
            }
            for (int i = 0; i < units.size(); i++) {
                check();
                fill(units.get(i), sheets.get(i));
                css.forget(root);
            }
            if (wb.getNumberOfSheets() == 0) {
                wb.createSheet("Sheet1");
            }
            wb.write(out);
        } finally {
            try {
                wb.close();
            } finally {
                if (docFonts != null) {
                    docFonts.close();
                }
                if (doc != null) {
                    doc.close();
                }
            }
        }
    }

    /** &lt;meta name=...&gt;의 content 값 */
    private static String meta(HtmlDom.Node root, String name) {
        List<HtmlDom.Node> metas = new ArrayList<HtmlDom.Node>();
        root.findAll("meta", metas);
        for (HtmlDom.Node m : metas) {
            if (name.equalsIgnoreCase(m.attr("name"))) {
                return m.attr("content");
            }
        }
        return null;
    }

    /** body 요소 (없으면 문서 전체) */
    private static HtmlDom.Node body(HtmlDom.Node root) {
        HtmlDom.Node b = root.find("body");
        return b != null ? b : root;
    }

    /** 시트로 만들 내용 찾기 */
    private List<Unit> units(HtmlDom.Node root) {
        List<Unit> out = new ArrayList<Unit>();
        if (own) {
            List<HtmlDom.Node> sections = new ArrayList<HtmlDom.Node>();
            root.findAll("section", sections);
            for (HtmlDom.Node sec : sections) {
                if (!sec.hasClass("xb")) {
                    continue;
                }
                Unit u = new Unit();
                u.section = sec;
                u.name = sec.attr("data-name");
                if (u.name == null) {
                    HtmlDom.Node h = sec.find("h2");
                    u.name = h == null ? null : h.textContent().trim();
                }
                for (HtmlDom.Node c : sec.children) {
                    if (c.is("table") && u.table == null) {
                        u.table = c;   // 손으로 고친 HTML: 쪽 div 없이 표가 바로 있는 경우
                    } else if (c.is("img")) {
                        u.images.add(c);
                    } else if (c.is("div") && c.hasClass("xp")) {
                        for (HtmlDom.Node d : c.children) {
                            if (d.is("table") && u.table == null) {
                                u.table = d;
                            } else if (d.is("img")) {
                                u.images.add(d);
                            }
                        }
                    }
                }
                u.chartOnly = u.table == null;
                out.add(u);
            }
            if (!out.isEmpty()) {
                return out;
            }
            own = false;   // 구조가 다르면 일반 HTML로 처리
        }
        List<HtmlDom.Node> tables = new ArrayList<HtmlDom.Node>();
        root.findAll("table", tables);
        for (HtmlDom.Node t : tables) {
            boolean nested = false;
            for (HtmlDom.Node p = t.parent; p != null; p = p.parent) {
                if (p.is("table")) {
                    nested = true;
                    break;
                }
            }
            if (nested) {
                continue;
            }
            Unit u = new Unit();
            u.table = t;
            u.name = tableName(t);
            out.add(u);
        }
        if (out.isEmpty()) {
            Unit u = new Unit();
            u.textRoot = body(root);
            HtmlDom.Node title = root.find("title");
            u.name = title == null ? null : title.textContent().trim();
            out.add(u);
        }
        return out;
    }

    /** 표 이름: 캡션, 없으면 바로 앞 제목(h1~h6) */
    private static String tableName(HtmlDom.Node t) {
        for (HtmlDom.Node c : t.children) {
            if (c.is("caption")) {
                String s = c.textContent().replaceAll("\\s+", " ").trim();
                if (!s.isEmpty()) {
                    return s;
                }
            }
        }
        HtmlDom.Node p = t.parent;
        if (p == null) {
            return null;
        }
        int idx = p.children.indexOf(t);
        for (int k = idx - 1; k >= 0; k--) {
            HtmlDom.Node s = p.children.get(k);
            if (s.isText()) {
                if (s.text.trim().isEmpty()) {
                    continue;
                }
                return null;
            }
            if (s.tag.length() == 2 && s.tag.charAt(0) == 'h' && Character.isDigit(s.tag.charAt(1))) {
                String name = s.textContent().replaceAll("\\s+", " ").trim();
                return name.isEmpty() ? null : name;
            }
            return null;
        }
        return null;
    }

    /** 엑셀 규칙에 맞는 겹치지 않는 시트 이름 (금지 문자 제거, 31자, "History" 예약어 피함, 겹치면 " (2)") */
    private String sheetName(String name, int index) {
        String base = name == null || name.trim().isEmpty() ? "Sheet" + (index + 1)
                : WorkbookUtil.createSafeSheetName(name.trim());
        if (base.trim().isEmpty() || base.equalsIgnoreCase("history")) {
            base = "Sheet" + (index + 1);
        }
        String n = base;
        int k = 2;
        while (sheetNames.contains(n.toLowerCase(Locale.ROOT))) {
            String suffix = " (" + k++ + ")";
            n = (base.length() + suffix.length() > 31 ? base.substring(0, 31 - suffix.length()) : base) + suffix;
        }
        sheetNames.add(n.toLowerCase(Locale.ROOT));
        return n;
    }

    // ================================================================== 시트 채우기

    /**
     * 표 하나 → 시트: 표 격자 계산(rowspan/colspan), 셀 값·서식·링크·그림, 병합, 열 너비·행 높이.
     * 이 모듈의 HTML이면 셀 주소·숨긴 행/열·열 너비·인쇄 설정 등을 data 속성에서 복원.
     */
    private void fill(Unit u, XSSFSheet sheet) throws IOException {
        if (u.textRoot != null) {
            textSheet(u.textRoot, sheet);
            return;
        }
        sheet.setDisplayGridlines(own && u.table != null && !u.table.hasClass("ng"));
        if (own && u.section != null) {
            sheetSettings(sheet, u.section);
        }
        if (u.table == null) {
            placeImages(sheet, u, null, null, 0, 0);
            return;
        }
        HtmlDom.Node table = u.table;
        HtmlDom.Node caption = null;
        if (!own) {
            for (HtmlDom.Node c : table.children) {
                if (c.is("caption")) {
                    caption = c;
                    break;
                }
            }
        }
        List<HtmlDom.Node> trs = rows(table);
        List<GridCell> cells = new ArrayList<GridCell>();
        int nCols = grid(trs, cells);
        int nRows = trs.size();
        useCells((long) Math.max(1, nRows) * Math.max(1, nCols));
        int top = 0;
        if (caption != null && nCols > 0) {
            String text = HtmlCellText.text(HtmlCellText.segments(caption, textCss));
            if (!text.isEmpty()) {
                top = 1;
                GridCell g = new GridCell();
                g.td = caption;
                g.i = -1;
                g.j = 0;
                g.rs = 1;
                g.cs = nCols;
                g.synthetic = true;
                cells.add(0, g);
            }
        }

        // 행·열 번호
        int[] rowIdx = new int[nRows + top];
        float[] rowPx = new float[nRows + top];
        int[] colIdx = new int[Math.max(nCols, 0)];
        float[] colPx = new float[colIdx.length];
        String[] colW = new String[colIdx.length];
        java.util.Arrays.fill(rowPx, Float.NaN);
        java.util.Arrays.fill(colPx, Float.NaN);
        int prev = -1;
        for (int i = 0; i < rowIdx.length; i++) {
            int r = prev + 1;
            if (own && i >= top) {
                Integer d = intAttr(trs.get(i - top), "data-r");
                if (d != null && d > prev) {
                    r = d;
                }
            }
            if (r >= EXCEL_ROWS) {
                throw new ConversionLimitException("표의 행 수가 엑셀 최대 행 수(" + EXCEL_ROWS + ")를 넘습니다.");
            }
            rowIdx[i] = r;
            prev = r;
            if (i >= top) {
                float h = lengthPx(css.style(trs.get(i - top)).get("height"));
                if (h >= 0) {
                    rowPx[i] = h;
                }
            }
        }
        columns(table, colIdx, colPx, colW);

        // 셀 내용·서식
        for (GridCell g : cells) {
            check();
            g.style = css.style(g.td);
            g.segments = HtmlCellText.segments(g.td, own ? null : textCss);
            g.text = HtmlCellText.text(g.segments);
            g.spec = spec(g, table);
        }

        float[] rowMinPx = new float[rowIdx.length];
        if (!own) {
            autoWidths(cells, colPx, top, rowMinPx);
            for (GridCell g : cells) {
                if (!g.spec.wrap && HtmlCellText.wraps(g.style.get("white-space")) && !g.text.isEmpty()) {
                    float w = 0;
                    for (int j = g.j; j < g.j + g.cs; j++) {
                        w += colPx[j];
                    }
                    if (textWidthPx(g.text, g.spec.font) + 6 > w) {
                        g.spec.wrap = true;
                    }
                }
                if (g.text.indexOf('\n') >= 0) {
                    g.spec.wrap = true;
                }
            }
        }

        // 열 너비·숨긴 열
        for (int j = 0; j < colIdx.length; j++) {
            int c = colIdx[j];
            if (colW[j] != null) {
                try {
                    double w = Double.parseDouble(colW[j]);
                    if (w >= 0 && w <= 255) {
                        sheet.setColumnWidth(c, (int) Math.round(w * 256));
                        continue;
                    }
                } catch (NumberFormatException ignore) {
                    // 픽셀 너비 사용
                }
            }
            if (!Float.isNaN(colPx[j]) && Math.abs(colPx[j] - defColPx) > 0.5f) {
                sheet.setColumnWidth(c, pxToWidth256(colPx[j]));
            }
        }
        if (own) {
            for (int j = 1; j < colIdx.length; j++) {
                for (int c = colIdx[j - 1] + 1; c < colIdx[j]; c++) {
                    sheet.setColumnHidden(c, true);
                }
            }
        }

        // 셀 쓰기
        for (GridCell g : cells) {
            check();
            int ri = g.i + top;
            int r = rowIdx[ri];
            int c = colIdx[g.j];
            int r2 = rowIdx[ri + g.rs - 1];
            int c2 = colIdx[g.j + g.cs - 1];
            String dm = own ? g.td.attr("data-m") : null;
            if (dm != null) {
                // 숨긴 행·열까지 이어진 병합의 실제 끝 (다음 보이는 행·열 앞까지만 허용)
                String[] p = dm.split(",");
                Integer lr = p.length == 2 ? intValue(p[0]) : null;
                Integer lc = p.length == 2 ? intValue(p[1]) : null;
                int nextRow = ri + g.rs < rowIdx.length ? rowIdx[ri + g.rs] : EXCEL_ROWS;
                int nextCol = g.j + g.cs < colIdx.length ? colIdx[g.j + g.cs] : EXCEL_COLS;
                if (lr != null && lr >= r2 && lr < nextRow) {
                    r2 = lr;
                }
                if (lc != null && lc >= c2 && lc < nextCol) {
                    c2 = lc;
                }
            }
            XSSFCellStyle style = style(g.spec);
            boolean merged = r2 > r || c2 > c;
            XSSFCell cell = null;
            boolean hasValue = !g.text.isEmpty() || (own && (g.td.attr("data-v") != null || g.td.attr("data-s") != null
                    || g.td.attr("data-f") != null || g.td.attr("data-t") != null));
            if (hasValue || style.getIndex() != 0 || merged) {
                cell = row(sheet, r).createCell(c);
                cell.setCellStyle(style);
                if (hasValue) {
                    value(cell, g);
                }
                link(cell, g.td);
            }
            if (merged) {
                long area = (long) (r2 - r + 1) * (c2 - c + 1);
                if (area > (long) g.rs * g.cs) {
                    useCells(area - (long) g.rs * g.cs);
                }
                sheet.addMergedRegionUnsafe(new CellRangeAddress(r, r2, c, c2));
                if (style.getIndex() != 0) {
                    for (int rr = r; rr <= r2; rr++) {
                        XSSFRow row = row(sheet, rr);
                        for (int cc = c; cc <= c2; cc++) {
                            if (rr == r && cc == c) {
                                continue;
                            }
                            row.createCell(cc).setCellStyle(style);
                        }
                        check();
                    }
                }
            }
            if (!own) {
                // 셀에 설정한 높이 (CSS height)
                float h = lengthPx(g.style.get("height"));
                if (h > 0 && g.rs == 1) {
                    rowMinPx[ri] = Math.max(rowMinPx[ri], h);
                }
            }
        }

        // 숨긴 행
        if (own) {
            for (int i = 1; i < rowIdx.length; i++) {
                for (int r = rowIdx[i - 1] + 1; r < rowIdx[i]; r++) {
                    row(sheet, r).setZeroHeight(true);
                    check();
                }
            }
        }

        // 행 높이: 자동 맞춤 결과와 비교해 필요한 행만 저장
        SheetModel model = new SheetModel(sheet, new Context(o, report, wb, doc, docFonts));
        for (int i = 0; i < rowIdx.length; i++) {
            check();
            int r = rowIdx[i];
            if (own) {
                if (Float.isNaN(rowPx[i])) {
                    continue;
                }
                float target = rowPx[i] * 0.75f;
                if (Math.abs(target - defRowPt) > 0.01f || Math.abs(model.rowHeight(r) - target) > 0.01f) {
                    row(sheet, r).setHeightInPoints(clampHeight(target));
                }
            } else {
                float auto = model.rowHeight(r);
                float min = Math.max(Float.isNaN(rowPx[i]) ? 0 : rowPx[i], rowMinPx[i]) * 0.75f;
                if (min > auto + 0.01f) {
                    row(sheet, r).setHeightInPoints(clampHeight(min));
                } else if (Math.abs(auto - defRowPt) > 0.01f) {
                    row(sheet, r).getCTRow().setHt(auto);   // 자동 높이 (사용자 지정 표시 없음)
                }
            }
        }

        // 그림
        placeImages(sheet, u, cells, rowIdx, colIdx.length == 0 ? 0 : colIdx[0], rowIdx.length == 0 ? 0 : rowIdx[0]);
        css.forget(table);
    }

    // ------------------------------------------------------------------ 시트 설정 (이 모듈의 HTML)

    private static final Pattern AREA = Pattern.compile(
            "[$]?[A-Z]{1,3}[$]?[0-9]{1,7}(:[$]?[A-Z]{1,3}[$]?[0-9]{1,7})?(,[$]?[A-Z]{1,3}[$]?[0-9]{1,7}(:[$]?[A-Z]{1,3}[$]?[0-9]{1,7})?){0,20}");

    /** 인쇄 설정·열 정의·시트 서식 복원. 잘못된 값은 경고 후 무시 */
    private void sheetSettings(XSSFSheet sheet, HtmlDom.Node sec) {
        org.openxmlformats.schemas.spreadsheetml.x2006.main.CTWorksheet ws = sheet.getCTWorksheet();
        try {
            String v;
            if ((v = safeXml(sec.attr("data-sf"))) != null) {
                ws.setSheetFormatPr(valid(org.openxmlformats.schemas.spreadsheetml.x2006.main.CTSheetFormatPr.Factory.parse(v, xmlOptions())));
            }
            if ((v = safeXml(sec.attr("data-ps"))) != null) {
                org.openxmlformats.schemas.spreadsheetml.x2006.main.CTPageSetup ps =
                        org.openxmlformats.schemas.spreadsheetml.x2006.main.CTPageSetup.Factory.parse(v, xmlOptions());
                if (ps.isSetId()) {
                    ps.unsetId();
                }
                ws.setPageSetup(valid(ps));
            }
            if ((v = safeXml(sec.attr("data-pm"))) != null) {
                ws.setPageMargins(valid(org.openxmlformats.schemas.spreadsheetml.x2006.main.CTPageMargins.Factory.parse(v, xmlOptions())));
            }
            if ((v = safeXml(sec.attr("data-po"))) != null) {
                ws.setPrintOptions(valid(org.openxmlformats.schemas.spreadsheetml.x2006.main.CTPrintOptions.Factory.parse(v, xmlOptions())));
            }
            if ((v = safeXml(sec.attr("data-hf"))) != null) {
                ws.setHeaderFooter(valid(org.openxmlformats.schemas.spreadsheetml.x2006.main.CTHeaderFooter.Factory.parse(v, xmlOptions())));
            }
            if ((v = safeXml(sec.attr("data-rb"))) != null) {
                ws.setRowBreaks(valid(org.openxmlformats.schemas.spreadsheetml.x2006.main.CTPageBreak.Factory.parse(v, xmlOptions())));
            }
            if ((v = safeXml(sec.attr("data-cb"))) != null) {
                ws.setColBreaks(valid(org.openxmlformats.schemas.spreadsheetml.x2006.main.CTPageBreak.Factory.parse(v, xmlOptions())));
            }
        } catch (org.apache.xmlbeans.XmlException | RuntimeException e) {
            report.warn("시트 인쇄 설정 일부를 복원할 수 없음");
        }
        if (ws.isSetPageMargins() && !ws.getPageMargins().validate()) {
            ws.unsetPageMargins();
        }
        if ("1".equals(sec.attr("data-fit"))) {
            sheet.setFitToPage(true);
        }
        String pa = sec.attr("data-pa");
        if (pa != null && AREA.matcher(pa).matches()) {
            try {
                wb.setPrintArea(wb.getSheetIndex(sheet), pa);
            } catch (RuntimeException e) {
                report.warn("인쇄 영역을 복원할 수 없음");
            }
        }
        int[] tr = pair(sec.attr("data-tr"), EXCEL_ROWS);
        if (tr != null) {
            sheet.setRepeatingRows(new CellRangeAddress(tr[0], tr[1], -1, -1));
        }
        int[] tc = pair(sec.attr("data-tc"), EXCEL_COLS);
        if (tc != null) {
            sheet.setRepeatingColumns(new CellRangeAddress(-1, -1, tc[0], tc[1]));
        }
        String cols = sec.attr("data-cols");
        if (cols != null && cols.length() < 100000) {
            org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCols ct = ws.sizeOfColsArray() == 0 ? ws.addNewCols()
                    : ws.getColsArray(0);
            for (String part : cols.split(";")) {
                String[] p = part.split(":", -1);
                int dash = p[0].indexOf('-');
                if (p.length < 2 || dash < 0) {
                    continue;
                }
                Integer min = intValue(p[0].substring(0, dash));
                Integer max = intValue(p[0].substring(dash + 1));
                Double w = p[1].isEmpty() ? null : number(p[1]);
                if (min == null || max == null || min < 1 || max < min || max > EXCEL_COLS || (w != null && (w < 0 || w > 255))) {
                    continue;
                }
                org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCol c = ct.addNewCol();
                c.setMin(min);
                c.setMax(max);
                if (w != null) {
                    c.setWidth(w);
                    c.setCustomWidth(true);
                }
                if (p.length > 2 && p[2].equals("h")) {
                    c.setHidden(true);
                }
            }
        }
    }

    /** "a:b" → {a, b} (0 ≤ a ≤ b &lt; limit가 아니면 null) */
    private static int[] pair(String v, int limit) {
        if (v == null) {
            return null;
        }
        String[] p = v.split(":");
        Integer a = p.length == 2 ? intValue(p[0]) : null;
        Integer b = p.length == 2 ? intValue(p[1]) : null;
        return a == null || b == null || a < 0 || b < a || b >= limit ? null : new int[] {a, b};
    }

    /** 설정 XML: DOCTYPE·처리 명령 없는 짧은 조각만 */
    private static String safeXml(String v) {
        if (v == null || v.length() > 65536 || v.contains("<!") || v.contains("<?")) {
            return null;
        }
        return v;
    }

    /** 스키마에 맞지 않는 설정(잘못된 값·모르는 속성)은 거부 */
    private static <T extends org.apache.xmlbeans.XmlObject> T valid(T x) throws org.apache.xmlbeans.XmlException {
        if (!x.validate()) {
            throw new org.apache.xmlbeans.XmlException("설정 형식 오류");
        }
        return x;
    }

    /** XML 조각 해석 옵션 (POI 기본: DOCTYPE 거부) */
    private static org.apache.xmlbeans.XmlOptions xmlOptions() {
        return new org.apache.xmlbeans.XmlOptions(org.apache.poi.ooxml.POIXMLTypeLoader.DEFAULT_XML_OPTIONS);
    }

    /** 행 높이를 Excel 범위(0~409pt)로 */
    private static float clampHeight(float pt) {
        return Math.max(0, Math.min(409, pt));
    }

    /** 행 (없으면 만듦) */
    private static XSSFRow row(XSSFSheet sheet, int r) {
        XSSFRow row = sheet.getRow(r);
        return row != null ? row : sheet.createRow(r);
    }

    /** 표의 행 (thead → 본문 → tfoot 순서, 브라우저와 같음) */
    private static List<HtmlDom.Node> rows(HtmlDom.Node table) {
        List<HtmlDom.Node> head = new ArrayList<HtmlDom.Node>();
        List<HtmlDom.Node> mid = new ArrayList<HtmlDom.Node>();
        List<HtmlDom.Node> foot = new ArrayList<HtmlDom.Node>();
        boolean seenHead = false;
        boolean seenFoot = false;
        for (HtmlDom.Node c : table.children) {
            if (c.is("tr")) {
                mid.add(c);
            } else if (c.is("thead") || c.is("tbody") || c.is("tfoot")) {
                List<HtmlDom.Node> to = c.is("thead") && !seenHead ? head : c.is("tfoot") && !seenFoot ? foot : mid;
                if (c.is("thead")) {
                    seenHead = true;
                }
                if (c.is("tfoot")) {
                    seenFoot = true;
                }
                for (HtmlDom.Node r : c.children) {
                    if (r.is("tr")) {
                        to.add(r);
                    }
                }
            }
        }
        List<HtmlDom.Node> out = new ArrayList<HtmlDom.Node>(head);
        out.addAll(mid);
        out.addAll(foot);
        return out;
    }

    /** rowspan/colspan을 반영한 격자. 열 수를 돌려줌 */
    private int grid(List<HtmlDom.Node> trs, List<GridCell> out) throws ConversionLimitException {
        int n = trs.size();
        if (n >= EXCEL_ROWS) {
            throw new ConversionLimitException("표의 행 수가 엑셀 최대 행 수(" + EXCEL_ROWS + ")를 넘습니다.");
        }
        List<BitSet> occ = new ArrayList<BitSet>();
        for (int i = 0; i < n; i++) {
            occ.add(new BitSet());
        }
        int width = 0;
        for (int i = 0; i < n; i++) {
            check();
            int j = 0;
            for (HtmlDom.Node td : trs.get(i).children) {
                if (!(td.is("td") || td.is("th"))) {
                    continue;
                }
                j = occ.get(i).nextClearBit(j);
                Integer csA = intAttr(td, "colspan");
                Integer rsA = intAttr(td, "rowspan");
                int cs = csA == null || csA < 1 ? 1 : Math.min(1000, csA);
                int rs = rsA == null ? 1 : rsA == 0 ? n - i : Math.max(1, Math.min(65534, rsA));
                rs = Math.min(rs, n - i);
                if (j + cs > EXCEL_COLS) {
                    throw new ConversionLimitException("표의 열 수가 엑셀 최대 열 수(" + EXCEL_COLS + ")를 넘습니다.");
                }
                useCells(0);
                for (int r = i; r < i + rs; r++) {
                    occ.get(r).set(j, j + cs);
                }
                GridCell g = new GridCell();
                g.td = td;
                g.i = i;
                g.j = j;
                g.rs = rs;
                g.cs = cs;
                out.add(g);
                j += cs;
                width = Math.max(width, j);
            }
        }
        for (BitSet b : occ) {
            width = Math.max(width, b.length());
        }
        return width;
    }

    /** col 요소 → 열 번호·너비 */
    private void columns(HtmlDom.Node table, int[] colIdx, float[] colPx, String[] colW)
            throws ConversionLimitException {
        List<HtmlDom.Node> cols = new ArrayList<HtmlDom.Node>();
        for (HtmlDom.Node c : table.children) {
            if (c.is("col")) {
                cols.add(c);
            } else if (c.is("colgroup")) {
                boolean any = false;
                for (HtmlDom.Node d : c.children) {
                    if (d.is("col")) {
                        cols.add(d);
                        any = true;
                    }
                }
                if (!any) {
                    cols.add(c);   // span만 있는 colgroup
                }
            }
        }
        int j = 0;
        int prev = -1;
        for (HtmlDom.Node col : cols) {
            Integer spanA = intAttr(col, "span");
            int span = spanA == null || spanA < 1 ? 1 : Math.min(1000, spanA);
            int start = prev + 1;
            if (own) {
                Integer d = intAttr(col, "data-c");
                if (d != null && d > prev) {
                    start = d;
                }
            }
            float px = lengthPx(css.style(col).get("width"));
            for (int k = 0; k < span && j < colIdx.length; k++, j++) {
                colIdx[j] = start + k;
                colPx[j] = px >= 0 ? px : Float.NaN;
                colW[j] = own ? col.attr("data-w") : null;
            }
            prev = start + span - 1;
        }
        for (; j < colIdx.length; j++) {
            colIdx[j] = ++prev;
        }
        if (colIdx.length > 0 && colIdx[colIdx.length - 1] >= EXCEL_COLS) {
            throw new ConversionLimitException("표의 열 수가 엑셀 최대 열 수(" + EXCEL_COLS + ")를 넘습니다.");
        }
    }

    /** 일반 HTML: 지정 너비 또는 내용 너비로 열 너비 (브라우저 자동 배치와 비슷하게, 최대 400px) */
    private void autoWidths(List<GridCell> cells, float[] colPx, int top, float[] rowMinPx) {
        float[] need = new float[colPx.length];
        float[] fixed = new float[colPx.length];
        java.util.Arrays.fill(fixed, -1);
        for (GridCell g : cells) {
            float imgW = 0;
            float imgH = 0;
            for (HtmlDom.Node img : cellImages(g.td)) {
                float[] sz = imageSizePx(img, null);
                if (sz != null) {
                    imgW = Math.max(imgW, sz[0]);
                    imgH += sz[1];
                }
            }
            if (imgH > 0 && g.rs == 1) {
                int ri = g.i + top;
                rowMinPx[ri] = Math.max(rowMinPx[ri], imgH + 4);
            }
            if (g.cs != 1 || g.synthetic) {
                continue;
            }
            float w = lengthPx(g.style.get("width"));
            if (w > 0) {
                fixed[g.j] = Math.max(fixed[g.j], w);
            }
            float tw = 0;
            for (String line : g.text.split("\n", -1)) {
                tw = Math.max(tw, textWidthPx(line, g.spec.font));
            }
            float pad = Math.max(0, lengthPx(g.style.get("padding-left"))) + Math.max(0, lengthPx(g.style.get("padding-right")));
            need[g.j] = Math.max(need[g.j], Math.max(tw, imgW) + Math.max(pad, 2) + 6);
        }
        for (int j = 0; j < colPx.length; j++) {
            if (!Float.isNaN(colPx[j])) {
                continue;   // col 요소의 너비
            }
            colPx[j] = fixed[j] > 0 ? fixed[j] : Math.max(20, Math.min(400, (float) Math.ceil(need[j])));
        }
    }

    /** 글자 폭 (px, 열 너비 자동 맞춤용) */
    private float textWidthPx(String text, FontSpec f) {
        if (text.isEmpty()) {
            return 0;
        }
        TextStyle ts = new TextStyle();
        ts.family = f.family;
        ts.size = (float) f.size;
        ts.bold = f.bold;
        ts.italic = f.italic;
        return mctx.layout.width(text, ts, 1f) / 0.75f;
    }

    /** px → 열 너비 (1/256 문자 단위): SheetModel.widthToPx로 다시 계산했을 때 같은 픽셀이 되는 값 */
    private int pxToWidth256(float px) {
        int target = Math.max(0, Math.round(px));
        double fl = Math.floor(128 / mdw);
        int u = (int) Math.ceil(target * 256.0 / mdw - fl);
        for (int k = -2; k <= 2; k++) {
            int c = Math.max(0, u + k);
            if (Math.floor((c + fl) / 256 * mdw) == target) {
                return Math.min(255 * 256, c);
            }
        }
        return Math.max(0, Math.min(255 * 256, u));
    }

    /** 표가 없는 문서: 보이는 글자를 줄마다 A열에 */
    private void textSheet(HtmlDom.Node root, XSSFSheet sheet) throws ConversionLimitException {
        String text = HtmlCellText.text(HtmlCellText.segments(root, textCss));
        int r = 0;
        float widest = 0;
        for (String line : text.split("\n")) {
            check();
            if (r >= EXCEL_ROWS) {
                throw new ConversionLimitException("행 수가 엑셀 최대 행 수(" + EXCEL_ROWS + ")를 넘습니다.");
            }
            useCells(1);
            String t = line.trim();
            if (!t.isEmpty()) {
                sheet.createRow(r).createCell(0).setCellValue(truncate(t));
                if (t.length() <= 1000) {
                    widest = Math.max(widest, textWidthPx(t, defFont));
                }
            }
            r++;
        }
        // 긴 줄이 인쇄 영역 끝에서 잘리지 않도록 A열을 가장 긴 줄에 맞춤 (엑셀 최대 열 너비까지)
        if (widest > 0) {
            sheet.setColumnWidth(0, pxToWidth256(Math.max(defColPx, (float) Math.ceil(widest) + 8)));
        }
    }

    // ================================================================== 값

    /**
     * 셀 값 넣기. 이 모듈의 HTML: data 속성의 원래 값(숫자·논리·오류·수식)을 그대로.
     * 일반 HTML: 보이는 글자가 숫자·백분율·날짜처럼 생겼으면 값과 표시 형식으로, 아니면 텍스트.
     */
    private void value(XSSFCell cell, GridCell g) {
        String text = g.text;
        HtmlDom.Node td = g.td;
        if (own && !g.synthetic) {
            String formula = td.attr("data-f");
            String ds = td.attr("data-s");
            String dv = td.attr("data-v");
            String dt = td.attr("data-t");
            String f = formula == null ? "" : (formula.startsWith("=") ? formula.substring(1) : formula).trim();
            if (!f.isEmpty()) {   // 앞의 "="는 있어도 없어도 됨
                if (OoxmlSanitizer.hasDangerousFunction(f) || OoxmlSanitizer.hasExternalReference(f)) {
                    report.warn("외부에 접근하는 수식은 값만 가져옴 (" + cell.getReference() + ")");
                } else if (f.length() > 8192) {
                    report.warn("너무 긴 수식은 값만 가져옴 (" + cell.getReference() + ")");
                } else {
                    formula(cell, f, ds, dv, dt, text);
                    return;
                }
            }
            if (ds != null) {
                cell.setCellValue(truncate(ds));
            } else if ("s".equals(dt)) {
                text(cell, g);
            } else if ("b".equals(dt)) {
                cell.setCellValue(dv != null ? "1".equals(dv) : text.equalsIgnoreCase("TRUE"));
            } else if ("e".equals(dt)) {
                FormulaError e = error(dv != null ? dv : text);
                if (e != null) {
                    cell.setCellErrorValue(e);
                } else {
                    cell.setCellValue(truncate(text));
                }
            } else if (dv != null && number(dv) != null) {
                cell.setCellValue(number(dv));
            } else if (text.isEmpty()) {
                return;
            } else if (HtmlTables.rawNumber(text) != null) {
                cell.setCellValue(HtmlTables.rawNumber(text));
            } else {
                text(cell, g);
            }
            return;
        }
        // 일반 HTML: 보이는 글자로 값 종류 추정 (Excel에 붙여 넣을 때와 비슷하게)
        String fmt = g.spec.numberFormat;
        if ("@".equals(fmt)) {
            text(cell, g);
            return;
        }
        String t = text.trim();
        if (t.equals("TRUE") || t.equals("FALSE")) {
            cell.setCellValue(t.equals("TRUE"));
            return;
        }
        HtmlTables.Num num = HtmlTables.parse(t);
        if (num != null) {
            cell.setCellValue(num.value);
            if (fmt == null && num.format != null) {
                g.spec.numberFormat = num.format;
                cell.setCellStyle(style(g.spec));
            }
            return;
        }
        Matcher m = DATE.matcher(t);
        if (m.matches()) {
            Double serial = serial(Integer.parseInt(m.group(1)), Integer.parseInt(m.group(2)),
                    Integer.parseInt(m.group(3)));
            if (serial != null) {
                cell.setCellValue(serial);
                if (fmt == null) {
                    g.spec.numberFormat = "yyyy-mm-dd";
                    cell.setCellStyle(style(g.spec));
                }
                return;
            }
        }
        text(cell, g);
    }

    /** 수식: 해석하지 않고 그대로 저장 + 마지막 계산 값 (POI가 모르는 함수도 보존) */
    private void formula(XSSFCell cell, String f, String ds, String dv, String dt, String text) {
        CTCell ct = cell.getCTCell();
        CTCellFormula cf = ct.isSetF() ? ct.getF() : ct.addNewF();
        cf.setStringValue(f);
        if (ds != null) {
            ct.setT(STCellType.STR);
            ct.setV(truncate(ds));
        } else if ("s".equals(dt)) {
            ct.setT(STCellType.STR);
            ct.setV(truncate(text));
        } else if ("b".equals(dt)) {
            ct.setT(STCellType.B);
            ct.setV((dv != null ? "1".equals(dv) : text.equalsIgnoreCase("TRUE")) ? "1" : "0");
        } else if ("e".equals(dt)) {
            FormulaError e = error(dv != null ? dv : text);
            ct.setT(STCellType.E);
            ct.setV(e == null ? "#VALUE!" : e.getString());
        } else if (dv != null && number(dv) != null) {
            ct.setV(Html.raw(number(dv)));
        } else if (HtmlTables.rawNumber(text) != null) {
            ct.setV(text);
        } else if (!text.isEmpty()) {
            ct.setT(STCellType.STR);
            ct.setV(truncate(text));
        }
    }

    /** 오류 표시 글자 → 오류 값 (아니면 null) */
    private static FormulaError error(String s) {
        try {
            return FormulaError.forString(s.trim());
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** 숫자 문자열 → 값 (NaN·무한대는 null) */
    private static Double number(String s) {
        try {
            double d = Double.parseDouble(s.trim());
            return Double.isNaN(d) || Double.isInfinite(d) ? null : d;
        } catch (NumberFormatException e) {
            return null;
        }
    }

    /** 날짜 → 엑셀 일련번호 (1900-03-01 이후만) */
    private static Double serial(int y, int m, int d) {
        if (y < 1900 || y > 9999 || m < 1 || m > 12 || d < 1 || d > 31) {
            return null;
        }
        try {
            java.time.LocalDate date = java.time.LocalDate.of(y, m, d);
            long days = java.time.temporal.ChronoUnit.DAYS.between(java.time.LocalDate.of(1899, 12, 30), date);
            return days < 61 ? null : (double) days;
        } catch (java.time.DateTimeException e) {
            return null;
        }
    }

    /** Excel 한도(32767자)를 넘는 글자는 자르고 경고 */
    private String truncate(String s) {
        if (s.length() > MAX_TEXT) {
            report.warn("셀 글자 수가 엑셀 한도(32767자)를 넘어 잘라냄");
            return s.substring(0, MAX_TEXT);
        }
        return s;
    }

    /** 글자 값: 조각마다 글꼴이 다르면 서식 있는 텍스트 */
    private void text(XSSFCell cell, GridCell g) {
        String text = truncate(g.text);
        if (g.segments.size() <= 1 || g.synthetic) {
            cell.setCellValue(text);
            return;
        }
        String cellKey = g.spec.font.key();
        List<FontSpec> fonts = new ArrayList<FontSpec>();
        boolean differs = false;
        for (HtmlCellText.Segment s : g.segments) {
            FontSpec f = segmentFont(s.element, g, g.spec);
            fonts.add(f);
            if (!f.key().equals(cellKey)) {
                differs = true;
            }
        }
        if (!differs) {
            cell.setCellValue(text);
            return;
        }
        XSSFRichTextString rt = new XSSFRichTextString(text);
        int pos = 0;
        for (int k = 0; k < g.segments.size() && pos < text.length(); k++) {
            int end = Math.min(text.length(), pos + g.segments.get(k).text.length());
            FontSpec f = fonts.get(k);
            if (end > pos && !f.key().equals(cellKey)) {
                XSSFFont xf = font(f);
                if (xf != null) {
                    rt.applyFont(pos, end, xf);
                }
            }
            pos = end;
        }
        cell.setCellValue(rt);
    }

    /** 셀 안 글자 조각의 글꼴 (서식 있는 텍스트용) */
    private FontSpec segmentFont(HtmlDom.Node el, GridCell g, Spec spec) {
        HtmlCss.Style st = css.style(el);
        FontSpec f = fontSpec(st);
        if (own && spec.shrink) {
            f.size = spec.font.size;   // 축소 맞춤: style의 줄인 크기 대신 원래 크기
        }
        for (HtmlDom.Node p = el; p != null && p != g.td; p = p.parent) {
            String va = css.style(p).get("vertical-align");
            if (va != null) {
                String v = va.trim().toLowerCase(Locale.ROOT);
                if (v.equals("super")) {
                    f.offset = Font.SS_SUPER;
                    break;
                }
                if (v.equals("sub")) {
                    f.offset = Font.SS_SUB;
                    break;
                }
            }
        }
        return f;
    }

    /** 셀 안 첫 링크를 셀 하이퍼링크로 (http·https·mailto만) */
    private void link(XSSFCell cell, HtmlDom.Node td) {
        HtmlDom.Node a = td.find("a");
        if (a == null || a.attr("href") == null) {
            return;
        }
        String href = a.attr("href").trim();
        if (href.isEmpty() || href.length() > 2000 || !OoxmlSanitizer.isSafeHyperlink(href)) {
            return;
        }
        XSSFHyperlink h = wb.getCreationHelper().createHyperlink(
                href.toLowerCase(Locale.ROOT).startsWith("mailto:") ? HyperlinkType.EMAIL : HyperlinkType.URL);
        try {
            h.setAddress(href);
            cell.setHyperlink(h);
        } catch (RuntimeException e) {
            report.warn("잘못된 링크 주소를 무시함");
        }
    }

    // ================================================================== 서식

    /** CSS font-family 목록에서 첫 글꼴 이름 (일반 글꼴 이름 sans-serif 등은 건너뜀) */
    private static String family(String cssValue) {
        if (cssValue == null) {
            return null;
        }
        for (String part : HtmlCss.splitTop(cssValue, ',')) {
            String f = HtmlCss.unquote(part.trim()).trim();
            String l = f.toLowerCase(Locale.ROOT);
            if (f.isEmpty() || l.equals("serif") || l.equals("sans-serif") || l.equals("monospace") || l.equals("cursive")
                    || l.equals("fantasy") || l.equals("system-ui") || l.startsWith("ui-") || l.startsWith("-")
                    || l.equals("blinkmacsystemfont") || l.equals("inherit") || l.equals("initial")
                    || l.equals("emoji") || l.equals("math")) {
                continue;
            }
            return f.length() > 31 ? f.substring(0, 31) : f;
        }
        return null;
    }

    /** 글꼴 크기를 0.05pt 단위로 반올림 (1~409pt) */
    private static double roundSize(float pt) {
        double s = Math.round(pt * 20) / 20.0;
        return Math.max(1, Math.min(409, s));
    }

    /** 계산된 스타일 → 글꼴 */
    private FontSpec fontSpec(HtmlCss.Style st) {
        FontSpec f = new FontSpec();
        String fam = family(st.get("font-family"));
        f.family = fam == null ? defFamily : fam;
        f.size = roundSize(st.fontPt);
        String w = st.get("font-weight");
        if (w != null) {
            String l = w.trim().toLowerCase(Locale.ROOT);
            f.bold = l.equals("bold") || l.equals("bolder") || (l.matches("[0-9]+") && Integer.parseInt(l) >= 600);
        }
        String s = st.get("font-style");
        f.italic = s != null && (s.toLowerCase(Locale.ROOT).contains("italic") || s.toLowerCase(Locale.ROOT).contains("oblique"));
        String d = st.get("text-decoration");
        if (d != null) {
            String l = d.toLowerCase(Locale.ROOT);
            if (l.contains("underline")) {
                f.underline = l.contains("double") ? Font.U_DOUBLE : Font.U_SINGLE;
            }
            f.strike = l.contains("line-through");
        }
        Color c = HtmlCss.color(st.get("color"));
        f.color = c == null || c.equals(Color.BLACK) ? null : c;
        return f;
    }

    /** 셀 스타일 → 셀 서식 (글꼴, 채우기, 테두리, 맞춤, 줄 바꿈, 회전, 들여쓰기, 표시 형식) */
    private Spec spec(GridCell g, HtmlDom.Node table) {
        HtmlCss.Style st = g.style;
        Spec s = new Spec();
        String t;
        // 맞춤
        boolean shrink = own ? "1".equals(trim(st.get("--sh")))
                : "shrinktofit".equalsIgnoreCase(trim(st.get("mso-text-control")));
        s.shrink = shrink;
        HtmlCss.Style fontStyle = st;
        if (own && shrink && g.td.attr("style") != null) {
            fontStyle = styleWithoutInline(g.td);   // 축소 맞춤은 줄인 글자 크기를 style에 넣으므로 원래 크기는 클래스에서
        }
        s.font = fontSpec(fontStyle);
        String ta = lower(st.get("text-align"));
        if (ta != null) {
            if (ta.equals("right") || ta.equals("end") || ta.equals("-webkit-right")) {
                s.h = HorizontalAlignment.RIGHT;
            } else if (ta.equals("center") || ta.equals("-webkit-center")) {
                s.h = HorizontalAlignment.CENTER;
            } else if (ta.equals("justify")) {
                s.h = HorizontalAlignment.JUSTIFY;
            } else if (ta.equals("left") || ta.equals("start") || ta.equals("-webkit-left")) {
                s.h = own ? HorizontalAlignment.GENERAL : HorizontalAlignment.LEFT;
            }
        }
        String ha = own ? trim(st.get("--ha")) : null;
        if (ha != null) {
            if (ha.equals("fill")) {
                s.h = HorizontalAlignment.FILL;
            } else if (ha.equals("dist")) {
                s.h = HorizontalAlignment.DISTRIBUTED;
            } else if (ha.equals("sel")) {
                s.h = HorizontalAlignment.CENTER_SELECTION;
            } else if (ha.equals("left")) {
                s.h = HorizontalAlignment.LEFT;
            } else if (ha.equals("gen")) {
                s.h = HorizontalAlignment.GENERAL;
            }
        }
        String va = lower(st.get("vertical-align"));
        s.v = own ? VerticalAlignment.BOTTOM : VerticalAlignment.CENTER;   // 브라우저 표 셀 기본은 가운데
        if (va != null) {
            if (va.equals("top") || va.equals("text-top")) {
                s.v = VerticalAlignment.TOP;
            } else if (va.equals("middle")) {
                s.v = VerticalAlignment.CENTER;
            } else if (va.equals("bottom") || va.equals("text-bottom") || va.equals("baseline")) {
                s.v = VerticalAlignment.BOTTOM;
            }
        }
        if (own) {
            String vv = trim(st.get("--va"));
            if ("just".equals(vv)) {
                s.v = VerticalAlignment.JUSTIFY;
            } else if ("dist".equals(vv)) {
                s.v = VerticalAlignment.DISTRIBUTED;
            }
            String ws = lower(st.get("white-space"));
            s.wrap = ws != null && (ws.equals("pre-wrap") || ws.equals("normal") || ws.equals("pre-line")
                    || ws.equals("break-spaces"));
            Integer ind = intValue(st.get("--ind"));
            s.indent = ind == null ? 0 : Math.max(0, Math.min(250, ind));
            Integer rot = intValue(st.get("--rot"));
            if (rot != null && ((rot >= 0 && rot <= 180) || rot == 255)) {
                s.rotation = rot;
            }
        } else {
            String rot = trim(st.get("mso-rotate"));
            Integer deg = intValue(rot);
            if (deg != null && deg >= -90 && deg <= 90) {
                s.rotation = deg >= 0 ? deg : 90 - deg;
            }
            String flow = lower(st.get("layout-flow"));
            String wm = lower(st.get("writing-mode"));
            if ((flow != null && flow.startsWith("vertical")) || (wm != null && wm.startsWith("vertical"))) {
                s.rotation = 255;
            }
        }
        // 표시 형식
        t = st.get("mso-number-format");
        if (t != null) {
            s.numberFormat = numberFormat(HtmlCss.unquote(t));
            String nfv = own ? st.get("--nf") : null;
            boolean explicit = nfv != null && nfv.trim().endsWith("x");
            Integer nf = nfv == null ? null : intValue(explicit ? nfv.trim().substring(0, nfv.trim().length() - 1) : nfv);
            if (s.numberFormat != null && nf != null && nf > 0 && nf < 164) {
                s.builtinFormat = nf;   // 원래 기본 형식 번호
                s.explicitFormat = explicit;
            }
        }
        // 채우기
        fill(s, st);
        // 테두리
        boolean tableBorder = false;
        String tb = table == null ? null : table.attr("border");
        if (!own && tb != null) {
            Integer n = intValue(tb.isEmpty() ? "1" : tb);
            tableBorder = n != null && n > 0;
        }
        for (int k = 0; k < 4; k++) {
            s.border[k] = border(st, SIDES[k], own ? trim(st.get(MARKERS[k])) : null, s.font.color);
            if (tableBorder && s.border[k].style == BorderStyle.NONE && !g.synthetic) {
                s.border[k].style = BorderStyle.THIN;
                s.border[k].color = new Color(0x80, 0x80, 0x80);
            }
        }
        if (own) {
            diagonal(s, trim(st.get("--dg")));
        }
        // 한 요소의 글자뿐이면 그 글꼴을 셀 글꼴로 (링크·굵게만 있는 셀)
        if (!g.synthetic && !g.segments.isEmpty()) {
            FontSpec first = null;
            boolean same = true;
            for (HtmlCellText.Segment seg : g.segments) {
                FontSpec f = segmentFont(seg.element, g, s);
                if (first == null) {
                    first = f;
                } else if (!first.key().equals(f.key())) {
                    same = false;
                    break;
                }
            }
            if (same && first != null && !(own && s.shrink)) {
                s.font = first;
            }
        }
        return s;
    }

    /** style 속성을 뺀 스타일 (셀 기본 서식과 인라인 덮어쓰기를 구분할 때) */
    private HtmlCss.Style styleWithoutInline(HtmlDom.Node td) {
        Map<String, String> attrs = new java.util.LinkedHashMap<String, String>(td.attrs);
        attrs.remove("style");
        HtmlDom.Node copy = new HtmlDom.Node(td.tag, attrs);
        copy.parent = td.parent;
        return css.style(copy);
    }

    /** null 허용 trim */
    private static String trim(String s) {
        return s == null ? null : s.trim();
    }

    /** null 허용 소문자 */
    private static String lower(String s) {
        return s == null ? null : s.trim().toLowerCase(Locale.ROOT);
    }

    /** 정수 문자열 (틀리면 null) */
    private static Integer intValue(String s) {
        if (s == null) {
            return null;
        }
        String t = s.trim();
        if (!t.matches("[+-]?[0-9]{1,9}")) {
            return null;
        }
        return Integer.valueOf(t.startsWith("+") ? t.substring(1) : t);
    }

    /** 정수 속성 */
    private static Integer intAttr(HtmlDom.Node n, String name) {
        return intValue(n.attr(name));
    }

    /** CSS 길이 → px. 없거나 해석할 수 없으면 -1 (% 등) */
    private static float lengthPx(String v) {
        if (v == null) {
            return -1;
        }
        float pt = HtmlCss.length(v, 12);
        return Float.isNaN(pt) || pt < 0 ? -1 : pt / 0.75f;
    }

    /** 표시 형식 문자열 검사·정리 (일반 형식이면 null) */
    private String numberFormat(String f) {
        String t = f;   // 앞뒤 공백도 형식의 일부 (예: "#,##0_ ;[Red]-#,##0 ")
        String k = t.trim();
        if (k.isEmpty() || k.equalsIgnoreCase("General") || k.equalsIgnoreCase("Standard")) {
            return null;
        }
        String named;
        switch (k.toLowerCase(Locale.ROOT)) {
            case "fixed":
                named = "0.00";
                break;
            case "percent":
                named = "0.00%";
                break;
            case "scientific":
                named = "0.00E+00";
                break;
            case "short date":
                named = "yyyy-mm-dd";
                break;
            case "medium date":
                named = "dd-mmm-yy";
                break;
            case "long date":
                named = "yyyy\"년\" m\"월\" d\"일\" dddd";
                break;
            case "short time":
                named = "h:mm";
                break;
            case "medium time":
                named = "h:mm AM/PM";
                break;
            case "long time":
                named = "h:mm:ss";
                break;
            default:
                named = t;
        }
        if (named.length() > 255) {
            return null;
        }
        try {
            NumFmt.parse(named);
        } catch (RuntimeException e) {
            report.warn("해석할 수 없는 표시 형식을 무시함");
            return null;
        }
        return named;
    }

    /** 채우기: 이 모듈의 무늬 정보(--fp 등) → 무늬, 그라데이션 → 그라데이션, background-color → 단색 */
    private void fill(Spec s, HtmlCss.Style st) {
        String fp = own ? trim(st.get("--fp")) : null;
        if (fp != null) {
            try {
                s.pattern = FillPatternType.valueOf(fp.toUpperCase(Locale.ROOT));
                s.patternColor = HtmlCss.color(st.get("--fc"));
                s.fill = HtmlCss.color(st.get("--bc"));
                if (s.patternColor == null) {
                    s.patternColor = Color.BLACK;
                }
                if (s.fill == null) {
                    s.fill = Color.WHITE;
                }
                return;
            } catch (IllegalArgumentException ignore) {
                s.pattern = null;
            }
        }
        Color bc = HtmlCss.color(st.get("background-color"));
        if (bc != null) {
            s.fill = bc;
            return;
        }
        String bg = st.get("background");
        if (bg == null) {
            return;
        }
        Matcher m = GRADIENT.matcher(bg);
        if (m.find()) {
            Color a = HtmlCss.color(m.group(2));
            Color b = HtmlCss.color(m.group(3));
            if (a != null && b != null) {
                s.fill = a;
                s.gradientEnd = b;
                s.gradientDegree = Double.parseDouble(m.group(1)) - 90;
                return;
            }
        }
        // 마지막 색 (repeating-gradient 뒤의 바탕색 등)
        Color last = null;
        for (String part : HtmlCss.splitSpaces(bg.replace(",", " , "))) {
            Color c = HtmlCss.color(part);
            if (c != null) {
                last = c;
            }
        }
        if (last != null && !bg.contains("url(")) {
            s.fill = last;
        }
    }

    /** CSS 테두리 한 변 → 엑셀 선 (굵기·모양으로 가장 가까운 선, 이 모듈 HTML이면 원래 모양 표시를 우선) */
    private Line border(HtmlCss.Style st, String side, String marker, Color textColor) {
        Line l = new Line();
        String style = null;
        float widthPx = 3;   // medium
        Color color = null;
        boolean colorGiven = false;
        boolean any = false;
        String sh = st.get("border-" + side);
        if (sh != null) {
            any = true;
            for (String tok : HtmlCss.splitSpaces(sh)) {
                String lt = tok.toLowerCase(Locale.ROOT);
                if (isBorderStyle(lt)) {
                    style = lt;
                } else if (lt.equals("thin") || lt.equals("medium") || lt.equals("thick")
                        || (!lt.isEmpty() && (Character.isDigit(lt.charAt(0)) || lt.charAt(0) == '.'))) {
                    widthPx = borderWidth(lt);
                } else {
                    colorGiven = true;
                    color = HtmlCss.color(tok);
                }
            }
        }
        String w = st.get("border-" + side + "-width");
        if (w != null) {
            widthPx = borderWidth(w.trim().toLowerCase(Locale.ROOT));
        }
        String s = st.get("border-" + side + "-style");
        if (s != null) {
            any = true;
            style = s.trim().toLowerCase(Locale.ROOT);
        }
        String c = st.get("border-" + side + "-color");
        if (c != null) {
            colorGiven = true;
            color = HtmlCss.color(c);
        }
        if (!any || style == null || style.equals("none") || style.equals("hidden") || widthPx <= 0.01f) {
            return l;
        }
        if (colorGiven && color == null) {
            return l;   // 투명·var(--g): 눈금선
        }
        l.color = colorGiven ? color : textColor;
        if (style.equals("double")) {
            l.style = BorderStyle.DOUBLE;
        } else if (style.equals("dotted")) {
            l.style = widthPx <= 1.5f ? BorderStyle.DOTTED : BorderStyle.MEDIUM_DASHED;
        } else if (style.equals("dashed")) {
            l.style = widthPx <= 1.5f ? BorderStyle.DASHED : BorderStyle.MEDIUM_DASHED;
        } else {
            l.style = widthPx <= 1.5f ? BorderStyle.THIN : widthPx <= 2.5f ? BorderStyle.MEDIUM : BorderStyle.THICK;
        }
        if (marker != null) {
            try {
                l.style = BorderStyle.valueOf(marker.toUpperCase(Locale.ROOT));
            } catch (IllegalArgumentException ignore) {
                // CSS 해석 결과 사용
            }
        }
        return l;
    }

    /** CSS 선 모양 낱말인지 */
    private static boolean isBorderStyle(String s) {
        return s.equals("none") || s.equals("hidden") || s.equals("solid") || s.equals("dotted") || s.equals("dashed")
                || s.equals("double") || s.equals("groove") || s.equals("ridge") || s.equals("inset")
                || s.equals("outset");
    }

    /** CSS 선 굵기 → px (thin 1, medium 3, thick 5, 길이 값은 px로 환산) */
    private static float borderWidth(String w) {
        if (w.equals("thin")) {
            return 1;
        }
        if (w.equals("medium")) {
            return 3;
        }
        if (w.equals("thick")) {
            return 5;
        }
        float pt = HtmlCss.length(w, 12);
        return Float.isNaN(pt) ? 1 : pt / 0.75f;
    }

    /** 대각선 정보 복원 (이 모듈 HTML의 표시 값) */
    private static void diagonal(Spec s, String dg) {
        if (dg == null) {
            return;
        }
        String[] p = dg.split("\\s+");
        if (p.length < 3) {
            return;
        }
        try {
            s.diagonal.style = BorderStyle.valueOf(p[1].toUpperCase(Locale.ROOT));
        } catch (IllegalArgumentException e) {
            return;
        }
        s.diagonal.color = HtmlCss.color(p[2]);
        s.diagonalDown = p[0].contains("d");
        s.diagonalUp = p[0].contains("u");
    }

    // ------------------------------------------------------------------ POI 서식 객체

    /** 색 → POI 색 */
    private XSSFColor xcolor(Color c) {
        return new XSSFColor(new byte[] {(byte) 0xFF, (byte) c.getRed(), (byte) c.getGreen(), (byte) c.getBlue()},
                wb.getStylesSource().getIndexedColors());
    }

    /** 글꼴 → 엑셀 글꼴 (캐시, 상한을 넘으면 기본 글꼴 + 경고) */
    private XSSFFont font(FontSpec f) {
        String key = f.key();
        XSSFFont x = fontCache.get(key);
        if (x != null) {
            return x;
        }
        if (fontCache.size() >= MAX_FONTS) {
            if (!fontWarned) {
                fontWarned = true;
                report.warn("글꼴 종류가 너무 많아 일부 글자는 기본 글꼴로 저장함");
            }
            return fontCache.get(defFont.key());
        }
        x = wb.createFont();
        x.setFontName(f.family);
        x.setFontHeight(f.size);
        x.setBold(f.bold);
        x.setItalic(f.italic);
        x.setStrikeout(f.strike);
        x.setUnderline(f.underline);
        x.setTypeOffset(f.offset);
        if (f.color != null) {
            x.setColor(xcolor(f.color));
        }
        x.setScheme(FontScheme.NONE);
        fontCache.put(key, x);
        return x;
    }

    /** 서식 → 엑셀 셀 서식 (캐시, 상한을 넘으면 기본 서식 + 경고) */
    private XSSFCellStyle style(Spec s) {
        String key = s.key();
        XSSFCellStyle cs = styleCache.get(key);
        if (cs != null) {
            return cs;
        }
        if (styleCache.isEmpty()) {
            // 기본 서식과 같은 조합이면 0번 서식 재사용
            Spec d = new Spec();
            d.font = defFont;
            styleCache.put(d.key(), wb.getCellStyleAt(0));
            cs = styleCache.get(key);
            if (cs != null) {
                return cs;
            }
        }
        if (wb.getNumCellStyles() >= MAX_STYLES) {
            if (!styleWarned) {
                styleWarned = true;
                report.warn("셀 서식 종류가 너무 많아 일부 셀은 기본 서식으로 저장함");
            }
            return wb.getCellStyleAt(0);
        }
        cs = wb.createCellStyle();
        cs.setFont(font(s.font));
        if (s.pattern != null) {
            cs.setFillForegroundColor(xcolor(s.patternColor));
            cs.setFillBackgroundColor(xcolor(s.fill));
            cs.setFillPattern(s.pattern);
        } else if (s.fill != null && s.gradientEnd == null) {
            cs.setFillForegroundColor(xcolor(s.fill));
            cs.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        }
        borders(cs, s);
        cs.setAlignment(s.h);
        cs.setVerticalAlignment(s.v);
        cs.setWrapText(s.wrap);
        cs.setShrinkToFit(s.shrink);
        if (s.indent > 0) {
            cs.setIndention((short) s.indent);
        }
        if (s.rotation != 0) {
            cs.getCoreXf().getAlignment().setTextRotation(s.rotation);
        }
        if (s.builtinFormat > 0) {
            // 원래 파일처럼 기본 형식 번호를 씀 (Excel이 자기 언어의 기본 형식으로 표시).
            // 원래 파일이 그 번호에 형식 문자열을 따로 넣어 두었던 경우만 문자열도 기록
            if ((s.explicitFormat || !s.numberFormat.equals(NumFmt.builtin(s.builtinFormat)))
                    && wb.getStylesSource().getNumberFormatAt((short) s.builtinFormat) == null) {
                wb.getStylesSource().putNumberFormat((short) s.builtinFormat, s.numberFormat);
            }
            cs.setDataFormat(s.builtinFormat);
        } else if (s.numberFormat != null) {
            // 항상 사용자 지정 형식으로 저장 (POI의 getFormat은 미국 기본 형식 표로 번호를 골라
            // 한국어 Excel에서 다르게 보일 수 있음). 기본 형식 번호는 HTML에 표시(--nf)가 있을 때만 씀
            Short idx = formatCache.get(s.numberFormat);
            if (idx == null) {
                idx = (short) wb.getStylesSource().putNumberFormat(s.numberFormat);
                formatCache.put(s.numberFormat, idx);
            }
            cs.setDataFormat(idx);
        }
        if (s.gradientEnd != null && s.fill != null) {
            gradient(cs, s.fill, s.gradientEnd, s.gradientDegree);
        }
        styleCache.put(key, cs);
        return cs;
    }

    /** null이면 검정 */
    private static Color nz(Color c) {
        return c == null ? Color.BLACK : c;
    }

    /** 색 → "FFRRGGBB" */
    private static String argb(Color c) {
        return String.format(Locale.ROOT, "FF%02X%02X%02X", c.getRed(), c.getGreen(), c.getBlue());
    }

    /** 그라데이션 채우기 (POI에 API가 없어 XML로 만듦). 실패하면 첫 색으로 단색 채우기 */
    private void gradient(XSSFCellStyle cs, Color a, Color b, double degree) {
        try {
            String xml = "<fill xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                    + "<gradientFill degree=\"" + Html.num(degree) + "\"><stop position=\"0\"><color rgb=\"" + argb(a)
                    + "\"/></stop><stop position=\"1\"><color rgb=\"" + argb(b) + "\"/></stop></gradientFill></fill>";
            CTFill fill = CTFill.Factory.parse(xml);
            StylesTable st = wb.getStylesSource();
            int id = st.putFill(new XSSFCellFill(fill, st.getIndexedColors()));
            cs.getCoreXf().setFillId(id);
            cs.getCoreXf().setApplyFill(true);
        } catch (Exception | LinkageError e) {
            cs.setFillForegroundColor(xcolor(a));
            cs.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        }
    }

    /** 네 변·대각선 테두리를 한 번에 만들어 등록 (변마다 POI API를 부르면 중간 테두리가 쌓임) */
    private void borders(XSSFCellStyle cs, Spec s) {
        boolean diag = (s.diagonalUp || s.diagonalDown) && s.diagonal.style != BorderStyle.NONE;
        boolean any = diag;
        for (Line l : s.border) {
            any |= l.style != BorderStyle.NONE;
        }
        if (!any) {
            return;
        }
        CTBorder b = CTBorder.Factory.newInstance();
        side(b.addNewLeft(), s.border[3]);
        side(b.addNewRight(), s.border[1]);
        side(b.addNewTop(), s.border[0]);
        side(b.addNewBottom(), s.border[2]);
        CTBorderPr d = b.addNewDiagonal();
        if (diag) {
            side(d, s.diagonal);
            if (s.diagonalUp) {
                b.setDiagonalUp(true);
            }
            if (s.diagonalDown) {
                b.setDiagonalDown(true);
            }
        }
        StylesTable st = wb.getStylesSource();
        // POI의 XSSFCellBorder.equals는 네 변만 비교해 대각선만 다른 테두리를 같은 것으로 봄 → XML 전체로 비교
        final String xml = b.xmlText();
        int id = st.putBorder(new XSSFCellBorder(b, st.getIndexedColors()) {
            @Override
            public boolean equals(Object other) {
                return other instanceof XSSFCellBorder && xml.equals(((XSSFCellBorder) other).getCTBorder().xmlText());
            }

            @Override
            public int hashCode() {
                return xml.hashCode();
            }
        });
        cs.getCoreXf().setBorderId(id);
        cs.getCoreXf().setApplyBorder(true);
    }

    /** 테두리 한 변을 XML에 기록 */
    private static void side(CTBorderPr pr, Line l) {
        if (l.style == BorderStyle.NONE) {
            return;
        }
        pr.setStyle(STBorderStyle.Enum.forInt(l.style.getCode() + 1));
        Color c = nz(l.color);
        pr.addNewColor().setRgb(new byte[] {(byte) 0xFF, (byte) c.getRed(), (byte) c.getGreen(), (byte) c.getBlue()});
    }

    // ================================================================== 그림

    /** 셀 안 img 요소 */
    private static List<HtmlDom.Node> cellImages(HtmlDom.Node td) {
        List<HtmlDom.Node> out = new ArrayList<HtmlDom.Node>();
        td.findAll("img", out);
        return out;
    }

    /**
     * 그림 배치. 이 모듈의 HTML은 표 기준 절대 위치(style left/top/width/height), 일반 HTML은 셀 안 그림을 셀 왼쪽 위에.
     */
    private void placeImages(XSSFSheet sheet, Unit u, List<GridCell> cells, int[] rowIdx, int firstCol, int firstRow)
            throws IOException {
        List<Object[]> todo = new ArrayList<Object[]>();   // {img, xPx, yPx, wPx, hPx}
        if (own) {
            for (HtmlDom.Node img : u.images) {
                HtmlCss.Style st = css.style(img);
                float x = lengthPx(st.get("left"));
                float y = lengthPx(st.get("top"));
                float w = lengthPx(st.get("width"));
                float h = lengthPx(st.get("height"));
                if (w <= 0 || h <= 0) {
                    continue;
                }
                todo.add(new Object[] {img, Math.max(0, x), Math.max(0, y), w, h});
            }
        } else if (cells != null) {
            SheetModel m = new SheetModel(sheet, new Context(o, report, wb, doc, docFonts));
            int top = rowIdx.length - (cells.isEmpty() ? 0 : maxRow(cells) + 1);
            for (GridCell g : cells) {
                float yOff = 2;
                for (HtmlDom.Node img : cellImages(g.td)) {
                    float x = 0;
                    for (int c = firstCol; c < g.j + firstCol; c++) {
                        x += m.colWidth(c) / 0.75f;
                    }
                    float y = 0;
                    int row = rowIdx[g.i + top];
                    for (int r = firstRow; r < row; r++) {
                        y += m.rowHeight(r) / 0.75f;
                    }
                    todo.add(new Object[] {img, x + 2, y + yOff, -1f, -1f});
                    float[] sz = imageSizePx(img, null);
                    yOff += sz == null ? 0 : sz[1];
                }
            }
        }
        if (todo.isEmpty()) {
            return;
        }
        SheetModel m = new SheetModel(sheet, new Context(o, report, wb, doc, docFonts));
        XSSFDrawing drawing = null;
        for (Object[] t : todo) {
            check();
            HtmlDom.Node img = (HtmlDom.Node) t[0];
            byte[] data = dataUri(img.attr("src"));
            if (data == null) {
                continue;
            }
            int type = pictureType(data);
            if (type < 0) {
                report.warn("지원하지 않는 그림 형식은 가져오지 않음 (PNG/JPEG/GIF만)");
                continue;
            }
            long[] dim = dimensions(data);
            if (dim == null) {
                report.warn("읽을 수 없는 그림을 건너뜀");
                continue;
            }
            if (dim[0] * dim[1] > o.getMaxImagePixels()) {
                report.warn("그림 크기가 제한을 넘어 건너뜀");
                continue;
            }
            if (++mctx.imageCount > o.getMaxImages()) {
                report.warn("그림 수가 제한(" + o.getMaxImages() + "개)을 넘어 일부 그림을 생략함");
                return;
            }
            float w = (Float) t[3];
            float h = (Float) t[4];
            if (w <= 0 || h <= 0) {
                float[] sz = imageSizePx(img, dim);
                w = sz[0];
                h = sz[1];
            }
            float x = (Float) t[1];
            float y = (Float) t[2];
            int[] a = locate(m, x, true, firstCol);
            int[] b = locate(m, x + w, true, firstCol);
            int[] c = locate(m, y, false, firstRow);
            int[] d = locate(m, y + h, false, firstRow);
            XSSFClientAnchor anchor = new XSSFClientAnchor(a[1] * EMU_PER_PX, c[1] * EMU_PER_PX, b[1] * EMU_PER_PX,
                    d[1] * EMU_PER_PX, a[0], c[0], b[0], d[0]);
            anchor.setAnchorType(ClientAnchor.AnchorType.MOVE_AND_RESIZE);
            if (drawing == null) {
                drawing = sheet.createDrawingPatriarch();
            }
            int idx = wb.addPicture(data, type);
            drawing.createPicture(anchor, idx);
        }
    }

    /** 격자의 마지막 행 */
    private static int maxRow(List<GridCell> cells) {
        int m = 0;
        for (GridCell g : cells) {
            m = Math.max(m, g.i + g.rs - 1);
        }
        return m;
    }

    /** 시트 좌표(px, 시작 행/열 기준) → {행 또는 열 번호, 그 안의 px} */
    private static int[] locate(SheetModel m, float px, boolean col, int start) {
        float acc = 0;
        int i = start;
        int max = col ? EXCEL_COLS - 1 : EXCEL_ROWS - 1;
        while (i < max) {
            float size = (col ? m.colWidth(i) : m.rowHeight(i)) / 0.75f;
            if (px < acc + size) {
                return new int[] {i, Math.max(0, Math.round(px - acc))};
            }
            acc += size;
            i++;
            if (i - start > 100000) {
                break;
            }
        }
        return new int[] {i, 0};
    }

    /** 그림 크기 (px): width/height 속성·CSS, 없으면 원래 크기 (한쪽만 있으면 비율 유지) */
    private float[] imageSizePx(HtmlDom.Node img, long[] dim) {
        HtmlCss.Style st = css.style(img);
        float w = lengthPx(st.get("width"));
        float h = lengthPx(st.get("height"));
        if (w <= 0) {
            w = lengthPx(img.attr("width"));
        }
        if (h <= 0) {
            h = lengthPx(img.attr("height"));
        }
        if (w > 0 && h > 0) {
            return new float[] {w, h};
        }
        if (dim == null) {
            byte[] data = dataUri(img.attr("src"));
            dim = data == null ? null : dimensions(data);
            if (dim == null) {
                return w > 0 || h > 0 ? new float[] {Math.max(w, 0), Math.max(h, 0)} : null;
            }
        }
        if (w > 0) {
            return new float[] {w, w * dim[1] / Math.max(1f, dim[0])};
        }
        if (h > 0) {
            return new float[] {h * dim[0] / Math.max(1f, dim[1]), h};
        }
        return new float[] {dim[0], dim[1]};
    }

    private final Map<String, byte[]> decoded = new HashMap<String, byte[]>();

    /** data:image/...;base64,... 만 읽음 (외부 주소는 읽지 않음) */
    private byte[] dataUri(String src) {
        if (src == null) {
            return null;
        }
        String s = src.trim();
        if (!s.regionMatches(true, 0, "data:", 0, 5)) {
            report.warn("외부 그림 주소는 읽지 않음 (data URI 그림만 가져옴)");
            return null;
        }
        if (decoded.containsKey(s)) {
            return decoded.get(s);
        }
        int comma = s.indexOf(',');
        byte[] out = null;
        if (comma > 0 && s.substring(0, comma).toLowerCase(Locale.ROOT).contains(";base64")) {
            try {
                out = Base64.getMimeDecoder().decode(s.substring(comma + 1));
            } catch (IllegalArgumentException e) {
                out = null;
            }
        }
        if (out == null) {
            report.warn("읽을 수 없는 그림 data URI를 건너뜀");
        }
        if (decoded.size() < 64) {
            decoded.put(s, out);
        }
        return out;
    }

    /** 그림 데이터 형식 (PNG·JPEG·GIF, 그 밖은 -1) */
    private static int pictureType(byte[] d) {
        if (d.length > 8 && (d[0] & 0xFF) == 0x89 && d[1] == 'P' && d[2] == 'N' && d[3] == 'G') {
            return Workbook.PICTURE_TYPE_PNG;
        }
        if (d.length > 3 && (d[0] & 0xFF) == 0xFF && (d[1] & 0xFF) == 0xD8) {
            return Workbook.PICTURE_TYPE_JPEG;
        }
        if (d.length > 6 && d[0] == 'G' && d[1] == 'I' && d[2] == 'F') {
            return XSSFWorkbook.PICTURE_TYPE_GIF;
        }
        return -1;
    }

    /** 그림 머리만 읽어 크기 확인 (전체 해독 없음) */
    private static long[] dimensions(byte[] data) {
        try (ImageInputStream in = ImageIO.createImageInputStream(new ByteArrayInputStream(data))) {
            Iterator<ImageReader> it = ImageIO.getImageReaders(in);
            if (!it.hasNext()) {
                return null;
            }
            ImageReader r = it.next();
            try {
                r.setInput(in, true, true);
                long w = r.getWidth(0);
                long h = r.getHeight(0);
                return w > 0 && h > 0 ? new long[] {w, h} : null;
            } finally {
                r.dispose();
            }
        } catch (IOException | RuntimeException e) {
            return null;
        }
    }
}
