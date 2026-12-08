package com.example.export;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/** 변환 1건 동안 공유하는 객체 */
final class Context {

    final ConversionOptions options;
    final ConversionReport report;
    final XSSFWorkbook wb;
    final PDDocument doc;
    final DocFonts fonts;
    final Colors colors;
    final Styles styles;
    final CellValues values;
    final TextLayout layout;
    final float maxDigitWidth;
    final float defaultRowHeightPt;
    /** 인쇄(600dpi)에서 열 너비 1자의 픽셀 수: 기본 글꼴 숫자 폭 × 인쇄 글꼴 크기(px) 반올림 (Excel 측정) */
    final int printCharPx600;
    /** 인쇄 행 높이 배율: 인쇄 기본 행 높이 / 화면 기본 행 높이 (Excel 측정) */
    final float printRowFactor;
    final TextStyle defaultFont;
    final long deadline;
    long cellBudget;
    int imageCount;

    /** 글꼴 이름 → {숫자 폭/em, (winAscent+winDescent)/em} */
    private static final java.util.Map<String, float[]> KNOWN_METRICS = new java.util.HashMap<String, float[]>();

    static {
        KNOWN_METRICS.put("calibri", new float[] {0.5068f, 1.2207f});
        KNOWN_METRICS.put("calibri light", new float[] {0.5068f, 1.2207f});
        KNOWN_METRICS.put("arial", new float[] {0.5562f, 1.1172f});
        KNOWN_METRICS.put("times new roman", new float[] {0.5f, 1.1074f});
        KNOWN_METRICS.put("verdana", new float[] {0.6362f, 1.2153f});
        KNOWN_METRICS.put("tahoma", new float[] {0.5464f, 1.2070f});
        KNOWN_METRICS.put("courier new", new float[] {0.6001f, 1.1328f});
        KNOWN_METRICS.put("cambria", new float[] {0.5562f, 1.1724f});
    }

    Context(ConversionOptions options, ConversionReport report, XSSFWorkbook wb, PDDocument doc, DocFonts fonts) {
        this(options, report, wb, doc, fonts, null);
    }

    /** themeColors: 테마 색을 직접 줄 때 (pptx 차트). null이면 통합 문서 테마 */
    Context(ConversionOptions options, ConversionReport report, XSSFWorkbook wb, PDDocument doc, DocFonts fonts,
            Colors themeColors) {
        this.options = options;
        this.report = report;
        this.wb = wb;
        this.doc = doc;
        this.fonts = fonts;
        this.colors = themeColors != null ? themeColors : new Colors(wb, options.getLocale());
        this.styles = new Styles(wb, this.colors);
        this.values = new CellValues(wb, options.getLocale(), this.colors, report);
        this.layout = new TextLayout(fonts);
        this.deadline = System.currentTimeMillis() + options.getTimeoutSeconds() * 1000L;
        this.cellBudget = options.getMaxCells();

        XSSFFont f = wb.getFontAt(0);
        this.defaultFont = TextStyle.of(f, this.colors);
        // 기본 글꼴의 최대 숫자 폭(px, 96dpi) → 열 너비 계산 기준
        DocFonts.Font[] chain = layout.chain(defaultFont);
        float px = defaultFont.size * 96f / 72f;
        float max = 0;
        for (char c = '0'; c <= '9'; c++) {
            max = Math.max(max, DocFonts.width(chain, String.valueOf(c)));
        }
        float lineRatio = chain.length == 0 ? 1.2f : chain[0].ascent + chain[0].descent;
        // 기본 글꼴이 서버에 없으면 널리 쓰이는 글꼴의 실제 치수로 열 너비·행 높이 계산 (Excel과 같은 격자 유지)
        float[] known = defaultFont.family == null || fonts.available(defaultFont.family) ? null
                : KNOWN_METRICS.get(defaultFont.family.toLowerCase(java.util.Locale.ROOT));
        if (known != null) {
            max = known[0];
            lineRatio = known[1];
        }
        float mdw = Math.round(max * px);
        this.maxDigitWidth = mdw <= 0 ? 7 : mdw;
        // 기본 행 높이: 측정한 글꼴은 Excel 줄 간격, 그 밖은 글꼴 높이로 계산
        this.defaultRowHeightPt = ExcelLineMetrics.known(defaultFont.family)
                ? ExcelLineMetrics.pitchPt(defaultFont.family, defaultFont.size, defaultFont.bold, false)
                : SheetModel.rowPx(lineRatio * defaultFont.size);
        // 인쇄 격자: Excel은 인쇄할 때 열 너비·행 높이를 프린터 해상도의 글꼴 크기로 다시 계산함
        int ppem600 = Math.round(defaultFont.size * 600f / 72f);
        int charPx = Math.round((max > 0 ? max : 0.5f) * ppem600);
        this.printCharPx600 = Math.max(1, charPx);
        int p600 = ExcelLineMetrics.printDefaultRowPx600(defaultFont.family, defaultFont.size);
        if (p600 <= 0) {
            // 측정하지 않은 글꼴: 글꼴 높이(윗부분·아랫부분 각각 반올림) + 8px (Calibri·Arial 등에서 확인한 규칙)
            float asc = chain.length == 0 ? 0.9f : chain[0].ascent;
            float desc = chain.length == 0 ? 0.3f : chain[0].descent;
            p600 = Math.round(asc * ppem600) + Math.round(desc * ppem600) + 8;
        }
        float screen600 = defaultRowHeightPt / 0.75f * 6.25f;
        this.printRowFactor = screen600 > 0 ? p600 / screen600 : 1f;
    }

    void check() throws ConversionLimitException {
        if (System.currentTimeMillis() > deadline) {
            throw new ConversionLimitException("변환 시간이 제한(" + options.getTimeoutSeconds() + "초)을 초과했습니다.");
        }
    }

    void useCells(long n) throws ConversionLimitException {
        cellBudget -= n;
        if (cellBudget < 0) {
            throw new ConversionLimitException("출력할 셀이 너무 많습니다. (제한 " + options.getMaxCells() + "개)");
        }
    }
}
