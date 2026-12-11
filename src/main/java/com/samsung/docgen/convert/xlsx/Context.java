package com.samsung.docgen.convert.xlsx;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import com.samsung.docgen.render.pdf.Colors;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.render.pdf.DocFonts;
import com.samsung.docgen.render.pdf.TextLayout;

/**
 * 엑셀 변환 1건 동안 공유하는 객체 묶음.
 * <p>변환기({@link XlsxToPdfConverter})가 통합 문서마다 하나 만들어 쪽 나누기·셀 그리기·차트 그리기에 넘깁니다.
 * 설정, 보고서, 글꼴, 색·서식 해석기와 함께 다음을 관리합니다.
 * <ul>
 * <li>제한: 처리 시간 마감 시각({@link #check()}), 남은 셀 수({@link #useCells(long)}), 그림 수</li>
 * <li>엑셀 격자 기준값: 열 너비 1자의 폭(maxDigitWidth), 기본 행 높이, 인쇄 해상도에서의 보정 배율</li>
 * </ul>
 * 스레드 하나에서만 사용합니다.
 */
public final class Context {

    public final ConversionOptions options;
    public final ConversionReport report;
    final XSSFWorkbook wb;
    final PDDocument doc;
    final DocFonts fonts;
    final Colors colors;
    final Styles styles;
    public final CellValues values;
    public final TextLayout layout;
    /**
     * 기본 글꼴 숫자 '0'~'9' 중 가장 넓은 폭 (px, 96dpi 정수).
     * 엑셀 열 너비 단위 "1자" = 이 폭이므로 열 너비를 pt로 바꿀 때 기준이 됨 (Calibri 11pt = 7px)
     */
    public final float maxDigitWidth;
    /** 높이를 지정하지 않은 행의 기본 높이 (pt, 화면 기준) */
    public final float defaultRowHeightPt;
    /** 인쇄(600dpi)에서 열 너비 1자의 픽셀 수: 기본 글꼴 숫자 폭 × 인쇄 글꼴 크기(px) 반올림 (Excel 측정) */
    final int printCharPx600;
    /** 인쇄 행 높이 배율: 인쇄 기본 행 높이 / 화면 기본 행 높이 (Excel 측정) */
    final float printRowFactor;
    /** 통합 문서 기본 글꼴 (글꼴 0번, 보통 "표준" 스타일 글꼴) */
    public final TextStyle defaultFont;
    /** 변환을 끝내야 하는 시각 (System.currentTimeMillis 기준) */
    final long deadline;
    /** 아직 출력할 수 있는 셀 수 (0보다 작아지면 제한 초과) */
    long cellBudget;
    /** 지금까지 그린 그림 수 (maxImages 제한용) */
    public int imageCount;

    /**
     * 서버에 없을 수 있는 대표 글꼴의 실제 치수: 글꼴 이름 → {숫자 폭/em, (winAscent+winDescent)/em}.
     * 원본 글꼴 파일에서 잰 값으로, 대체 글꼴로 그리더라도 열 너비·행 높이 격자는 Excel과 같게 유지하려고 씀.
     */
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

    /** 엑셀 변환용 (통합 문서 테마 색 사용) */
    public Context(ConversionOptions options, ConversionReport report, XSSFWorkbook wb, PDDocument doc, DocFonts fonts) {
        this(options, report, wb, doc, fonts, null);
    }

    /** themeColors: 테마 색을 직접 줄 때 (pptx 차트). null이면 통합 문서 테마 */
    public Context(ConversionOptions options, ConversionReport report, XSSFWorkbook wb, PDDocument doc, DocFonts fonts,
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

    /** 시간 제한 확인: 긴 반복(행·셀·쪽) 안에서 자주 호출 */
    public void check() throws ConversionLimitException {
        if (System.currentTimeMillis() > deadline) {
            throw new ConversionLimitException("변환 시간이 제한(" + options.getTimeoutSeconds() + "초)을 초과했습니다.");
        }
    }

    /** 셀 n개를 출력에 쓴 것으로 기록 (메모리·시간 폭주 방지) */
    public void useCells(long n) throws ConversionLimitException {
        cellBudget -= n;
        if (cellBudget < 0) {
            throw new ConversionLimitException("출력할 셀이 너무 많습니다. (제한 " + options.getMaxCells() + "개)");
        }
    }
}
