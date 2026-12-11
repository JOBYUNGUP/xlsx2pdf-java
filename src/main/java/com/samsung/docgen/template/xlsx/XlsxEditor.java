package com.samsung.docgen.template.xlsx;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.Closeable;
import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.StandardCopyOption;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.ZoneId;
import java.util.ArrayList;
import java.util.Calendar;
import java.util.Collections;
import java.util.Date;
import java.util.HashMap;
import java.util.Iterator;
import java.util.List;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import javax.imageio.ImageIO;
import javax.imageio.ImageReader;
import javax.imageio.stream.ImageInputStream;

import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.formula.FormulaParseException;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.FontUnderline;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.model.StylesTable;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFChartSheet;
import org.apache.poi.xssf.usermodel.XSSFClientAnchor;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFDrawing;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFFormulaEvaluator;
import org.apache.poi.xssf.usermodel.XSSFHyperlink;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.ss.usermodel.FontScheme;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.convert.xlsx.NumFmt;
import com.samsung.docgen.core.OfficeOutput;
import com.samsung.docgen.security.OoxmlSanitizer;
import com.samsung.docgen.core.OutputOptions;
import com.samsung.docgen.core.XlsxSecurityException;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * xlsx 파일을 열어 값·수식·그림·서식·병합을 추가하고, 다른 이름의 xlsx 또는 PDF로 저장합니다.
 *
 * <pre>
 * try (XlsxEditor editor = XlsxEditor.open(new File("양식.xlsx"))) {
 *     editor.selectSheet("견적서");
 *     editor.setText("B2", "홍길동");
 *     editor.setNumber("C5", 15000);
 *     editor.setFormula("D5", "B5*C5");
 *     editor.setFormat("B4:D4", new CellFormat().bold(true).background("#D9E1F2").border(BorderStyle.THIN));
 *     editor.merge("B2:D2", new CellFormat().align(HorizontalAlignment.CENTER));
 *     editor.addImage("F2", Files.readAllBytes(Paths.get("도장.png")), 60, 0);
 *     editor.saveAs(new File("견적서_홍길동.xlsx"));
 *     editor.saveAsPdf(new File("견적서_홍길동.pdf"), converter);   // converter는 싱글톤 XlsxToPdfConverter
 * }
 * </pre>
 *
 * <ul>
 * <li>주소는 Excel 형식("B3", 범위는 "A1:D5")이며, 현재 선택된 시트에 적용됩니다. 처음에는 첫 번째 시트가 선택됩니다.</li>
 * <li>열 때 {@link OoxmlSanitizer} 검사를 먼저 거칩니다. 매크로·외부 연결 등이 있으면 {@link XlsxSecurityException}.</li>
 * <li>외부에 접근하는 수식(WEBSERVICE 등)·다른 통합 문서 참조·http/https/mailto 외의 링크는 넣을 수 없습니다.</li>
 * <li>잘못된 주소나 값은 {@link IllegalArgumentException} (메시지는 한국어, 사용자에게 보여 줘도 됨).</li>
 * <li>파일 전체를 메모리에 올리며, 스레드 안전하지 않습니다. 요청마다 새로 열고 다 쓰면 close 하세요.</li>
 * </ul>
 */
public class XlsxEditor implements Closeable {

    /** 서식·병합 등을 한 번에 적용할 수 있는 최대 셀 수 */
    public static final int MAX_RANGE_CELLS = 100000;
    /** 그림 파일 1개 최대 크기 (10MB) */
    public static final int MAX_IMAGE_BYTES = 10 << 20;
    /** 그림 1개 최대 화소 수 (변환기 기본값과 같음) */
    public static final long MAX_IMAGE_PIXELS = 40000000L;
    /** 통합 문서 전체 그림 수 상한 (변환기 기본값과 같음) */
    public static final int MAX_IMAGES = 500;

    private static final int MAX_TEXT = 32767;
    private static final int MAX_FORMULA = 8192;
    private static final int MAX_URL = 2000;
    private static final double PX_TO_PT = 0.75;   // 96 dpi 기준
    private static final int EMU_PER_PT = 12700;
    private static final int EMU_PER_PX = 9525;
    private static final Pattern CELL = Pattern.compile("\\$?([A-Za-z]{1,3})\\$?([0-9]{1,7})");
    private static final Pattern COLUMN = Pattern.compile("[A-Za-z]{1,3}");
    private static final String INVALID_SHEET_CHARS = "[]:*?/\\";
    private static final CellFormat LINK_FORMAT = new CellFormat()
            .fontColor("#0563C1").underline(FontUnderline.SINGLE);

    private final XSSFWorkbook wb;
    private final List<String> removedItems;
    private final List<String> warnings = new ArrayList<String>();
    private final Map<String, XSSFCellStyle> styleCache = new HashMap<String, XSSFCellStyle>();
    private final Map<String, XSSFFont> fontCache = new HashMap<String, XSSFFont>();
    private XSSFSheet sheet;

    /** 처음 편집할 시트는 첫 번째 일반 시트 (시트가 없으면 "Sheet1"을 만듦) */
    private XlsxEditor(XSSFWorkbook wb, List<String> removedItems) {
        this.wb = wb;
        this.removedItems = removedItems;
        this.sheet = wb.getNumberOfSheets() > 0 ? firstEditableSheet(wb) : wb.createSheet("Sheet1");
    }

    // ================================================================== 열기·만들기

    /** 빈 통합 문서를 만듭니다. ("Sheet1" 시트 하나) */
    public static XlsxEditor create() {
        return new XlsxEditor(new XSSFWorkbook(), Collections.<String>emptyList());
    }

    /** 이미 검사를 통과해 연 통합 문서를 편집기로 감쌈 (값 추출·채우기에서 사용) */
    public static XlsxEditor of(XSSFWorkbook wb) {
        return new XlsxEditor(wb, Collections.<String>emptyList());
    }

    /** 파일을 기본 검사기로 검사한 뒤 엽니다. */
    public static XlsxEditor open(File xlsx) throws IOException {
        return open(xlsx, new OoxmlSanitizer());
    }

    /** 파일을 지정한 검사기로 검사한 뒤 엽니다. */
    public static XlsxEditor open(File xlsx, OoxmlSanitizer sanitizer) throws IOException {
        try (InputStream in = Files.newInputStream(xlsx.toPath())) {
            return open(in, sanitizer);
        }
    }

    /** 스트림을 기본 검사기로 검사한 뒤 엽니다. (스트림은 호출한 쪽에서 닫음) */
    public static XlsxEditor open(InputStream xlsx) throws IOException {
        return open(xlsx, new OoxmlSanitizer());
    }

    /**
     * @throws XlsxSecurityException 보안 검사 불통과, 손상된 파일 (메시지를 사용자에게 보여 줘도 됨)
     */
    public static XlsxEditor open(InputStream xlsx, OoxmlSanitizer sanitizer) throws IOException {
        Path root = Files.createDirectories(Paths.get(System.getProperty("java.io.tmpdir"), "xlsx2pdf"));
        Path job = Files.createTempDirectory(root, "edit");
        try {
            Path upload = job.resolve("upload.bin");
            XlsxToPdfConverter.copyLimited(xlsx, upload, sanitizer.getMaxFileBytes());
            Path clean = job.resolve("clean.xlsx");
            OoxmlSanitizer.Report report = sanitizer.sanitize(upload, clean);
            XSSFWorkbook wb;
            try (InputStream in = Files.newInputStream(clean)) {
                wb = new XSSFWorkbook(in);
            } catch (RuntimeException e) {
                throw new XlsxSecurityException("xlsx 파일을 읽을 수 없습니다.", e);
            }
            return new XlsxEditor(wb, new ArrayList<String>(report.getRemoved()));
        } finally {
            XlsxToPdfConverter.deleteQuietly(job);
        }
    }

    /** 열 때 보안 검사에서 제거·무력화된 항목 (감사 로그용) */
    public List<String> getRemovedItems() {
        return Collections.unmodifiableList(removedItems);
    }

    /** 저장 중 생긴 경고 (계산하지 못한 수식 등) */
    public List<String> getWarnings() {
        return Collections.unmodifiableList(warnings);
    }

    // ================================================================== 시트

    /** 모든 시트 이름 (순서대로) */
    public List<String> getSheetNames() {
        List<String> names = new ArrayList<String>();
        for (int i = 0; i < wb.getNumberOfSheets(); i++) {
            names.add(wb.getSheetName(i));
        }
        return names;
    }

    /** 지금 편집 중인 시트 이름 */
    public String getCurrentSheetName() {
        return sheet.getSheetName();
    }

    /** 이름으로 시트를 선택합니다. 이후 작업은 이 시트에 적용됩니다. */
    public XlsxEditor selectSheet(String name) {
        XSSFSheet s = name == null ? null : wb.getSheet(name);
        if (s == null) {
            throw new IllegalArgumentException("시트를 찾을 수 없습니다: " + name);
        }
        return select(s);
    }

    /** 순서(0부터)로 시트를 선택합니다. */
    public XlsxEditor selectSheet(int index) {
        if (index < 0 || index >= wb.getNumberOfSheets()) {
            throw new IllegalArgumentException("시트 번호가 범위를 벗어났습니다: " + index);
        }
        return select(wb.getSheetAt(index));
    }

    /** 맨 뒤에 시트를 추가하고 선택합니다. */
    public XlsxEditor addSheet(String name) {
        checkSheetName(name);
        return select(wb.createSheet(name));
    }

    /** 편집할 시트 바꾸기 (차트 시트는 셀이 없어 거부) */
    private XlsxEditor select(XSSFSheet s) {
        if (s instanceof XSSFChartSheet) {
            throw new IllegalArgumentException("차트 시트는 편집할 수 없습니다: " + s.getSheetName());
        }
        sheet = s;
        return this;
    }

    // ================================================================== 값

    /** 텍스트. "="로 시작해도 수식이 아닌 텍스트로 들어갑니다. */
    public XlsxEditor setText(String cell, String text) {
        if (text == null) {
            return clear(cell);
        }
        if (text.length() > MAX_TEXT) {
            throw new IllegalArgumentException("셀 텍스트는 " + MAX_TEXT + "자를 넘을 수 없습니다.");
        }
        cell(cell).setCellValue(text);
        return this;
    }

    /** 숫자 넣기 (NaN·무한대는 Excel에 저장할 수 없어 거부) */
    public XlsxEditor setNumber(String cell, double value) {
        if (Double.isNaN(value) || Double.isInfinite(value)) {
            throw new IllegalArgumentException("숫자가 아닌 값은 넣을 수 없습니다: " + value);
        }
        cell(cell).setCellValue(value);
        return this;
    }

    /** 논리값(TRUE/FALSE) 넣기 */
    public XlsxEditor setBoolean(String cell, boolean value) {
        cell(cell).setCellValue(value);
        return this;
    }

    /** 날짜. 셀에 날짜 표시 형식이 없으면 "yyyy-mm-dd"를 적용합니다. */
    public XlsxEditor setDate(String cell, LocalDate date) {
        return setDate(cell, Date.from(date.atStartOfDay(ZoneId.systemDefault()).toInstant()), "yyyy-mm-dd");
    }

    /** 날짜·시각. 셀에 날짜 표시 형식이 없으면 "yyyy-mm-dd hh:mm"을 적용합니다. */
    public XlsxEditor setDate(String cell, LocalDateTime dateTime) {
        return setDate(cell, Date.from(dateTime.atZone(ZoneId.systemDefault()).toInstant()), "yyyy-mm-dd hh:mm");
    }

    /** 날짜. 셀에 날짜 표시 형식이 없으면 시각이 0시면 "yyyy-mm-dd", 아니면 "yyyy-mm-dd hh:mm"을 적용합니다. */
    public XlsxEditor setDate(String cell, Date date) {
        Calendar c = Calendar.getInstance();
        c.setTime(date);
        boolean midnight = c.get(Calendar.HOUR_OF_DAY) == 0 && c.get(Calendar.MINUTE) == 0
                && c.get(Calendar.SECOND) == 0;
        return setDate(cell, date, midnight ? "yyyy-mm-dd" : "yyyy-mm-dd hh:mm");
    }

    /** 날짜 넣기: 셀에 날짜 형식이 없으면 기본 형식을 함께 적용 (없으면 일련번호 숫자로 보임) */
    private XlsxEditor setDate(String address, Date date, String defaultFormat) {
        XSSFCell c = cell(address);
        c.setCellValue(date);
        String fmt = c.getCellStyle().getDataFormatString();
        if (fmt == null || !NumFmt.isDate(fmt)) {   // 따옴표 글자("년" 등)가 있는 날짜 형식도 날짜로 인정
            applyFormat(c, new CellFormat().numberFormat(defaultFormat));
        }
        return this;
    }

    /**
     * 값의 형식에 맞게 넣습니다. null(지움), String, Number, Boolean, Date, Calendar, LocalDate, LocalDateTime.
     * 템플릿에 값을 채울 때 편리합니다.
     */
    public XlsxEditor setValue(String cell, Object value) {
        if (value == null) {
            return clear(cell);
        } else if (value instanceof String) {
            return setText(cell, (String) value);
        } else if (value instanceof Number) {
            return setNumber(cell, ((Number) value).doubleValue());
        } else if (value instanceof Boolean) {
            return setBoolean(cell, (Boolean) value);
        } else if (value instanceof Date) {
            return setDate(cell, (Date) value);
        } else if (value instanceof Calendar) {
            return setDate(cell, ((Calendar) value).getTime());
        } else if (value instanceof LocalDate) {
            return setDate(cell, (LocalDate) value);
        } else if (value instanceof LocalDateTime) {
            return setDate(cell, (LocalDateTime) value);
        }
        throw new IllegalArgumentException("지원하지 않는 값 형식입니다: " + value.getClass().getSimpleName());
    }

    /**
     * 수식. 앞의 "="는 있어도 없어도 됩니다. 예: "SUM(B2:B10)", "=B5*C5", "IF(A1>0,\"양수\",\"음수\")"
     * 값은 저장할 때 계산되어 함께 저장되고, Excel에서 열 때도 다시 계산됩니다.
     */
    public XlsxEditor setFormula(String cell, String formula) {
        String f = formula == null ? "" : formula.trim();
        if (f.startsWith("=")) {
            f = f.substring(1).trim();
        }
        if (f.isEmpty()) {
            throw new IllegalArgumentException("수식이 비어 있습니다.");
        }
        if (f.length() > MAX_FORMULA) {
            throw new IllegalArgumentException("수식은 " + MAX_FORMULA + "자를 넘을 수 없습니다.");
        }
        if (OoxmlSanitizer.hasDangerousFunction(f)) {
            throw new IllegalArgumentException("외부에 접근하는 함수(WEBSERVICE, RTD, IMAGE 등)는 사용할 수 없습니다.");
        }
        if (OoxmlSanitizer.hasExternalReference(f)) {
            throw new IllegalArgumentException("다른 통합 문서를 참조하는 수식은 사용할 수 없습니다.");
        }
        XSSFCell c = cell(cell);
        try {
            c.setCellFormula(f);
        } catch (FormulaParseException e) {
            throw new IllegalArgumentException("수식을 해석할 수 없습니다: " + f, e);
        } catch (IllegalStateException e) {
            throw new IllegalArgumentException("이 셀에는 수식을 넣을 수 없습니다(배열 수식 범위 등): " + cell, e);
        }
        return this;
    }

    /**
     * 하이퍼링크 (http, https, mailto만 가능). text가 null이면 셀 값은 그대로 두고 링크만 겁니다.
     * 링크 모양(파란색, 밑줄)이 함께 적용됩니다.
     */
    public XlsxEditor setHyperlink(String cell, String url, String text) {
        String u = url == null ? "" : url.trim();
        if (u.isEmpty() || u.length() > MAX_URL || !OoxmlSanitizer.isSafeHyperlink(u)) {
            throw new IllegalArgumentException("링크는 http, https, mailto 주소만 넣을 수 있습니다.");
        }
        try {
            new java.net.URI(u);
        } catch (java.net.URISyntaxException e) {
            throw new IllegalArgumentException("링크 주소 형식이 올바르지 않습니다.", e);
        }
        XSSFCell c = cell(cell);
        if (text != null) {
            setText(cell, text);
        } else if (c.getCellType() == CellType.BLANK) {
            c.setCellValue(u);
        }
        boolean mail = u.regionMatches(true, 0, "mailto:", 0, 7);
        XSSFHyperlink link = wb.getCreationHelper().createHyperlink(mail ? HyperlinkType.EMAIL : HyperlinkType.URL);
        link.setAddress(u);
        c.setHyperlink(link);
        applyFormat(c, LINK_FORMAT);
        return this;
    }

    /** 값·수식·링크를 지웁니다. (서식은 유지) */
    public XlsxEditor clear(String rangeOrCell) {
        CellRangeAddress r = range(rangeOrCell);
        for (int row = r.getFirstRow(); row <= r.getLastRow(); row++) {
            XSSFRow sr = sheet.getRow(row);
            if (sr == null) {
                continue;
            }
            for (int col = r.getFirstColumn(); col <= r.getLastColumn(); col++) {
                XSSFCell c = sr.getCell(col);
                if (c != null) {
                    c.removeHyperlink();
                    c.setBlank();
                }
            }
        }
        return this;
    }

    /** 셀에 표시되는 문자열 (표시 형식 적용, 수식은 계산 결과). 셀이 없으면 "" */
    public String getText(String cell) {
        CellReference ref = ref(cell);
        XSSFRow row = sheet.getRow(ref.getRow());
        XSSFCell c = row == null ? null : row.getCell(ref.getCol());
        if (c == null) {
            return "";
        }
        XSSFFormulaEvaluator ev = wb.getCreationHelper().createFormulaEvaluator();
        try {
            return new DataFormatter().formatCellValue(c, ev);
        } catch (RuntimeException e) {
            return new DataFormatter().formatCellValue(c);
        }
    }

    // ================================================================== 서식

    /** 범위(또는 셀 하나)의 모든 셀에 서식을 적용합니다. 지정하지 않은 서식 항목은 기존 값을 유지합니다. */
    public XlsxEditor setFormat(String rangeOrCell, CellFormat format) {
        if (format == null) {
            throw new IllegalArgumentException("서식이 없습니다.");
        }
        CellRangeAddress r = range(rangeOrCell);
        for (int row = r.getFirstRow(); row <= r.getLastRow(); row++) {
            for (int col = r.getFirstColumn(); col <= r.getLastColumn(); col++) {
                applyFormat(cell(row, col), format);
            }
        }
        return this;
    }

    /** 범위의 바깥쪽 테두리만 그립니다. (안쪽 테두리는 그대로) */
    public XlsxEditor setOutline(String range, BorderStyle style, String color) {
        CellRangeAddress r = range(range);
        CellFormat top = new CellFormat().borderTop(style, color);
        CellFormat bottom = new CellFormat().borderBottom(style, color);
        CellFormat left = new CellFormat().borderLeft(style, color);
        CellFormat right = new CellFormat().borderRight(style, color);
        for (int col = r.getFirstColumn(); col <= r.getLastColumn(); col++) {
            applyFormat(cell(r.getFirstRow(), col), top);
            applyFormat(cell(r.getLastRow(), col), bottom);
        }
        for (int row = r.getFirstRow(); row <= r.getLastRow(); row++) {
            applyFormat(cell(row, r.getFirstColumn()), left);
            applyFormat(cell(row, r.getLastColumn()), right);
        }
        return this;
    }

    /** 열 너비 (글자 수 기준, Excel 열 너비 값과 같음, 0~255). column은 "A" 같은 열 이름 */
    public XlsxEditor setColumnWidth(String column, double characters) {
        if (characters < 0 || characters > 255) {
            throw new IllegalArgumentException("열 너비는 0~255 사이여야 합니다: " + characters);
        }
        sheet.setColumnWidth(column(column), (int) Math.round(characters * 256));
        return this;
    }

    /** 행 높이 (pt, 0~409). row는 Excel 행 번호(1부터) */
    public XlsxEditor setRowHeight(int row, double points) {
        if (points < 0 || points > 409) {
            throw new IllegalArgumentException("행 높이는 0~409pt 사이여야 합니다: " + points);
        }
        checkRow(row - 1);
        XSSFRow r = sheet.getRow(row - 1);
        if (r == null) {
            r = sheet.createRow(row - 1);
        }
        r.setHeightInPoints((float) points);
        return this;
    }

    // ================================================================== 병합

    /** 셀 병합. 왼쪽 위 셀 값만 남기고 나머지 셀 값은 지웁니다(Excel과 같음). */
    public XlsxEditor merge(String range) {
        CellRangeAddress r = range(range);
        if (r.getNumberOfCells() < 2) {
            throw new IllegalArgumentException("병합하려면 두 칸 이상이어야 합니다: " + range);
        }
        try {
            sheet.addMergedRegion(r);
        } catch (IllegalStateException e) {
            throw new IllegalArgumentException("이미 병합된 영역이나 배열 수식과 겹칩니다: " + range, e);
        }
        for (int row = r.getFirstRow(); row <= r.getLastRow(); row++) {
            XSSFRow sr = sheet.getRow(row);
            for (int col = r.getFirstColumn(); sr != null && col <= r.getLastColumn(); col++) {
                XSSFCell c = sr.getCell(col);
                if (c != null && !(row == r.getFirstRow() && col == r.getFirstColumn())) {
                    c.setBlank();
                }
            }
        }
        return this;
    }

    /** 셀 병합 후 서식 적용 (예: 가운데 정렬, 테두리) */
    public XlsxEditor merge(String range, CellFormat format) {
        merge(range);
        return setFormat(range, format);
    }

    /** 병합 해제. 범위가 병합 영역과 정확히 같아야 합니다. */
    public XlsxEditor unmerge(String range) {
        CellRangeAddress r = range(range);
        for (int i = sheet.getNumMergedRegions() - 1; i >= 0; i--) {
            CellRangeAddress m = sheet.getMergedRegion(i);
            if (m.getFirstRow() == r.getFirstRow() && m.getLastRow() == r.getLastRow()
                    && m.getFirstColumn() == r.getFirstColumn() && m.getLastColumn() == r.getLastColumn()) {
                sheet.removeMergedRegion(i);
                return this;
            }
        }
        throw new IllegalArgumentException("병합된 영역이 아닙니다: " + range);
    }

    // ================================================================== 그림

    /** 그림을 원래 크기(96dpi 기준)로 셀 왼쪽 위에 넣습니다. PNG, JPEG, GIF */
    public XlsxEditor addImage(String cell, byte[] image) {
        return addImage(cell, image, 0, 0);
    }

    /**
     * 그림을 지정한 크기(pt)로 셀 왼쪽 위에 넣습니다. 너비나 높이 중 하나를 0으로 주면 비율을 유지합니다.
     * 둘 다 0이면 원래 크기입니다. (1cm ≈ 28.35pt)
     */
    public XlsxEditor addImage(String cell, byte[] image, double widthPt, double heightPt) {
        if (widthPt < 0 || heightPt < 0) {
            throw new IllegalArgumentException("그림 크기는 0 이상이어야 합니다.");
        }
        CellReference ref = ref(cell);
        Image img = image(image);
        double w = widthPt;
        double h = heightPt;
        if (w == 0 && h == 0) {
            w = img.width * PX_TO_PT;
            h = img.height * PX_TO_PT;
        } else if (w == 0) {
            w = h * img.width / img.height;
        } else if (h == 0) {
            h = w * img.height / img.width;
        }
        place(img, ref.getCol(), ref.getRow(), 0, 0, w, h, ClientAnchor.AnchorType.MOVE_DONT_RESIZE);
        return this;
    }

    /** 파일에서 읽은 그림을 지정한 크기로 넣습니다. (크기 의미는 byte[] 판과 같음) */
    public XlsxEditor addImage(String cell, File image, double widthPt, double heightPt) throws IOException {
        return addImage(cell, readImage(image), widthPt, heightPt);
    }

    /**
     * 범위에 맞춰 그림을 넣습니다. keepAspectRatio가 true면 비율을 유지한 채 범위 가운데에,
     * false면 범위를 꽉 채웁니다(셀 크기를 바꾸면 그림도 함께 바뀜).
     */
    public XlsxEditor addImageInRange(String range, byte[] image, boolean keepAspectRatio) {
        CellRangeAddress r = range(range);
        Image img = image(image);
        if (!keepAspectRatio) {
            XSSFClientAnchor a = wb.getCreationHelper().createClientAnchor();
            a.setCol1(r.getFirstColumn());
            a.setRow1(r.getFirstRow());
            a.setCol2(r.getLastColumn() + 1);
            a.setRow2(r.getLastRow() + 1);
            a.setAnchorType(ClientAnchor.AnchorType.MOVE_AND_RESIZE);
            sheet.createDrawingPatriarch().createPicture(a, wb.addPicture(img.data, img.type));
            return this;
        }
        long boxW = 0;
        for (int c = r.getFirstColumn(); c <= r.getLastColumn(); c++) {
            boxW += columnEmu(c);
        }
        long boxH = 0;
        for (int row = r.getFirstRow(); row <= r.getLastRow(); row++) {
            boxH += rowEmu(row);
        }
        double scale = Math.min((double) boxW / img.width, (double) boxH / img.height);
        double w = img.width * scale;
        double h = img.height * scale;
        place(img, r.getFirstColumn(), r.getFirstRow(), (long) ((boxW - w) / 2), (long) ((boxH - h) / 2),
                w / EMU_PER_PT, h / EMU_PER_PT, ClientAnchor.AnchorType.MOVE_AND_RESIZE);
        return this;
    }

    /** 그림 파일을 범위에 맞춰 넣습니다 (바이트 배열 판과 같음). */
    public XlsxEditor addImageInRange(String range, File image, boolean keepAspectRatio) throws IOException {
        return addImageInRange(range, readImage(image), keepAspectRatio);
    }

    /** (col,row) 셀의 왼쪽 위에서 (offX,offY) EMU 떨어진 곳에 w×h pt 크기로 그림을 놓습니다. */
    private void place(Image img, int col, int row, long offX, long offY, double wPt, double hPt,
            ClientAnchor.AnchorType type) {
        if (wPt > 20000 || hPt > 20000) {
            throw new IllegalArgumentException("그림이 너무 큽니다.");
        }
        long[] start = walk(true, col, offX);
        long[] end = walk(true, (int) start[0], start[1] + Math.round(wPt * EMU_PER_PT));
        long[] startR = walk(false, row, offY);
        long[] endR = walk(false, (int) startR[0], startR[1] + Math.round(hPt * EMU_PER_PT));
        XSSFClientAnchor a = wb.getCreationHelper().createClientAnchor();
        a.setCol1((int) start[0]);
        a.setDx1((int) start[1]);
        a.setRow1((int) startR[0]);
        a.setDy1((int) startR[1]);
        a.setCol2((int) end[0]);
        a.setDx2((int) end[1]);
        a.setRow2((int) endR[0]);
        a.setDy2((int) endR[1]);
        a.setAnchorType(type);
        XSSFDrawing d = sheet.createDrawingPatriarch();
        d.createPicture(a, wb.addPicture(img.data, img.type));
    }

    /** index 열(행)의 시작에서 emu만큼 떨어진 위치 → {열(행) 번호, 그 안의 오프셋} */
    private long[] walk(boolean column, int index, long emu) {
        SpreadsheetVersion v = SpreadsheetVersion.EXCEL2007;
        int max = column ? v.getLastColumnIndex() : v.getLastRowIndex();
        long rest = emu;
        int i = index;
        while (i < max) {
            long size = column ? columnEmu(i) : rowEmu(i);
            if (rest < size || size == 0 && rest == 0) {
                break;
            }
            rest -= size;
            i++;
        }
        return new long[] { i, rest };
    }

    /** 열 너비 (EMU, 숨긴 열은 0) */
    private long columnEmu(int col) {
        return sheet.isColumnHidden(col) ? 0 : Math.round(sheet.getColumnWidthInPixels(col) * EMU_PER_PX);
    }

    /** 행 높이 (EMU, 숨긴 행은 0) */
    private long rowEmu(int row) {
        XSSFRow r = sheet.getRow(row);
        if (r != null && r.getZeroHeight()) {
            return 0;
        }
        float pt = r != null ? r.getHeightInPoints() : sheet.getDefaultRowHeightInPoints();
        return Math.round(pt * EMU_PER_PT);
    }

    /** 그림 데이터 검사: 크기·개수 제한, 형식(PNG·JPEG·GIF만, 파일 머리로 판별), 가로·세로 화소 수 읽기 */
    private Image image(byte[] data) {
        if (data == null || data.length == 0) {
            throw new IllegalArgumentException("그림 데이터가 없습니다.");
        }
        if (data.length > MAX_IMAGE_BYTES) {
            throw new IllegalArgumentException("그림 파일이 너무 큽니다(최대 " + (MAX_IMAGE_BYTES >> 20) + "MB).");
        }
        if (wb.getAllPictures().size() >= MAX_IMAGES) {
            throw new IllegalArgumentException("그림은 최대 " + MAX_IMAGES + "개까지 넣을 수 있습니다.");
        }
        int type;
        if (startsWith(data, 0x89, 'P', 'N', 'G')) {
            type = Workbook.PICTURE_TYPE_PNG;
        } else if (startsWith(data, 0xFF, 0xD8, 0xFF)) {
            type = Workbook.PICTURE_TYPE_JPEG;
        } else if (startsWith(data, 'G', 'I', 'F', '8')) {
            type = XSSFWorkbook.PICTURE_TYPE_GIF;
        } else {
            throw new IllegalArgumentException("PNG, JPEG, GIF 그림만 넣을 수 있습니다.");
        }
        int w;
        int h;
        try {
            ImageInputStream in = ImageIO.createImageInputStream(new ByteArrayInputStream(data));
            try {
                Iterator<ImageReader> it = ImageIO.getImageReaders(in);
                if (!it.hasNext()) {
                    throw new IllegalArgumentException("그림을 읽을 수 없습니다.");
                }
                ImageReader reader = it.next();
                try {
                    reader.setInput(in, true, true);
                    w = reader.getWidth(0);
                    h = reader.getHeight(0);
                } finally {
                    reader.dispose();
                }
            } finally {
                in.close();
            }
        } catch (IOException e) {
            throw new IllegalArgumentException("그림을 읽을 수 없습니다.", e);
        }
        if (w <= 0 || h <= 0 || (long) w * h > MAX_IMAGE_PIXELS) {
            throw new IllegalArgumentException("그림 크기(" + w + "x" + h + ")가 허용 범위를 벗어납니다.");
        }
        return new Image(data, type, w, h);
    }

    /** 그림 파일 읽기 (크기 제한 검사) */
    private static byte[] readImage(File file) throws IOException {
        if (file.length() > MAX_IMAGE_BYTES) {
            throw new IllegalArgumentException("그림 파일이 너무 큽니다(최대 " + (MAX_IMAGE_BYTES >> 20) + "MB).");
        }
        try (InputStream in = Files.newInputStream(file.toPath())) {
            ByteArrayOutputStream bos = new ByteArrayOutputStream();
            byte[] buf = new byte[16384];
            int n;
            while ((n = in.read(buf)) > 0) {
                bos.write(buf, 0, n);
                if (bos.size() > MAX_IMAGE_BYTES) {
                    throw new IllegalArgumentException("그림 파일이 너무 큽니다(최대 " + (MAX_IMAGE_BYTES >> 20) + "MB).");
                }
            }
            return bos.toByteArray();
        }
    }

    /** 데이터가 주어진 바이트로 시작하는지 (파일 형식 판별) */
    private static boolean startsWith(byte[] data, int... prefix) {
        if (data.length < prefix.length) {
            return false;
        }
        for (int i = 0; i < prefix.length; i++) {
            if ((data[i] & 0xFF) != prefix[i]) {
                return false;
            }
        }
        return true;
    }

    /** 검사를 마친 그림: 데이터, POI 그림 형식, 화소 크기 */
    private static final class Image {
        final byte[] data;
        final int type;
        final int width;
        final int height;

        Image(byte[] data, int type, int width, int height) {
            this.data = data;
            this.type = type;
            this.width = width;
            this.height = height;
        }
    }

    // ================================================================== 인쇄 설정 (PDF 저장 결과에도 반영)

    /** 용지 방향 (true: 가로) */
    public XlsxEditor setLandscape(boolean landscape) {
        sheet.getPrintSetup().setLandscape(landscape);
        return this;
    }

    /** 자동 맞춤: 가로 wide쪽 × 세로 tall쪽에 맞춤. 0은 "자동"(예: 가로 1쪽, 세로 자동 → 1, 0) */
    public XlsxEditor setFitToPage(int wide, int tall) {
        if (wide < 0 || tall < 0 || wide > 32767 || tall > 32767) {
            throw new IllegalArgumentException("쪽 수는 0~32767 사이여야 합니다.");
        }
        sheet.setFitToPage(true);
        sheet.getPrintSetup().setFitWidth((short) wide);
        sheet.getPrintSetup().setFitHeight((short) tall);
        return this;
    }

    /** 인쇄 영역 (예: "A1:H40") */
    public XlsxEditor setPrintArea(String range) {
        CellRangeAddress r = range(range);
        wb.setPrintArea(wb.getSheetIndex(sheet), r.getFirstColumn(), r.getLastColumn(), r.getFirstRow(),
                r.getLastRow());
        return this;
    }

    // ================================================================== 저장

    /** xlsx로 저장합니다. 실패하면 대상 파일을 만들지 않습니다(기존 파일은 그대로). */
    public void saveAs(File xlsx) throws IOException {
        saveAs(xlsx, null);
    }

    /**
     * 보호·생성 이력을 적용해 xlsx로 저장합니다 ({@link OutputOptions}: 편집 보호, 작성자·추적 ID 등).
     * 보호는 편집 중인 통합 문서에 적용되므로 이후 저장에도 남습니다. 실패하면 대상 파일을 만들지 않습니다.
     *
     * @param output null이면 보호·이력 없음
     */
    public void saveAs(File xlsx, OutputOptions output) throws IOException {
        Path target = xlsx.getAbsoluteFile().toPath();
        Path tmp = Files.createTempFile(target.getParent(), "xlsxedit", ".tmp");
        try {
            try (OutputStream out = Files.newOutputStream(tmp)) {
                write(out, output);
            }
            Files.move(tmp, target, StandardCopyOption.REPLACE_EXISTING);
        } finally {
            Files.deleteIfExists(tmp);
        }
    }

    /** xlsx를 스트림에 씁니다. (스트림은 호출한 쪽에서 닫음) */
    public void write(OutputStream xlsx) throws IOException {
        write(xlsx, null);
    }

    /** 보호·생성 이력을 적용해 xlsx를 스트림에 씁니다 (output이 null이면 없음, 스트림은 호출한 쪽에서 닫음) */
    public void write(OutputStream xlsx, OutputOptions output) throws IOException {
        recalculate();
        OfficeOutput.provenance(wb, output);
        OfficeOutput.protectXlsx(wb, output);
        wb.write(xlsx);
    }

    /**
     * 현재 내용을 PDF로 저장합니다. 실패하면 대상 파일을 만들지 않습니다.
     *
     * @param converter 애플리케이션에서 하나만 만들어 쓰는 변환기
     */
    public ConversionReport saveAsPdf(File pdf, XlsxToPdfConverter converter) throws IOException {
        return saveAsPdf(pdf, converter, null);
    }

    /**
     * 현재 내용을 PDF로 저장하며 보호(인쇄·복사·수정 금지)와 생성 이력을 적용합니다. 실패하면 대상 파일을 만들지 않습니다.
     *
     * @param output null이면 보호·이력 없음
     */
    public ConversionReport saveAsPdf(File pdf, XlsxToPdfConverter converter, OutputOptions output)
            throws IOException {
        Path tmp = Files.createTempFile("xlsxedit", ".xlsx");
        try {
            try (OutputStream out = Files.newOutputStream(tmp)) {
                write(out);
            }
            return converter.convert(tmp.toFile(), pdf, output);
        } finally {
            Files.deleteIfExists(tmp);
        }
    }

    /** 현재 내용을 PDF로 스트림에 씁니다. (스트림은 호출한 쪽에서 닫음) */
    public ConversionReport writePdf(OutputStream pdf, XlsxToPdfConverter converter) throws IOException {
        ByteArrayOutputStream xlsx = new ByteArrayOutputStream();
        write(xlsx);
        return converter.convert(new ByteArrayInputStream(xlsx.toByteArray()), pdf);
    }

    /** 셀의 표시 형식 문자열 (셀이 없으면 null: 값 채우기에서 숫자·날짜 판단용) */
    public String formatOf(String address) {
        CellReference r = ref(address);
        XSSFRow row = sheet.getRow(r.getRow());
        XSSFCell c = row == null ? null : row.getCell(r.getCol());
        return c == null ? null : c.getCellStyle().getDataFormatString();
    }

    /** 셀 원래 값 (Double·Date(날짜 형식 셀)·Boolean·String, 수식은 저장된 계산 결과, 비었으면 null): 값 추출용 */
    public Object rawValue(String address) {
        CellReference r = ref(address);
        XSSFRow row = sheet.getRow(r.getRow());
        XSSFCell c = row == null ? null : row.getCell(r.getCol());
        if (c == null) {
            return null;
        }
        CellType t = c.getCellType() == CellType.FORMULA ? c.getCachedFormulaResultType() : c.getCellType();
        switch (t) {
            case NUMERIC:
                String fmt = c.getCellStyle().getDataFormatString();
                if (fmt != null && NumFmt.isDate(fmt)) {
                    return c.getDateCellValue();
                }
                return c.getNumericCellValue();
            case BOOLEAN:
                return c.getBooleanCellValue();
            case STRING:
                return c.getStringCellValue();
            default:
                return null;
        }
    }

    /** 통합 문서를 닫습니다 (저장하지 않음: 먼저 write나 save를 호출). */
    @Override
    public void close() throws IOException {
        wb.close();
    }

    /** 모든 수식을 계산해 결과를 셀에 저장하고, Excel에서 열 때 다시 계산하도록 표시합니다. */
    private void recalculate() {
        XSSFFormulaEvaluator ev = wb.getCreationHelper().createFormulaEvaluator();
        ev.setIgnoreMissingWorkbooks(true);
        warnings.clear();
        for (int i = 0; i < wb.getNumberOfSheets(); i++) {
            XSSFSheet s = wb.getSheetAt(i);
            if (s instanceof XSSFChartSheet) {
                continue;
            }
            for (Row row : s) {
                for (Cell c : row) {
                    if (c.getCellType() != CellType.FORMULA) {
                        continue;
                    }
                    try {
                        ev.evaluateFormulaCell(c);
                    } catch (RuntimeException e) {
                        warnings.add("수식을 계산하지 못함(Excel에서 열면 계산됨): " + s.getSheetName() + "!"
                                + new CellReference(c).formatAsString(false));
                    }
                }
            }
        }
        wb.setForceFormulaRecalculation(true);
    }

    // ================================================================== 서식 적용

    /**
     * 셀에 서식 적용: 셀의 기존 서식을 복사해 지정한 항목만 바꾼 새 서식을 씀.
     * 같은 (기존 서식, 바꿀 내용) 조합은 캐시해 다시 쓰므로 많은 셀에 적용해도 서식 수가 늘지 않음
     * (Excel 서식 수 한도 64000개).
     */
    private void applyFormat(XSSFCell cell, CellFormat f) {
        XSSFCellStyle base = cell.getCellStyle();
        String key = base.getIndex() + "|" + f.key();
        XSSFCellStyle style = styleCache.get(key);
        if (style == null) {
            try {
                style = wb.createCellStyle();
            } catch (IllegalStateException e) {
                throw new IllegalStateException("서식 종류가 Excel 한도(64,000개)를 넘었습니다.", e);
            }
            style.cloneStyleFrom(base);
            apply(style, base, f);
            styleCache.put(key, style);
        }
        cell.setCellStyle(style);
    }

    /** CellFormat에 지정된 항목만 서식에 반영 */
    private void apply(XSSFCellStyle st, XSSFCellStyle base, CellFormat f) {
        if (f.hasFontChange()) {
            st.setFont(font(base.getFont(), f));
        }
        if (f.horizontal != null) {
            st.setAlignment(f.horizontal);
        }
        if (f.vertical != null) {
            st.setVerticalAlignment(f.vertical);
        }
        if (f.wrapText != null) {
            st.setWrapText(f.wrapText);
        }
        if (f.shrinkToFit != null) {
            st.setShrinkToFit(f.shrinkToFit);
        }
        if (f.indent != null) {
            st.setIndention(f.indent.shortValue());
        }
        if (f.rotation != null) {
            st.setRotation(f.rotation.shortValue());
        }
        if (f.background != null) {
            if (CellFormat.NO_FILL.equals(f.background)) {
                st.setFillPattern(FillPatternType.NO_FILL);
            } else {
                st.setFillForegroundColor(color(f.background));
                st.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            }
        }
        if (f.borders[0] != null) {
            st.setBorderTop(f.borders[0]);
        }
        if (f.borders[1] != null) {
            st.setBorderBottom(f.borders[1]);
        }
        if (f.borders[2] != null) {
            st.setBorderLeft(f.borders[2]);
        }
        if (f.borders[3] != null) {
            st.setBorderRight(f.borders[3]);
        }
        if (f.borderColors[0] != null) {
            st.setTopBorderColor(color(f.borderColors[0]));
        }
        if (f.borderColors[1] != null) {
            st.setBottomBorderColor(color(f.borderColors[1]));
        }
        if (f.borderColors[2] != null) {
            st.setLeftBorderColor(color(f.borderColors[2]));
        }
        if (f.borderColors[3] != null) {
            st.setRightBorderColor(color(f.borderColors[3]));
        }
        if (f.numberFormat != null) {
            st.setDataFormat(wb.createDataFormat().getFormat(f.numberFormat));
        }
        if (f.locked != null) {
            st.setLocked(f.locked);
        }
        if (f.hidden != null) {
            st.setHidden(f.hidden);
        }
    }

    /** 기존 글꼴을 복사한 뒤 지정한 항목만 바꾼 글꼴 */
    private XSSFFont font(XSSFFont old, CellFormat f) {
        String key = old.getIndex() + "|" + f.fontKey();
        XSSFFont nf = fontCache.get(key);
        if (nf != null) {
            return nf;
        }
        nf = wb.createFont();
        nf.getCTFont().set(old.getCTFont());
        if (f.fontName != null) {
            nf.setFontName(f.fontName);
            nf.setScheme(FontScheme.NONE);   // 테마 글꼴이면 Excel이 이름을 무시하므로 해제
        }
        if (f.fontSize != null) {
            nf.setFontHeight(f.fontSize);
        }
        if (f.bold != null) {
            nf.setBold(f.bold);
        }
        if (f.italic != null) {
            nf.setItalic(f.italic);
        }
        if (f.strikeout != null) {
            nf.setStrikeout(f.strikeout);
        }
        if (f.underline != null) {
            nf.setUnderline(f.underline);
        }
        if (f.fontColor != null) {
            nf.setColor(color(f.fontColor));
        }
        if (Boolean.TRUE.equals(f.superscript)) {
            nf.setTypeOffset(Font.SS_SUPER);
        } else if (Boolean.TRUE.equals(f.subscript)) {
            nf.setTypeOffset(Font.SS_SUB);
        } else if (Boolean.FALSE.equals(f.superscript) && nf.getTypeOffset() == Font.SS_SUPER
                || Boolean.FALSE.equals(f.subscript) && nf.getTypeOffset() == Font.SS_SUB) {
            nf.setTypeOffset(Font.SS_NONE);
        }
        fontCache.put(key, nf);
        return nf;
    }

    /** "#RRGGBB" → POI 색 */
    private XSSFColor color(String hex) {
        StylesTable styles = wb.getStylesSource();
        return new XSSFColor(CellFormat.rgb(hex), styles.getIndexedColors());
    }

    // ================================================================== 주소

    /** 주소("B3")의 셀 (없으면 만듦) */
    private XSSFCell cell(String address) {
        CellReference r = ref(address);
        return cell(r.getRow(), r.getCol());
    }

    /** (행, 열) 셀 (행·셀이 없으면 만듦) */
    private XSSFCell cell(int row, int col) {
        XSSFRow r = sheet.getRow(row);
        if (r == null) {
            r = sheet.createRow(row);
        }
        XSSFCell c = r.getCell(col);
        if (c == null) {
            c = r.createCell(col);
            // 행·열에 지정된 서식이 있으면 Excel처럼 새 셀에 이어받음
            if (r.isFormatted()) {
                c.setCellStyle(r.getRowStyle());
            } else if (sheet.getColumnStyle(col) != null && sheet.getColumnStyle(col).getIndex() != 0) {
                c.setCellStyle(sheet.getColumnStyle(col));
            }
        }
        return c;
    }

    /** 셀 주소 해석·검사 (Excel 범위 밖이면 IllegalArgumentException) */
    private static CellReference ref(String address) {
        if (address == null) {
            throw new IllegalArgumentException("셀 주소가 없습니다.");
        }
        Matcher m = CELL.matcher(address.trim());
        if (!m.matches()) {
            throw new IllegalArgumentException("셀 주소 형식이 올바르지 않습니다(예: B3): " + address);
        }
        int col = CellReference.convertColStringToIndex(m.group(1));
        int row = Integer.parseInt(m.group(2)) - 1;
        if (col > SpreadsheetVersion.EXCEL2007.getLastColumnIndex()) {
            throw new IllegalArgumentException("열이 Excel 범위(XFD)를 벗어났습니다: " + address);
        }
        checkRow(row);
        return new CellReference(row, col);
    }

    /** "A1:D5" 또는 "B3" (셀 하나) */
    private static CellRangeAddress range(String range) {
        if (range == null) {
            throw new IllegalArgumentException("범위가 없습니다.");
        }
        String[] parts = range.trim().split(":", -1);
        if (parts.length > 2) {
            throw new IllegalArgumentException("범위 형식이 올바르지 않습니다(예: A1:D5): " + range);
        }
        CellReference a = ref(parts[0]);
        CellReference b = parts.length == 2 ? ref(parts[1]) : a;
        CellRangeAddress r = new CellRangeAddress(Math.min(a.getRow(), b.getRow()), Math.max(a.getRow(), b.getRow()),
                Math.min(a.getCol(), b.getCol()), Math.max(a.getCol(), b.getCol()));
        if ((long) r.getNumberOfCells() > MAX_RANGE_CELLS) {
            throw new IllegalArgumentException("한 번에 처리할 수 있는 셀은 " + MAX_RANGE_CELLS + "개까지입니다: " + range);
        }
        return r;
    }

    /** 열 이름("A", "BC") → 열 번호 (0부터) */
    private static int column(String column) {
        if (column == null || !COLUMN.matcher(column.trim()).matches()) {
            throw new IllegalArgumentException("열 이름 형식이 올바르지 않습니다(예: A, BC): " + column);
        }
        int col = CellReference.convertColStringToIndex(column.trim());
        if (col > SpreadsheetVersion.EXCEL2007.getLastColumnIndex()) {
            throw new IllegalArgumentException("열이 Excel 범위(XFD)를 벗어났습니다: " + column);
        }
        return col;
    }

    /** 행 번호 범위 검사 (0부터) */
    private static void checkRow(int row) {
        if (row < 0 || row > SpreadsheetVersion.EXCEL2007.getLastRowIndex()) {
            throw new IllegalArgumentException("행 번호는 1~1048576 사이여야 합니다: " + (row + 1));
        }
    }

    /** 시트 이름 규칙 검사 (1~31자, 금지 문자 없음, 다른 시트와 겹치지 않음) */
    private void checkSheetName(String name) {
        if (name == null || name.trim().isEmpty() || name.length() > 31) {
            throw new IllegalArgumentException("시트 이름은 1~31자여야 합니다.");
        }
        for (char ch : name.toCharArray()) {
            if (INVALID_SHEET_CHARS.indexOf(ch) >= 0) {
                throw new IllegalArgumentException("시트 이름에 다음 문자는 쓸 수 없습니다: " + INVALID_SHEET_CHARS);
            }
        }
        if (name.startsWith("'") || name.endsWith("'")) {
            throw new IllegalArgumentException("시트 이름은 작은따옴표(')로 시작하거나 끝날 수 없습니다.");
        }
        if (wb.getSheetIndex(name) >= 0) {
            throw new IllegalArgumentException("같은 이름의 시트가 이미 있습니다: " + name);
        }
    }

    /** 첫 번째 일반 시트 (차트 시트 제외) */
    private static XSSFSheet firstEditableSheet(XSSFWorkbook wb) {
        for (int i = 0; i < wb.getNumberOfSheets(); i++) {
            if (!(wb.getSheetAt(i) instanceof XSSFChartSheet)) {
                return wb.getSheetAt(i);
            }
        }
        throw new IllegalArgumentException("편집할 수 있는 시트가 없습니다.");
    }
}
