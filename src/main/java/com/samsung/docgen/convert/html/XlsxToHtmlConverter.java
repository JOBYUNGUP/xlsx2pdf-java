package com.samsung.docgen.convert.html;

import java.awt.image.BufferedImage;
import java.io.BufferedWriter;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.io.OutputStreamWriter;
import java.io.Reader;
import java.io.Writer;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.ArrayList;
import java.util.Base64;
import java.util.HashMap;
import java.util.Iterator;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import javax.imageio.ImageIO;
import javax.imageio.ImageReader;
import javax.imageio.stream.ImageInputStream;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.pdfbox.rendering.ImageType;
import org.apache.pdfbox.rendering.PDFRenderer;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFChart;
import org.apache.poi.xssf.usermodel.XSSFChartSheet;
import org.apache.poi.xssf.usermodel.XSSFPicture;
import org.apache.poi.xssf.usermodel.XSSFPictureData;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import com.samsung.docgen.render.pdf.Canvas;
import com.samsung.docgen.convert.xlsx.Context;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.convert.xlsx.Drawings;
import com.samsung.docgen.render.html.Html;
import com.samsung.docgen.convert.xlsx.Icons;
import com.samsung.docgen.convert.xlsx.SheetModel;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;
import com.samsung.docgen.convert.xlsx.TextStyle;

/**
 * xlsx → HTML 변환기. Excel 화면에서 보이는 모습(시트 격자)을 HTML 표로 만듭니다.
 *
 * <ul>
 * <li>숨기지 않은 모든 시트를 차례로 출력 (시트가 둘 이상이면 시트 이름 제목 표시)</li>
 * <li>열 너비·행 높이·병합·글꼴·채우기·테두리·맞춤·표시 형식·조건부 서식·표 스타일·하이퍼링크 반영</li>
 * <li>셀 서식은 CSS 클래스로 묶어 크기를 줄임. 그림·도형·차트는 HTML 안에 그림(data URI)으로 포함 (외부 파일 없음)</li>
 * <li>원래 값·수식·표시 형식을 함께 넣어 {@link HtmlToXlsxConverter}로 엑셀을 복원할 수 있음
 * ({@link ConversionOptions#setHtmlRoundTripData(boolean)})</li>
 * <li>숨긴 행·열은 출력하지 않습니다. 인쇄 설정(용지·여백·쪽 나누기·머리글/바닥글·인쇄 영역)은 화면에 보이지 않고
 * 복원용 속성으로만 넣어 엑셀로 되돌릴 때 같은 쪽으로 인쇄되게 합니다.</li>
 * </ul>
 *
 * PDF 변환기와 같은 보안 검사·제한을 적용하며, 스레드 안전하므로 싱글톤으로 사용합니다.
 * PDF 변환기와 함께 쓸 때는 {@link #XlsxToHtmlConverter(XlsxToPdfConverter)}로 글꼴 검색 결과를 공유하세요.
 */
public class XlsxToHtmlConverter {

    private static final Pattern SRC_RECT = Pattern.compile("<a:srcRect\\b([^>]*)/?>");

    /** 글꼴 목록·설정·동시 실행 제한을 가진 엑셀 변환기 (공유 가능) */
    private final XlsxToPdfConverter engine;

    /** 기본 설정으로 생성 (서버 글꼴 폴더를 검색하므로 시간이 걸림: 한 번만 만들어 재사용) */
    public XlsxToHtmlConverter() throws IOException {
        this(new ConversionOptions());
    }

    /** 지정한 설정으로 생성 */
    public XlsxToHtmlConverter(ConversionOptions options) throws IOException {
        this(new XlsxToPdfConverter(options));
    }

    /** PDF 변환기와 글꼴·설정·동시 실행 제한을 공유합니다. */
    public XlsxToHtmlConverter(XlsxToPdfConverter shared) {
        if (shared == null) {
            throw new IllegalArgumentException("변환기가 없습니다.");
        }
        this.engine = shared;
    }

    /** 파일 → 파일. 실패하면 대상 파일을 만들지 않습니다. */
    public ConversionReport convert(File xlsx, File html) throws IOException {
        Path tmp = Files.createTempFile(html.getAbsoluteFile().getParentFile().toPath(), "xlsx2html", ".tmp");
        try {
            ConversionReport report;
            try (InputStream in = Files.newInputStream(xlsx.toPath());
                 OutputStream out = Files.newOutputStream(tmp)) {
                report = convert(in, out);
            }
            Files.move(tmp, html.toPath(), StandardCopyOption.REPLACE_EXISTING);
            return report;
        } finally {
            Files.deleteIfExists(tmp);
        }
    }

    /**
     * 스트림 → 스트림 (UTF-8 HTML, 스트림은 호출한 쪽에서 닫습니다).
     *
     * @throws XlsxSecurityException    보안 검사 불통과 (메시지를 사용자에게 보여 줘도 됨)
     * @throws ConversionLimitException 셀·시간 제한 초과 (메시지를 사용자에게 보여 줘도 됨)
     */
    public ConversionReport convert(InputStream xlsx, final OutputStream html) throws IOException {
        return engine.process(xlsx, new XlsxToPdfConverter.Job() {
            @Override
            public void run(Path clean, ConversionReport report) throws IOException {
                render(clean, html, report);
            }
        });
    }

    // ================================================================== 변환

    /** 시트 하나의 출력 준비물: 모델, 사용 범위, 그림 목록 (차트 시트면 chart) */
    private static final class SheetJob {
        XSSFSheet sheet;
        SheetModel model;
        CellRangeAddress used;
        final List<HtmlSheetWriter.Image> images = new ArrayList<HtmlSheetWriter.Image>();
        boolean chart;
        float chartW;
        float chartH;
    }

    /**
     * 검사를 마친 xlsx → HTML.
     * <ol>
     * <li>1단계: 시트마다 사용 범위와 그림을 모음 (PNG·JPEG·GIF 그림은 그대로, 도형·차트·그 밖의 그림은 PDF로 그린 뒤 PNG로 바꿈)</li>
     * <li>2단계: 표 본문을 임시 파일에 쓰면서 쓰인 CSS 선언을 클래스로 모음 (클래스 목록이 본문을 다 써야 확정되므로)</li>
     * <li>3단계: &lt;head&gt;(CSS)를 쓰고 임시 본문을 이어 붙임</li>
     * </ol>
     */
    private void render(Path xlsx, OutputStream out, ConversionReport report) throws IOException {
        ConversionOptions o = engine.options();
        XlsxToPdfConverter.Session s = engine.new Session(xlsx, report);
        Path bodyFile = null;
        try {
            XSSFWorkbook wb = s.wb;
            Context ctx = s.ctx;
            Rasterizer raster = new Rasterizer(s, o.getHtmlImageScale());

            // 1단계: 시트별 범위와 그림 수집 (도형·차트는 PDF로 그린 뒤 그림으로)
            List<SheetJob> jobs = new ArrayList<SheetJob>();
            for (int i = 0; i < wb.getNumberOfSheets(); i++) {
                if (wb.isSheetHidden(i) || wb.isSheetVeryHidden(i)) {
                    continue;
                }
                ctx.check();
                SheetJob job = new SheetJob();
                job.sheet = wb.getSheetAt(i);
                jobs.add(job);
                if (job.sheet instanceof XSSFChartSheet) {
                    job.chart = true;
                    List<XSSFChart> charts = ((XSSFChartSheet) job.sheet).createDrawingPatriarch().getCharts();
                    if (!charts.isEmpty() && o.isRenderCharts()) {
                        Drawings.Item it = new Drawings.Item();
                        it.kind = Drawings.Kind.CHART;
                        it.obj = charts.get(0);
                        it.w = 841.89f - 72;
                        it.h = 595.28f - 72;
                        job.chartW = it.w;
                        job.chartH = it.h;
                        job.images.add(raster.add(it));
                    }
                    continue;
                }
                job.model = new SheetModel(job.sheet, ctx);
                List<Drawings.Item> items = s.drawings.collect(job.model);
                job.used = job.model.usedRange(items);
                for (Drawings.Item it : items) {
                    if (it.w <= 0.1f && it.h <= 0.1f) {
                        continue;
                    }
                    HtmlSheetWriter.Image im = directPicture(ctx, it);
                    if (im == null) {
                        if ((it.kind == Drawings.Kind.CHART && !o.isRenderCharts())
                                || ((it.kind == Drawings.Kind.SHAPE || it.kind == Drawings.Kind.CONNECTOR)
                                        && !o.isRenderShapes())) {
                            continue;
                        }
                        im = raster.add(it);
                    }
                    job.images.add(im);
                }
            }
            raster.finish(ctx);
            for (SheetJob job : jobs) {
                for (Iterator<HtmlSheetWriter.Image> it = job.images.iterator(); it.hasNext(); ) {
                    if (it.next().src == null) {
                        it.remove();
                    }
                }
            }

            // 2단계: 본문을 임시 파일에 쓰면서 CSS 클래스 수집
            Html.Classes cells = new Html.Classes("c");
            Html.Classes fonts = new Html.Classes("f");
            Html.Classes iconClasses = new Html.Classes("i");
            IconRenderer icons = new IconRenderer();
            StringBuilder tableCss = new StringBuilder();
            bodyFile = Files.createTempFile("xlsx2html", ".body");
            boolean headings = jobs.size() > 1;
            try (Writer body = new BufferedWriter(new OutputStreamWriter(Files.newOutputStream(bodyFile),
                    StandardCharsets.UTF_8))) {
                int t = 0;
                for (SheetJob job : jobs) {
                    StringBuilder sb = new StringBuilder();
                    sb.append("<section class=\"xb\"");
                    if (o.isHtmlRoundTripData()) {
                        sb.append(" data-name=\"");
                        Html.attr(sb, job.sheet.getSheetName());
                        sb.append('"');
                        if (!job.chart) {
                            sheetData(sb, wb, job.sheet);
                        }
                    }
                    sb.append(">\n");
                    if (headings) {
                        sb.append("<h2>");
                        Html.text(sb, job.sheet.getSheetName());
                        sb.append("</h2>\n");
                    }
                    if (job.chart) {
                        if (!job.images.isEmpty()) {
                            HtmlSheetWriter.Image im = job.images.get(0);
                            sb.append("<div class=\"xp\" style=\"width:").append(Html.px(job.chartW)).append(";height:")
                                    .append(Html.px(job.chartH)).append("\"><img src=\"").append(im.src)
                                    .append("\" alt=\"\" style=\"left:0;top:0;width:").append(Html.px(job.chartW))
                                    .append(";height:").append(Html.px(job.chartH)).append("\"></div>\n");
                        }
                    } else {
                        String tc = "t" + Integer.toString(t++, 36);
                        boolean grid = o.getHtmlGridlines() != null ? o.getHtmlGridlines() : job.sheet.isDisplayGridlines();
                        float defaultRow = defaultRowPx(job);
                        HtmlSheetWriter w = new HtmlSheetWriter(ctx, job.model, cells, fonts, iconClasses, icons,
                                o.isHtmlRoundTripData());
                        float[] size = w.write(sb, grid ? tc : tc + " ng", job.used, job.images, defaultRow);
                        if (size != null) {
                            tableCss.append(".").append(tc).append(" tr{height:").append(Html.num(defaultRow))
                                    .append("px}\n");
                        }
                    }
                    sb.append("</section>\n");
                    body.write(sb.toString());
                    ctx.check();
                }
            }

            // 3단계: 머리말(CSS) + 본문
            Writer w = new BufferedWriter(new OutputStreamWriter(out, StandardCharsets.UTF_8));
            head(w, ctx, o, jobs, cells, fonts, iconClasses, tableCss);
            try (Reader r = Files.newBufferedReader(bodyFile, StandardCharsets.UTF_8)) {
                char[] buf = new char[16384];
                int n;
                while ((n = r.read(buf)) > 0) {
                    w.write(buf, 0, n);
                }
            }
            w.write("</body>\n</html>\n");
            w.flush();
            report.setPageCount(jobs.size());
        } finally {
            try {
                s.close();
            } finally {
                if (bodyFile != null) {
                    Files.deleteIfExists(bodyFile);
                }
            }
        }
    }

    /**
     * 화면에 보이지 않는 시트 설정 (HTML → 엑셀 복원용): 인쇄 설정 XML, 인쇄 영역·제목, 열 정의, 시트 서식
     */
    private static void sheetData(StringBuilder sb, XSSFWorkbook wb, XSSFSheet sheet) {
        org.openxmlformats.schemas.spreadsheetml.x2006.main.CTWorksheet ws = sheet.getCTWorksheet();
        try {
            if (ws.isSetPageSetup()) {
                org.openxmlformats.schemas.spreadsheetml.x2006.main.CTPageSetup ps =
                        (org.openxmlformats.schemas.spreadsheetml.x2006.main.CTPageSetup) ws.getPageSetup().copy();
                if (ps.isSetId()) {
                    ps.unsetId();   // 프린터 설정 파일 연결은 가져가지 않음
                }
                xmlAttr(sb, "data-ps", ps.xmlText());
            }
            if (ws.isSetPageMargins()) {
                xmlAttr(sb, "data-pm", ws.getPageMargins().xmlText());
            }
            if (ws.isSetPrintOptions()) {
                xmlAttr(sb, "data-po", ws.getPrintOptions().xmlText());
            }
            if (ws.isSetHeaderFooter()) {
                xmlAttr(sb, "data-hf", ws.getHeaderFooter().xmlText());
            }
            if (ws.isSetRowBreaks()) {
                xmlAttr(sb, "data-rb", ws.getRowBreaks().xmlText());
            }
            if (ws.isSetColBreaks()) {
                xmlAttr(sb, "data-cb", ws.getColBreaks().xmlText());
            }
            if (ws.isSetSheetFormatPr()) {
                xmlAttr(sb, "data-sf", ws.getSheetFormatPr().xmlText());
            }
            if (ws.isSetSheetPr() && ws.getSheetPr().isSetPageSetUpPr() && ws.getSheetPr().getPageSetUpPr().getFitToPage()) {
                sb.append(" data-fit=\"1\"");
            }
            int idx = wb.getSheetIndex(sheet);
            String area = wb.getPrintArea(idx);
            if (area != null && area.indexOf('!') >= 0) {
                xmlAttr(sb, "data-pa", area.substring(area.lastIndexOf('!') + 1));
            }
            CellRangeAddress rr = sheet.getRepeatingRows();
            if (rr != null) {
                xmlAttr(sb, "data-tr", rr.getFirstRow() + ":" + rr.getLastRow());
            }
            CellRangeAddress rc = sheet.getRepeatingColumns();
            if (rc != null) {
                xmlAttr(sb, "data-tc", rc.getFirstColumn() + ":" + rc.getLastColumn());
            }
            StringBuilder cols = new StringBuilder();
            for (org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCols cs : ws.getColsArray()) {
                for (org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCol c : cs.getColArray()) {
                    if (!c.isSetWidth() && !c.getHidden()) {
                        continue;
                    }
                    if (cols.length() > 0) {
                        cols.append(';');
                    }
                    cols.append(c.getMin()).append('-').append(c.getMax()).append(':')
                            .append(c.isSetWidth() ? Html.raw(c.getWidth()) : "").append(c.getHidden() ? ":h" : "");
                }
            }
            if (cols.length() > 0) {
                xmlAttr(sb, "data-cols", cols.toString());
            }
        } catch (RuntimeException e) {
            // 읽을 수 없는 설정은 넣지 않음 (화면 모양과 무관)
        }
    }

    /** 속성 하나 출력 (값 이스케이프) */
    private static void xmlAttr(StringBuilder sb, String name, String value) {
        sb.append(' ').append(name).append("=\"");
        Html.attr(sb, value);
        sb.append('"');
    }

    /** 가장 많이 쓰인 행 높이 (px) → 표 기본 행 높이 */
    private static float defaultRowPx(SheetJob job) {
        if (job.used == null) {
            return 20;
        }
        Map<Float, Integer> count = new HashMap<Float, Integer>();
        float best = 20;
        int bestN = -1;
        for (int r = job.used.getFirstRow(); r <= job.used.getLastRow(); r++) {
            float h = job.model.rowHeight(r);
            if (h <= 0) {
                continue;
            }
            float px = Math.round(h / 0.75f * 100) / 100f;
            int n = count.containsKey(px) ? count.get(px) + 1 : 1;
            count.put(px, n);
            if (n > bestN) {
                bestN = n;
                best = px;
            }
        }
        return best;
    }

    /** 문서 머리: 제목, 기본 글꼴, 표 CSS, 셀·글꼴·아이콘 클래스, 인쇄용 CSS */
    private void head(Writer w, Context ctx, ConversionOptions o, List<SheetJob> jobs, Html.Classes cells,
            Html.Classes fonts, Html.Classes icons, StringBuilder tableCss) throws IOException {
        TextStyle base = ctx.defaultFont;
        String title = o.getDocumentTitle() != null ? o.getDocumentTitle()
                : jobs.isEmpty() ? "" : jobs.get(0).sheet.getSheetName();
        w.write("<!DOCTYPE html>\n<html lang=\"");
        w.write(Html.attr(o.getLocale().getLanguage().isEmpty() ? "ko" : o.getLocale().getLanguage()));
        w.write("\">\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width\">\n");
        w.write("<meta name=\"generator\" content=\"xlsx2html\">\n");
        if (o.isHtmlRoundTripData()) {
            w.write("<meta name=\"xlsx-font\" content=\"");
            w.write(Html.attr((base.family == null ? "" : base.family) + ";" + Html.num(base.size)));
            w.write("\">\n");
        }
        w.write("<title>");
        w.write(Html.text(title));
        w.write("</title>\n<style>\n");
        float ratio = ctx.layout.cellLineHeight(base, false) / base.size;
        String color = Html.color(base.color == null ? java.awt.Color.BLACK : base.color);
        w.write(":root{--g:#d4d4d4}\n");
        w.write("body{margin:8px;background:#fff}\n");
        w.write(".xb{margin:0 0 24px}\n");
        w.write(".xb>h2{font:bold 13px/1.4 \"맑은 고딕\",\"Malgun Gothic\",sans-serif;margin:0 0 6px;color:#333}\n");
        w.write(".xp{position:relative}\n");
        w.write(".xp>img{position:absolute;max-width:none}\n");
        w.write(".xs{border-collapse:separate;border-spacing:0;table-layout:fixed;font-family:");
        w.write(Html.fontFamily(base.family));
        w.write(";font-size:" + Html.num(base.size) + "pt;color:" + color + ";line-height:" + Html.num(ratio)
                + ";-webkit-print-color-adjust:exact;print-color-adjust:exact}\n");
        w.write(".xs td{padding:0 2px;overflow:hidden;white-space:pre;vertical-align:bottom;box-sizing:border-box;"
                + "border-right:1px solid var(--g);border-bottom:1px solid var(--g)}\n");
        w.write(".xs td.xv{overflow:visible}\n");
        w.write(".xs .xo{overflow:hidden}\n");
        w.write(".xs .xc{overflow:hidden;display:flex;flex-direction:column}\n");
        w.write(".xs .xf{display:flex;white-space:pre}.xs .xff{flex:1;overflow:hidden;text-align:left}\n");
        w.write(".xs .xh{visibility:hidden}\n");
        w.write(".xs .xd{display:flex;justify-content:space-between;white-space:pre}.xs .xd1{justify-content:center}\n");
        w.write(".xs .xr{position:relative;overflow:hidden}.xs .xr>div{position:absolute;white-space:pre}\n");
        w.write(".xs a{color:inherit;text-decoration:inherit}\n");
        w.write(".xs i{float:left;margin-right:2px;background:center/contain no-repeat}\n");
        w.write(".ng{--g:transparent}\n");
        w.write(tableCss.toString());
        cells.write(w, ".xs ");
        fonts.write(w, ".xs ");
        icons.write(w, ".xs ");
        w.write("</style>\n</head>\n<body>\n");
    }

    // ================================================================== 그림

    /** 자르기·회전·뒤집기가 없는 PNG/JPEG/GIF는 원본 그대로 */
    private static HtmlSheetWriter.Image directPicture(Context ctx, Drawings.Item it) {
        if (it.kind != Drawings.Kind.PICTURE || it.rotation != 0 || it.flipH || it.flipV) {
            return null;
        }
        if (it.xml != null) {
            Matcher m = SRC_RECT.matcher(it.xml);
            if (m.find() && m.group(1).matches(".*\\b[ltrb]=\"-?[1-9].*")) {
                return null;
            }
        }
        XSSFPictureData pd;
        try {
            pd = ((XSSFPicture) it.obj).getPictureData();
        } catch (RuntimeException e) {
            return null;
        }
        if (pd == null) {
            return null;
        }
        String ext = pd.suggestFileExtension() == null ? "" : pd.suggestFileExtension().toLowerCase(Locale.ROOT);
        String mime = ext.equals("png") ? "image/png" : ext.equals("jpeg") || ext.equals("jpg") ? "image/jpeg"
                : ext.equals("gif") ? "image/gif" : null;
        if (mime == null) {
            return null;
        }
        byte[] data = pd.getData();
        long pixels = pixels(data);
        if (pixels <= 0 || pixels > ctx.options.getMaxImagePixels()) {
            return null;   // 그리기 경로에서 축소·제한 처리
        }
        if (++ctx.imageCount > ctx.options.getMaxImages()) {
            ctx.report.warn("그림 수가 제한(" + ctx.options.getMaxImages() + "개)을 넘어 일부 그림을 생략함");
            HtmlSheetWriter.Image skip = new HtmlSheetWriter.Image();
            return skip;   // src 없음 → 출력 안 함
        }
        HtmlSheetWriter.Image im = new HtmlSheetWriter.Image();
        im.x = it.x;
        im.y = it.y;
        im.w = it.w;
        im.h = it.h;
        im.src = "data:" + mime + ";base64," + Base64.getEncoder().encodeToString(data);
        return im;
    }

    /** 그림의 화소 수 (헤더만 읽음, 읽을 수 없으면 -1: 화소 수 제한 검사용) */
    private static long pixels(byte[] data) {
        try (ImageInputStream in = ImageIO.createImageInputStream(new ByteArrayInputStream(data))) {
            Iterator<ImageReader> it = ImageIO.getImageReaders(in);
            if (!it.hasNext()) {
                return -1;
            }
            ImageReader r = it.next();
            try {
                r.setInput(in, true, true);
                return (long) r.getWidth(0) * r.getHeight(0);
            } finally {
                r.dispose();
            }
        } catch (IOException | RuntimeException e) {
            return -1;
        }
    }

    /** 도형·차트·특수 그림: 세션 PDF 문서에 한 쪽씩 그린 뒤 저장·렌더링해 PNG로 */
    private static final class Rasterizer {
        private final XlsxToPdfConverter.Session s;
        private final float scale;
        private final List<HtmlSheetWriter.Image> images = new ArrayList<HtmlSheetWriter.Image>();

        /** @param scale HTML 그림 배율 (선명도, 1~4) */
        Rasterizer(XlsxToPdfConverter.Session s, float scale) {
            this.s = s;
            this.scale = scale;
        }

        /** 개체를 회전을 포함한 크기의 쪽에 그리고 그림 자리를 예약 (PNG는 finish에서 한꺼번에 만듦) */
        HtmlSheetWriter.Image add(Drawings.Item it) throws IOException {
            double a = Math.toRadians(it.rotation);
            float bw = (float) (Math.abs(it.w * Math.cos(a)) + Math.abs(it.h * Math.sin(a)));
            float bh = (float) (Math.abs(it.w * Math.sin(a)) + Math.abs(it.h * Math.cos(a)));
            float margin = 2;
            PDPage page = new PDPage(new PDRectangle(bw + 2 * margin, bh + 2 * margin));
            s.doc.addPage(page);
            Canvas g = new Canvas(s.doc, page);
            try {
                s.drawings.draw(g, it, (bw - it.w) / 2 + margin, (bh - it.h) / 2 + margin, 1f);
            } finally {
                g.close();
            }
            HtmlSheetWriter.Image im = new HtmlSheetWriter.Image();
            im.x = it.x - (bw - it.w) / 2 - margin;
            im.y = it.y - (bh - it.h) / 2 - margin;
            im.w = bw + 2 * margin;
            im.h = bh + 2 * margin;
            images.add(im);
            return im;
        }

        /** 모은 쪽들을 저장해 한 번에 PNG로 렌더링하고 각 그림 자리에 data URI로 채움 */
        void finish(Context ctx) throws IOException {
            if (images.isEmpty()) {
                return;
            }
            ByteArrayOutputStream bos = new ByteArrayOutputStream();
            s.doc.save(bos);
            try (PDDocument d = PDDocument.load(bos.toByteArray())) {
                PDFRenderer r = new PDFRenderer(d);
                for (int i = 0; i < images.size(); i++) {
                    ctx.check();
                    HtmlSheetWriter.Image im = images.get(i);
                    float f = scale / 0.75f;   // pt → 화면 px × 배율
                    double pixels = (double) im.w * f * im.h * f;
                    if (pixels > ctx.options.getMaxImagePixels()) {
                        f *= (float) Math.sqrt(ctx.options.getMaxImagePixels() / pixels);
                    }
                    try {
                        BufferedImage bi = r.renderImage(i, f, ImageType.ARGB);
                        ByteArrayOutputStream png = new ByteArrayOutputStream();
                        ImageIO.write(bi, "png", png);
                        im.src = "data:image/png;base64," + Base64.getEncoder().encodeToString(png.toByteArray());
                    } catch (IOException | RuntimeException e) {
                        ctx.report.warn("그림/도형/차트를 HTML 그림으로 만들 수 없음: " + e.getClass().getSimpleName());
                    }
                }
            }
        }
    }

    /** 조건부 서식 아이콘 → PNG data URI (글꼴을 쓰지 않으므로 별도 문서에서 그림) */
    private static final class IconRenderer implements HtmlSheetWriter.IconSource {
        private final Map<String, String> cache = new HashMap<String, String>();

        /** 아이콘 PNG data URI (집합·번호·크기별 캐시) */
        @Override
        public String dataUri(String set, int index, float sizePx) {
            String key = set + "|" + index + "|" + Math.round(sizePx * 4);
            if (cache.containsKey(key)) {
                return cache.get(key);
            }
            String uri = null;
            float size = sizePx * 0.75f;
            try (PDDocument d = new PDDocument()) {
                PDPage page = new PDPage(new PDRectangle(size, size));
                d.addPage(page);
                Canvas g = new Canvas(d, page);
                try {
                    Icons.draw(g, set, index, 0, 0, size);
                } finally {
                    g.close();
                }
                BufferedImage bi = new PDFRenderer(d).renderImage(0, 4f / 0.75f, ImageType.ARGB);
                ByteArrayOutputStream png = new ByteArrayOutputStream();
                ImageIO.write(bi, "png", png);
                uri = "data:image/png;base64," + Base64.getEncoder().encodeToString(png.toByteArray());
            } catch (IOException | RuntimeException e) {
                uri = null;
            }
            cache.put(key, uri);
            return uri;
        }
    }
}
