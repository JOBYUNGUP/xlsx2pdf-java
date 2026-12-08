package com.example.export;

import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.FileVisitResult;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.SimpleFileVisitor;
import java.nio.file.StandardCopyOption;
import java.nio.file.attribute.BasicFileAttributes;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Calendar;
import java.util.List;
import java.util.concurrent.Semaphore;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDDocumentInformation;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackageAccess;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFChart;
import org.apache.poi.xssf.usermodel.XSSFChartSheet;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/**
 * xlsx → PDF 변환기 (Java 1.8, Apache POI 4.1.2 + Apache PDFBox 2.0.x, 모두 Apache License 2.0).
 *
 * Excel의 "전체 통합 문서 인쇄"와 같이 숨기지 않은 모든 시트를 인쇄 설정에 따라 쪽으로 나눠 출력합니다.
 * 외부에서 받은 파일은 XlsxSanitizer로 먼저 검사하며, 쪽 수·셀 수·그림 크기·처리 시간을 제한합니다.
 *
 * 스레드 안전하므로 Spring 싱글톤 빈으로 등록해 사용합니다.
 */
public class XlsxToPdfConverter {

    private static final List<String> KOREAN_FALLBACKS = Arrays.asList(
            "맑은 고딕", "Malgun Gothic", "나눔고딕", "NanumGothic", "굴림", "Gulim", "돋움", "Dotum", "바탕", "Batang");

    private final ConversionOptions options;
    private final FontRegistry fonts;
    private final Semaphore permits;
    private final String defaultFamily;
    private final Path workRoot;

    public XlsxToPdfConverter() throws IOException {
        this(new ConversionOptions());
    }

    public XlsxToPdfConverter(ConversionOptions options) throws IOException {
        this.options = options;
        this.fonts = new FontRegistry(options.getFontDirectories());
        String family = options.getDefaultFontFamily();
        if (!fonts.contains(family)) {
            family = null;
            for (String f : KOREAN_FALLBACKS) {
                if (fonts.contains(f)) {
                    family = f;
                    break;
                }
            }
        }
        if (family == null) {
            throw new IllegalStateException("기본 글꼴(" + options.getDefaultFontFamily() + ")을 찾을 수 없습니다. "
                    + "fontDirectories 설정을 확인하세요: " + options.getFontDirectories());
        }
        this.defaultFamily = family;
        this.permits = new Semaphore(Math.max(1, options.getMaxConcurrent()), true);
        this.workRoot = Files.createDirectories(Paths.get(System.getProperty("java.io.tmpdir"), "xlsx2pdf"));
    }

    /** 실제로 사용하는 기본 글꼴 이름 */
    public String getDefaultFontFamily() {
        return defaultFamily;
    }

    /**
     * 파일 → 파일. 실패하면 대상 파일을 만들지 않습니다.
     *
     * @throws XlsxSecurityException    보안 검사 불통과 (메시지를 사용자에게 보여 줘도 됨)
     * @throws ConversionLimitException 쪽·셀·시간 제한 초과 (메시지를 사용자에게 보여 줘도 됨)
     */
    public ConversionReport convert(File xlsx, File pdf) throws IOException {
        Path tmp = Files.createTempFile(pdf.getAbsoluteFile().getParentFile().toPath(), "xlsx2pdf", ".tmp");
        try {
            ConversionReport report;
            try (InputStream in = Files.newInputStream(xlsx.toPath());
                 OutputStream out = Files.newOutputStream(tmp)) {
                report = convert(in, out);
            }
            Files.move(tmp, pdf.toPath(), StandardCopyOption.REPLACE_EXISTING);
            return report;
        } finally {
            Files.deleteIfExists(tmp);
        }
    }

    /** 스트림 → 스트림 (스트림은 호출한 쪽에서 닫습니다) */
    public ConversionReport convert(InputStream xlsx, final OutputStream pdf) throws IOException {
        return process(xlsx, new Job() {
            @Override
            public void run(Path clean, ConversionReport report) throws IOException {
                render(clean, pdf, report);
            }
        });
    }

    /** 검사를 통과한 xlsx로 하는 작업 */
    interface Job {
        void run(Path cleanXlsx, ConversionReport report) throws IOException;
    }

    /** 업로드 크기 제한 → 보안 검사 → 동시 실행 제한 안에서 작업 실행 → 임시 파일 정리 (다른 변환기도 공유) */
    ConversionReport process(InputStream xlsx, Job work) throws IOException {
        return process(xlsx, XlsxSanitizer.Kind.XLSX, work);
    }

    /** 문서 종류(pptx, docx 등)를 지정해 같은 절차로 실행. Job은 검사를 통과한 파일을 받음 */
    ConversionReport process(InputStream input, XlsxSanitizer.Kind kind, Job work) throws IOException {
        Path job = Files.createTempDirectory(workRoot, "job");
        boolean acquired = false;
        try {
            Path upload = job.resolve("upload.bin");
            copyLimited(input, upload, options.getSanitizer().getMaxFileBytes());
            Path clean = job.resolve("clean." + kind.ext);
            XlsxSanitizer.Report sr = options.getSanitizer().sanitize(upload, clean, kind);
            Files.delete(upload);

            permits.acquire();
            acquired = true;
            ConversionReport report = new ConversionReport(sr);
            work.run(clean, report);
            return report;
        } catch (InterruptedException e) {
            Thread.currentThread().interrupt();
            throw new IOException("변환이 중단되었습니다.", e);
        } finally {
            if (acquired) {
                permits.release();
            }
            deleteQuietly(job);
        }
    }

    /** xlsx가 아닌 입력(HTML 등)의 작업: 임시 폴더 하나를 받아 씀 */
    interface Work {
        void run(Path workDir, ConversionReport report) throws IOException;
    }

    /** 동시 실행 제한·임시 폴더 정리를 xlsx 변환과 같게 적용해 작업 실행 */
    ConversionReport processOther(Work work) throws IOException {
        Path job = Files.createTempDirectory(workRoot, "job");
        boolean acquired = false;
        try {
            permits.acquire();
            acquired = true;
            ConversionReport report = new ConversionReport(new XlsxSanitizer.Report());
            work.run(job, report);
            return report;
        } catch (InterruptedException e) {
            Thread.currentThread().interrupt();
            throw new IOException("변환이 중단되었습니다.", e);
        } finally {
            if (acquired) {
                permits.release();
            }
            deleteQuietly(job);
        }
    }

    FontRegistry fontRegistry() {
        return fonts;
    }

    ConversionOptions options() {
        return options;
    }

    /**
     * 변환 1건 동안 쓰는 통합 문서·글꼴·그리기 객체. 닫으면 모두 정리됩니다.
     * doc은 글자 폭 계산과 그리기에 쓰는 PDF 문서입니다(HTML 변환에서는 저장하지 않음).
     */
    final class Session implements java.io.Closeable {
        final OPCPackage pkg;
        final XSSFWorkbook wb;
        final PDDocument doc;
        final DocFonts docFonts;
        final Context ctx;
        final Drawings drawings;

        Session(Path xlsx, ConversionReport report) throws IOException {
            try {
                pkg = OPCPackage.open(xlsx.toFile(), PackageAccess.READ);
            } catch (InvalidFormatException | RuntimeException e) {
                throw new XlsxSecurityException("xlsx 파일을 열 수 없습니다.", e);
            }
            PDDocument d = null;
            DocFonts f = null;
            try {
                try {
                    wb = new XSSFWorkbook(pkg);
                } catch (RuntimeException e) {
                    throw new XlsxSecurityException("xlsx 파일을 읽을 수 없습니다.", e);
                }
                d = new PDDocument();
                f = new DocFonts(fonts, d, defaultFamily, options.getFallbackFontFamilies(), report);
                f.setSubstitutes(options.getFontSubstitutes());
                ctx = new Context(options, report, wb, d, f);
                drawings = new Drawings(ctx);
                doc = d;
                docFonts = f;
            } catch (IOException | RuntimeException e) {
                closeQuietly(d, f, null);
                pkg.revert();
                throw e;
            }
        }

        @Override
        public void close() throws IOException {
            try {
                closeQuietly(doc, docFonts, drawings);
            } finally {
                pkg.revert();
            }
        }
    }

    /** 다른 형식 변환에 쓰는 빈 작업 공간 (통합 문서 없이 글꼴 계산만 필요할 때) */
    DocFonts newDocFonts(PDDocument doc, ConversionReport report) {
        DocFonts f = new DocFonts(fonts, doc, defaultFamily, options.getFallbackFontFamilies(), report);
        f.setSubstitutes(options.getFontSubstitutes());
        return f;
    }

    private static void closeQuietly(PDDocument doc, DocFonts docFonts, Drawings drawings) throws IOException {
        try {
            if (doc != null) {
                doc.close();
            }
        } finally {
            if (docFonts != null) {
                docFonts.close();
            }
            if (drawings != null) {
                drawings.close();
            }
        }
    }

    private void render(Path xlsx, OutputStream out, ConversionReport report) throws IOException {
        Session session = new Session(xlsx, report);
        try {
            XSSFWorkbook wb = session.wb;
            PDDocument doc = session.doc;
            Context ctx = session.ctx;
            Drawings drawings = session.drawings;

            // 1단계: 시트별 쪽 나누기
            List<Object[]> plans = new ArrayList<Object[]>();
            int total = 0;
            for (int i = 0; i < wb.getNumberOfSheets(); i++) {
                if (wb.isSheetHidden(i) || wb.isSheetVeryHidden(i)) {
                    continue;
                }
                XSSFSheet sheet = wb.getSheetAt(i);
                ctx.check();
                if (sheet instanceof XSSFChartSheet) {
                    plans.add(new Object[] {sheet});
                    total++;
                    continue;
                }
                SheetModel model = new SheetModel(sheet, ctx, true);
                List<Drawings.Item> objects = drawings.collect(model);
                List<CellRangeAddress> areas = PrintLayout.areas(model, objects);
                if (areas.isEmpty()) {
                    continue;
                }
                PrintLayout pl = new PrintLayout(model, areas, "ko".equals(options.getLocale().getLanguage()));
                total += pl.pages.size();
                if (total > options.getMaxPages()) {
                    throw new ConversionLimitException("출력할 쪽 수가 제한(" + options.getMaxPages() + "쪽)을 초과합니다.");
                }
                plans.add(new Object[] {sheet, model, objects, pl});
            }

            // 2단계: 그리기
            int pageNo = 0;
            for (Object[] plan : plans) {
                if (plan.length == 1) {
                    chartSheet(ctx, drawings, (XSSFChartSheet) plan[0]);
                    pageNo++;
                    continue;
                }
                SheetModel model = (SheetModel) plan[1];
                @SuppressWarnings("unchecked")
                List<Drawings.Item> objects = (List<Drawings.Item>) plan[2];
                PrintLayout pl = (PrintLayout) plan[3];
                HeaderFooter hf = new HeaderFooter(ctx, model.sheet);
                int sheetTotal = options.isContinuousPageNumbers() ? total : pl.pages.size();
                for (int p = 0; p < pl.pages.size(); p++) {
                    int number = options.isContinuousPageNumbers() ? pageNo + 1 : p + 1;
                    if (pl.firstPageNumber > 0) {
                        number = pl.firstPageNumber + p;
                    }
                    new Page(ctx, model, pl, pl.pages.get(p)).render(hf, objects, drawings, p, number, sheetTotal);
                    pageNo++;
                    ctx.check();
                }
            }
            if (doc.getNumberOfPages() == 0) {
                doc.addPage(new PDPage(PrintLayout.paper(9)));
            }
            report.setPageCount(doc.getNumberOfPages());

            PDDocumentInformation info = doc.getDocumentInformation();
            if (options.getDocumentTitle() != null) {
                info.setTitle(options.getDocumentTitle());
            }
            info.setProducer("xlsx2pdf");
            info.setCreationDate(Calendar.getInstance());
            doc.save(out);
        } finally {
            session.close();
        }
    }

    /** 차트 시트: 쪽 전체에 차트 하나 */
    private void chartSheet(Context ctx, Drawings drawings, XSSFChartSheet sheet) throws IOException {
        PDPage page = new PDPage(new org.apache.pdfbox.pdmodel.common.PDRectangle(841.89f, 595.28f));
        ctx.doc.addPage(page);
        try {
            List<XSSFChart> charts = sheet.createDrawingPatriarch().getCharts();
            if (charts.isEmpty()) {
                return;
            }
            Canvas g = new Canvas(ctx.doc, page);
            try {
                Drawings.Item it = new Drawings.Item();
                it.kind = Drawings.Kind.CHART;
                it.obj = charts.get(0);
                it.x = 0;
                it.y = 0;
                it.w = 841.89f - 72;
                it.h = 595.28f - 72;
                drawings.draw(g, it, 36, 36, 1f);
            } finally {
                g.close();
            }
        } catch (RuntimeException e) {
            ctx.report.warn("차트 시트를 그릴 수 없음: " + sheet.getSheetName());
        }
    }

    static void copyLimited(InputStream in, Path target, long limit) throws IOException {
        byte[] b = new byte[16384];
        long total = 0;
        try (OutputStream out = Files.newOutputStream(target)) {
            int n;
            while ((n = in.read(b)) >= 0) {
                total += n;
                if (total > limit) {
                    throw new XlsxSecurityException("파일 크기가 제한(" + (limit >> 20) + "MB)을 초과합니다.");
                }
                out.write(b, 0, n);
            }
        }
    }

    static void deleteQuietly(Path dir) {
        try {
            Files.walkFileTree(dir, new SimpleFileVisitor<Path>() {
                @Override
                public FileVisitResult visitFile(Path f, BasicFileAttributes a) throws IOException {
                    Files.deleteIfExists(f);
                    return FileVisitResult.CONTINUE;
                }

                @Override
                public FileVisitResult postVisitDirectory(Path d, IOException e) throws IOException {
                    Files.deleteIfExists(d);
                    return FileVisitResult.CONTINUE;
                }
            });
        } catch (IOException ignore) {
            // 임시 폴더 정리 실패는 결과에 영향 없음
        }
    }
}
