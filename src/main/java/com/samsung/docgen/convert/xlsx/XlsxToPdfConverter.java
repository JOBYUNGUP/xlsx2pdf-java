package com.samsung.docgen.convert.xlsx;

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
import com.samsung.docgen.render.pdf.Canvas;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.render.pdf.DocFonts;
import com.samsung.docgen.render.pdf.FontRegistry;
import com.samsung.docgen.security.OoxmlSanitizer;
import com.samsung.docgen.core.OutputOptions;
import com.samsung.docgen.convert.pdf.PdfFontMapper;
import com.samsung.docgen.core.PdfOutput;
import com.samsung.docgen.core.XlsxSecurityException;

/**
 * xlsx → PDF 변환기 (Java 1.8, Apache POI 4.1.2 + Apache PDFBox 2.0.x, 모두 Apache License 2.0).
 *
 * Excel의 "전체 통합 문서 인쇄"와 같이 숨기지 않은 모든 시트를 인쇄 설정에 따라 쪽으로 나눠 출력합니다.
 * 외부에서 받은 파일은 OoxmlSanitizer로 먼저 검사하며, 쪽 수·셀 수·그림 크기·처리 시간을 제한합니다.
 *
 * 스레드 안전하므로 Spring 싱글톤 빈으로 등록해 사용합니다.
 */
public class XlsxToPdfConverter {

    /** 설정한 기본 글꼴이 서버에 없을 때 차례로 찾아볼 한글 글꼴 */
    private static final List<String> KOREAN_FALLBACKS = Arrays.asList(
            "맑은 고딕", "Malgun Gothic", "나눔고딕", "NanumGothic", "굴림", "Gulim", "돋움", "Dotum", "바탕", "Batang");

    /** 생성 시점의 설정 (이후 바꾸지 않음) */
    private final ConversionOptions options;
    /** 서버 글꼴 목록 (생성자에서 한 번 검색, 모든 변환이 공유) */
    private final FontRegistry fonts;
    /** 동시 변환 수 제한 (공정 모드: 먼저 온 요청부터) */
    private final Semaphore permits;
    /** 실제로 쓰는 기본 글꼴 이름 */
    private final String defaultFamily;
    /** 임시 작업 폴더 (java.io.tmpdir/xlsx2pdf, 변환마다 하위 폴더를 만들고 끝나면 지움) */
    private final Path workRoot;

    /** 기본 설정으로 생성 (서버 글꼴 폴더를 검색하므로 시간이 걸림: 한 번만 만들어 재사용) */
    public XlsxToPdfConverter() throws IOException {
        this(new ConversionOptions());
    }

    /**
     * 지정한 설정으로 생성.
     *
     * @throws IllegalStateException 기본 글꼴도 한글 대체 글꼴도 찾을 수 없을 때 (글꼴 폴더 설정 오류)
     */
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
        // PDF 입력의 넣어지지 않은 글꼴도 설정한 글꼴 폴더에서만 찾게 (PDFBox 기본은 시스템 글꼴 폴더 전체를 훑음)
        PdfFontMapper.install(fonts, family);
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
        return convert(xlsx, pdf, null);
    }

    /**
     * 파일 → 파일, 산출물 보호·생성 이력 적용 ({@link OutputOptions}: 인쇄·복사·수정 금지, 작성자·추적 ID 등).
     * 실패하면 대상 파일을 만들지 않습니다.
     *
     * @param output null이면 보호·이력 없음
     */
    public ConversionReport convert(File xlsx, File pdf, OutputOptions output) throws IOException {
        Path tmp = Files.createTempFile(pdf.getAbsoluteFile().getParentFile().toPath(), "xlsx2pdf", ".tmp");
        try {
            ConversionReport report;
            try (InputStream in = Files.newInputStream(xlsx.toPath());
                 OutputStream out = Files.newOutputStream(tmp)) {
                report = convert(in, out, output);
            }
            Files.move(tmp, pdf.toPath(), StandardCopyOption.REPLACE_EXISTING);
            return report;
        } finally {
            Files.deleteIfExists(tmp);
        }
    }

    /** 스트림 → 스트림 (스트림은 호출한 쪽에서 닫습니다) */
    public ConversionReport convert(InputStream xlsx, OutputStream pdf) throws IOException {
        return convert(xlsx, pdf, null);
    }

    /** 스트림 → 스트림, 산출물 보호·생성 이력 적용 (output이 null이면 없음, 스트림은 호출한 쪽에서 닫습니다) */
    public ConversionReport convert(InputStream xlsx, final OutputStream pdf, final OutputOptions output)
            throws IOException {
        return process(xlsx, new Job() {
            @Override
            public void run(Path clean, ConversionReport report) throws IOException {
                render(clean, pdf, report, output);
            }
        });
    }

    /** 검사를 통과한 xlsx로 하는 작업 */
    public interface Job {
        void run(Path cleanXlsx, ConversionReport report) throws IOException;
    }

    /** 업로드 크기 제한 → 보안 검사 → 동시 실행 제한 안에서 작업 실행 → 임시 파일 정리 (다른 변환기도 공유) */
    public ConversionReport process(InputStream xlsx, Job work) throws IOException {
        return process(xlsx, OoxmlSanitizer.Kind.XLSX, work);
    }

    /** 문서 종류(pptx, docx 등)를 지정해 같은 절차로 실행. Job은 검사를 통과한 파일을 받음 */
    public ConversionReport process(InputStream input, OoxmlSanitizer.Kind kind, Job work) throws IOException {
        Path job = Files.createTempDirectory(workRoot, "job");
        boolean acquired = false;
        try {
            Path upload = job.resolve("upload.bin");
            copyLimited(input, upload, options.getSanitizer().getMaxFileBytes());
            Path clean = job.resolve("clean." + kind.ext);
            OoxmlSanitizer.Report sr = options.getSanitizer().sanitize(upload, clean, kind);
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
    public interface Work {
        void run(Path workDir, ConversionReport report) throws IOException;
    }

    /** 동시 실행 제한·임시 폴더 정리를 xlsx 변환과 같게 적용해 작업 실행 */
    public ConversionReport processOther(Work work) throws IOException {
        Path job = Files.createTempDirectory(workRoot, "job");
        boolean acquired = false;
        try {
            permits.acquire();
            acquired = true;
            ConversionReport report = new ConversionReport(new OoxmlSanitizer.Report());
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

    /** 서버 글꼴 목록 (다른 형식 변환기와 공유) */
    public FontRegistry fontRegistry() {
        return fonts;
    }

    /** 기본 글꼴 이름 (설치 확인을 마친 이름) */
    public String defaultFamily() {
        return defaultFamily;
    }

    /** 설정 */
    public ConversionOptions options() {
        return options;
    }

    /**
     * 변환 1건 동안 쓰는 통합 문서·글꼴·그리기 객체. 닫으면 모두 정리됩니다.
     * doc은 글자 폭 계산과 그리기에 쓰는 PDF 문서입니다(HTML 변환에서는 저장하지 않음).
     */
    public final class Session implements java.io.Closeable {
        /** 읽기 전용으로 연 패키지 (닫을 때 revert: 원본 파일을 고치지 않음) */
        final OPCPackage pkg;
        public final XSSFWorkbook wb;
        public final PDDocument doc;
        final DocFonts docFonts;
        public final Context ctx;
        public final Drawings drawings;

        /** 검사를 마친 파일을 읽기 전용으로 열고 통합 문서·PDF 문서·글꼴·문맥·그림 정보를 준비 (실패하면 모두 닫음) */
        public Session(Path xlsx, ConversionReport report) throws IOException {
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
    public DocFonts newDocFonts(PDDocument doc, ConversionReport report) {
        DocFonts f = new DocFonts(fonts, doc, defaultFamily, options.getFallbackFontFamilies(), report);
        f.setSubstitutes(options.getFontSubstitutes());
        return f;
    }

    /** 열린 자원을 차례로 닫음 (앞의 것이 실패해도 뒤의 것은 닫힘) */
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

    /**
     * 검사를 마친 xlsx → PDF.
     * <ol>
     * <li>1단계: 보이는 시트마다 시트 모델·그림 목록·인쇄 영역을 만들고 쪽 나누기 계산 (전체 쪽 수를 먼저 알아야
     * "&amp;N"(총 쪽 수) 머리글과 쪽 수 제한 검사를 할 수 있음)</li>
     * <li>2단계: 쪽마다 Page.render로 그리기 (차트 시트는 쪽 전체에 차트 하나)</li>
     * </ol>
     * 출력할 쪽이 하나도 없으면 Excel처럼 빈 A4 한 쪽을 만듭니다.
     */
    private void render(Path xlsx, OutputStream out, ConversionReport report, OutputOptions output)
            throws IOException {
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
            PdfOutput.apply(doc, output);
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

    /** 입력을 파일로 복사하되 limit바이트를 넘으면 거부 (거대 업로드 방지) */
    public static void copyLimited(InputStream in, Path target, long limit) throws IOException {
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

    /** 폴더와 그 안의 파일을 모두 지움 (실패는 무시) */
    public static void deleteQuietly(Path dir) {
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
