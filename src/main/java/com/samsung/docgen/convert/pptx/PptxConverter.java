package com.samsung.docgen.convert.pptx;

import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDDocumentInformation;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.render.pdf.DocFonts;
import com.samsung.docgen.render.html.Html;
import com.samsung.docgen.security.OoxmlSanitizer;
import com.samsung.docgen.core.OutputOptions;
import com.samsung.docgen.render.pdf.PdfGraphics2D;
import com.samsung.docgen.core.PdfOutput;
import com.samsung.docgen.render.html.SvgGraphics2D;
import com.samsung.docgen.render.pdf.VectorGraphics2D;
import com.samsung.docgen.core.XlsxSecurityException;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * PowerPoint(pptx) → PDF·HTML 변환기.
 *
 * <ul>
 * <li>슬라이드 하나가 PDF 한 쪽(슬라이드 크기 그대로) 또는 HTML의 SVG 그림 하나가 됩니다.</li>
 * <li>글자는 선택·검색 가능한 글자로, 도형·선·그라데이션은 벡터로 출력합니다.</li>
 * <li>xlsx와 같은 보안 검사를 먼저 거칩니다 (매크로·ActiveX 거부, 포함된 개체·소리·동영상·외부 연결 제거).</li>
 * <li>숨긴 슬라이드, 발표자 메모, 애니메이션·전환 효과는 출력하지 않습니다.</li>
 * </ul>
 *
 * 스레드 안전하므로 싱글톤으로 사용합니다.
 */
public class PptxConverter {

    /** 글꼴 목록·설정·동시 실행 제한을 가진 엑셀 변환기 (pptx 안의 차트도 이 엔진으로 그림) */
    private final XlsxToPdfConverter engine;

    /** 기본 설정으로 생성 (서버 글꼴 폴더를 검색하므로 시간이 걸림: 한 번만 만들어 재사용) */
    public PptxConverter() throws IOException {
        this(new ConversionOptions());
    }

    /** 지정한 설정으로 생성 */
    public PptxConverter(ConversionOptions options) throws IOException {
        this(new XlsxToPdfConverter(options));
    }

    /** 엑셀 변환기와 글꼴·설정·동시 실행 제한을 공유합니다. */
    public PptxConverter(XlsxToPdfConverter shared) {
        if (shared == null) {
            throw new IllegalArgumentException("변환기가 없습니다.");
        }
        this.engine = shared;
    }

    /**
     * 파일 → PDF 파일. 실패하면 대상 파일을 만들지 않습니다.
     *
     * @throws XlsxSecurityException    보안 검사 불통과 (메시지를 사용자에게 보여 줘도 됨)
     * @throws ConversionLimitException 쪽·시간 제한 초과 (메시지를 사용자에게 보여 줘도 됨)
     */
    public ConversionReport toPdf(File pptx, File pdf) throws IOException {
        return toPdf(pptx, pdf, null);
    }

    /**
     * 파일 → PDF 파일, 산출물 보호·생성 이력 적용 ({@link OutputOptions}). 실패하면 대상 파일을 만들지 않습니다.
     *
     * @param output null이면 보호·이력 없음
     */
    public ConversionReport toPdf(File pptx, File pdf, OutputOptions output) throws IOException {
        Path tmp = Files.createTempFile(pdf.getAbsoluteFile().getParentFile().toPath(), "pptx2pdf", ".tmp");
        try {
            ConversionReport report;
            try (InputStream in = Files.newInputStream(pptx.toPath());
                 OutputStream out = Files.newOutputStream(tmp)) {
                report = toPdf(in, out, output);
            }
            Files.move(tmp, pdf.toPath(), StandardCopyOption.REPLACE_EXISTING);
            return report;
        } finally {
            Files.deleteIfExists(tmp);
        }
    }

    /** 스트림 → PDF 스트림 (스트림은 호출한 쪽에서 닫습니다) */
    public ConversionReport toPdf(InputStream pptx, OutputStream pdf) throws IOException {
        return toPdf(pptx, pdf, null);
    }

    /** 스트림 → PDF 스트림, 산출물 보호·생성 이력 적용 (output이 null이면 없음, 스트림은 호출한 쪽에서 닫습니다) */
    public ConversionReport toPdf(InputStream pptx, final OutputStream pdf, final OutputOptions output)
            throws IOException {
        return engine.process(pptx, OoxmlSanitizer.Kind.PPTX, new XlsxToPdfConverter.Job() {
            @Override
            public void run(Path clean, ConversionReport report) throws IOException {
                renderPdf(clean, pdf, report, output);
            }
        });
    }

    /**
     * 파일 → HTML 파일 (UTF-8, 그림을 포함한 파일 하나). 실패하면 대상 파일을 만들지 않습니다.
     *
     * @throws XlsxSecurityException    보안 검사 불통과 (메시지를 사용자에게 보여 줘도 됨)
     * @throws ConversionLimitException 쪽·시간 제한 초과 (메시지를 사용자에게 보여 줘도 됨)
     */
    public ConversionReport toHtml(File pptx, File html) throws IOException {
        Path tmp = Files.createTempFile(html.getAbsoluteFile().getParentFile().toPath(), "pptx2html", ".tmp");
        try {
            ConversionReport report;
            try (InputStream in = Files.newInputStream(pptx.toPath());
                 OutputStream out = Files.newOutputStream(tmp)) {
                report = toHtml(in, out);
            }
            Files.move(tmp, html.toPath(), StandardCopyOption.REPLACE_EXISTING);
            return report;
        } finally {
            Files.deleteIfExists(tmp);
        }
    }

    /**
     * 스트림 → HTML 스트림 (스트림은 호출한 쪽에서 닫습니다).
     * 슬라이드마다 SVG 그림 하나. 글자는 선택·검색할 수 있고, 그림은 문서 안에 포함되며 외부 주소를 읽지 않습니다.
     */
    public ConversionReport toHtml(InputStream pptx, final OutputStream html) throws IOException {
        return engine.process(pptx, OoxmlSanitizer.Kind.PPTX, new XlsxToPdfConverter.Job() {
            @Override
            public void run(Path clean, ConversionReport report) throws IOException {
                renderHtml(clean, html, report);
            }
        });
    }

    /**
     * 슬라이드마다 SVG 하나를 만들어 HTML 한 파일에 이어 붙임.
     * 글꼴·그림은 Resources가 문서 전체에서 한 번만 정의해 재사용 (같은 그림이 여러 슬라이드에 있어도 한 번만 들어감).
     */
    private void renderHtml(Path pptx, OutputStream out, ConversionReport report) throws IOException {
        // 글자 폭 계산(차트 배치)에만 쓰는 PDF 문서
        try (final PDDocument doc = new PDDocument()) {
            final DocFonts fonts = engine.newDocFonts(doc, report);
            try {
                final java.io.Writer w = new java.io.BufferedWriter(
                        new java.io.OutputStreamWriter(new NonClosing(out), java.nio.charset.StandardCharsets.UTF_8));
                String title = engine.options().getDocumentTitle();
                w.write("<!DOCTYPE html>\n<html lang=\"ko\">\n<head>\n<meta charset=\"utf-8\">\n"
                        + "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n"
                        + "<meta name=\"generator\" content=\"xlsx2pdf\">\n<title>");
                w.write(Html.text(title == null ? "프레젠테이션" : title));
                w.write("</title>\n<style>\n"
                        + "body{margin:0;padding:16px 0;background:#e8e8e8}\n"
                        + "svg.slide{display:block;margin:0 auto 16px;max-width:calc(100% - 32px);height:auto;"
                        + "background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.3)}\n"
                        + "svg.slide text{white-space:pre}\n"
                        + "@media print{body{padding:0;background:none}"
                        + "svg.slide{margin:0;max-width:100%;box-shadow:none;break-after:page}}\n"
                        + "</style>\n</head>\n<body>\n");
                final SvgGraphics2D.Resources res = new SvgGraphics2D.Resources();
                final SvgGraphics2D.Sink[] current = new SvgGraphics2D.Sink[1];
                int n = new SlideRenderer(engine, report).render(pptx, new SlideRenderer.Target() {
                    @Override
                    public VectorGraphics2D begin(float width, float height) {
                        current[0] = new SvgGraphics2D.Sink(res, width, height);
                        return new SvgGraphics2D(current[0]);
                    }

                    @Override
                    public void end() throws IOException {
                        w.write(current[0].finish());
                        w.write("\n");
                        current[0] = null;
                    }

                    @Override
                    public PDDocument document() {
                        return doc;
                    }

                    @Override
                    public DocFonts fonts() {
                        return fonts;
                    }
                });
                if (n == 0) {
                    throw new XlsxSecurityException("출력할 슬라이드가 없습니다.");
                }
                w.write("</body>\n</html>\n");
                w.flush();
                report.setPageCount(n);
            } finally {
                fonts.close();
            }
        }
    }

    /** 호출한 쪽의 스트림을 닫지 않게 감쌈 */
    private static final class NonClosing extends java.io.FilterOutputStream {
        NonClosing(OutputStream out) {
            super(out);
        }

        @Override
        public void write(byte[] b, int off, int len) throws IOException {
            out.write(b, off, len);
        }

        @Override
        public void close() throws IOException {
            flush();
        }
    }

    /** 슬라이드마다 PDF 쪽 하나 (쪽 크기 = 슬라이드 크기), PdfGraphics2D로 벡터 그대로 그림 */
    private void renderPdf(Path pptx, OutputStream out, ConversionReport report, final OutputOptions output)
            throws IOException {
        try (final PDDocument doc = new PDDocument()) {
            final DocFonts fonts = engine.newDocFonts(doc, report);
            try {
                final PdfGraphics2D.Resources res = new PdfGraphics2D.Resources();
                final PdfGraphics2D.Sink[] current = new PdfGraphics2D.Sink[1];
                int n = new SlideRenderer(engine, report).render(pptx, new SlideRenderer.Target() {
                    @Override
                    public VectorGraphics2D begin(float width, float height) throws IOException {
                        PDPage page = new PDPage(new PDRectangle(width, height));
                        doc.addPage(page);
                        current[0] = new PdfGraphics2D.Sink(doc, page, fonts, res);
                        return new PdfGraphics2D(current[0]);
                    }

                    @Override
                    public void end() throws IOException {
                        current[0].finish();
                        current[0] = null;
                    }

                    @Override
                    public PDDocument document() {
                        return doc;
                    }

                    @Override
                    public DocFonts fonts() {
                        return fonts;
                    }
                });
                if (n == 0) {
                    throw new XlsxSecurityException("출력할 슬라이드가 없습니다.");
                }
                report.setPageCount(n);
                PDDocumentInformation info = doc.getDocumentInformation();
                info.setProducer("xlsx2pdf");
                String title = engine.options().getDocumentTitle();
                if (title != null) {
                    info.setTitle(title);
                }
                PdfOutput.apply(doc, output);
                doc.save(out);
            } finally {
                fonts.close();
            }
        }
    }
}
