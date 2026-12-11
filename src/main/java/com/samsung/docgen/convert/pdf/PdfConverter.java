package com.samsung.docgen.convert.pdf;

import java.awt.image.BufferedImage;
import java.io.BufferedWriter;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.io.OutputStreamWriter;
import java.io.Writer;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.Base64;
import java.util.List;

import javax.imageio.ImageIO;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.pdfbox.pdmodel.interactive.annotation.PDAnnotationWidget;
import org.apache.pdfbox.pdmodel.interactive.form.PDAcroForm;
import org.apache.pdfbox.pdmodel.interactive.form.PDField;
import org.apache.pdfbox.rendering.ImageType;
import org.apache.pdfbox.rendering.PDFRenderer;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.template.FieldLocator;
import com.samsung.docgen.render.html.Html;
import com.samsung.docgen.template.pdf.PdfFields;
import com.samsung.docgen.security.PdfSanitizer;
import com.samsung.docgen.core.XlsxSecurityException;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * PDF → HTML (첨부한 PDF를 화면에 보여 주고, 사용자가 위치를 골라 좌표 기준정보로 저장할 수 있게).
 *
 * <p>쪽마다:
 * <ul>
 * <li>쪽을 그린 그림(PNG, 기본 2배 해상도: ConversionOptions.htmlImageScale)을 깔고</li>
 * <li>그 위에 같은 위치의 투명 글자(선택·검색용)를 올립니다. 글자 조각마다 data-loc="pdf:page[n]/rect(x,y,w,h)"</li>
 * <li>양식 필드는 점선 상자로 표시하고 data-loc="pdf:field(이름)"</li>
 * <li>쪽 요소(div.pg)에는 data-page(쪽 번호), data-w·data-h(쪽 크기 pt). 크기를 pt 단위 CSS로 지정하므로,
 * 응용 화면에서 끌어 고른 사각형의 화면 좌표를 쪽 요소 크기에 대한 비율로 pt로 바꾸면 FieldLocator.pdfRect가 됩니다.</li>
 * </ul>
 * 입력은 PDF 보안 검사(PdfSanitizer)를 거칩니다. 넣어지지 않은 글꼴은 설정한 글꼴 폴더에서만 찾습니다. 스레드 안전합니다.
 */
public final class PdfConverter {

    private final XlsxToPdfConverter engine;

    /** @param shared 애플리케이션에서 하나만 만들어 쓰는 변환기 (설정·제한·동시 실행 수를 공유) */
    public PdfConverter(XlsxToPdfConverter shared) {
        if (shared == null) {
            throw new IllegalArgumentException("변환기가 없습니다.");
        }
        this.engine = shared;
    }

    /**
     * 파일 → HTML 파일 (UTF-8, 그림을 포함한 파일 하나). 실패하면 대상 파일을 만들지 않습니다.
     *
     * @throws XlsxSecurityException    보안 검사 불통과 (메시지를 사용자에게 보여 줘도 됨)
     * @throws ConversionLimitException 쪽·시간 제한 초과 (메시지를 사용자에게 보여 줘도 됨)
     */
    public ConversionReport toHtml(File pdf, File html) throws IOException {
        Path tmp = Files.createTempFile(html.getAbsoluteFile().getParentFile().toPath(), "pdf2html", ".tmp");
        try {
            ConversionReport report;
            try (InputStream in = Files.newInputStream(pdf.toPath());
                 OutputStream out = Files.newOutputStream(tmp)) {
                report = toHtml(in, out);
            }
            Files.move(tmp, html.toPath(), StandardCopyOption.REPLACE_EXISTING);
            return report;
        } finally {
            Files.deleteIfExists(tmp);
        }
    }

    /** 스트림 → HTML 스트림 (스트림은 호출한 쪽에서 닫습니다) */
    public ConversionReport toHtml(InputStream pdf, final OutputStream html) throws IOException {
        return PdfSanitizer.process(engine, pdf, false, new PdfSanitizer.Job() {
            @Override
            public void run(PDDocument doc, ConversionReport report) throws IOException {
                render(doc, html, report);
            }
        });
    }

    /** 쪽마다 그림 + 투명 글자 + 양식 필드 상자 */
    private void render(PDDocument doc, OutputStream out, ConversionReport report) throws IOException {
        ConversionOptions o = engine.options();
        long deadline = System.currentTimeMillis() + o.getTimeoutSeconds() * 1000L;
        boolean locs = o.isHtmlFieldLocators();
        Writer w = new BufferedWriter(new OutputStreamWriter(out, StandardCharsets.UTF_8));
        w.write("<!DOCTYPE html>\n<html lang=\"ko\"><head><meta charset=\"utf-8\">");
        w.write("<meta name=\"generator\" content=\"pdf2html\"><title>");
        StringBuilder sb = new StringBuilder();
        Html.text(sb, o.getDocumentTitle() != null ? o.getDocumentTitle() : "PDF");
        w.write(sb.toString());
        w.write("</title><style>body{margin:0;background:#e9e9e9}"
                + ".pg{position:relative;margin:12px auto;background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.3);overflow:hidden}"
                + ".pg>img{position:absolute;left:0;top:0;width:100%;height:100%;user-select:none}"
                + ".tx{position:absolute;color:transparent;white-space:pre;line-height:1;overflow:hidden}"
                + ".tx::selection{background:rgba(0,120,215,.3)}"
                + ".fd{position:absolute;outline:1px dashed #0078d4;background:rgba(0,120,215,.06)}"
                + "@media print{body{background:none}.pg{margin:0;box-shadow:none;page-break-after:always}}"
                + "</style></head><body>\n");
        PDFRenderer renderer = new PDFRenderer(doc);
        float scale = Math.max(1f, Math.min(4f, o.getHtmlImageScale()));
        int n = doc.getNumberOfPages();
        for (int i = 0; i < n; i++) {
            if (System.currentTimeMillis() > deadline) {
                throw new ConversionLimitException("변환 시간이 제한(" + o.getTimeoutSeconds() + "초)을 초과했습니다.");
            }
            PDPage page = doc.getPage(i);
            PDRectangle cb = page.getCropBox();
            boolean turned = page.getRotation() % 180 != 0;
            float pw = turned ? cb.getHeight() : cb.getWidth();
            float ph = turned ? cb.getWidth() : cb.getHeight();
            if (!(pw > 0 && ph > 0 && pw <= 14400 && ph <= 14400)) {
                throw new XlsxSecurityException("쪽 크기가 올바르지 않습니다.");
            }
            float k = scale;
            double px = pw * ph * k * k;
            if (px > o.getMaxImagePixels()) {
                k = (float) Math.sqrt(o.getMaxImagePixels() / (double) (pw * ph));
            }
            BufferedImage img = renderer.renderImage(i, k, ImageType.RGB);
            ByteArrayOutputStream png = new ByteArrayOutputStream();
            ImageIO.write(img, "png", png);

            sb.setLength(0);
            sb.append("<div class=\"pg\" data-page=\"").append(i + 1).append("\" data-w=\"").append(Html.num(pw))
                    .append("\" data-h=\"").append(Html.num(ph)).append("\" style=\"width:").append(Html.num(pw))
                    .append("pt;height:").append(Html.num(ph)).append("pt\">");
            sb.append("<img alt=\"\" src=\"data:image/png;base64,");
            w.write(sb.toString());
            w.write(Base64.getEncoder().encodeToString(png.toByteArray()));
            w.write("\">");
            png = null;

            sb.setLength(0);
            List<PdfFields.Piece> pieces = PdfFields.pieces(doc, i);
            for (PdfFields.Piece p : pieces) {
                sb.append("<span class=\"tx\"");
                if (locs) {
                    sb.append(" data-loc=\"");
                    Html.attr(sb, FieldLocator.pdfRect(i + 1, p.x, p.top, p.width, p.height).toString());
                    sb.append('"');
                }
                sb.append(" style=\"left:").append(Html.num(p.x)).append("pt;top:").append(Html.num(p.top))
                        .append("pt;width:").append(Html.num(p.width)).append("pt;height:").append(Html.num(p.height))
                        .append("pt;font-size:").append(Html.num(p.height * 0.8f)).append("pt\">");
                Html.text(sb, p.text);
                sb.append("</span>");
                if (sb.length() > 1 << 16) {
                    w.write(sb.toString());
                    sb.setLength(0);
                }
            }
            if (locs) {
                fields(doc, page, i, cb, sb);
            }
            sb.append("</div>\n");
            w.write(sb.toString());
        }
        w.write("</body></html>\n");
        w.flush();
        report.setPageCount(n);
    }

    /** 이 쪽에 있는 양식 필드 위젯 상자 (회전하지 않은 쪽만) */
    private static void fields(PDDocument doc, PDPage page, int index, PDRectangle cb, StringBuilder sb)
            throws IOException {
        PDAcroForm form = doc.getDocumentCatalog().getAcroForm();
        if (form == null || page.getRotation() % 360 != 0) {
            return;
        }
        int count = 0;
        for (PDField f : form.getFieldTree()) {
            if (++count > 10000) {
                break;
            }
            for (PDAnnotationWidget wd : f.getWidgets()) {
                if (!onPage(page, wd)) {
                    continue;
                }
                PDRectangle r = wd.getRectangle();
                if (r == null || f.getFullyQualifiedName() == null) {
                    continue;
                }
                float x = r.getLowerLeftX() - cb.getLowerLeftX();
                float top = cb.getUpperRightY() - r.getUpperRightY();
                String loc;
                try {
                    loc = FieldLocator.pdfField(f.getFullyQualifiedName()).toString();
                } catch (IllegalArgumentException e) {
                    continue;
                }
                sb.append("<div class=\"fd\" data-loc=\"");
                Html.attr(sb, loc);
                sb.append("\" title=\"");
                Html.attr(sb, f.getFullyQualifiedName());
                sb.append("\" style=\"left:").append(Html.num(x)).append("pt;top:").append(Html.num(top))
                        .append("pt;width:").append(Html.num(r.getWidth())).append("pt;height:")
                        .append(Html.num(r.getHeight())).append("pt\"></div>");
            }
        }
    }

    /** 위젯이 이 쪽의 것인지 (/P가 없으면 쪽의 주석 목록에서 찾음) */
    private static boolean onPage(PDPage page, PDAnnotationWidget wd) throws IOException {
        if (wd.getPage() != null) {
            return wd.getPage().getCOSObject() == page.getCOSObject();
        }
        for (org.apache.pdfbox.pdmodel.interactive.annotation.PDAnnotation a : page.getAnnotations()) {
            if (a.getCOSObject() == wd.getCOSObject()) {
                return true;
            }
        }
        return false;
    }
}
