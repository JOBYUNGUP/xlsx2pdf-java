package com.samsung.docgen;

import java.awt.Color;
import java.awt.Graphics2D;
import java.awt.geom.Rectangle2D;
import java.awt.image.BufferedImage;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

import javax.imageio.ImageIO;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.sl.usermodel.PictureData;
import org.apache.poi.sl.usermodel.ShapeType;
import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFAutoShape;
import org.apache.poi.xslf.usermodel.XSLFPictureData;
import org.apache.poi.xslf.usermodel.XSLFPictureShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTable;
import org.apache.poi.xslf.usermodel.XSLFTableRow;
import org.apache.poi.xslf.usermodel.XSLFTextBox;
import org.apache.poi.xslf.usermodel.XSLFTextRun;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.convert.pptx.PptxConverter;
import com.samsung.docgen.core.XlsxSecurityException;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * PowerPoint 변환 확인 (SampleRunner에서 호출).
 *
 * <ul>
 * <li>자동 생성 pptx와 samples 폴더의 pptx: PDF·HTML 변환 성공, 슬라이드 수(숨긴 슬라이드 제외)·글자 확인</li>
 * <li>보안 샘플: 매크로·ActiveX·XXE·zip slip·zip bomb는 거부, 포함된 개체·소리·외부 그림·위험한 링크는 제거</li>
 * <li>제한: 쪽 수 제한 초과는 ConversionLimitException</li>
 * </ul>
 */
final class PptxCheck {

    private static final String SLIDE_RELS = "ppt/slides/_rels/slide1.xml.rels";

    private final List<String> failures = new ArrayList<String>();
    private int passed;
    private final XlsxToPdfConverter converter;
    private final PptxConverter pptx;
    private final File dir;

    private PptxCheck(XlsxToPdfConverter converter, File outDir) {
        this.converter = converter;
        this.pptx = new PptxConverter(converter);
        this.dir = new File(outDir, "pptx");
        dir.mkdirs();
    }

    int passed() {
        return passed;
    }

    List<String> failures() {
        return failures;
    }

    /** 샘플 pptx를 PDF·HTML로 변환해 확인하고 결과를 돌려줌 */
    static PptxCheck run(File[] samples, XlsxToPdfConverter converter, File outDir) throws Exception {
        PptxCheck c = new PptxCheck(converter, outDir);
        File gen = new File(c.dir, "generated");
        gen.mkdirs();
        File basic = new File(gen, "basic.pptx");
        writeBasic(basic);
        c.convert(basic, 3, new String[] {"제목 슬라이드", "Hello", "표 내용"});
        for (File f : samples) {
            c.convert(f, -1, new String[0]);
        }
        for (File f : securitySamples(basic, gen)) {
            c.blocked(f);
        }
        for (File f : neutralizedSamples(basic, gen)) {
            c.neutralized(f);
        }
        c.pageLimit(basic);
        System.out.println("PPTX 확인: 통과 " + c.passed + "건, 실패 " + c.failures.size() + "건");
        return c;
    }

    // ---------------------------------------------------------------- 판정

    /** PDF·HTML 모두 변환되고, 쪽 수와 글자가 맞는지 */
    private void convert(File f, int slides, String[] texts) {
        String name = f.getName();
        File pdf = new File(dir, base(f) + ".pdf");
        File html = new File(dir, base(f) + ".html");
        try {
            long t = System.currentTimeMillis();
            ConversionReport r = pptx.toPdf(f, pdf);
            long pdfMs = System.currentTimeMillis() - t;
            t = System.currentTimeMillis();
            ConversionReport h = pptx.toHtml(f, html);
            long htmlMs = System.currentTimeMillis() - t;
            List<String> problems = new ArrayList<String>();
            if (slides >= 0 && r.getPageCount() != slides) {
                problems.add("PDF 쪽 수 " + r.getPageCount() + " (예상 " + slides + ")");
            }
            if (h.getPageCount() != r.getPageCount()) {
                problems.add("HTML 슬라이드 수 " + h.getPageCount() + " ≠ PDF " + r.getPageCount());
            }
            String pdfText;
            try (PDDocument d = PDDocument.load(pdf)) {
                if (d.getNumberOfPages() != r.getPageCount()) {
                    problems.add("PDF 실제 쪽 수 " + d.getNumberOfPages());
                }
                pdfText = new PDFTextStripper().getText(d);
            }
            String doc = new String(Files.readAllBytes(html.toPath()), StandardCharsets.UTF_8);
            int svgs = count(doc, "<svg class=\"slide\"");
            if (svgs != h.getPageCount()) {
                problems.add("HTML의 svg " + svgs + "개");
            }
            // 브라우저에 보이는 글자 (태그 제거: tspan으로 나뉜 단어도 이어짐)
            String htmlText = doc.replaceAll("<style>[^<]*</style>", "").replaceAll("<[^>]*>", "");
            for (String s : texts) {
                if (!pdfText.contains(s)) {
                    problems.add("PDF에 글자 없음: " + s);
                }
                if (!htmlText.contains(s)) {
                    problems.add("HTML에 글자 없음: " + s);
                }
            }
            problems.addAll(unsafeHtml(doc));
            if (problems.isEmpty()) {
                System.out.println("[통과] " + name + " -> PDF " + r.getPageCount() + "쪽 " + pdfMs + "ms ("
                        + pdf.length() / 1024 + "KB), HTML " + htmlMs + "ms (" + html.length() / 1024 + "KB)");
                for (String s : r.getRemovedItems()) {
                    System.out.println("       제거: " + s);
                }
                for (String s : r.getWarnings()) {
                    System.out.println("       경고: " + s);
                }
                passed++;
            } else {
                fail(name, problems.toString());
            }
        } catch (Exception e) {
            fail(name, "변환 실패: " + e);
        }
    }

    /** 거부되어야 하는 파일 (PDF·HTML 모두) */
    private void blocked(File f) {
        for (int k = 0; k < 2; k++) {
            String what = f.getName() + (k == 0 ? " PDF" : " HTML");
            File out = new File(dir, base(f) + (k == 0 ? ".pdf" : ".html"));
            try {
                if (k == 0) {
                    pptx.toPdf(f, out);
                } else {
                    pptx.toHtml(f, out);
                }
                fail(what, "거부되지 않음");
            } catch (XlsxSecurityException e) {
                if (out.exists()) {
                    fail(what, "거부되었지만 출력 파일이 남음");
                } else {
                    System.out.println("[통과] " + what + " 거부: " + e.getMessage());
                    passed++;
                }
            } catch (Exception e) {
                fail(what, "보안 예외가 아닌 오류: " + e);
            }
        }
    }

    /** 위험한 부분만 제거하고 변환되어야 하는 파일 */
    private void neutralized(File f) {
        for (int k = 0; k < 2; k++) {
            String what = f.getName() + (k == 0 ? " PDF" : " HTML");
            File out = new File(dir, base(f) + (k == 0 ? ".pdf" : ".html"));
            try {
                ConversionReport r = k == 0 ? pptx.toPdf(f, out) : pptx.toHtml(f, out);
                String body = new String(Files.readAllBytes(out.toPath()), StandardCharsets.ISO_8859_1);
                List<String> problems = new ArrayList<String>();
                if (r.getRemovedItems().isEmpty()) {
                    problems.add("제거 항목 없음");
                }
                String lower = body.toLowerCase(java.util.Locale.ROOT);
                for (String bad : new String[] {"javascript:", "file:", "evil.example"}) {
                    if (lower.contains(bad)) {
                        problems.add("출력에 남은 주소: " + bad);
                    }
                }
                if (problems.isEmpty()) {
                    System.out.println("[통과] " + what + " 무력화 후 변환: " + r.getRemovedItems());
                    passed++;
                } else {
                    fail(what, problems.toString());
                }
            } catch (Exception e) {
                fail(what, "변환 실패: " + e);
            }
        }
    }

    /** 쪽 수 제한 */
    private void pageLimit(File basic) {
        ConversionOptions o = new ConversionOptions();
        o.setMaxPages(2);
        File out = new File(dir, "limit.pdf");
        try {
            new PptxConverter(o).toPdf(basic, out);
            fail("쪽 수 제한", "제한을 넘었는데 변환됨");
        } catch (ConversionLimitException e) {
            System.out.println("[통과] 쪽 수 제한: " + e.getMessage());
            passed++;
        } catch (Exception e) {
            fail("쪽 수 제한", "다른 오류: " + e);
        }
    }

    /** HTML에 스크립트·외부 주소가 없어야 함 (링크는 http/https/mailto만) */
    private static List<String> unsafeHtml(String doc) {
        List<String> out = new ArrayList<String>();
        String lower = doc.toLowerCase(java.util.Locale.ROOT);
        for (String bad : new String[] {"<script", "javascript:", "<iframe", "<object", "<embed", "<foreignobject",
            " onload=", " onclick=", "@import"}) {
            if (lower.contains(bad)) {
                out.add("HTML에 위험한 내용: " + bad);
            }
        }
        int i = 0;
        while ((i = lower.indexOf("href=\"", i)) >= 0) {
            i += 6;
            String v = lower.substring(i, Math.min(lower.length(), i + 12));
            if (!(v.startsWith("#") || v.startsWith("data:image/") || v.startsWith("http://")
                    || v.startsWith("https://") || v.startsWith("mailto:"))) {
                out.add("HTML에 허용하지 않는 주소: " + v);
            }
        }
        return out;
    }

    private void fail(String what, String why) {
        System.out.println("[실패] " + what + " " + why);
        failures.add(what + " (" + why + ")");
    }

    private static int count(String s, String sub) {
        int n = 0;
        int i = 0;
        while ((i = s.indexOf(sub, i)) >= 0) {
            n++;
            i += sub.length();
        }
        return n;
    }

    private static String base(File f) {
        String n = f.getName();
        int dot = n.lastIndexOf('.');
        return dot > 0 ? n.substring(0, dot) : n;
    }

    // ---------------------------------------------------------------- 샘플 생성

    /** 글자·도형·링크(슬라이드 1), 표(2), 그림(3), 숨긴 슬라이드(4) */
    private static void writeBasic(File target) throws IOException {
        try (XMLSlideShow ppt = new XMLSlideShow()) {
            XSLFSlide s1 = ppt.createSlide();
            XSLFTextBox tb = s1.createTextBox();
            tb.setAnchor(new Rectangle2D.Double(50, 40, 600, 60));
            XSLFTextRun r = tb.addNewTextParagraph().addNewTextRun();
            r.setText("제목 슬라이드");
            r.setFontSize(32.0);
            r.setBold(true);
            XSLFTextRun link = tb.addNewTextParagraph().addNewTextRun();
            link.setText("Hello 링크");
            link.createHyperlink().setAddress("https://example.com/");
            XSLFAutoShape sh = s1.createAutoShape();
            sh.setShapeType(ShapeType.ELLIPSE);
            sh.setAnchor(new Rectangle2D.Double(100, 200, 200, 120));
            sh.setFillColor(new Color(0x44, 0x72, 0xC4));
            sh.setText("도형");

            XSLFSlide s2 = ppt.createSlide();
            XSLFTable t = s2.createTable();
            t.setAnchor(new Rectangle2D.Double(50, 50, 400, 80));
            for (int i = 0; i < 2; i++) {
                XSLFTableRow row = t.addRow();
                row.setHeight(30);
                for (int j = 0; j < 2; j++) {
                    row.addCell().setText(i == 0 ? "머리 " + j : "표 내용 " + j);
                }
            }
            t.setColumnWidth(0, 200);
            t.setColumnWidth(1, 200);

            XSLFSlide s3 = ppt.createSlide();
            BufferedImage img = new BufferedImage(120, 80, BufferedImage.TYPE_INT_RGB);
            Graphics2D g = img.createGraphics();
            g.setColor(new Color(0xED, 0x7D, 0x31));
            g.fillRect(0, 0, 120, 80);
            g.setColor(Color.WHITE);
            g.fillOval(30, 10, 60, 60);
            g.dispose();
            ByteArrayOutputStream png = new ByteArrayOutputStream();
            ImageIO.write(img, "png", png);
            XSLFPictureData pd = ppt.addPicture(png.toByteArray(), PictureData.PictureType.PNG);
            XSLFPictureShape pic = s3.createPicture(pd);
            pic.setAnchor(new Rectangle2D.Double(100, 100, 240, 160));

            XSLFSlide s4 = ppt.createSlide();
            s4.createTextBox().setText("숨긴 슬라이드");
            s4.getXmlObject().setShow(false);

            try (OutputStream out = new FileOutputStream(target)) {
                ppt.write(out);
            }
        }
    }

    /** 거부되어야 하는 파일 */
    private static List<File> securitySamples(File basic, File dir) throws IOException {
        List<File> out = new ArrayList<File>();

        File notZip = new File(dir, "sec-not-zip.pptx");
        Files.write(notZip.toPath(), "이것은 ZIP이 아닙니다".getBytes(StandardCharsets.UTF_8));
        out.add(notZip);

        // 엑셀 파일을 pptx로 (주 내용 형식이 다름)
        File basicXlsx = new File(dir, "../../generated/basic.xlsx");
        if (basicXlsx.isFile()) {
            File wrong = new File(dir, "sec-xlsx-as-pptx.pptx");
            Files.copy(basicXlsx.toPath(), wrong.toPath(), java.nio.file.StandardCopyOption.REPLACE_EXISTING);
            out.add(wrong);
        }

        // 매크로 사용 프레젠테이션 (pptm 내용 형식)
        out.add(SampleRunner.rewrite(basic, new File(dir, "sec-pptm.pptx"),
                new SampleRunner.Replacer("[Content_Types].xml", "presentationml.presentation.main+xml",
                        "presentationml.presentation.macroEnabled.main+xml"), null));

        // vbaProject
        Map<String, byte[]> vba = new LinkedHashMap<String, byte[]>();
        vba.put("ppt/vbaProject.bin", new byte[] {0, 1, 2, 3});
        out.add(SampleRunner.rewrite(basic, new File(dir, "sec-pptx-macro.pptx"),
                new SampleRunner.Replacer("[Content_Types].xml", "</Types>",
                        "<Override PartName=\"/ppt/vbaProject.bin\""
                                + " ContentType=\"application/vnd.ms-office.vbaProject\"/></Types>"), vba));

        // ActiveX 컨트롤
        Map<String, byte[]> ax = new LinkedHashMap<String, byte[]>();
        ax.put("ppt/activeX/activeX1.xml", ("<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<ax:ocx xmlns:ax=\"http://schemas.microsoft.com/office/2006/activeX\" ax:classid=\"{00000000-0000-0000-0000-000000000000}\"/>")
                .getBytes(StandardCharsets.UTF_8));
        out.add(SampleRunner.rewrite(basic, new File(dir, "sec-pptx-activex.pptx"), null, ax));

        // XXE: 슬라이드 XML에 DOCTYPE/외부 개체
        Map<String, String> xxe = new LinkedHashMap<String, String>();
        xxe.put("ppt/slides/slide1.xml", "<!DOCTYPE p:sld [<!ENTITY xxe SYSTEM \"file:///C:/Windows/win.ini\">]>");
        out.add(SampleRunner.rewrite(basic, new File(dir, "sec-pptx-xxe.pptx"), new SampleRunner.XmlPrefixer(xxe),
                null));

        // 경로 조작 항목명
        Map<String, byte[]> slip = new LinkedHashMap<String, byte[]>();
        slip.put("../../evil.xml", "<x/>".getBytes(StandardCharsets.UTF_8));
        out.add(SampleRunner.rewrite(basic, new File(dir, "sec-pptx-zip-slip.pptx"), null, slip));

        // 패키지 밖을 가리키는 내부 관계
        out.add(SampleRunner.rewrite(basic, new File(dir, "sec-pptx-outside.pptx"),
                new SampleRunner.Replacer(SLIDE_RELS, "</Relationships>",
                        "<Relationship Id=\"rIdX\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\""
                                + " Target=\"../../../../secret.png\"/></Relationships>"), null));

        // zip bomb: 압축 해제하면 60MB가 되는 항목
        out.add(bomb(basic, new File(dir, "sec-pptx-bomb.pptx")));
        return out;
    }

    /** 위험한 부분만 제거하고 변환되어야 하는 파일 */
    private static List<File> neutralizedSamples(File basic, File dir) throws IOException {
        List<File> out = new ArrayList<File>();
        String imageRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

        // 포함된 OLE 개체
        Map<String, byte[]> ole = new LinkedHashMap<String, byte[]>();
        ole.put("ppt/embeddings/oleObject1.bin", new byte[] {(byte) 0xD0, (byte) 0xCF, 0x11, (byte) 0xE0});
        out.add(SampleRunner.rewrite(basic, new File(dir, "sec-pptx-ole.pptx"),
                new SampleRunner.Replacer(SLIDE_RELS, "</Relationships>",
                        "<Relationship Id=\"rIdOle\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject\""
                                + " Target=\"../embeddings/oleObject1.bin\"/></Relationships>"), ole));

        // 소리
        Map<String, byte[]> media = new LinkedHashMap<String, byte[]>();
        media.put("ppt/media/sound1.wav", "RIFF0000WAVE".getBytes(StandardCharsets.US_ASCII));
        out.add(SampleRunner.rewrite(basic, new File(dir, "sec-pptx-media.pptx"),
                new SampleRunner.Replacer(SLIDE_RELS, "</Relationships>",
                        "<Relationship Id=\"rIdSnd\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio\""
                                + " Target=\"../media/sound1.wav\"/></Relationships>"), media));

        // 외부 주소 그림 (연결된 그림)
        out.add(SampleRunner.rewrite(basic, new File(dir, "sec-pptx-ext-image.pptx"),
                new SampleRunner.Replacer(SLIDE_RELS, "</Relationships>",
                        "<Relationship Id=\"rIdExt\" Type=\"" + imageRel + "\" Target=\"http://evil.example/a.png\""
                                + " TargetMode=\"External\"/></Relationships>"), null));

        // 스크립트·로컬 파일 링크: 슬라이드의 https 링크를 바꿔 치기
        out.add(SampleRunner.rewrite(basic, new File(dir, "sec-pptx-js-link.pptx"),
                new SampleRunner.Replacer(SLIDE_RELS, "https://example.com/", "javascript:alert(1)"), null));
        out.add(SampleRunner.rewrite(basic, new File(dir, "sec-pptx-file-link.pptx"),
                new SampleRunner.Replacer(SLIDE_RELS, "https://example.com/", "file:///C:/Windows/win.ini"), null));
        return out;
    }

    /** 원본 항목 + 0으로 채운 큰 항목 */
    private static File bomb(File basic, File target) throws IOException {
        File tmp = SampleRunner.rewrite(basic, new File(target.getPath() + ".tmp"), null, null);
        try (java.util.zip.ZipFile zip = new java.util.zip.ZipFile(tmp);
             ZipOutputStream zos = new ZipOutputStream(new FileOutputStream(target))) {
            java.util.Enumeration<? extends ZipEntry> en = zip.entries();
            byte[] buf = new byte[8192];
            while (en.hasMoreElements()) {
                ZipEntry e = en.nextElement();
                zos.putNextEntry(new ZipEntry(e.getName()));
                try (java.io.InputStream in = zip.getInputStream(e)) {
                    int n;
                    while ((n = in.read(buf)) > 0) {
                        zos.write(buf, 0, n);
                    }
                }
                zos.closeEntry();
            }
            zos.putNextEntry(new ZipEntry("ppt/slides/bomb.xml"));
            byte[] zeros = new byte[1 << 20];
            for (int i = 0; i < 60; i++) {
                zos.write(zeros);
            }
            zos.closeEntry();
        } finally {
            Files.deleteIfExists(tmp.toPath());
        }
        return target;
    }
}
