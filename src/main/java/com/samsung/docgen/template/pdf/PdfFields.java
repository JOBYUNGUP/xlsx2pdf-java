package com.samsung.docgen.template.pdf;

import java.awt.geom.Rectangle2D;
import java.awt.image.BufferedImage;
import java.io.IOException;
import java.io.StringWriter;
import java.util.ArrayList;
import java.util.List;

import org.apache.fontbox.ttf.TrueTypeFont;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.pdfbox.pdmodel.font.PDType0Font;
import org.apache.pdfbox.pdmodel.interactive.form.PDAcroForm;
import org.apache.pdfbox.pdmodel.interactive.form.PDCheckBox;
import org.apache.pdfbox.pdmodel.interactive.form.PDField;
import org.apache.pdfbox.pdmodel.interactive.form.PDTerminalField;
import org.apache.pdfbox.rendering.ImageType;
import org.apache.pdfbox.rendering.PDFRenderer;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.pdfbox.text.PDFTextStripperByArea;
import org.apache.pdfbox.text.TextPosition;
import com.samsung.docgen.template.FieldLocator;
import com.samsung.docgen.render.pdf.FontRegistry;
import com.samsung.docgen.convert.pdf.PdfConverter;
import com.samsung.docgen.core.XlsxSecurityException;

/**
 * PDF에서 {@link FieldLocator} 위치(쪽 영역, 양식 필드)의 글자를 읽고 값을 넣습니다.
 *
 * <p>좌표는 PDFBox 글자 위치(TextPosition getX/getY)와 같은 기준입니다: 단위 pt, 보이는 영역(CropBox)의 왼쪽 위가 원점,
 * y는 아래로. HTML 변환({@link PdfConverter})의 글자 위치도 같은 값을 쓰므로 화면에서 고른 영역을 그대로 쓸 수 있습니다.
 * 영역 읽기는 글자의 기준선 왼쪽 점이 영역 안에 있는 글자를 모읍니다.
 */
public final class PdfFields {

    /** 영역 하나에 넣을 수 있는 글자 수 */
    public static final int MAX_TEXT = 10000;

    private PdfFields() {
    }

    // ================================================================== 읽기

    /** 쪽 영역의 글자 (줄은 \n, 앞뒤 공백 제거, 없으면 null) */
    public static String regionText(PDDocument doc, FieldLocator l) throws IOException {
        if (l.getIndex() > doc.getNumberOfPages()) {
            return null;
        }
        PDFTextStripperByArea s = new PDFTextStripperByArea();
        s.setSortByPosition(true);
        s.addRegion("r", new Rectangle2D.Double(l.getX(), l.getY(), l.getWidth(), l.getHeight()));
        s.extractRegions(doc.getPage(l.getIndex() - 1));
        String t = s.getTextForRegion("r");
        if (t == null) {
            return null;
        }
        t = t.replace("\r\n", "\n").replace('\r', '\n').trim();
        return t.isEmpty() ? null : t;
    }

    /** 양식 필드 값 (확인란은 TRUE/FALSE, 없는 필드는 null) */
    public static String fieldText(PDDocument doc, FieldLocator l) throws IOException {
        PDAcroForm form = doc.getDocumentCatalog().getAcroForm();
        PDField f = form == null ? null : form.getField(l.getFieldName());
        if (f == null) {
            return null;
        }
        if (f instanceof PDCheckBox) {
            return ((PDCheckBox) f).isChecked() ? "TRUE" : "FALSE";
        }
        String v = f.getValueAsString();
        if (v == null) {
            return null;
        }
        v = v.replace("\r\n", "\n").replace('\r', '\n').trim();
        return v.isEmpty() ? null : v;
    }

    /** 영역을 300dpi 그림으로 (OCR용, 화소 수 제한) */
    public static BufferedImage regionImage(PDDocument doc, FieldLocator l, long maxPixels) throws IOException {
        float dpi = 300;
        double px = l.getWidth() * l.getHeight() * (dpi / 72.0) * (dpi / 72.0);
        if (px > maxPixels) {
            dpi = (float) (72 * Math.sqrt(maxPixels / (l.getWidth() * l.getHeight())));
        }
        PDPage page = doc.getPage(l.getIndex() - 1);
        PDRectangle cb = page.getCropBox();
        // 쪽 전체를 그리면 화소가 너무 많을 수 있어, 쪽 크기 기준으로도 제한
        double pagePx = cb.getWidth() * cb.getHeight() * (dpi / 72.0) * (dpi / 72.0);
        if (pagePx > maxPixels) {
            dpi = (float) (72 * Math.sqrt(maxPixels / (cb.getWidth() * cb.getHeight())));
        }
        BufferedImage full = new PDFRenderer(doc).renderImageWithDPI(l.getIndex() - 1, dpi, ImageType.RGB);
        double k = dpi / 72.0;
        int x = clamp((int) Math.floor(l.getX() * k), full.getWidth());
        int y = clamp((int) Math.floor(l.getY() * k), full.getHeight());
        int w = clamp((int) Math.ceil(l.getWidth() * k), full.getWidth() - x);
        int h = clamp((int) Math.ceil(l.getHeight() * k), full.getHeight() - y);
        if (w <= 0 || h <= 0) {
            return null;
        }
        return full.getSubimage(x, y, w, h);
    }

    private static int clamp(int v, int max) {
        return Math.max(0, Math.min(v, max));
    }

    // ================================================================== 쓰기

    /**
     * 양식 필드에 값 넣기 (글자 필드, 확인란 TRUE/FALSE). 필드 글꼴에 없는 글자(한글 등)가 있으면
     * 기본 글꼴(한글 가능)을 양식 기본 자원에 넣어 그 글꼴로 표시합니다.
     *
     * @return 필드가 있으면 true
     */
    public static boolean setField(PDDocument doc, FieldLocator l, String value, FontRegistry fonts, String family)
            throws IOException {
        PDAcroForm form = doc.getDocumentCatalog().getAcroForm();
        PDField f = form == null ? null : form.getField(l.getFieldName());
        if (!(f instanceof PDTerminalField)) {
            return false;
        }
        String v = value == null ? "" : clean(value);
        if (f instanceof PDCheckBox) {
            PDCheckBox cb = (PDCheckBox) f;
            if ("TRUE".equalsIgnoreCase(v.trim()) || "Y".equalsIgnoreCase(v.trim()) || "1".equals(v.trim())) {
                cb.check();
            } else {
                cb.unCheck();
            }
            return true;
        }
        try {
            f.setValue(v);
        } catch (IllegalArgumentException | IOException e) {
            // 필드 글꼴(Helvetica 등)에 없는 글자: 한글 글꼴을 양식 자원에 넣고 다시
            PDType0Font kor = formFont(doc, form, fonts, family);
            if (kor == null) {
                throw new XlsxSecurityException("양식 필드 글꼴로 쓸 수 없는 글자가 있습니다: " + l.getFieldName());
            }
            String da = f.getCOSObject().getString(org.apache.pdfbox.cos.COSName.DA);
            float size = 0;   // 0: 자동 크기
            if (da != null) {
                String[] parts = da.trim().split("\\s+");
                for (int i = 1; i < parts.length; i++) {
                    if ("Tf".equals(parts[i])) {
                        try {
                            size = Float.parseFloat(parts[i - 1]);
                        } catch (NumberFormatException ignore) {
                            size = 0;
                        }
                    }
                }
            }
            f.getCOSObject().setString(org.apache.pdfbox.cos.COSName.DA,
                    "/" + FORM_FONT + " " + (size > 0 ? size : 0) + " Tf 0 g");
            f.setValue(v);
        }
        return true;
    }

    /** 양식 기본 자원에 넣는 한글 글꼴 이름 */
    private static final String FORM_FONT = "X2PKor";

    /** 양식 기본 자원(DR)에 한글 글꼴 추가 (양식 필드는 글꼴 전체를 넣어야 PDFBox가 모양을 만들 수 있음) */
    private static PDType0Font formFont(PDDocument doc, PDAcroForm form, FontRegistry fonts, String family)
            throws IOException {
        org.apache.pdfbox.cos.COSName name = org.apache.pdfbox.cos.COSName.getPDFName(FORM_FONT);
        org.apache.pdfbox.pdmodel.PDResources dr = form.getDefaultResources();
        if (dr == null) {
            dr = new org.apache.pdfbox.pdmodel.PDResources();
            form.setDefaultResources(dr);
        }
        if (dr.getFont(name) instanceof PDType0Font) {
            return (PDType0Font) dr.getFont(name);
        }
        TrueTypeFont ttf = trueType(fonts, family);
        if (ttf == null) {
            return null;
        }
        PDType0Font f = PDType0Font.load(doc, ttf, false);
        dr.put(name, f);
        return f;
    }

    /**
     * 쪽 영역에 글자 그리기: 영역 안에 들어가게 글자 크기를 줄이고(최대 12pt, 최소 4pt) 줄을 바꿈. 영역 왼쪽 위부터.
     * 회전한 쪽은 지원하지 않음 (오류).
     */
    public static void drawInRect(PDDocument doc, FieldLocator l, String value, PDType0Font font) throws IOException {
        if (l.getIndex() > doc.getNumberOfPages()) {
            throw new XlsxSecurityException("양식에 없는 쪽입니다: " + l);
        }
        PDPage page = doc.getPage(l.getIndex() - 1);
        if (page.getRotation() % 360 != 0) {
            throw new XlsxSecurityException("회전한 쪽에는 영역 값을 넣을 수 없습니다: " + l);
        }
        String text = value == null ? "" : clean(value);
        if (text.trim().isEmpty()) {
            return;
        }
        float w = (float) l.getWidth();
        float h = (float) l.getHeight();
        float size = Math.min(12f, h * 0.8f);
        List<String> lines = null;
        while (size >= 4f) {
            lines = wrap(text, font, size, w - 2);
            if (lines.size() * size * 1.2f <= h + 0.01f) {
                break;
            }
            size -= 0.5f;
        }
        if (size < 4f) {
            size = 4f;
            lines = wrap(text, font, size, w - 2);
        }
        PDRectangle cb = page.getCropBox();
        float x0 = cb.getLowerLeftX() + (float) l.getX() + 1;
        float top = cb.getUpperRightY() - (float) l.getY();
        try (PDPageContentStream cs = new PDPageContentStream(doc, page, PDPageContentStream.AppendMode.APPEND, true,
                true)) {
            cs.beginText();
            cs.setFont(font, size);
            cs.setNonStrokingColor(0f, 0f, 0f);
            float y = top - size * 0.95f;
            cs.newLineAtOffset(x0, y);
            boolean first = true;
            for (String line : lines) {
                if (top - (y - size * 0.25f) > h + 0.01f) {
                    break;   // 영역을 넘는 줄은 버림
                }
                if (!first) {
                    cs.newLineAtOffset(0, -size * 1.2f);
                }
                cs.showText(line);
                first = false;
                y -= size * 1.2f;
            }
            cs.endText();
        }
    }

    /** 글꼴에 없는 글자는 '?'로 (PDFBox가 예외를 내지 않게) */
    static String encodable(String s, PDType0Font font) {
        StringBuilder sb = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); ) {
            int cp = s.codePointAt(i);
            String ch = new String(Character.toChars(cp));
            try {
                font.encode(ch);
                sb.append(ch);
            } catch (IllegalArgumentException | IOException e) {
                sb.append('?');
            }
            i += Character.charCount(cp);
        }
        return sb.toString();
    }

    /** 줄 바꿈 (\n, 폭을 넘으면 공백에서, 공백이 없으면 글자에서) */
    private static List<String> wrap(String text, PDType0Font font, float size, float width) throws IOException {
        List<String> out = new ArrayList<String>();
        for (String para : text.split("\n", -1)) {
            String p = encodable(para.replace('\t', ' '), font);
            StringBuilder line = new StringBuilder();
            int lastSpace = -1;
            for (int i = 0; i < p.length(); ) {
                int cp = p.codePointAt(i);
                int n = Character.charCount(cp);
                line.appendCodePoint(cp);
                if (cp == ' ') {
                    lastSpace = line.length();
                }
                if (font.getStringWidth(line.toString()) / 1000f * size > width && line.length() > n) {
                    String rest;
                    if (lastSpace > 0 && lastSpace < line.length()) {
                        rest = line.substring(lastSpace);
                        line.setLength(lastSpace);
                    } else {
                        rest = line.substring(line.length() - n);
                        line.setLength(line.length() - n);
                    }
                    out.add(line.toString().trim());
                    line.setLength(0);
                    line.append(rest);
                    lastSpace = -1;
                }
                i += n;
            }
            out.add(line.toString());
            if (out.size() > 500) {
                break;
            }
        }
        return out;
    }

    /** 제어 문자 제거 (\n, \t는 유지), 길이 제한 */
    private static String clean(String v) {
        if (v.length() > MAX_TEXT) {
            throw new IllegalArgumentException("값은 " + MAX_TEXT + "자를 넘을 수 없습니다.");
        }
        StringBuilder sb = new StringBuilder(v.length());
        for (int i = 0; i < v.length(); i++) {
            char c = v.charAt(i);
            if (c == '\r') {
                continue;
            }
            if (c == '\n' || c == '\t' || !Character.isISOControl(c)) {
                sb.append(c);
            }
        }
        return sb.toString();
    }

    /** 영역 그리기용 글꼴 (기본 글꼴, 쓴 글자만 넣음) */
    public static PDType0Font regionFont(PDDocument doc, FontRegistry fonts, String family) throws IOException {
        TrueTypeFont ttf = trueType(fonts, family);
        if (ttf == null) {
            throw new XlsxSecurityException("값을 쓸 글꼴을 찾을 수 없습니다.");
        }
        return PDType0Font.load(doc, ttf, true);
    }

    /** 등록된 글꼴 → 해석한 TrueType 글꼴 (모음 파일이면 그 안의 글꼴) */
    private static TrueTypeFont trueType(FontRegistry fonts, String family) throws IOException {
        FontRegistry.Face face = fonts.find(family, false, false);
        if (face == null) {
            return null;
        }
        byte[] data = fonts.data(face.file);
        if (face.collection) {
            return new org.apache.fontbox.ttf.TrueTypeCollection(new java.io.ByteArrayInputStream(data))
                    .getFontByName(face.postScriptName);
        }
        return new org.apache.fontbox.ttf.TTFParser().parse(new java.io.ByteArrayInputStream(data));
    }

    // ================================================================== HTML용 글자 위치

    /** 쪽 글자 조각 (HTML 투명 글자 층과 data-loc 영역) */
    public static final class Piece {
        public String text;
        public float x;
        public float top;
        public float width;
        public float height;
    }

    /** 쪽의 글자 조각들 (단어·줄 조각 단위, 좌표는 위 설명과 같은 기준) */
    public static List<Piece> pieces(PDDocument doc, int pageIndex) throws IOException {
        final List<Piece> out = new ArrayList<Piece>();
        PDFTextStripper s = new PDFTextStripper() {
            @Override
            protected void writeString(String text, List<TextPosition> positions) throws IOException {
                if (positions.isEmpty() || text.trim().isEmpty() || out.size() > 200000) {
                    return;
                }
                float minX = Float.MAX_VALUE;
                float maxX = -Float.MAX_VALUE;
                float minTop = Float.MAX_VALUE;
                float maxBase = -Float.MAX_VALUE;
                for (TextPosition p : positions) {
                    minX = Math.min(minX, p.getX());
                    maxX = Math.max(maxX, p.getX() + p.getWidth());
                    float hgt = Math.max(p.getHeight(), p.getFontSizeInPt() * 0.7f);
                    minTop = Math.min(minTop, p.getY() - hgt);
                    maxBase = Math.max(maxBase, p.getY());
                }
                Piece pc = new Piece();
                pc.text = text;
                pc.x = minX;
                pc.top = minTop;
                pc.width = Math.max(0.5f, maxX - minX);
                pc.height = Math.max(1f, maxBase - minTop + 2f);   // 아래 내림 글자 여유
                out.add(pc);
            }
        };
        s.setSortByPosition(true);
        s.setStartPage(pageIndex + 1);
        s.setEndPage(pageIndex + 1);
        s.writeText(doc, new StringWriter());
        return out;
    }
}
