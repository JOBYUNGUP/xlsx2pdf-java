package com.example.export;

import java.awt.Color;
import java.io.IOException;
import java.util.List;

import org.apache.pdfbox.cos.COSArray;
import org.apache.pdfbox.cos.COSBoolean;
import org.apache.pdfbox.cos.COSDictionary;
import org.apache.pdfbox.cos.COSFloat;
import org.apache.pdfbox.cos.COSInteger;
import org.apache.pdfbox.cos.COSName;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.pdfbox.pdmodel.common.function.PDFunctionType2;
import org.apache.pdfbox.pdmodel.graphics.color.PDDeviceRGB;
import org.apache.pdfbox.pdmodel.graphics.image.PDImageXObject;
import org.apache.pdfbox.pdmodel.graphics.shading.PDShadingType2;
import org.apache.pdfbox.pdmodel.graphics.state.PDExtendedGraphicsState;
import org.apache.pdfbox.pdmodel.graphics.state.RenderingMode;
import org.apache.pdfbox.util.Matrix;

/**
 * PDF 그리기 도우미. 좌표는 모두 쪽 왼쪽 위 기준 pt (y는 아래로 증가).
 */
class Canvas {

    final PDPage page;
    final float pageHeight;
    private final PDPageContentStream cs;

    Canvas(PDDocument doc, PDPage page) throws IOException {
        this.page = page;
        this.pageHeight = page.getMediaBox().getHeight();
        this.cs = new PDPageContentStream(doc, page, PDPageContentStream.AppendMode.APPEND, true, true);
    }

    /** PDF가 아닌 출력용 (하위 클래스가 모든 그리기 메서드를 다시 정의) */
    Canvas(float pageHeight) {
        this.page = null;
        this.pageHeight = pageHeight;
        this.cs = null;
    }

    float y(float top) {
        return pageHeight - top;
    }

    void save() throws IOException {
        cs.saveGraphicsState();
    }

    void restore() throws IOException {
        cs.restoreGraphicsState();
    }

    void clip(float x, float top, float w, float h) throws IOException {
        cs.addRect(x, y(top + h), w, h);
        cs.clip();
    }

    void fillRect(float x, float top, float w, float h, Color c) throws IOException {
        if (c == null || w <= 0 || h <= 0) {
            return;
        }
        cs.setNonStrokingColor(c);
        cs.addRect(x, y(top + h), w, h);
        cs.fill();
    }

    void strokeRect(float x, float top, float w, float h, Color c, float lineWidth) throws IOException {
        cs.setStrokingColor(c);
        cs.setLineWidth(lineWidth);
        cs.setLineDashPattern(new float[0], 0);
        cs.addRect(x, y(top + h), w, h);
        cs.stroke();
    }

    void alpha(float a) throws IOException {
        PDExtendedGraphicsState gs = new PDExtendedGraphicsState();
        gs.setNonStrokingAlphaConstant(a);
        gs.setStrokingAlphaConstant(a);
        cs.setGraphicsStateParameters(gs);
    }

    void line(float x1, float top1, float x2, float top2, Color c, float width, float[] dash) throws IOException {
        cs.setStrokingColor(c);
        cs.setLineWidth(width);
        cs.setLineDashPattern(dash == null ? new float[0] : dash, 0);
        cs.setLineCapStyle(0);
        cs.moveTo(x1, y(top1));
        cs.lineTo(x2, y(top2));
        cs.stroke();
    }

    void polyline(float[] xs, float[] tops, Color c, float width, boolean close) throws IOException {
        if (xs.length < 2) {
            return;
        }
        cs.setStrokingColor(c);
        cs.setLineWidth(width);
        cs.setLineDashPattern(new float[0], 0);
        cs.setLineJoinStyle(1);
        cs.moveTo(xs[0], y(tops[0]));
        for (int i = 1; i < xs.length; i++) {
            cs.lineTo(xs[i], y(tops[i]));
        }
        if (close) {
            cs.closePath();
        }
        cs.stroke();
    }

    /** 부드러운 곡선 (Catmull-Rom → 베지어) */
    void curve(float[] xs, float[] tops, Color c, float width) throws IOException {
        int n = xs.length;
        if (n < 3) {
            polyline(xs, tops, c, width, false);
            return;
        }
        cs.setStrokingColor(c);
        cs.setLineWidth(width);
        cs.setLineDashPattern(new float[0], 0);
        cs.setLineJoinStyle(1);
        cs.moveTo(xs[0], y(tops[0]));
        for (int i = 0; i < n - 1; i++) {
            float x0 = xs[Math.max(0, i - 1)];
            float y0 = tops[Math.max(0, i - 1)];
            float x1 = xs[i];
            float y1 = tops[i];
            float x2 = xs[i + 1];
            float y2 = tops[i + 1];
            float x3 = xs[Math.min(n - 1, i + 2)];
            float y3 = tops[Math.min(n - 1, i + 2)];
            float t = 1f / 6;
            cs.curveTo(x1 + (x2 - x0) * t, y(y1 + (y2 - y0) * t), x2 - (x3 - x1) * t, y(y2 - (y3 - y1) * t), x2, y(y2));
        }
        cs.stroke();
    }

    void fillPolygon(float[] xs, float[] tops, Color c) throws IOException {
        if (xs.length < 3 || c == null) {
            return;
        }
        cs.setNonStrokingColor(c);
        cs.moveTo(xs[0], y(tops[0]));
        for (int i = 1; i < xs.length; i++) {
            cs.lineTo(xs[i], y(tops[i]));
        }
        cs.closePath();
        cs.fill();
    }

    /** 타원 (채우기/윤곽 중 null이 아닌 것만) */
    void ellipse(float x, float top, float w, float h, Color fill, Color stroke, float lineWidth) throws IOException {
        float k = 0.5523f;
        float cx = x + w / 2;
        float cy = y(top + h / 2);
        float rx = w / 2;
        float ry = h / 2;
        cs.moveTo(cx + rx, cy);
        cs.curveTo(cx + rx, cy + ry * k, cx + rx * k, cy + ry, cx, cy + ry);
        cs.curveTo(cx - rx * k, cy + ry, cx - rx, cy + ry * k, cx - rx, cy);
        cs.curveTo(cx - rx, cy - ry * k, cx - rx * k, cy - ry, cx, cy - ry);
        cs.curveTo(cx + rx * k, cy - ry, cx + rx, cy - ry * k, cx + rx, cy);
        cs.closePath();
        paint(fill, stroke, lineWidth);
    }

    /** 부채꼴 (각도: 12시 방향 0도, 시계 방향) */
    void pieSlice(float cx, float cyTop, float r, double startDeg, double sweepDeg, Color fill, Color stroke,
            float lineWidth, float innerRatio) throws IOException {
        int steps = Math.max(2, (int) Math.ceil(Math.abs(sweepDeg) / 5));
        float cy = y(cyTop);
        if (innerRatio <= 0) {
            cs.moveTo(cx, cy);
        }
        for (int i = 0; i <= steps; i++) {
            double a = Math.toRadians(startDeg + sweepDeg * i / steps);
            float px = (float) (cx + r * Math.sin(a));
            float py = (float) (cy + r * Math.cos(a));
            if (i == 0 && innerRatio > 0) {
                cs.moveTo(px, py);
            } else {
                cs.lineTo(px, py);
            }
        }
        if (innerRatio > 0) {
            float ir = r * innerRatio;
            for (int i = steps; i >= 0; i--) {
                double a = Math.toRadians(startDeg + sweepDeg * i / steps);
                cs.lineTo((float) (cx + ir * Math.sin(a)), (float) (cy + ir * Math.cos(a)));
            }
        }
        cs.closePath();
        paint(fill, stroke, lineWidth);
    }

    void roundRect(float x, float top, float w, float h, float r, Color fill, Color stroke, float lineWidth)
            throws IOException {
        r = Math.min(r, Math.min(w, h) / 2);
        float k = 0.5523f * r;
        float l = x;
        float rr = x + w;
        float t = y(top);
        float b = y(top + h);
        cs.moveTo(l + r, t);
        cs.lineTo(rr - r, t);
        cs.curveTo(rr - r + k, t, rr, t - r + k, rr, t - r);
        cs.lineTo(rr, b + r);
        cs.curveTo(rr, b + r - k, rr - r + k, b, rr - r, b);
        cs.lineTo(l + r, b);
        cs.curveTo(l + r - k, b, l, b + r - k, l, b + r);
        cs.lineTo(l, t - r);
        cs.curveTo(l, t - r + k, l + r - k, t, l + r, t);
        cs.closePath();
        paint(fill, stroke, lineWidth);
    }

    private void paint(Color fill, Color stroke, float lineWidth) throws IOException {
        if (fill != null) {
            cs.setNonStrokingColor(fill);
        }
        if (stroke != null) {
            cs.setStrokingColor(stroke);
            cs.setLineWidth(lineWidth);
            cs.setLineDashPattern(new float[0], 0);
        }
        if (fill != null && stroke != null) {
            cs.fillAndStroke();
        } else if (fill != null) {
            cs.fill();
        } else if (stroke != null) {
            cs.stroke();
        } else {
            cs.closePath();
        }
    }

    /** 선형 그라데이션 사각형 (angle: 0=왼쪽→오른쪽, 90=위→아래) */
    void gradientRect(float x, float top, float w, float h, Color c0, Color c1, double angleDeg) throws IOException {
        if (w <= 0 || h <= 0) {
            return;
        }
        double a = Math.toRadians(angleDeg);
        float cx = x + w / 2;
        float cy = y(top + h / 2);
        float dx = (float) (Math.cos(a) * w / 2);
        float dy = (float) (-Math.sin(a) * h / 2);

        COSDictionary fd = new COSDictionary();
        fd.setInt(COSName.FUNCTION_TYPE, 2);
        COSArray domain = new COSArray();
        domain.add(COSInteger.ZERO);
        domain.add(COSInteger.ONE);
        fd.setItem(COSName.DOMAIN, domain);
        fd.setItem(COSName.C0, rgbArray(c0));
        fd.setItem(COSName.C1, rgbArray(c1));
        fd.setInt(COSName.N, 1);

        PDShadingType2 sh = new PDShadingType2(new COSDictionary());
        sh.setShadingType(2);
        sh.setColorSpace(PDDeviceRGB.INSTANCE);
        COSArray coords = new COSArray();
        coords.add(new COSFloat(cx - dx));
        coords.add(new COSFloat(cy - dy));
        coords.add(new COSFloat(cx + dx));
        coords.add(new COSFloat(cy + dy));
        sh.setCoords(coords);
        sh.setFunction(new PDFunctionType2(fd));
        COSArray ext = new COSArray();
        ext.add(COSBoolean.TRUE);
        ext.add(COSBoolean.TRUE);
        sh.setExtend(ext);

        save();
        clip(x, top, w, h);
        cs.shadingFill(sh);
        restore();
    }

    private static COSArray rgbArray(Color c) {
        COSArray a = new COSArray();
        a.add(new COSFloat(c.getRed() / 255f));
        a.add(new COSFloat(c.getGreen() / 255f));
        a.add(new COSFloat(c.getBlue() / 255f));
        return a;
    }

    void image(PDImageXObject img, float x, float top, float w, float h) throws IOException {
        cs.drawImage(img, x, y(top + h), w, h);
    }

    /** 회전: (px,ptop)를 중심으로 deg만큼 반시계 회전한 좌표계에서 이후 그리기 (save/restore와 함께 사용) */
    void rotate(float px, float ptop, double deg) throws IOException {
        float py = y(ptop);
        cs.transform(Matrix.getTranslateInstance(px, py));
        cs.transform(Matrix.getRotateInstance(Math.toRadians(deg), 0, 0));
        cs.transform(Matrix.getTranslateInstance(-px, -py));
    }

    /**
     * 문자열 출력. x: 시작 위치, baseline: 기준선 (위에서부터 pt).
     *
     * @return 그린 폭
     */
    float text(List<DocFonts.Segment> segs, float x, float baseline, TextStyle st, float size) throws IOException {
        float cx = x;
        float shift = 0;
        float fsize = size;
        if (st.offset == 1) {
            fsize = size * 0.65f;
            shift = -size * 0.33f;
        } else if (st.offset == 2) {
            fsize = size * 0.65f;
            shift = size * 0.14f;
        }
        if (st.hidden) {
            // 표시 형식의 여백: 자리만 차지
            float w = 0;
            for (DocFonts.Segment s : segs) {
                w += s.width * fsize;
            }
            return w;
        }
        Color color = st.color == null ? Color.BLACK : st.color;
        for (DocFonts.Segment s : segs) {
            cs.beginText();
            cs.setFont(s.font.pdf, fsize);
            cs.setNonStrokingColor(color);
            if (s.font.syntheticBold || (st.bold && s.font.syntheticBold)) {
                cs.setRenderingMode(RenderingMode.FILL_STROKE);
                cs.setStrokingColor(color);
                cs.setLineWidth(fsize * 0.03f);
            } else {
                cs.setRenderingMode(RenderingMode.FILL);
            }
            float by = y(baseline + shift);
            if (s.font.syntheticItalic) {
                cs.setTextMatrix(new Matrix(1, 0, 0.2f, 1, cx, by));
            } else {
                cs.setTextMatrix(Matrix.getTranslateInstance(cx, by));
            }
            try {
                cs.showText(s.text);
            } catch (IllegalArgumentException e) {
                // 글꼴에서 인코딩할 수 없는 글자: 건너뜀
            }
            cs.endText();
            cx += s.width * fsize;
        }
        float w = cx - x;
        if (st.underline != 0 || st.strike) {
            float lw = Math.max(0.4f, fsize * 0.055f);
            if (st.underline != 0) {
                float uy = baseline + shift + fsize * (st.underline >= 3 ? 0.22f : 0.12f);
                line(x, uy, x + w, uy, color, lw, null);
                if (st.underline == 2 || st.underline == 4) {
                    line(x, uy + lw * 2.2f, x + w, uy + lw * 2.2f, color, lw, null);
                }
            }
            if (st.strike) {
                float sy = baseline + shift - fsize * 0.28f;
                line(x, sy, x + w, sy, color, lw, null);
            }
        }
        return w;
    }

    void close() throws IOException {
        cs.close();
    }
}
