package com.example.export;

import java.awt.Dimension;
import java.awt.image.BufferedImage;
import java.io.IOException;

import org.apache.poi.hemf.draw.HemfImageRenderer;
import org.apache.poi.hwmf.draw.HwmfImageRenderer;
import org.apache.poi.sl.draw.ImageRenderer;

/**
 * EMF/WMF 그림을 이미지로 변환 (poi-scratchpad 필요).
 * 이 클래스는 poi-scratchpad가 없으면 로드되지 않으며, 호출 측에서 LinkageError를 처리합니다.
 */
final class VectorImages {

    private VectorImages() {
    }

    static BufferedImage render(byte[] data, String ext, Dimension size) throws IOException {
        ImageRenderer r = "emf".equals(ext) ? new HemfImageRenderer() : new HwmfImageRenderer();
        r.loadImage(data, "emf".equals(ext) ? "image/x-emf" : "image/x-wmf");
        return r.getImage(size);
    }
}
