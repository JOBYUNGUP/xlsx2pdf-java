package com.samsung.docgen.render.pdf;

import java.awt.Dimension;
import java.awt.image.BufferedImage;
import java.io.IOException;

import org.apache.poi.hemf.draw.HemfImageRenderer;
import org.apache.poi.hwmf.draw.HwmfImageRenderer;
import org.apache.poi.sl.draw.ImageRenderer;

/**
 * EMF/WMF 그림을 이미지로 변환 (poi-scratchpad 필요).
 * 이 클래스는 poi-scratchpad가 없으면 로드되지 않으며, 호출 측에서 LinkageError를 처리합니다.
  * <p>EMF/WMF는 Windows 벡터 그림 형식입니다. POI scratchpad의 렌더러(HEMF/HWMF)가 그림을 Graphics2D로 다시 그려
  * 비트맵으로 만들어 줍니다. 렌더러가 복잡한 그림에서 오래 걸릴 수 있으므로, 호출 측은 시간 제한을 두고
  * 별도 스레드에서 실행합니다 (DocxPaint, Drawings, SlideRenderer 참고).
 */
public final class VectorImages {

    /** 정적 메서드만 있는 도구 클래스 */
    private VectorImages() {
    }

    /**
     * 그림을 지정한 크기의 비트맵으로 그림.
     *
     * @param data 그림 파일 내용
     * @param ext  "emf" 또는 "wmf" (그 외는 wmf로 처리)
     * @param size 만들 비트맵 크기 (화소)
     * @return 그린 비트맵
     * @throws IOException 그림을 해석할 수 없을 때
     */
    public static BufferedImage render(byte[] data, String ext, Dimension size) throws IOException {
        ImageRenderer r = "emf".equals(ext) ? new HemfImageRenderer() : new HwmfImageRenderer();
        r.loadImage(data, "emf".equals(ext) ? "image/x-emf" : "image/x-wmf");
        return r.getImage(size);
    }
}
