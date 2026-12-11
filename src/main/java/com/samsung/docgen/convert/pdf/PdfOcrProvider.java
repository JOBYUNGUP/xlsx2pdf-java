package com.samsung.docgen.convert.pdf;

import java.awt.image.BufferedImage;
import java.io.IOException;
import com.samsung.docgen.template.DocumentValueReader;

/**
 * 스캔한 PDF(글자가 그림으로만 있는 PDF)의 영역 글자를 읽는 글자 인식(OCR) 확장 지점.
 *
 * <p>이 모듈은 Apache License 2.0 순수 Java 라이브러리만 쓰기 때문에 글자 인식 기능을 포함하지 않습니다.
 * 응용 시스템이 사내 OCR 서비스 등을 이 인터페이스로 연결하면, {@link DocumentValueReader}가
 * PDF 영역(pdf:page[n]/rect(...))에서 글자를 찾지 못했을 때 그 영역을 그림으로 그려 넘깁니다.
 *
 * <p>구현은 스레드 안전해야 합니다 (변환 여러 건이 동시에 부를 수 있음). 넘겨받은 그림 외의 파일·네트워크 접근은
 * 구현 책임입니다.
 */
public interface PdfOcrProvider {

    /**
     * 영역 그림의 글자.
     *
     * @param image 영역을 300dpi로 그린 그림 (화소 수는 ConversionOptions.maxImagePixels 이하)
     * @return 인식한 글자 (없으면 null)
     */
    String recognize(BufferedImage image) throws IOException;
}
