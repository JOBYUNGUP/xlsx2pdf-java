package com.samsung.docgen.core;

import java.io.IOException;

/**
 * 업로드된 xlsx가 보안 검증을 통과하지 못했을 때 발생합니다.
 * 메시지는 사용자에게 그대로 보여 줘도 되는 내용으로만 구성됩니다.
  * <p>{@code IOException}의 하위 클래스라서 파일 입출력 오류와 같은 경로로 처리할 수 있지만,
  * 이 예외는 "파일이 위험하거나 지원하지 않는 형식"이라는 뜻이므로 별도로 잡아 사용자에게 안내하는 것을 권장합니다.
  * xlsx뿐 아니라 pptx·docx·HTML 변환에서도 같은 예외를 씁니다.
  * <ul>
  * <li>예: 매크로·ActiveX 포함, DOCTYPE(XXE) 포함, 압축 폭탄, 패키지 밖을 가리키는 경로</li>
  * <li>자원 제한 초과는 하위 클래스 {@link ConversionLimitException}</li>
  * </ul>
 */
public class XlsxSecurityException extends IOException {

    private static final long serialVersionUID = 1L;

    /** @param message 사용자에게 보여 줄 한국어 메시지 (경로·스택 등 내부 정보 없음) */
    public XlsxSecurityException(String message) {
        super(message);
    }

    /**
     * @param message 사용자에게 보여 줄 한국어 메시지
     * @param cause   원래 예외 (로그용, 메시지에는 드러내지 않음)
     */
    public XlsxSecurityException(String message, Throwable cause) {
        super(message, cause);
    }
}
