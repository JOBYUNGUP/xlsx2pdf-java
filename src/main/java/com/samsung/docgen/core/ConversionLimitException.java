package com.samsung.docgen.core;

/**
 * 쪽 수, 셀 수, 처리 시간 등 자원 제한을 넘었을 때 발생합니다.
  * <p>{@link XlsxSecurityException}의 하위 클래스이므로 보안 예외만 잡아도 함께 처리됩니다.
  * 원인은 업로드 파일이 너무 크거나 복잡한 경우이므로, 사용자에게는 "파일을 나누어 다시 올려 달라"는 식으로 안내하면 됩니다.
  * 제한값은 {@link ConversionOptions}(maxPages, maxCells, timeoutSeconds 등)로 바꿀 수 있습니다.
 * 메시지는 사용자에게 그대로 보여 줘도 되는 내용입니다.
 */
public class ConversionLimitException extends XlsxSecurityException {

    private static final long serialVersionUID = 1L;

    /** @param message 사용자에게 보여 줄 한국어 메시지 (경로·내부 정보 없음) */
    public ConversionLimitException(String message) {
        super(message);
    }
}
