package com.example.export;

/**
 * 쪽 수, 셀 수, 처리 시간 등 자원 제한을 넘었을 때 발생합니다.
 * 메시지는 사용자에게 그대로 보여 줘도 되는 내용입니다.
 */
public class ConversionLimitException extends XlsxSecurityException {

    private static final long serialVersionUID = 1L;

    public ConversionLimitException(String message) {
        super(message);
    }
}
