package com.samsung.erms.web;

/** 사용자 입력 오류 (메시지를 화면에 그대로 보여 줌) */
public class InvalidRequestException extends RuntimeException {

    private static final long serialVersionUID = 1L;

    public InvalidRequestException(String message) {
        super(message);
    }
}
