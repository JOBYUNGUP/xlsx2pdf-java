package com.samsung.erms.web;

import javax.servlet.http.HttpServletRequest;
import javax.servlet.http.HttpServletResponse;

import org.apache.commons.logging.Log;
import org.apache.commons.logging.LogFactory;
import org.springframework.web.bind.MissingServletRequestParameterException;
import org.springframework.web.bind.annotation.ControllerAdvice;
import org.springframework.web.bind.annotation.ExceptionHandler;
import org.springframework.web.multipart.MultipartException;
import org.springframework.web.servlet.ModelAndView;

import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.core.XlsxSecurityException;

/**
 * 오류 화면. 보안 검사·제한 초과·입력 오류는 메시지를 보여 주고,
 * 그 밖의 오류는 서버 로그에만 남기고 일반 안내만 보여 줌 (경로·스택 노출 금지).
 */
@ControllerAdvice(basePackageClasses = DocgenExceptionHandler.class)
public class DocgenExceptionHandler {

    private static final Log log = LogFactory.getLog(DocgenExceptionHandler.class);

    @ExceptionHandler(InvalidRequestException.class)
    public ModelAndView invalid(InvalidRequestException e, HttpServletResponse response) {
        return error(response, HttpServletResponse.SC_BAD_REQUEST, e.getMessage());
    }

    @ExceptionHandler(MissingServletRequestParameterException.class)
    public ModelAndView missing(MissingServletRequestParameterException e, HttpServletResponse response) {
        return error(response, HttpServletResponse.SC_BAD_REQUEST, "필요한 입력이 빠졌습니다: " + e.getParameterName());
    }

    @ExceptionHandler(ConversionLimitException.class)
    public ModelAndView limit(ConversionLimitException e, HttpServletRequest request, HttpServletResponse response) {
        log.warn("제한 초과: uri=" + request.getRequestURI() + ", reason=" + e.getMessage());
        return error(response, HttpServletResponse.SC_BAD_REQUEST, e.getMessage());
    }

    @ExceptionHandler(XlsxSecurityException.class)
    public ModelAndView security(XlsxSecurityException e, HttpServletRequest request, HttpServletResponse response) {
        log.warn("보안 검사 거부: uri=" + request.getRequestURI() + ", reason=" + e.getMessage());
        return error(response, HttpServletResponse.SC_BAD_REQUEST, e.getMessage());
    }

    @ExceptionHandler(MultipartException.class)
    public ModelAndView multipart(MultipartException e, HttpServletResponse response) {
        log.warn("업로드 실패: " + e.getMessage());
        return error(response, HttpServletResponse.SC_REQUEST_ENTITY_TOO_LARGE,
                "파일을 받을 수 없습니다. 20MB 이하 파일을 선택하세요.");
    }

    @ExceptionHandler(Exception.class)
    public ModelAndView other(Exception e, HttpServletRequest request, HttpServletResponse response) {
        log.error("처리 실패: uri=" + request.getRequestURI(), e);
        return error(response, HttpServletResponse.SC_INTERNAL_SERVER_ERROR,
                "처리 중 오류가 발생했습니다. 잠시 후 다시 시도하세요.");
    }

    private static ModelAndView error(HttpServletResponse response, int status, String message) {
        response.setStatus(status);
        ModelAndView mv = new ModelAndView("docgen/error");
        mv.addObject("status", status);
        mv.addObject("message", message);
        return mv;
    }
}
