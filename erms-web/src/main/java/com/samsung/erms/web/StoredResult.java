package com.samsung.erms.web;

import java.io.Serializable;
import java.util.Locale;

/** 세션에 보관하는 결과 파일 1건 (시험 화면용) */
public final class StoredResult implements Serializable {

    private static final long serialVersionUID = 1L;

    private final String fileName;
    private final byte[] data;

    public StoredResult(String fileName, byte[] data) {
        this.fileName = fileName;
        this.data = data;
    }

    public String getFileName() {
        return fileName;
    }

    public int getSize() {
        return data.length;
    }

    /** 화면 표시용 크기 (KB) */
    public String getSizeText() {
        return String.format(Locale.ROOT, "%,.1f KB", data.length / 1024.0);
    }

    public String getExtension() {
        int dot = fileName.lastIndexOf('.');
        return dot < 0 ? "" : fileName.substring(dot + 1).toLowerCase(Locale.ROOT);
    }

    public boolean isHtml() {
        return "html".equals(getExtension());
    }

    /** 브라우저에서 바로 볼 수 있는 형식 */
    public boolean isViewable() {
        return isHtml() || "pdf".equals(getExtension());
    }

    public String getContentType() {
        switch (getExtension()) {
            case "pdf":
                return "application/pdf";
            case "html":
                return "text/html; charset=UTF-8";
            case "xlsx":
                return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
            case "docx":
                return "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
            case "pptx":
                return "application/vnd.openxmlformats-officedocument.presentationml.presentation";
            default:
                return "application/octet-stream";
        }
    }

    byte[] data() {
        return data;
    }
}
