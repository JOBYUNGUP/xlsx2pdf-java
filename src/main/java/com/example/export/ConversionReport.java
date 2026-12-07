package com.example.export;

import java.util.ArrayList;
import java.util.Collections;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Set;

/** 변환 결과: 쪽 수, 업로드 검사에서 제거한 항목, 표시하지 못한 요소에 대한 경고 */
public final class ConversionReport {

    private final XlsxSanitizer.Report sanitizeReport;
    private final Set<String> warnings = new LinkedHashSet<String>();
    private int pageCount;

    ConversionReport(XlsxSanitizer.Report sanitizeReport) {
        this.sanitizeReport = sanitizeReport;
    }

    void warn(String message) {
        if (warnings.size() < 200) {
            warnings.add(message);
        }
    }

    void setPageCount(int pageCount) {
        this.pageCount = pageCount;
    }

    public int getPageCount() {
        return pageCount;
    }

    /** 업로드 검사에서 제거한 외부 링크 등 (감사 로그용) */
    public List<String> getRemovedItems() {
        return sanitizeReport.getRemoved();
    }

    /** 지원하지 않거나 표시하지 못한 요소 (예: 지원하지 않는 차트 종류) */
    public List<String> getWarnings() {
        return Collections.unmodifiableList(new ArrayList<String>(warnings));
    }

    @Override
    public String toString() {
        return "pages=" + pageCount + ", removed=" + getRemovedItems() + ", warnings=" + warnings;
    }
}
