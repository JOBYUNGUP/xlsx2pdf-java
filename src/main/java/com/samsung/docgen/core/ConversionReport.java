package com.samsung.docgen.core;

import java.util.ArrayList;
import java.util.Collections;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Set;
import com.samsung.docgen.security.OoxmlSanitizer;

/**
 * 변환 결과 보고서.
 * <p>변환이 성공했을 때 돌려주며 다음 세 가지를 담습니다.
 * <ul>
 * <li>{@link #getPageCount()}: 만든 쪽(슬라이드) 수</li>
 * <li>{@link #getRemovedItems()}: 업로드 검사({@link OoxmlSanitizer})가 무력화한 항목 (외부 링크, 포함 개체 등) — 감사 로그용</li>
 * <li>{@link #getWarnings()}: 지원하지 않아 생략하거나 대체해 그린 요소 — 원본과 다르게 보일 수 있는 이유</li>
 * </ul>
 * 경고는 같은 내용이 반복되지 않도록 집합으로 모으고, 최대 200개까지만 보관합니다 (악성 파일로 메모리를 늘리지 못하게).
 * 객체는 변환 한 번에 하나씩 만들어지며 여러 스레드가 공유하지 않습니다.
 */
public final class ConversionReport {

    /** 업로드 검사 결과 (제거 항목 목록의 출처) */
    private final OoxmlSanitizer.Report sanitizeReport;
    /** 경고 (입력 순서 유지, 중복 제거) */
    private final Set<String> warnings = new LinkedHashSet<String>();
    private int pageCount;

    /** 변환기 내부에서만 생성 */
    public ConversionReport(OoxmlSanitizer.Report sanitizeReport) {
        this.sanitizeReport = sanitizeReport;
    }

    /** 경고 추가 (최대 200개, 같은 문장은 한 번만) */
    public void warn(String message) {
        if (warnings.size() < 200) {
            warnings.add(message);
        }
    }

    /** 렌더링이 끝난 뒤 변환기가 기록 */
    public void setPageCount(int pageCount) {
        this.pageCount = pageCount;
    }

    /** @return 출력한 쪽 수 (pptx는 슬라이드 수, HTML 변환은 HTML 안의 쪽·슬라이드 수) */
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
