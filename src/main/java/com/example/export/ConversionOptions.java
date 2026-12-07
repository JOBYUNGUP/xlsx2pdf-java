package com.example.export;

import java.io.File;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.List;
import java.util.Locale;

/**
 * XlsxToPdfConverter 설정. Spring XML에서 property로 설정할 수 있도록 JavaBean 형식으로 작성했습니다.
 * 변환기를 만든 뒤에 값을 바꾸면 안 됩니다 (변환기 생성 시점의 값으로 동작).
 */
public class ConversionOptions {

    // ------------------------------------------------------------------ 글꼴
    private List<String> fontDirectories = defaultFontDirectories();
    private String defaultFontFamily = "맑은 고딕";
    private List<String> fallbackFontFamilies = new ArrayList<String>(Arrays.asList(
            "Malgun Gothic", "굴림", "Gulim", "돋움", "Dotum", "바탕", "Batang", "Arial", "Segoe UI Symbol"));

    private java.util.Map<String, String> fontSubstitutes = defaultSubstitutes();

    /** 서버에 없는 글꼴 대신 쓸 글꼴 (폭이 같은 오픈 글꼴: Linux 서버용). Windows에서는 원래 글꼴이 있으므로 사용되지 않음 */
    private static java.util.Map<String, String> defaultSubstitutes() {
        java.util.Map<String, String> m = new java.util.LinkedHashMap<String, String>();
        m.put("Calibri", "Carlito");
        m.put("Cambria", "Caladea");
        m.put("Arial", "Liberation Sans");
        m.put("Times New Roman", "Liberation Serif");
        m.put("Courier New", "Liberation Mono");
        m.put("Malgun Gothic", "맑은 고딕");
        m.put("맑은 고딕", "Malgun Gothic");
        return m;
    }

    public java.util.Map<String, String> getFontSubstitutes() {
        return fontSubstitutes;
    }

    public void setFontSubstitutes(java.util.Map<String, String> fontSubstitutes) {
        this.fontSubstitutes = new java.util.LinkedHashMap<String, String>(fontSubstitutes);
    }

    // ------------------------------------------------------------------ 표시
    private Locale locale = Locale.KOREA;
    private boolean renderCharts = true;
    private boolean renderShapes = true;
    private boolean renderVectorImages = true;
    private boolean continuousPageNumbers = true;
    private boolean hyperlinks = true;
    private String documentTitle;

    // ------------------------------------------------------------------ 자원 제한
    private int maxConcurrent = 2;
    private long timeoutSeconds = 120;
    private int maxPages = 500;
    private long maxCells = 2000000L;
    private long maxImagePixels = 40000000L;
    private int maxImages = 500;
    private long vectorImageTimeoutMillis = 10000;
    private XlsxSanitizer sanitizer = new XlsxSanitizer();

    private static List<String> defaultFontDirectories() {
        String os = System.getProperty("os.name", "").toLowerCase(Locale.ROOT);
        if (os.contains("win")) {
            String windir = System.getenv("WINDIR");
            return new ArrayList<String>(Collections.singletonList(
                    (windir == null ? "C:\\Windows" : windir) + File.separator + "Fonts"));
        }
        if (os.contains("mac")) {
            return new ArrayList<String>(Arrays.asList("/Library/Fonts", "/System/Library/Fonts"));
        }
        return new ArrayList<String>(Arrays.asList("/usr/share/fonts", "/usr/local/share/fonts"));
    }

    /** 글꼴을 찾을 폴더. 기본: Windows는 %WINDIR%\Fonts */
    public List<String> getFontDirectories() {
        return fontDirectories;
    }

    public void setFontDirectories(List<String> fontDirectories) {
        this.fontDirectories = new ArrayList<String>(fontDirectories);
    }

    /** 통합 문서에 지정된 글꼴이 서버에 없을 때 쓰는 기본 글꼴. 기본: 맑은 고딕 */
    public String getDefaultFontFamily() {
        return defaultFontFamily;
    }

    public void setDefaultFontFamily(String defaultFontFamily) {
        this.defaultFontFamily = defaultFontFamily;
    }

    /** 글자가 없을 때 차례로 찾아보는 대체 글꼴 */
    public List<String> getFallbackFontFamilies() {
        return fallbackFontFamilies;
    }

    public void setFallbackFontFamilies(List<String> fallbackFontFamilies) {
        this.fallbackFontFamilies = new ArrayList<String>(fallbackFontFamilies);
    }

    /** 숫자·날짜 표시 형식의 기준 지역. 기본: 한국 (기본 날짜 형식 yyyy-mm-dd) */
    public Locale getLocale() {
        return locale;
    }

    public void setLocale(Locale locale) {
        this.locale = locale;
    }

    public boolean isRenderCharts() {
        return renderCharts;
    }

    public void setRenderCharts(boolean renderCharts) {
        this.renderCharts = renderCharts;
    }

    public boolean isRenderShapes() {
        return renderShapes;
    }

    public void setRenderShapes(boolean renderShapes) {
        this.renderShapes = renderShapes;
    }

    /** EMF/WMF 그림 표시 여부 (래스터로 변환해 출력) */
    public boolean isRenderVectorImages() {
        return renderVectorImages;
    }

    public void setRenderVectorImages(boolean renderVectorImages) {
        this.renderVectorImages = renderVectorImages;
    }

    /** 여러 시트를 출력할 때 쪽 번호를 이어서 매길지 여부 (Excel "전체 통합 문서 인쇄"와 동일) */
    public boolean isContinuousPageNumbers() {
        return continuousPageNumbers;
    }

    public void setContinuousPageNumbers(boolean continuousPageNumbers) {
        this.continuousPageNumbers = continuousPageNumbers;
    }

    /** http/https/mailto 하이퍼링크를 PDF 링크로 넣을지 여부 */
    public boolean isHyperlinks() {
        return hyperlinks;
    }

    public void setHyperlinks(boolean hyperlinks) {
        this.hyperlinks = hyperlinks;
    }

    /** PDF 문서 제목, 머리글/바닥글의 &F(파일 이름)에도 사용 */
    public String getDocumentTitle() {
        return documentTitle;
    }

    public void setDocumentTitle(String documentTitle) {
        this.documentTitle = documentTitle;
    }

    public int getMaxConcurrent() {
        return maxConcurrent;
    }

    public void setMaxConcurrent(int maxConcurrent) {
        this.maxConcurrent = maxConcurrent;
    }

    /** 변환 1건 제한 시간(초). 넘으면 ConversionLimitException */
    public long getTimeoutSeconds() {
        return timeoutSeconds;
    }

    public void setTimeoutSeconds(long timeoutSeconds) {
        this.timeoutSeconds = timeoutSeconds;
    }

    public int getMaxPages() {
        return maxPages;
    }

    public void setMaxPages(int maxPages) {
        this.maxPages = maxPages;
    }

    /** 출력 범위 셀 수 상한 (모든 시트 합계) */
    public long getMaxCells() {
        return maxCells;
    }

    public void setMaxCells(long maxCells) {
        this.maxCells = maxCells;
    }

    /** 그림 1개의 최대 화소 수 (압축 폭탄 방지) */
    public long getMaxImagePixels() {
        return maxImagePixels;
    }

    public void setMaxImagePixels(long maxImagePixels) {
        this.maxImagePixels = maxImagePixels;
    }

    public int getMaxImages() {
        return maxImages;
    }

    public void setMaxImages(int maxImages) {
        this.maxImages = maxImages;
    }

    public long getVectorImageTimeoutMillis() {
        return vectorImageTimeoutMillis;
    }

    public void setVectorImageTimeoutMillis(long vectorImageTimeoutMillis) {
        this.vectorImageTimeoutMillis = vectorImageTimeoutMillis;
    }

    /** 업로드 파일 검사기. 크기 제한 등을 바꾸려면 직접 만들어 설정 */
    public XlsxSanitizer getSanitizer() {
        return sanitizer;
    }

    public void setSanitizer(XlsxSanitizer sanitizer) {
        this.sanitizer = sanitizer;
    }
}
