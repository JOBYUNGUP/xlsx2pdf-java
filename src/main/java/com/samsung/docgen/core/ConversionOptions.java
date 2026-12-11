package com.samsung.docgen.core;

import java.io.File;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.List;
import java.util.Locale;
import com.samsung.docgen.template.FieldLocator;
import com.samsung.docgen.security.OoxmlSanitizer;

/**
 * XlsxToPdfConverter 설정. Spring XML에서 property로 설정할 수 있도록 JavaBean 형식으로 작성했습니다.
 * 변환기를 만든 뒤에 값을 바꾸면 안 됩니다 (변환기 생성 시점의 값으로 동작).
  * <p>설정 묶음:
  * <ul>
  * <li>글꼴: 글꼴 폴더, 기본·대체 글꼴, 이름 바꿔 쓰기(서버에 없는 글꼴 → 폭이 같은 글꼴)</li>
  * <li>표시: 지역(숫자·날짜 형식), 차트·도형·벡터 그림 출력 여부, 쪽 번호, 하이퍼링크, 문서 제목</li>
  * <li>HTML: 최대 크기, 눈금선, 왕복용 데이터, 그림 배율</li>
  * <li>자원 제한: 동시 변환 수, 시간, 쪽·셀·그림 수, 그림 크기, 업로드 검사기 — 외부 사용자 파일로부터
  * 서버를 보호하는 값이므로 함부로 크게 하지 마세요</li>
  * </ul>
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

    /** 글꼴 이름 바꿔 쓰기 표 (원래 이름 → 대신 쓸 글꼴). 원래 글꼴이 서버에 없을 때만 사용 */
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
    private OoxmlSanitizer sanitizer = new OoxmlSanitizer();

    /** 운영체제별 기본 글꼴 폴더 */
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

    /** 차트 출력 여부 (false면 차트 자리를 비워 둠). 기본 true */
    public boolean isRenderCharts() {
        return renderCharts;
    }

    public void setRenderCharts(boolean renderCharts) {
        this.renderCharts = renderCharts;
    }

    /** 도형·글상자 출력 여부. 기본 true */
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

    // ------------------------------------------------------------------ HTML 변환

    private Boolean htmlGridlines;
    private boolean htmlRoundTripData = true;
    private boolean htmlFieldLocators = true;
    private float htmlImageScale = 2f;
    private long htmlMaxBytes = 100L << 20;

    /** HTML → 엑셀 변환에서 받을 HTML 최대 크기 (바이트, 기본 100MB: 그림이 data URI로 들어 있어 xlsx보다 큼) */
    public long getHtmlMaxBytes() {
        return htmlMaxBytes;
    }

    public void setHtmlMaxBytes(long htmlMaxBytes) {
        if (htmlMaxBytes < 1024) {
            throw new IllegalArgumentException("htmlMaxBytes가 너무 작습니다.");
        }
        this.htmlMaxBytes = htmlMaxBytes;
    }

    /** HTML에 눈금선 표시. null(기본)이면 시트의 "눈금선 표시" 설정을 따름 */
    public Boolean getHtmlGridlines() {
        return htmlGridlines;
    }

    public void setHtmlGridlines(Boolean htmlGridlines) {
        this.htmlGridlines = htmlGridlines;
    }

    /**
     * HTML에 원래 값·수식·표시 형식·열 너비·인쇄 설정을 함께 저장해 HtmlToXlsxConverter로 원래 엑셀을 복원할 수 있게 함 (기본 true).
     * 끄면 HTML이 조금 작아지지만 엑셀로 되돌릴 때 화면에 보이는 값(문자열)만 복원됩니다.
     */
    public boolean isHtmlRoundTripData() {
        return htmlRoundTripData;
    }

    public void setHtmlRoundTripData(boolean htmlRoundTripData) {
        this.htmlRoundTripData = htmlRoundTripData;
    }

    /**
     * HTML의 셀·글자 묶음에 위치 문자열(data-loc, {@link FieldLocator} 형식)을 넣음 (기본 true).
     * 화면에서 사용자가 고른 위치를 좌표 기준정보로 저장할 때 씁니다. 끄면 HTML이 조금 작아집니다.
     */
    public boolean isHtmlFieldLocators() {
        return htmlFieldLocators;
    }

    public void setHtmlFieldLocators(boolean htmlFieldLocators) {
        this.htmlFieldLocators = htmlFieldLocators;
    }

    /** HTML에 그림으로 넣는 도형·차트의 해상도 배율 (1~4, 기본 2: 고해상도 화면에서도 선명) */
    public float getHtmlImageScale() {
        return htmlImageScale;
    }

    public void setHtmlImageScale(float htmlImageScale) {
        if (htmlImageScale < 1 || htmlImageScale > 4) {
            throw new IllegalArgumentException("htmlImageScale은 1~4 사이여야 합니다.");
        }
        this.htmlImageScale = htmlImageScale;
    }

    /** 동시에 실행할 수 있는 변환 수 (넘는 요청은 차례를 기다림: CPU·메모리 보호). 기본 2 */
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

    /** 출력 쪽 수 상한. 넘으면 ConversionLimitException. 기본 500 */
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

    /** 변환 1건에서 그릴 그림 수 상한 (넘는 그림은 생략하고 보고서에 기록). 기본 500 */
    public int getMaxImages() {
        return maxImages;
    }

    public void setMaxImages(int maxImages) {
        this.maxImages = maxImages;
    }

    /** EMF/WMF 그림 하나를 그리는 데 허용하는 시간(ms). 넘으면 그 그림은 생략. 기본 10초 */
    public long getVectorImageTimeoutMillis() {
        return vectorImageTimeoutMillis;
    }

    public void setVectorImageTimeoutMillis(long vectorImageTimeoutMillis) {
        this.vectorImageTimeoutMillis = vectorImageTimeoutMillis;
    }

    /** 업로드 파일 검사기. 크기 제한 등을 바꾸려면 직접 만들어 설정 */
    public OoxmlSanitizer getSanitizer() {
        return sanitizer;
    }

    public void setSanitizer(OoxmlSanitizer sanitizer) {
        this.sanitizer = sanitizer;
    }
}
