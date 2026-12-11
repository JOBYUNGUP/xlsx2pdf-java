package com.samsung.docgen.core;

import java.util.Date;
import com.samsung.docgen.template.DocumentValueReader;

/**
 * 산출물 저장 옵션: 보호 설정과 생성 이력.
 *
 * <h3>보호</h3>
 * <ul>
 * <li>{@code readOnly}: 편집 보호
 *   <ul>
 *   <li>xlsx: 모든 시트 보호 + 통합 문서 구조 보호 + "읽기 전용으로 열기 권장"</li>
 *   <li>docx: 문서 보호(읽기 전용) 강제</li>
 *   <li>pptx: 쓰기 암호(modifyVerifier): PowerPoint가 열 때 "읽기 전용"을 권함</li>
 *   <li>pdf: 수정·주석·양식 채우기 권한 없음 (암호화)</li>
 *   </ul></li>
 * <li>{@code noPrint}, {@code noCopy}: PDF에만 적용 (암호화 권한). Office 형식에는 인쇄·복사를 막는 기능이 없습니다.</li>
 * <li>{@code ownerPassword}: 보호를 풀 때 쓰는 암호. 지정하지 않으면 무작위 암호를 만들어 아무도 풀 수 없게 됩니다.</li>
 * <li>{@code openPassword}: PDF를 열 때 필요한 암호 (PDF만, 없으면 누구나 열 수 있음)</li>
 * </ul>
 * Office 문서의 보호는 "실수로 고치지 않게" 하는 수준입니다. 파일을 직접 고치면 풀 수 있으므로 원본 보관·위변조 확인은
 * 응용 시스템에서 해시 등으로 따로 해야 합니다.
 *
 * <h3>생성 이력 (화면에 보이지 않는 문서 속성)</h3>
 * <ul>
 * <li>Office: 문서 속성의 작성자·마지막 수정자(creator), 사용자 지정 속성 GeneratedBy(creatorSystem),
 *   CreatorId(creator), TraceId, GeneratedAt</li>
 * <li>PDF: 문서 정보(Author, Creator, Producer, 사용자 키 TraceId·GeneratedBy·GeneratedAt)와 XMP 메타데이터</li>
 * </ul>
 * 저장한 값은 {@link DocumentValueReader#readProvenance(java.io.File)}로 다시 읽을 수 있습니다.
 *
 * <p>변경 가능한 설정 객체입니다 (스레드 간 공유하지 말 것). 각 setter는 자신을 돌려줘 이어 쓸 수 있습니다.
 */
public final class OutputOptions {

    /** 문자열 속성 최대 길이 */
    static final int MAX_TEXT = 200;

    private boolean readOnly;
    private boolean noPrint;
    private boolean noCopy;
    private String ownerPassword;
    private String openPassword;
    private String creator;
    private String creatorSystem;
    private String traceId;
    private Date createdAt;
    private boolean flattenForm;

    /** 보호·이력 모두 없음 */
    public OutputOptions() {
    }

    /** PDF 양식 채우기 후 양식 필드를 평탄화할지 (필드가 일반 내용으로 바뀌어 더는 고칠 수 없음, PDF만) */
    public boolean isFlattenForm() {
        return flattenForm;
    }

    /** @see #isFlattenForm() */
    public OutputOptions setFlattenForm(boolean flattenForm) {
        this.flattenForm = flattenForm;
        return this;
    }

    /** 편집 보호 */
    public boolean isReadOnly() {
        return readOnly;
    }

    public OutputOptions setReadOnly(boolean readOnly) {
        this.readOnly = readOnly;
        return this;
    }

    /** 인쇄 금지 (PDF만) */
    public boolean isNoPrint() {
        return noPrint;
    }

    public OutputOptions setNoPrint(boolean noPrint) {
        this.noPrint = noPrint;
        return this;
    }

    /** 내용 복사 금지 (PDF만) */
    public boolean isNoCopy() {
        return noCopy;
    }

    public OutputOptions setNoCopy(boolean noCopy) {
        this.noCopy = noCopy;
        return this;
    }

    /** 보호 해제 암호 (null이면 무작위) */
    public String getOwnerPassword() {
        return ownerPassword;
    }

    public OutputOptions setOwnerPassword(String ownerPassword) {
        this.ownerPassword = check(ownerPassword, "보호 해제 암호");
        return this;
    }

    /** PDF 열기 암호 (null이면 없음) */
    public String getOpenPassword() {
        return openPassword;
    }

    public OutputOptions setOpenPassword(String openPassword) {
        this.openPassword = check(openPassword, "열기 암호");
        return this;
    }

    /** 생성자 (사용자 ID·이름) */
    public String getCreator() {
        return creator;
    }

    public OutputOptions setCreator(String creator) {
        this.creator = check(creator, "생성자");
        return this;
    }

    /** 생성 시스템 이름 */
    public String getCreatorSystem() {
        return creatorSystem;
    }

    public OutputOptions setCreatorSystem(String creatorSystem) {
        this.creatorSystem = check(creatorSystem, "생성 시스템");
        return this;
    }

    /** 추적 ID (응용 시스템의 산출물·요청 번호 등) */
    public String getTraceId() {
        return traceId;
    }

    public OutputOptions setTraceId(String traceId) {
        this.traceId = check(traceId, "추적 ID");
        return this;
    }

    /** 생성 시각 (null이면 저장하는 시각) */
    public Date getCreatedAt() {
        return createdAt == null ? null : new Date(createdAt.getTime());
    }

    public OutputOptions setCreatedAt(Date createdAt) {
        this.createdAt = createdAt == null ? null : new Date(createdAt.getTime());
        return this;
    }

    /** PDF 암호화가 필요한지 */
    boolean needsPdfEncryption() {
        return readOnly || noPrint || noCopy || openPassword != null;
    }

    /** 이력 값이 하나라도 있는지 */
    boolean hasProvenance() {
        return creator != null || creatorSystem != null || traceId != null;
    }

    /** 실제로 쓸 생성 시각 */
    Date effectiveCreatedAt() {
        return createdAt == null ? new Date() : new Date(createdAt.getTime());
    }

    /** 길이·제어 문자 검사 (빈 문자열은 null로) */
    private static String check(String v, String what) {
        if (v == null || v.isEmpty()) {
            return null;
        }
        if (v.length() > MAX_TEXT) {
            throw new IllegalArgumentException(what + "은(는) " + MAX_TEXT + "자를 넘을 수 없습니다.");
        }
        for (int i = 0; i < v.length(); i++) {
            if (Character.isISOControl(v.charAt(i))) {
                throw new IllegalArgumentException(what + "에 제어 문자가 있습니다.");
            }
        }
        return v;
    }
}
