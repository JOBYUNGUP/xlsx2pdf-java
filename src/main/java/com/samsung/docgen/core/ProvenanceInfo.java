package com.samsung.docgen.core;

import java.util.Date;
import com.samsung.docgen.template.DocumentValueReader;

/**
 * 산출물에 저장된 생성 이력 ({@link OutputOptions}로 넣은 값). 값이 없으면 null.
 *
 * <p>{@link DocumentValueReader#readProvenance(java.io.File)}가 돌려줍니다. 변경할 수 없는 값 객체입니다.
 */
public final class ProvenanceInfo {

    private final String creator;
    private final String creatorSystem;
    private final String traceId;
    private final Date createdAt;

    ProvenanceInfo(String creator, String creatorSystem, String traceId, Date createdAt) {
        this.creator = creator;
        this.creatorSystem = creatorSystem;
        this.traceId = traceId;
        this.createdAt = createdAt == null ? null : new Date(createdAt.getTime());
    }

    /** 생성자 */
    public String getCreator() {
        return creator;
    }

    /** 생성 시스템 */
    public String getCreatorSystem() {
        return creatorSystem;
    }

    /** 추적 ID */
    public String getTraceId() {
        return traceId;
    }

    /** 생성 시각 */
    public Date getCreatedAt() {
        return createdAt == null ? null : new Date(createdAt.getTime());
    }

    /** 이력이 하나라도 있는지 */
    public boolean isPresent() {
        return creator != null || creatorSystem != null || traceId != null;
    }

    @Override
    public String toString() {
        return "생성자=" + creator + ", 생성 시스템=" + creatorSystem + ", 추적 ID=" + traceId + ", 생성 시각="
                + (createdAt == null ? null : OfficeOutput.iso(createdAt));
    }
}
