package com.samsung.docgen.core;

import java.security.SecureRandom;
import java.text.ParseException;
import java.text.SimpleDateFormat;
import java.util.Base64;
import java.util.Date;
import java.util.Locale;
import java.util.Optional;

import javax.xml.namespace.QName;

import org.apache.poi.ooxml.POIXMLDocument;
import org.apache.poi.ooxml.POIXMLProperties;
import org.apache.poi.poifs.crypt.HashAlgorithm;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.xmlbeans.XmlCursor;
import org.openxmlformats.schemas.officeDocument.x2006.customProperties.CTProperties;
import org.openxmlformats.schemas.officeDocument.x2006.customProperties.CTProperty;

/**
 * Office 산출물(xlsx·docx·pptx)에 {@link OutputOptions}의 보호 설정과 생성 이력을 넣고, 이력을 다시 읽습니다.
 *
 * <p>생성 이력은 화면에 보이지 않는 문서 속성에 저장합니다.
 * <ul>
 * <li>기본 속성(docProps/core.xml): 작성자(creator), 마지막 수정자(lastModifiedBy), 만든 날짜(created)</li>
 * <li>사용자 지정 속성(docProps/custom.xml): {@value #P_SYSTEM}, {@value #P_CREATOR}, {@value #P_TRACE},
 * {@value #P_AT} (Office의 "파일 → 정보 → 속성 → 고급 속성 → 사용자 지정"에서 보임)</li>
 * </ul>
 */
public final class OfficeOutput {

    /** 사용자 지정 속성 이름: 생성 시스템 */
    static final String P_SYSTEM = "GeneratedBy";
    /** 사용자 지정 속성 이름: 생성자 */
    static final String P_CREATOR = "CreatorId";
    /** 사용자 지정 속성 이름: 추적 ID */
    static final String P_TRACE = "TraceId";
    /** 사용자 지정 속성 이름: 생성 시각 (ISO 8601) */
    static final String P_AT = "GeneratedAt";

    private static final String SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static final SecureRandom RANDOM = new SecureRandom();

    private OfficeOutput() {
    }

    // ================================================================== 생성 이력

    /** 문서 속성에 생성 이력 저장 (값이 없는 항목은 건드리지 않음, 생성 시각은 항상 기록) */
    public static void provenance(POIXMLDocument doc, OutputOptions o) {
        if (o == null || !o.hasProvenance()) {
            return;
        }
        POIXMLProperties props = doc.getProperties();
        POIXMLProperties.CoreProperties core = props.getCoreProperties();
        Date at = o.effectiveCreatedAt();
        if (o.getCreator() != null) {
            core.setCreator(o.getCreator());
            core.setLastModifiedByUser(o.getCreator());
        }
        core.setCreated(Optional.of(at));
        POIXMLProperties.CustomProperties custom = props.getCustomProperties();
        put(custom, P_SYSTEM, o.getCreatorSystem());
        put(custom, P_CREATOR, o.getCreator());
        put(custom, P_TRACE, o.getTraceId());
        put(custom, P_AT, iso(at));
    }

    /** 사용자 지정 속성 하나 (같은 이름이 있으면 지우고 문자열로 새로 넣음: 형식이 다른 기존 값과 섞이지 않게) */
    private static void put(POIXMLProperties.CustomProperties custom, String name, String value) {
        if (value == null) {
            return;
        }
        CTProperties ct = custom.getUnderlyingProperties();
        for (int i = ct.sizeOfPropertyArray() - 1; i >= 0; i--) {
            if (name.equals(ct.getPropertyArray(i).getName())) {
                ct.removeProperty(i);
            }
        }
        custom.addProperty(name, value);
    }

    /** 문서 속성에서 생성 이력 읽기 */
    public static ProvenanceInfo readProvenance(POIXMLDocument doc) {
        POIXMLProperties props = doc.getProperties();
        POIXMLProperties.CustomProperties custom = props.getCustomProperties();
        String creator = text(custom, P_CREATOR);
        if (creator == null) {
            creator = blankToNull(props.getCoreProperties().getCreator());
        }
        Date at = parseIso(text(custom, P_AT));
        if (at == null) {
            at = props.getCoreProperties().getCreated();
        }
        return new ProvenanceInfo(creator, text(custom, P_SYSTEM), text(custom, P_TRACE), at);
    }

    /** 사용자 지정 속성의 문자열 값 (없거나 문자열이 아니면 null) */
    private static String text(POIXMLProperties.CustomProperties custom, String name) {
        CTProperty p = custom.getProperty(name);
        return p == null || !p.isSetLpwstr() ? null : blankToNull(p.getLpwstr());
    }

    // ================================================================== 보호

    /**
     * xlsx 편집 보호: 모든 시트 보호(잠긴 셀 수정 불가), 통합 문서 구조 보호(시트 추가·삭제·이름 바꾸기 불가),
     * "읽기 전용으로 열기 권장" 표시. 암호는 SHA-512 해시로 저장.
     */
    public static void protectXlsx(XSSFWorkbook wb, OutputOptions o) {
        if (o == null || !o.isReadOnly()) {
            return;
        }
        String pw = password(o);
        for (int i = 0; i < wb.getNumberOfSheets(); i++) {
            XSSFSheet s = wb.getSheetAt(i);
            s.setSheetPassword(pw, HashAlgorithm.sha512);
            s.enableLocking();
        }
        wb.setWorkbookPassword(pw, HashAlgorithm.sha512);
        wb.lockStructure();
        readOnlyRecommended(wb);
    }

    /**
     * workbook.xml에 &lt;fileSharing readOnlyRecommended="1"/&gt; 추가.
     * 경량 스키마에 CTFileSharing 클래스가 없어 XmlCursor로 직접 넣음 (순서: fileVersion 다음, 나머지 앞).
     */
    private static void readOnlyRecommended(XSSFWorkbook wb) {
        XmlCursor c = wb.getCTWorkbook().newCursor();
        try {
            if (!c.toFirstChild()) {
                return;
            }
            if ("fileVersion".equals(c.getName().getLocalPart()) && !c.toNextSibling()) {
                return;
            }
            if ("fileSharing".equals(c.getName().getLocalPart())) {
                c.setAttributeText(new QName("readOnlyRecommended"), "1");
                return;
            }
            c.beginElement(new QName(SML, "fileSharing"));
            c.insertAttributeWithValue("readOnlyRecommended", "1");
        } finally {
            c.dispose();
        }
    }

    /**
     * pptx 편집 보호: presentation.xml에 쓰기 암호(p:modifyVerifier, SHA-512 해시) 추가.
     * PowerPoint는 파일을 열 때 암호를 묻고, 암호가 없으면 "읽기 전용"으로 엽니다.
     * 경량 스키마에 CTModifyVerifier가 없을 수 있어 XmlCursor로 넣음 (순서: extLst 앞, 없으면 맨 끝).
     */
    public static void protectPptx(org.apache.poi.xslf.usermodel.XMLSlideShow ppt, OutputOptions o) {
        if (o == null || !o.isReadOnly()) {
            return;
        }
        byte[] salt = new byte[16];
        RANDOM.nextBytes(salt);
        int spin = 100000;
        byte[] hash = org.apache.poi.poifs.crypt.CryptoFunctions.hashPassword(password(o), HashAlgorithm.sha512,
                salt, spin, false);
        String pml = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XmlCursor c = ppt.getCTPresentation().newCursor();
        try {
            // 기존 쓰기 암호는 지우고, extLst 앞(없으면 맨 끝)에 새로 넣음
            boolean beforeExt = false;
            if (c.toFirstChild()) {
                while (true) {
                    String n = c.getName().getLocalPart();
                    if ("modifyVerifier".equals(n)) {
                        c.removeXml();   // 커서는 다음 형제 앞으로 이동
                        if (c.isStart()) {
                            continue;
                        }
                        break;
                    }
                    if ("extLst".equals(n)) {
                        beforeExt = true;
                        break;
                    }
                    if (!c.toNextSibling()) {
                        break;
                    }
                }
            }
            if (!beforeExt) {
                c.dispose();
                c = ppt.getCTPresentation().newCursor();
                c.toEndToken();
            }
            c.beginElement(new QName(pml, "modifyVerifier"));
            c.insertAttributeWithValue("algorithmName", "SHA-512");
            c.insertAttributeWithValue("hashValue", Base64.getEncoder().encodeToString(hash));
            c.insertAttributeWithValue("saltValue", Base64.getEncoder().encodeToString(salt));
            c.insertAttributeWithValue("spinValue", Integer.toString(spin));
        } finally {
            c.dispose();
        }
    }

    /** 보호 암호 (지정하지 않으면 무작위: 아무도 풀 수 없음) */
    public static String password(OutputOptions o) {
        if (o.getOwnerPassword() != null) {
            return o.getOwnerPassword();
        }
        byte[] b = new byte[18];
        RANDOM.nextBytes(b);
        return Base64.getUrlEncoder().withoutPadding().encodeToString(b);
    }

    // ================================================================== 날짜

    /** ISO 8601 (예: 2026-12-09T10:15:30+09:00) */
    static String iso(Date d) {
        return new SimpleDateFormat("yyyy-MM-dd'T'HH:mm:ssXXX", Locale.ROOT).format(d);
    }

    /** ISO 8601 해석 (틀리면 null) */
    static Date parseIso(String s) {
        if (s == null) {
            return null;
        }
        try {
            return new SimpleDateFormat("yyyy-MM-dd'T'HH:mm:ssXXX", Locale.ROOT).parse(s);
        } catch (ParseException e) {
            return null;
        }
    }

    static String blankToNull(String s) {
        return s == null || s.trim().isEmpty() ? null : s;
    }
}
