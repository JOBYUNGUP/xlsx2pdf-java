package com.samsung.docgen.core;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.Calendar;
import java.util.Date;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDDocumentInformation;
import org.apache.pdfbox.pdmodel.common.PDMetadata;
import org.apache.pdfbox.pdmodel.encryption.AccessPermission;
import org.apache.pdfbox.pdmodel.encryption.StandardProtectionPolicy;

/**
 * PDF 산출물에 {@link OutputOptions}의 생성 이력과 보호(암호화 권한)를 넣고, 이력을 다시 읽습니다.
 *
 * <ul>
 * <li>생성 이력: 문서 정보 사전(Author = 생성자, Creator = 생성 시스템, 사용자 키
 * {@value OfficeOutput#P_CREATOR}·{@value OfficeOutput#P_SYSTEM}·{@value OfficeOutput#P_TRACE}·{@value OfficeOutput#P_AT})과
 * 같은 내용의 XMP 메타데이터(dc:creator, xmp:CreatorTool, xmp:CreateDate, 이 모듈 이름공간의 TraceId 등).
 * XMP는 xmpbox 의존성을 늘리지 않으려고 XML 문자열로 직접 만듭니다.</li>
 * <li>보호: AES-128 암호화 + 권한 (인쇄·복사·수정 금지). 열기 암호가 없으면 누구나 열 수 있고 권한만 제한됩니다.
 * 권한은 PDF 뷰어가 지키는 약속이므로, 위변조 확인은 응용 시스템에서 해시 등으로 따로 해야 합니다.</li>
 * </ul>
 * 저장(save) 직전에 {@link #apply(PDDocument, OutputOptions)}를 부릅니다.
 */
public final class PdfOutput {

    /** XMP 사용자 이름공간 (이 모듈의 생성 이력) */
    static final String NS = "urn:xlsx2pdf:provenance:1";

    private PdfOutput() {
    }

    /** 생성 이력과 보호를 문서에 적용 (o가 null이면 아무것도 안 함) */
    public static void apply(PDDocument doc, OutputOptions o) throws IOException {
        if (o == null) {
            return;
        }
        if (o.hasProvenance()) {
            provenance(doc, o);
        }
        if (o.needsPdfEncryption()) {
            AccessPermission ap = new AccessPermission();
            boolean ro = o.isReadOnly();
            ap.setCanModify(!ro);
            ap.setCanModifyAnnotations(!ro);
            ap.setCanFillInForm(!ro);
            ap.setCanAssembleDocument(!ro);
            ap.setCanPrint(!o.isNoPrint());
            ap.setCanPrintFaithful(!o.isNoPrint());
            ap.setCanExtractContent(!o.isNoCopy());
            ap.setCanExtractForAccessibility(true);   // 화면 낭독기는 허용 (접근성)
            String user = o.getOpenPassword() == null ? "" : o.getOpenPassword();
            StandardProtectionPolicy p = new StandardProtectionPolicy(OfficeOutput.password(o), user, ap);
            p.setEncryptionKeyLength(128);
            p.setPreferAES(true);
            doc.protect(p);
        }
    }

    /** 문서 정보 사전과 XMP에 생성 이력 저장 */
    private static void provenance(PDDocument doc, OutputOptions o) throws IOException {
        Date at = o.effectiveCreatedAt();
        Calendar cal = Calendar.getInstance();
        cal.setTime(at);
        PDDocumentInformation info = doc.getDocumentInformation();
        if (o.getCreator() != null) {
            info.setAuthor(o.getCreator());
            info.setCustomMetadataValue(OfficeOutput.P_CREATOR, o.getCreator());
        }
        if (o.getCreatorSystem() != null) {
            info.setCreator(o.getCreatorSystem());
            info.setCustomMetadataValue(OfficeOutput.P_SYSTEM, o.getCreatorSystem());
        }
        if (o.getTraceId() != null) {
            info.setCustomMetadataValue(OfficeOutput.P_TRACE, o.getTraceId());
        }
        info.setCustomMetadataValue(OfficeOutput.P_AT, OfficeOutput.iso(at));
        info.setCreationDate(cal);
        doc.setDocumentInformation(info);

        String producer = info.getProducer();
        StringBuilder x = new StringBuilder();
        x.append("<?xpacket begin=\"﻿\" id=\"W5M0MpCehiHzreSzNTczkc9d\"?>\n")
                .append("<x:xmpmeta xmlns:x=\"adobe:ns:meta/\">")
                .append("<rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\">")
                .append("<rdf:Description rdf:about=\"\"")
                .append(" xmlns:dc=\"http://purl.org/dc/elements/1.1/\"")
                .append(" xmlns:xmp=\"http://ns.adobe.com/xap/1.0/\"")
                .append(" xmlns:pdf=\"http://ns.adobe.com/pdf/1.3/\"")
                .append(" xmlns:prov=\"").append(NS).append("\">");
        if (info.getTitle() != null) {
            x.append("<dc:title><rdf:Alt><rdf:li xml:lang=\"x-default\">").append(esc(info.getTitle()))
                    .append("</rdf:li></rdf:Alt></dc:title>");
        }
        if (o.getCreator() != null) {
            x.append("<dc:creator><rdf:Seq><rdf:li>").append(esc(o.getCreator())).append("</rdf:li></rdf:Seq></dc:creator>");
            x.append("<prov:CreatorId>").append(esc(o.getCreator())).append("</prov:CreatorId>");
        }
        if (o.getCreatorSystem() != null) {
            x.append("<xmp:CreatorTool>").append(esc(o.getCreatorSystem())).append("</xmp:CreatorTool>");
            x.append("<prov:GeneratedBy>").append(esc(o.getCreatorSystem())).append("</prov:GeneratedBy>");
        }
        if (producer != null) {
            x.append("<pdf:Producer>").append(esc(producer)).append("</pdf:Producer>");
        }
        if (o.getTraceId() != null) {
            x.append("<prov:TraceId>").append(esc(o.getTraceId())).append("</prov:TraceId>");
        }
        x.append("<xmp:CreateDate>").append(OfficeOutput.iso(at)).append("</xmp:CreateDate>");
        x.append("<prov:GeneratedAt>").append(OfficeOutput.iso(at)).append("</prov:GeneratedAt>");
        x.append("</rdf:Description></rdf:RDF></x:xmpmeta>\n<?xpacket end=\"w\"?>");
        PDMetadata md = new PDMetadata(doc, new ByteArrayInputStream(x.toString().getBytes(StandardCharsets.UTF_8)));
        doc.getDocumentCatalog().setMetadata(md);
    }

    /** 문서 정보 사전에서 생성 이력 읽기 */
    public static ProvenanceInfo readProvenance(PDDocument doc) {
        PDDocumentInformation info = doc.getDocumentInformation();
        String creator = OfficeOutput.blankToNull(info.getCustomMetadataValue(OfficeOutput.P_CREATOR));
        if (creator == null) {
            creator = OfficeOutput.blankToNull(info.getAuthor());
        }
        String system = OfficeOutput.blankToNull(info.getCustomMetadataValue(OfficeOutput.P_SYSTEM));
        String trace = OfficeOutput.blankToNull(info.getCustomMetadataValue(OfficeOutput.P_TRACE));
        Date at = OfficeOutput.parseIso(info.getCustomMetadataValue(OfficeOutput.P_AT));
        if (at == null && info.getCreationDate() != null) {
            at = info.getCreationDate().getTime();
        }
        return new ProvenanceInfo(creator, system, trace, at);
    }

    /** XML 글자 이스케이프 */
    private static String esc(String s) {
        StringBuilder sb = new StringBuilder(s.length() + 8);
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            switch (c) {
                case '<':
                    sb.append("&lt;");
                    break;
                case '>':
                    sb.append("&gt;");
                    break;
                case '&':
                    sb.append("&amp;");
                    break;
                case '"':
                    sb.append("&quot;");
                    break;
                default:
                    sb.append(c);
            }
        }
        return sb.toString();
    }
}
