package com.samsung.docgen.security;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.FilterInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.Enumeration;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipException;
import java.util.zip.ZipFile;
import java.util.zip.ZipOutputStream;

import javax.xml.parsers.DocumentBuilder;
import javax.xml.parsers.DocumentBuilderFactory;
import javax.xml.parsers.ParserConfigurationException;
import javax.xml.stream.XMLInputFactory;
import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;
import javax.xml.transform.OutputKeys;
import javax.xml.transform.Transformer;
import javax.xml.transform.TransformerFactory;
import javax.xml.transform.dom.DOMSource;
import javax.xml.transform.stream.StreamResult;

import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NodeList;
import org.xml.sax.SAXException;
import com.samsung.docgen.core.XlsxSecurityException;

/**
 * 외부에서 업로드된 xlsx를 POI로 열기 전에 검사하고 정리합니다. (JDK만 사용)
 *
 * <h3>거부 (XlsxSecurityException)</h3>
 * <ul>
 * <li>ZIP이 아니거나 손상된 파일, 크기·항목 수·압축 해제 크기 초과 (zip bomb)</li>
 * <li>경로 조작 항목명(.., 절대 경로, 역슬래시 등), 중복 항목명</li>
 * <li>xlsx가 아닌 형식: xlsm(매크로), xlsb, xltx/xltm(서식 파일)</li>
 * <li>매크로(vbaProject), ActiveX, OLE 개체, 외부 통합 문서 연결(DDE 포함), 데이터 연결/쿼리</li>
 * <li>XML의 DOCTYPE/ENTITY 선언 (XXE)</li>
 * <li>외부 접근 함수: WEBSERVICE, RTD, CALL, REGISTER.ID, IMAGE, DDE, EXEC, 외부 참조 [n]</li>
 * <li>이미지가 아닌 미디어 파일, 외부 주소를 참조하는 SVG/VML</li>
 * </ul>
 *
 * <h3>무력화 후 계속 진행 (대상 주소를 about:blank로 바꾸고 Report에 기록)</h3>
 * <ul>
 * <li>외부 주소를 가리키는 연결 이미지 등 모든 외부 관계(TargetMode="External")</li>
 * <li>http/https/mailto 외의 하이퍼링크 (file://, \\서버\공유, C:\... 등)</li>
 * </ul>
 *
 * 스레드 안전합니다.
 */
public class OoxmlSanitizer {

    static final String MAIN_TYPE =
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
    private static final String HYPERLINK_TYPE_SUFFIX = "/hyperlink";
    private static final String MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    /** 문서 종류별 검사 규칙 */
    public enum Kind {
        XLSX("xlsx", "xl/",
                new String[] {MAIN_TYPE},
                new String[] {"macroenabled", "vbaproject", "activex", "oleobject", "sheet.binary", "template.main",
                    "externallink", "connections+xml", "querytable", "macrosheet", "dialogsheet"},
                new String[] {"xl/activex/", "xl/embeddings/", "xl/externallinks/", "xl/querytables/",
                    "xl/macrosheets/", "xl/dialogsheets/", "customui/", "xl/connections.xml"},
                new String[0]),
        /** 프레젠테이션: 포함된 개체(OLE)·소리·동영상은 미리 보기 그림만 남기고 제거 */
        PPTX("pptx", "ppt/",
                new String[] {
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                    "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
                    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"},
                new String[] {"macroenabled", "vbaproject", "activex"},
                new String[] {"ppt/activex/", "customui/"},
                new String[] {"ppt/embeddings/"}),
        /** 문서: 포함된 개체(OLE)는 미리 보기 그림만 남기고 제거 */
        DOCX("docx", "word/",
                new String[] {
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"},
                new String[] {"macroenabled", "vbaproject", "activex"},
                new String[] {"word/activex/", "customui/"},
                new String[] {"word/embeddings/"});

        /** 확장자 (메시지용) */
        public final String ext;
        /** 미디어 폴더 (예: ppt/media/, 그림이 아닌 소리·동영상은 pptx·docx에서 제거) */
        final String media;
        /** 주 문서로 인정하는 내용 형식 (하나는 있어야 함) */
        final String[] mainTypes;
        /** 들어 있으면 파일 전체를 거부하는 내용 형식 일부 문자열 (매크로, VBA, ActiveX …) */
        final String[] forbiddenTypes;
        /** 들어 있으면 거부하는 항목 경로 */
        final String[] forbiddenPrefixes;
        /** 거부하지 않고 조용히 제거하는 항목 경로 (포함된 개체 등, 보고서에 기록) */
        final String[] removablePrefixes;

        /** 파일 종류별 검사 규칙 (확장자, 본문 뿌리 요소, 허용·금지 내용 형식, 금지·제거 경로) */
        Kind(String ext, String root, String[] mainTypes, String[] forbiddenTypes, String[] forbiddenPrefixes,
                String[] removablePrefixes) {
            this.ext = ext;
            this.media = root + "media/";
            this.mainTypes = mainTypes;
            this.forbiddenTypes = forbiddenTypes;
            this.forbiddenPrefixes = forbiddenPrefixes;
            this.removablePrefixes = removablePrefixes;
        }
    }
    /** 그림 파일 확장자 (pptx·docx 미디어 폴더에서 이 밖의 파일(소리·동영상 등)은 제거) */
    private static final Set<String> IMAGE_EXTENSIONS = new HashSet<String>(Arrays.asList(
            "png", "jpg", "jpeg", "jfif", "gif", "bmp", "dib", "tif", "tiff", "emf", "wmf", "svg"));
    /** 수식이 들어 있는 XML 요소 이름 (셀 수식, 조건부 서식·데이터 유효성 수식, 이름 정의) */
    private static final Set<String> FORMULA_ELEMENTS = new HashSet<String>(Arrays.asList(
            "f", "formula", "formula1", "formula2", "definedName"));

    /**
     * 외부에 접근하거나 프로그램을 실행할 수 있는 함수. 서버에서 계산하지 않더라도 결과 파일을 사용자가 Excel에서
     * 열면 실행될 수 있으므로 거부합니다.
     */
    private static final Pattern DANGEROUS_FUNCTION = Pattern.compile(
            "(?i)(?:^|[^A-Za-z0-9_.])(?:_xlfn\\.|_xlws\\.)?"
                    + "(WEBSERVICE|RTD|CALL|REGISTER\\.ID|IMAGE|DDE|EXEC)\\s*\\(");
    /** 외부 통합 문서 참조 ([1]Sheet1!A1 형식) */
    private static final Pattern EXTERNAL_REFERENCE = Pattern.compile("\\[\\d+\\][^\\[\\](),;]*!");
    /** XML 안의 외부 주소 (href/src/url에 http:, file:, \서버, // 등. data: 주소는 허용) */
    private static final Pattern EXTERNAL_URL_IN_MARKUP = Pattern.compile(
            "(?i)(?:href|src|url)\\s*[=(]\\s*[\"']?\\s*(?:(?!data:)[a-z][a-z0-9+.-]*:|\\\\\\\\|//)");
    /** DTD·개체 선언 (XXE·billion laughs 공격 차단: 파서 설정과 별도로 한 번 더 검사) */
    private static final Pattern DTD = Pattern.compile("<!(?:DOCTYPE|ENTITY)", Pattern.CASE_INSENSITIVE);

    /** 업로드 파일 크기 상한 */
    private final long maxFileBytes;
    /** zip 안 항목 수 상한 */
    private final int maxEntries;
    /** 항목 하나의 압축 해제 크기 상한 (zip bomb 방지) */
    private final long maxEntryBytes;
    /** 모든 항목의 압축 해제 크기 합계 상한 */
    private final long maxTotalBytes;

    /**
     * 기본값: 파일 20MB, 항목 3,000개, 항목당 압축 해제 50MB, 전체 압축 해제 150MB.
     * POI는 XML 전체를 메모리에 올리므로 압축 해제 크기가 곧 메모리 사용량을 좌우합니다.
     */
    public OoxmlSanitizer() {
        this(20L << 20, 3000, 50L << 20, 150L << 20);
    }

    /**
     * 제한 값을 직접 지정합니다.
     *
     * @param maxFileBytes  업로드 파일 크기 상한 (바이트)
     * @param maxEntries    zip 안 항목 수 상한
     * @param maxEntryBytes 항목 하나의 압축 해제 크기 상한 (바이트)
     * @param maxTotalBytes 압축 해제 크기 합계 상한 (바이트)
     */
    public OoxmlSanitizer(long maxFileBytes, int maxEntries, long maxEntryBytes, long maxTotalBytes) {
        this.maxFileBytes = maxFileBytes;
        this.maxEntries = maxEntries;
        this.maxEntryBytes = maxEntryBytes;
        this.maxTotalBytes = maxTotalBytes;
    }

    /** 업로드 파일 크기 상한 (바이트) */
    public long getMaxFileBytes() {
        return maxFileBytes;
    }

    /**
     * source를 검사하고, 정리된 파일을 target에 씁니다.
     *
     * @return 제거한 항목 목록 (감사 로그용)
     * @throws XlsxSecurityException 허용하지 않는 내용이 있는 경우
     */
    public Report sanitize(Path source, Path target) throws IOException {
        return sanitize(source, target, Kind.XLSX);
    }

    /** 문서 종류를 지정해 검사 (pptx, docx 변환기에서 사용) */
    public Report sanitize(Path source, Path target, Kind kind) throws IOException {
        if (Files.size(source) > maxFileBytes) {
            throw new XlsxSecurityException("파일 크기가 제한(" + (maxFileBytes >> 20) + "MB)을 초과합니다.");
        }
        if (!startsWithZipSignature(source)) {
            throw new XlsxSecurityException(kind.ext + " 파일이 아닙니다.");
        }

        Report report = new Report();
        Map<String, byte[]> rewritten = new HashMap<String, byte[]>();

        try (ZipFile zip = new ZipFile(source.toFile(), StandardCharsets.UTF_8)) {
            List<ZipEntry> entries = listEntries(zip, kind);
            Set<String> names = new HashSet<String>();
            for (ZipEntry e : entries) {
                names.add(e.getName());
            }

            checkContentTypes(zip, kind);

            // 제거할 항목 (포함된 개체, 그림이 아닌 미디어): 가리키는 관계는 외부 빈 주소로 바꿈
            Set<String> removed = new HashSet<String>();
            for (ZipEntry e : entries) {
                String lower = e.getName().toLowerCase(Locale.ROOT);
                boolean remove = false;
                for (String prefix : kind.removablePrefixes) {
                    remove |= lower.startsWith(prefix);
                }
                if (kind != Kind.XLSX && lower.startsWith(kind.media) && !IMAGE_EXTENSIONS.contains(extension(lower))) {
                    remove = true;
                }
                if (remove) {
                    removed.add(e.getName());
                    report.add((lower.startsWith(kind.media) ? "소리·동영상 제거: " : "포함된 개체 제거: ") + e.getName());
                }
            }

            long[] total = {0};
            List<ZipEntry> kept = new ArrayList<ZipEntry>();
            for (ZipEntry e : entries) {
                String name = e.getName();
                String lower = name.toLowerCase(Locale.ROOT);

                for (String prefix : kind.forbiddenPrefixes) {
                    if (lower.startsWith(prefix)) {
                        throw new XlsxSecurityException(
                                "매크로, ActiveX, OLE 개체, 외부 연결이 포함된 파일은 변환할 수 없습니다. (" + name + ")");
                    }
                }
                if (lower.contains("vbaproject")) {
                    throw new XlsxSecurityException("매크로가 포함된 파일은 변환할 수 없습니다.");
                }
                if (removed.contains(name)) {
                    drain(zip, e, total);   // 크기 제한만 확인하고 내보내지 않음
                    continue;
                }
                kept.add(e);
                if (lower.startsWith(kind.media)) {
                    if (!IMAGE_EXTENSIONS.contains(extension(lower))) {
                        throw new XlsxSecurityException("허용하지 않는 미디어 파일이 포함되어 있습니다. (" + name + ")");
                    }
                }

                if (lower.endsWith(".rels")) {
                    byte[] data = read(zip, e, total);
                    byte[] cleaned = cleanRelationships(name, data, removed, report, kind);
                    if (cleaned != null) {
                        rewritten.put(name, cleaned);
                    }
                } else if (lower.endsWith(".xml")) {
                    scanXml(zip, e, total, kind);
                } else if (lower.endsWith(".vml") || lower.endsWith(".svg")) {
                    byte[] data = read(zip, e, total);
                    String text = decode(data);
                    if (DTD.matcher(text).find()) {
                        throw new XlsxSecurityException("DTD 선언이 포함된 파일은 변환할 수 없습니다. (" + name + ")");
                    }
                    if (EXTERNAL_URL_IN_MARKUP.matcher(text).find()) {
                        throw new XlsxSecurityException("외부 주소를 참조하는 그림이 포함되어 있습니다. (" + name + ")");
                    }
                } else {
                    // 이미지 등 바이너리: 크기 제한만 확인
                    drain(zip, e, total);
                }
            }

            write(zip, kept, rewritten, target);
        } catch (ZipException ex) {
            throw new XlsxSecurityException("손상된 " + kind.ext + " 파일입니다.", ex);
        }
        return report;
    }

    /** 파일 이름의 확장자 (점 뒤, 없으면 빈 문자열) */
    private static String extension(String name) {
        int slash = name.lastIndexOf('/');
        int dot = name.lastIndexOf('.');
        return dot > slash ? name.substring(dot + 1) : "";
    }

    // ------------------------------------------------------------------ ZIP

    /** zip 항목 목록 (항목 수 제한, 이름 검사, 대소문자만 다른 중복 이름 거부: 해석기마다 다른 항목을 읽는 공격 방지) */
    private List<ZipEntry> listEntries(ZipFile zip, Kind kind) throws XlsxSecurityException {
        List<ZipEntry> list = new ArrayList<ZipEntry>();
        Set<String> seen = new HashSet<String>();
        Enumeration<? extends ZipEntry> en = zip.entries();
        while (en.hasMoreElements()) {
            ZipEntry e = en.nextElement();
            if (list.size() >= maxEntries) {
                throw new XlsxSecurityException("파일 내부 항목 수가 너무 많습니다.");
            }
            String name = e.getName();
            checkEntryName(name);
            if (!seen.add(name.toLowerCase(Locale.ROOT))) {
                throw new XlsxSecurityException("손상된 " + kind.ext + " 파일입니다. (중복 항목)");
            }
            if (!e.isDirectory()) {
                list.add(e);
            }
        }
        return list;
    }

    /** 항목 이름 검사: 절대 경로, 역슬래시, 드라이브 문자, "..", 너무 긴 이름 거부 (zip slip 방지) */
    private static void checkEntryName(String name) throws XlsxSecurityException {
        boolean bad = name.isEmpty() || name.startsWith("/") || name.indexOf('\\') >= 0
                || name.indexOf(':') >= 0 || name.length() > 260;
        for (String seg : name.split("/")) {
            if (seg.equals("..") || seg.equals(".")) {
                bad = true;
            }
        }
        for (int i = 0; i < name.length() && !bad; i++) {
            if (name.charAt(i) < 0x20) {
                bad = true;
            }
        }
        if (bad) {
            throw new XlsxSecurityException("허용하지 않는 경로가 포함된 파일입니다.");
        }
    }

    /** 파일이 zip 머리("PK\3\4")로 시작하는지 (암호화된 문서·옛 xls는 zip이 아님) */
    private static boolean startsWithZipSignature(Path file) throws IOException {
        byte[] sig = new byte[4];
        try (InputStream in = Files.newInputStream(file)) {
            int n = in.read(sig);
            return n == 4 && sig[0] == 'P' && sig[1] == 'K' && sig[2] == 3 && sig[3] == 4;
        }
    }

    /** 검사를 통과한 항목만 새 zip으로 씀 (고쳐 쓴 관계 파일은 새 내용으로) */
    private void write(ZipFile zip, List<ZipEntry> entries, Map<String, byte[]> rewritten, Path target)
            throws IOException {
        long[] total = {0};
        try (ZipOutputStream out = new ZipOutputStream(Files.newOutputStream(target), StandardCharsets.UTF_8)) {
            for (ZipEntry e : entries) {
                out.putNextEntry(new ZipEntry(e.getName()));
                byte[] replaced = rewritten.get(e.getName());
                if (replaced != null) {
                    out.write(replaced);
                } else {
                    try (InputStream in = limited(zip, e, total)) {
                        copy(in, out);
                    }
                }
                out.closeEntry();
            }
        }
    }

    /** 압축 해제 크기를 세며 제한을 넘으면 예외를 던지는 입력 스트림 */
    private InputStream limited(ZipFile zip, ZipEntry e, long[] total) throws IOException {
        return new LimitedInputStream(zip.getInputStream(e), e.getName(), total);
    }

    /** 항목 전체를 읽음 (크기 제한 적용) */
    private byte[] read(ZipFile zip, ZipEntry e, long[] total) throws IOException {
        ByteArrayOutputStream buf = new ByteArrayOutputStream();
        try (InputStream in = limited(zip, e, total)) {
            copy(in, buf);
        }
        return buf.toByteArray();
    }

    /** 항목을 끝까지 읽어 버림 (압축 해제 크기 검사만 목적) */
    private void drain(ZipFile zip, ZipEntry e, long[] total) throws IOException {
        byte[] b = new byte[16384];
        try (InputStream in = limited(zip, e, total)) {
            while (in.read(b) >= 0) {
                // 크기 확인만
            }
        }
    }

    /** 스트림 복사 */
    private static void copy(InputStream in, OutputStream out) throws IOException {
        byte[] b = new byte[16384];
        int n;
        while ((n = in.read(b)) >= 0) {
            out.write(b, 0, n);
        }
    }

    /** 실제 압축 해제 크기로 제한을 검사 (ZIP 헤더의 크기 값은 조작될 수 있음) */
    private final class LimitedInputStream extends FilterInputStream {
        private final String name;
        private final long[] total;
        private long count;

        LimitedInputStream(InputStream in, String name, long[] total) {
            super(in);
            this.name = name;
            this.total = total;
        }

        @Override
        public int read() throws IOException {
            int b = super.read();
            if (b >= 0) {
                add(1);
            }
            return b;
        }

        @Override
        public int read(byte[] b, int off, int len) throws IOException {
            int n = super.read(b, off, len);
            if (n > 0) {
                add(n);
            }
            return n;
        }

        /** 읽은 바이트를 항목별·전체 합계에 더하고 제한 검사 */
        private void add(int n) throws XlsxSecurityException {
            count += n;
            total[0] += n;
            if (count > maxEntryBytes || total[0] > maxTotalBytes) {
                throw new XlsxSecurityException("압축 해제 크기가 제한을 초과합니다. (" + name + ")");
            }
        }
    }

    // ------------------------------------------------------------------ [Content_Types].xml

    /**
     * [Content_Types].xml 검사: 주 문서 형식이 맞는지(xlsx/pptx/docx), 매크로 사용 문서(xlsm·pptm·docm)·
     * ActiveX·VBA 등 금지된 내용 형식이 있는지.
     */
    private void checkContentTypes(ZipFile zip, Kind kind) throws IOException {
        ZipEntry ct = zip.getEntry("[Content_Types].xml");
        if (ct == null) {
            throw new XlsxSecurityException(kind.ext + " 파일이 아닙니다.");
        }
        Document doc = parseDom(read(zip, ct, new long[] {0}), "[Content_Types].xml", kind);
        boolean hasMain = false;
        for (String tag : new String[] {"Override", "Default"}) {
            NodeList list = doc.getElementsByTagNameNS("*", tag);
            for (int i = 0; i < list.getLength(); i++) {
                String type = ((Element) list.item(i)).getAttribute("ContentType");
                String lower = type.toLowerCase(Locale.ROOT);
                for (String bad : kind.forbiddenTypes) {
                    if (lower.contains(bad)) {
                        throw new XlsxSecurityException(kind == Kind.XLSX
                                ? "매크로 사용 통합 문서(xlsm), xlsb, 서식 파일이나 매크로·외부 연결이 포함된 파일은 변환할 수 없습니다."
                                : "매크로나 ActiveX가 포함된 파일은 변환할 수 없습니다.");
                    }
                }
                for (String main : kind.mainTypes) {
                    hasMain |= main.equals(type);
                }
            }
        }
        if (!hasMain) {
            throw new XlsxSecurityException(kind.ext + " 파일이 아닙니다.");
        }
    }

    // ------------------------------------------------------------------ 관계(.rels)

    /** @return 변경된 내용, 변경이 없으면 null */
    private byte[] cleanRelationships(String relsName, byte[] data, Set<String> removedParts, Report report,
            Kind kind) throws IOException {
        Document doc = parseDom(data, relsName, kind);
        NodeList list = doc.getElementsByTagNameNS("*", "Relationship");
        List<Element> remove = new ArrayList<Element>();

        for (int i = 0; i < list.getLength(); i++) {
            Element rel = (Element) list.item(i);
            String target = rel.getAttribute("Target").trim();
            String type = rel.getAttribute("Type");
            boolean external = "External".equalsIgnoreCase(rel.getAttribute("TargetMode"));

            if (external) {
                if (type.endsWith(HYPERLINK_TYPE_SUFFIX) && isSafeHyperlink(target)) {
                    continue;
                }
                remove.add(rel);
                report.add((type.endsWith(HYPERLINK_TYPE_SUFFIX) ? "하이퍼링크 제거: " : "외부 참조 제거: ")
                        + relsName + " → " + abbreviate(target));
            } else {
                String part = checkInternalTarget(relsName, target);
                if (removedParts.contains(part)) {
                    remove.add(rel);   // 제거한 항목을 가리키는 관계 (보고는 항목 제거 때 함)
                }
            }
        }
        if (remove.isEmpty()) {
            return null;
        }
        // 관계를 지우면 이를 참조하는 시트/그림 XML이 깨지므로, 대상만 무해한 외부 주소로 바꿈
        for (Element rel : remove) {
            rel.setAttribute("Target", "about:blank");
            rel.setAttribute("TargetMode", "External");
        }
        return serialize(doc);
    }

    /** 안전한 외부 하이퍼링크인지 (http·https·mailto만 허용: javascript:, file: 등은 거부) */
    public static boolean isSafeHyperlink(String target) {
        String t = target.toLowerCase(Locale.ROOT);
        return t.startsWith("http://") || t.startsWith("https://") || t.startsWith("mailto:");
    }

    /** @return 패키지 안의 대상 항목 이름 (앞의 / 없이) */
    private static String checkInternalTarget(String relsName, String target) throws XlsxSecurityException {
        if (target.isEmpty() || target.indexOf(':') >= 0 || target.startsWith("//") || target.indexOf('\\') >= 0) {
            throw new XlsxSecurityException("허용하지 않는 내부 참조가 포함된 파일입니다. (" + relsName + ")");
        }
        // 패키지 밖을 가리키는지 확인
        String base;
        if (target.startsWith("/")) {
            base = "";
        } else {
            // xl/worksheets/_rels/sheet1.xml.rels → xl/worksheets/
            int idx = relsName.lastIndexOf("_rels/");
            base = idx < 0 ? "" : relsName.substring(0, idx);
        }
        List<String> path = new ArrayList<String>();
        if (!base.isEmpty()) {
            path.addAll(Arrays.asList(base.split("/")));
        }
        String t = target;
        int hash = t.indexOf('#');
        if (hash >= 0) {
            t = t.substring(0, hash);
        }
        for (String seg : t.split("/")) {
            if (seg.equals("..")) {
                if (path.isEmpty()) {
                    throw new XlsxSecurityException("허용하지 않는 내부 참조가 포함된 파일입니다. (" + relsName + ")");
                }
                path.remove(path.size() - 1);
            } else if (!seg.isEmpty() && !seg.equals(".")) {
                path.add(seg);
            }
        }
        StringBuilder sb = new StringBuilder();
        for (String seg : path) {
            if (sb.length() > 0) {
                sb.append('/');
            }
            sb.append(seg);
        }
        return sb.toString();
    }

    // ------------------------------------------------------------------ XML 내용 검사

    /** XML 항목을 스트리밍으로 훑어 DTD·개체 참조를 거부하고 수식의 위험 함수·외부 참조를 검사 */
    private void scanXml(ZipFile zip, ZipEntry e, long[] total, Kind kind) throws IOException {
        XMLInputFactory f = XMLInputFactory.newInstance();
        f.setProperty(XMLInputFactory.SUPPORT_DTD, Boolean.FALSE);
        f.setProperty(XMLInputFactory.IS_SUPPORTING_EXTERNAL_ENTITIES, Boolean.FALSE);
        f.setProperty(XMLInputFactory.IS_REPLACING_ENTITY_REFERENCES, Boolean.FALSE);

        try (InputStream in = limited(zip, e, total)) {
            XMLStreamReader r = f.createXMLStreamReader(in);
            try {
                while (r.hasNext()) {
                    int ev = r.next();
                    if (ev == XMLStreamConstants.DTD || ev == XMLStreamConstants.ENTITY_REFERENCE) {
                        throw new XlsxSecurityException("DTD 선언이 포함된 파일은 변환할 수 없습니다. (" + e.getName() + ")");
                    }
                    if (ev == XMLStreamConstants.START_ELEMENT && FORMULA_ELEMENTS.contains(r.getLocalName())
                            && !MATH_NS.equals(r.getNamespaceURI())) {   // 수식 편집기의 m:f(분수)는 제외
                        checkFormula(e.getName(), collectText(r));
                    }
                }
            } finally {
                r.close();
            }
        } catch (XMLStreamException ex) {
            if (ex.getNestedException() instanceof XlsxSecurityException) {
                throw (XlsxSecurityException) ex.getNestedException();
            }
            throw new XlsxSecurityException("손상된 " + kind.ext + " 파일입니다. (" + e.getName() + ")", ex);
        }
    }

    /** 현재 요소의 텍스트를 읽음 (하위 요소가 있어도 오류 없이 텍스트만 모음) */
    private static String collectText(XMLStreamReader r) throws XMLStreamException {
        StringBuilder sb = new StringBuilder();
        int depth = 1;
        while (depth > 0 && r.hasNext()) {
            int ev = r.next();
            if (ev == XMLStreamConstants.START_ELEMENT) {
                depth++;
            } else if (ev == XMLStreamConstants.END_ELEMENT) {
                depth--;
            } else if (ev == XMLStreamConstants.CHARACTERS || ev == XMLStreamConstants.CDATA) {
                if (sb.length() < 65536) {
                    sb.append(r.getText());
                }
            }
        }
        return sb.toString();
    }

    /** 수식 검사 (위험 함수, 외부 통합 문서 참조) */
    private static void checkFormula(String part, String formula) throws XlsxSecurityException {
        if (hasDangerousFunction(formula)) {
            throw new XlsxSecurityException(
                    "외부에 접근하는 함수(WEBSERVICE, RTD, IMAGE 등)가 포함된 파일은 변환할 수 없습니다. (" + part + ")");
        }
        if (hasExternalReference(formula)) {
            throw new XlsxSecurityException("다른 통합 문서를 참조하는 수식이 포함된 파일은 변환할 수 없습니다. (" + part + ")");
        }
    }

    /** 외부에 접근하는 함수(WEBSERVICE, RTD, CALL 등)가 있는지. XlsxEditor도 같은 규칙을 씀 */
    public static boolean hasDangerousFunction(String formula) {
        return DANGEROUS_FUNCTION.matcher(formula).find();
    }

    /** 다른 통합 문서 참조([1]Sheet1!A1)가 있는지. XlsxEditor도 같은 규칙을 씀 */
    public static boolean hasExternalReference(String formula) {
        return EXTERNAL_REFERENCE.matcher(stripStringLiterals(formula)).find();
    }

    /** 수식의 문자열 상수를 빈 문자열로 바꿈 (따옴표 안 글자를 함수 이름으로 오인하지 않게) */
    private static String stripStringLiterals(String formula) {
        return formula.replaceAll("\"(?:[^\"]|\"\")*\"", "\"\"");
    }

    // ------------------------------------------------------------------ XML 유틸

    /** 작은 XML(관계·내용 형식 파일)을 안전하게 DOM으로 읽음 (DTD 금지, 외부 개체 끔) */
    private static Document parseDom(byte[] data, String name, Kind kind) throws XlsxSecurityException {
        if (DTD.matcher(decode(data)).find()) {
            throw new XlsxSecurityException("DTD 선언이 포함된 파일은 변환할 수 없습니다. (" + name + ")");
        }
        try {
            DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
            f.setNamespaceAware(true);
            f.setFeature("http://javax.xml.XMLConstants/feature/secure-processing", true);
            f.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true);
            f.setFeature("http://xml.org/sax/features/external-general-entities", false);
            f.setFeature("http://xml.org/sax/features/external-parameter-entities", false);
            f.setXIncludeAware(false);
            f.setExpandEntityReferences(false);
            DocumentBuilder b = f.newDocumentBuilder();
            b.setErrorHandler(null);
            return b.parse(new ByteArrayInputStream(data));
        } catch (ParserConfigurationException ex) {
            throw new IllegalStateException(ex);
        } catch (SAXException | IOException ex) {
            throw new XlsxSecurityException("손상된 " + kind.ext + " 파일입니다. (" + name + ")", ex);
        }
    }

    /** DOM → XML 바이트 (외부 DTD·스타일시트 접근 금지) */
    public static byte[] serialize(Document doc) throws IOException {
        try {
            TransformerFactory tf = TransformerFactory.newInstance();
            tf.setAttribute("http://javax.xml.XMLConstants/property/accessExternalDTD", "");
            tf.setAttribute("http://javax.xml.XMLConstants/property/accessExternalStylesheet", "");
            Transformer t = tf.newTransformer();
            t.setOutputProperty(OutputKeys.ENCODING, "UTF-8");
            t.setOutputProperty(OutputKeys.STANDALONE, "yes");
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            t.transform(new DOMSource(doc), new StreamResult(out));
            return out.toByteArray();
        } catch (Exception ex) {
            throw new IOException("XML 저장 실패", ex);
        }
    }

    /** XML 바이트 → 문자열 (UTF-16 BOM이면 UTF-16, 아니면 UTF-8: DTD 검사용) */
    private static String decode(byte[] data) {
        if (data.length >= 2 && ((data[0] == (byte) 0xFE && data[1] == (byte) 0xFF)
                || (data[0] == (byte) 0xFF && data[1] == (byte) 0xFE))) {
            return new String(data, StandardCharsets.UTF_16);
        }
        return new String(data, StandardCharsets.UTF_8);
    }

    /** 보고서·메시지에 넣을 수 있게 긴 문자열을 줄임 */
    private static String abbreviate(String s) {
        return s.length() > 200 ? s.substring(0, 200) + "..." : s;
    }

    // ------------------------------------------------------------------ 결과

    /** 정리 결과. 제거한 항목이 없으면 isClean()이 true */
    public static final class Report {
        private final List<String> removed = new ArrayList<String>();

        /** 제거한 항목 기록 */
        void add(String item) {
            removed.add(item);
        }

        /** 제거한 항목이 없으면 true */
        public boolean isClean() {
            return removed.isEmpty();
        }

        /** 제거한 항목 목록 (감사 로그용) */
        public List<String> getRemoved() {
            return Collections.unmodifiableList(removed);
        }

        @Override
        public String toString() {
            return isClean() ? "제거 항목 없음" : "제거 " + removed.size() + "건: " + removed;
        }
    }
}
