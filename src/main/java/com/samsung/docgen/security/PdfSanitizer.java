package com.samsung.docgen.security;

import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayDeque;
import java.util.Arrays;
import java.util.Collections;
import java.util.Deque;
import java.util.HashSet;
import java.util.IdentityHashMap;
import java.util.Map;
import java.util.Set;

import org.apache.pdfbox.cos.COSArray;
import org.apache.pdfbox.cos.COSBase;
import org.apache.pdfbox.cos.COSDictionary;
import org.apache.pdfbox.cos.COSName;
import org.apache.pdfbox.cos.COSObject;
import org.apache.pdfbox.io.MemoryUsageSetting;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.encryption.InvalidPasswordException;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.core.XlsxSecurityException;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * 업로드한 PDF의 보안 검사. 통과한 문서만 값 추출·HTML 변환·양식 채우기에 씁니다.
 *
 * <p>거부하는 것 (화면 표시·산출물로 퍼질 수 있는 동작):
 * <ul>
 * <li>자바스크립트 (JS 키, JavaScript 동작, 문서 이름 트리의 JavaScript)</li>
 * <li>프로그램 실행·외부 접근 동작: Launch, ImportData, SubmitForm, GoToR, GoToE, Rendition, RichMedia</li>
 * <li>문서를 열거나 페이지·필드 이벤트로 자동 실행되는 URI 동작 (링크를 누르는 URI는 허용)</li>
 * <li>내장 파일 (EmbeddedFiles, EmbeddedFile, 파일 첨부 주석 FileAttachment)</li>
 * <li>XFA 양식 (동적 양식: 내용이 XML로 따로 있어 PDF와 다르게 보일 수 있음)</li>
 * <li>열기 암호가 있는 PDF. 권한 암호만 있는 PDF(이 모듈의 산출물 등)는 읽기에는 허용, 양식으로는 거부</li>
 * </ul>
 * 그 밖의 제한: 파일 크기(OoxmlSanitizer 설정), 쪽 수(ConversionOptions.maxPages), 객체 수, 시간.
 * 객체 그래프 전체를 따라가며 검사하므로 숨겨 둔(쪽에 연결되지 않은) 객체의 동작도 찾습니다.
 */
public final class PdfSanitizer {

    /** 검사할 객체 수 상한 (지나치게 큰 객체 그래프로 시간을 끌지 않게) */
    static final int MAX_OBJECTS = 2000000;

    private static final Set<String> FORBIDDEN_ACTIONS = new HashSet<String>(Arrays.asList(
            "JavaScript", "Launch", "ImportData", "SubmitForm", "GoToR", "GoToE", "Rendition", "RichMediaExecute"));
    private static final Set<String> FORBIDDEN_SUBTYPES = new HashSet<String>(Arrays.asList(
            "FileAttachment", "RichMedia", "Screen", "Movie", "Sound", "3D"));

    /** 검사를 통과한 PDF로 하는 작업 */
    public interface Job {
        void run(PDDocument doc, ConversionReport report) throws IOException;
    }

    private PdfSanitizer() {
    }

    /**
     * 업로드 크기 제한 → 동시 실행 제한 → 열기·검사 → 작업 → 정리.
     *
     * @param forTemplate 양식으로 쓸 문서인지 (권한 암호가 걸린 PDF는 양식으로 쓸 수 없음)
     */
    public static ConversionReport process(final XlsxToPdfConverter engine, final InputStream pdf, final boolean forTemplate,
            final Job job) throws IOException {
        return engine.processOther(new XlsxToPdfConverter.Work() {
            @Override
            public void run(Path dir, ConversionReport report) throws IOException {
                Path upload = dir.resolve("upload.pdf");
                XlsxToPdfConverter.copyLimited(pdf, upload, engine.options().getSanitizer().getMaxFileBytes());
                try (PDDocument doc = open(upload, engine.options(), forTemplate)) {
                    try {
                        job.run(doc, report);
                    } catch (XlsxSecurityException e) {
                        throw e;
                    } catch (RuntimeException e) {
                        throw new XlsxSecurityException("PDF 파일을 처리할 수 없습니다.", e);
                    }
                }
            }
        });
    }

    /** PDF를 열고 검사 (통과하지 못하면 닫고 예외) */
    static PDDocument open(Path pdf, ConversionOptions options, boolean forTemplate) throws IOException {
        if (!startsWithPdfHeader(pdf)) {
            throw new XlsxSecurityException("PDF 파일이 아닙니다.");
        }
        long deadline = System.currentTimeMillis() + options.getTimeoutSeconds() * 1000L;
        PDDocument doc;
        try {
            // 큰 파일은 임시 파일로 (메모리 64MB까지)
            doc = PDDocument.load(pdf.toFile(), "", MemoryUsageSetting.setupMixed(64L << 20));
        } catch (InvalidPasswordException e) {
            throw new XlsxSecurityException("열기 암호가 있는 PDF는 사용할 수 없습니다.", e);
        } catch (IOException | RuntimeException e) {
            throw new XlsxSecurityException("손상된 PDF 파일입니다.", e);
        }
        try {
            if (doc.isEncrypted() && forTemplate) {
                throw new XlsxSecurityException("보호(권한 암호)가 걸린 PDF는 양식으로 사용할 수 없습니다.");
            }
            if (doc.getNumberOfPages() <= 0) {
                throw new XlsxSecurityException("쪽이 없는 PDF입니다.");
            }
            if (doc.getNumberOfPages() > options.getMaxPages()) {
                throw new ConversionLimitException("쪽 수가 제한(" + options.getMaxPages() + "쪽)을 초과합니다.");
            }
            scan(doc, deadline, options.getTimeoutSeconds());
            return doc;
        } catch (IOException | RuntimeException e) {
            doc.close();
            if (e instanceof IOException) {
                throw (IOException) e;
            }
            throw new XlsxSecurityException("손상된 PDF 파일입니다.", e);
        }
    }

    /** 파일 앞 1024바이트 안에 %PDF- 머리글이 있는지 */
    private static boolean startsWithPdfHeader(Path pdf) throws IOException {
        byte[] head = new byte[1024];
        int n;
        try (InputStream in = Files.newInputStream(pdf)) {
            n = in.read(head);
        }
        if (n < 5) {
            return false;
        }
        String s = new String(head, 0, n, java.nio.charset.StandardCharsets.ISO_8859_1);
        return s.contains("%PDF-");
    }

    /** 객체 그래프 전체 검사 (트레일러에서 시작, 간접 객체는 한 번만) */
    private static void scan(PDDocument doc, long deadline, long timeoutSeconds) throws IOException {
        COSDictionary catalog = doc.getDocumentCatalog().getCOSObject();
        checkAutoActions(catalog.getDictionaryObject(COSName.getPDFName("OpenAction")));
        COSBase names = catalog.getDictionaryObject(COSName.NAMES);
        if (names instanceof COSDictionary) {
            if (((COSDictionary) names).containsKey(COSName.JAVA_SCRIPT)) {
                throw new XlsxSecurityException("자바스크립트가 들어 있는 PDF는 사용할 수 없습니다.");
            }
            if (((COSDictionary) names).containsKey(COSName.EMBEDDED_FILES)) {
                throw new XlsxSecurityException("다른 파일이 내장된 PDF는 사용할 수 없습니다.");
            }
        }
        COSBase acro = catalog.getDictionaryObject(COSName.ACRO_FORM);
        if (acro instanceof COSDictionary && ((COSDictionary) acro).containsKey(COSName.getPDFName("XFA"))) {
            throw new XlsxSecurityException("XFA(동적 양식) PDF는 사용할 수 없습니다.");
        }

        Map<COSBase, Boolean> seen = new IdentityHashMap<COSBase, Boolean>();
        Deque<COSBase> todo = new ArrayDeque<COSBase>();
        todo.push(doc.getDocument().getTrailer());
        int count = 0;
        while (!todo.isEmpty()) {
            COSBase b = todo.pop();
            if (b instanceof COSObject) {
                b = ((COSObject) b).getObject();
            }
            if (b == null || seen.put(b, Boolean.TRUE) != null) {
                continue;
            }
            if (++count > MAX_OBJECTS) {
                throw new XlsxSecurityException("PDF 객체가 너무 많아 사용할 수 없습니다.");
            }
            if ((count & 4095) == 0 && System.currentTimeMillis() > deadline) {
                throw new ConversionLimitException("변환 시간이 제한(" + timeoutSeconds + "초)을 초과했습니다.");
            }
            if (b instanceof COSDictionary) {
                COSDictionary d = (COSDictionary) b;
                checkDictionary(d);
                for (COSBase v : d.getValues()) {
                    todo.push(v);
                }
            } else if (b instanceof COSArray) {
                for (COSBase v : (COSArray) b) {
                    todo.push(v);
                }
            }
        }
    }

    /** 사전 하나 검사 */
    private static void checkDictionary(COSDictionary d) throws XlsxSecurityException {
        if (d.containsKey(COSName.JS)) {
            throw new XlsxSecurityException("자바스크립트가 들어 있는 PDF는 사용할 수 없습니다.");
        }
        String s = d.getNameAsString(COSName.S);
        if (s != null && FORBIDDEN_ACTIONS.contains(s)) {
            throw new XlsxSecurityException("허용하지 않는 동작(" + s + ")이 들어 있는 PDF는 사용할 수 없습니다.");
        }
        String type = d.getNameAsString(COSName.TYPE);
        if ("EmbeddedFile".equals(type) || d.containsKey(COSName.EF)) {
            throw new XlsxSecurityException("다른 파일이 내장된 PDF는 사용할 수 없습니다.");
        }
        String sub = d.getNameAsString(COSName.SUBTYPE);
        if (sub != null && FORBIDDEN_SUBTYPES.contains(sub) && ("Annot".equals(type) || d.containsKey(COSName.RECT))) {
            throw new XlsxSecurityException("허용하지 않는 주석(" + sub + ")이 들어 있는 PDF는 사용할 수 없습니다.");
        }
        COSBase aa = d.getDictionaryObject(COSName.AA);
        if (aa instanceof COSDictionary) {
            for (COSBase v : ((COSDictionary) aa).getValues()) {
                checkAutoActions(v instanceof COSObject ? ((COSObject) v).getObject() : v);
            }
        }
    }

    /** 자동 실행 동작(문서 열기, 이벤트)에 URI가 있으면 거부 (다음 동작 Next 포함) */
    private static void checkAutoActions(COSBase action) throws XlsxSecurityException {
        Set<COSBase> seen = Collections.newSetFromMap(new IdentityHashMap<COSBase, Boolean>());
        Deque<COSBase> todo = new ArrayDeque<COSBase>();
        if (action != null) {
            todo.push(action);
        }
        while (!todo.isEmpty() && seen.size() < 1000) {
            COSBase b = todo.pop();
            if (b instanceof COSObject) {
                b = ((COSObject) b).getObject();
            }
            if (b == null || !seen.add(b)) {
                continue;
            }
            if (b instanceof COSArray) {
                for (COSBase v : (COSArray) b) {
                    todo.push(v);
                }
            } else if (b instanceof COSDictionary) {
                COSDictionary d = (COSDictionary) b;
                if ("URI".equals(d.getNameAsString(COSName.S))) {
                    throw new XlsxSecurityException("문서를 열 때 외부 주소로 이동하는 PDF는 사용할 수 없습니다.");
                }
                COSBase next = d.getDictionaryObject(COSName.NEXT);
                if (next != null) {
                    todo.push(next);
                }
            }
        }
    }
}
