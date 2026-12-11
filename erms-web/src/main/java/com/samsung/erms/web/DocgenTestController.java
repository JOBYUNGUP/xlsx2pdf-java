package com.samsung.erms.web;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.UnsupportedEncodingException;
import java.net.URLEncoder;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;

import javax.servlet.http.HttpServletResponse;
import javax.servlet.http.HttpSession;

import org.apache.commons.logging.Log;
import org.apache.commons.logging.LogFactory;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.stereotype.Controller;
import org.springframework.ui.Model;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RequestMethod;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.multipart.MultipartFile;

import com.samsung.docgen.convert.docx.DocxConverter;
import com.samsung.docgen.convert.html.HtmlToXlsxConverter;
import com.samsung.docgen.convert.html.XlsxToHtmlConverter;
import com.samsung.docgen.convert.pdf.PdfConverter;
import com.samsung.docgen.convert.pptx.PptxConverter;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.core.OutputOptions;
import com.samsung.docgen.core.ProvenanceInfo;
import com.samsung.docgen.template.DocumentFiller;
import com.samsung.docgen.template.DocumentValueReader;
import com.samsung.docgen.template.FieldLocator;

/**
 * xlsx2pdf 기능 시험 화면 (개발용).
 * <p>변환, 위치(data-loc) 확인, 값 추출, 양식 채우기, 생성 이력 읽기를 공개 API로만 호출합니다.
 * 결과 파일은 세션에 마지막 1건만 보관하고 결과 화면에서 보기·내려받기 합니다.</p>
 */
@Controller
@RequestMapping("/docgen")
public class DocgenTestController {

    private static final Log log = LogFactory.getLog(DocgenTestController.class);

    /** 세션에 보관하는 마지막 결과 */
    static final String RESULT_ATTR = "docgenResult";

    @Autowired
    private XlsxToPdfConverter xlsxToPdf;
    @Autowired
    private XlsxToHtmlConverter xlsxToHtml;
    @Autowired
    private HtmlToXlsxConverter htmlToXlsx;
    @Autowired
    private DocxConverter docxConverter;
    @Autowired
    private PptxConverter pptxConverter;
    @Autowired
    private PdfConverter pdfConverter;
    @Autowired
    private DocumentValueReader valueReader;
    @Autowired
    private DocumentFiller filler;

    /** 시험 화면 */
    @RequestMapping(value = { "", "/" }, method = RequestMethod.GET)
    public String index() {
        return "docgen/index";
    }

    /** 문서 변환 (xlsx·docx·pptx → PDF·HTML, PDF → HTML, HTML → xlsx) */
    @RequestMapping(value = "/convert", method = RequestMethod.POST)
    public String convert(@RequestParam("file") MultipartFile file, @RequestParam("target") String target,
            HttpSession session, Model model) throws IOException {
        String name = uploadName(file);
        String ext = extension(name);
        String to = target.toLowerCase(Locale.ROOT);
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        ConversionReport report = convert(file, ext, to, out);
        StoredResult result = store(session, baseName(name) + "." + to, out);
        logReport("변환", name, report);
        model.addAttribute("title", "변환 결과");
        model.addAttribute("sourceName", name);
        model.addAttribute("report", report);
        model.addAttribute("result", result);
        return "docgen/result";
    }

    /** 위치 확인: HTML로 바꿔 화면에 띄우고, 누른 요소의 data-loc(FieldLocator 문자열)를 보여 줌 */
    @RequestMapping(value = "/locate", method = RequestMethod.POST)
    public String locate(@RequestParam("file") MultipartFile file, HttpSession session, Model model)
            throws IOException {
        String name = uploadName(file);
        String ext = extension(name);
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        ConversionReport report = convert(file, ext, "html", out);
        StoredResult result = store(session, baseName(name) + ".html", out);
        logReport("위치 확인", name, report);
        model.addAttribute("sourceName", name);
        model.addAttribute("report", report);
        model.addAttribute("result", result);
        return "docgen/locate";
    }

    /** 값 추출: 줄마다 "항목ID = 좌표" 또는 "좌표" */
    @RequestMapping(value = "/extract", method = RequestMethod.POST)
    public String extract(@RequestParam("file") MultipartFile file, @RequestParam("items") String itemsText,
            Model model) throws IOException {
        String name = uploadName(file);
        FieldLocator.Format format = format(name);
        Map<String, FieldLocator> items = new LinkedHashMap<String, FieldLocator>();
        for (String[] kv : lines(itemsText)) {
            String id = kv[0] != null ? kv[0] : kv[1];
            if (items.containsKey(id)) {
                throw new InvalidRequestException("항목 ID가 중복되었습니다: " + id);
            }
            items.put(id, locator(kv[1]));
        }
        if (items.isEmpty()) {
            throw new InvalidRequestException("추출할 좌표를 한 줄에 하나씩 입력하세요.");
        }
        Map<String, String> values;
        try (InputStream in = file.getInputStream()) {
            values = valueReader.read(in, format, items);
        } catch (IllegalArgumentException e) {
            throw new InvalidRequestException(e.getMessage());
        }
        model.addAttribute("title", "값 추출 결과");
        model.addAttribute("sourceName", name);
        model.addAttribute("items", items);
        model.addAttribute("values", values);
        return "docgen/result";
    }

    /** 양식 채우기: 줄마다 "좌표 = 값" (값 안의 \n은 줄 바꿈) */
    @RequestMapping(value = "/fill", method = RequestMethod.POST)
    public String fill(@RequestParam("file") MultipartFile file, @RequestParam("values") String valuesText,
            @RequestParam(value = "readOnly", defaultValue = "false") boolean readOnly,
            @RequestParam(value = "noPrint", defaultValue = "false") boolean noPrint,
            @RequestParam(value = "noCopy", defaultValue = "false") boolean noCopy,
            @RequestParam(value = "flattenForm", defaultValue = "false") boolean flattenForm,
            @RequestParam(value = "ownerPassword", required = false) String ownerPassword,
            @RequestParam(value = "creator", required = false) String creator,
            @RequestParam(value = "traceId", required = false) String traceId,
            HttpSession session, Model model) throws IOException {
        String name = uploadName(file);
        FieldLocator.Format format = format(name);
        Map<FieldLocator, String> values = new LinkedHashMap<FieldLocator, String>();
        for (String[] kv : lines(valuesText)) {
            if (kv[0] == null) {
                throw new InvalidRequestException("\"좌표 = 값\" 형식으로 입력하세요: " + kv[1]);
            }
            values.put(locator(kv[0]), kv[1].replace("\\n", "\n"));
        }
        if (values.isEmpty()) {
            throw new InvalidRequestException("채울 값을 한 줄에 하나씩 입력하세요.");
        }
        OutputOptions options = new OutputOptions()
                .setReadOnly(readOnly).setNoPrint(noPrint).setNoCopy(noCopy).setFlattenForm(flattenForm)
                .setOwnerPassword(blankToNull(ownerPassword))
                .setCreator(blankToNull(creator)).setCreatorSystem("ERMS 기능 시험").setTraceId(blankToNull(traceId));
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        ConversionReport report;
        try (InputStream in = file.getInputStream()) {
            report = filler.fill(in, format, values, out, options);
        } catch (IllegalArgumentException e) {
            throw new InvalidRequestException(e.getMessage());
        }
        StoredResult result = store(session, baseName(name) + "-filled." + extension(name), out);
        logReport("양식 채우기", name, report);
        model.addAttribute("title", "양식 채우기 결과");
        model.addAttribute("sourceName", name);
        model.addAttribute("report", report);
        model.addAttribute("result", result);
        return "docgen/result";
    }

    /** 생성 이력 읽기 (이 모듈이 만든 산출물의 문서 속성·XMP) */
    @RequestMapping(value = "/provenance", method = RequestMethod.POST)
    public String provenance(@RequestParam("file") MultipartFile file, Model model) throws IOException {
        String name = uploadName(file);
        format(name);
        Path tmp = Files.createTempFile("docgen-", "." + extension(name));
        try {
            try (InputStream in = file.getInputStream()) {
                Files.copy(in, tmp, StandardCopyOption.REPLACE_EXISTING);
            }
            ProvenanceInfo info = valueReader.readProvenance(tmp.toFile());
            model.addAttribute("title", "생성 이력");
            model.addAttribute("sourceName", name);
            model.addAttribute("provenance", info);
            return "docgen/result";
        } finally {
            Files.deleteIfExists(tmp);
        }
    }

    /** 마지막 결과 내려받기 */
    @RequestMapping(value = "/result/download", method = RequestMethod.GET)
    public void download(HttpSession session, HttpServletResponse response) throws IOException {
        send(lastResult(session), "attachment", response);
    }

    /** 마지막 결과 브라우저에서 보기 (HTML·PDF만, 그 밖의 형식은 내려받기) */
    @RequestMapping(value = "/result/view", method = RequestMethod.GET)
    public void view(HttpSession session, HttpServletResponse response) throws IOException {
        StoredResult r = lastResult(session);
        if (r.isHtml()) {
            // 변환한 HTML 안의 스크립트·외부 자원은 실행·요청하지 않음 (시험 화면의 iframe 안에서만 표시)
            response.setHeader("Content-Security-Policy",
                    "default-src 'none'; img-src data: blob:; style-src 'unsafe-inline' data:; font-src data:; "
                            + "frame-ancestors 'self'");
        }
        send(r, r.isViewable() ? "inline" : "attachment", response);
    }

    // ---------------------------------------------------------------- 도우미

    private ConversionReport convert(MultipartFile file, String ext, String to, ByteArrayOutputStream out)
            throws IOException {
        try (InputStream in = file.getInputStream()) {
            switch (ext + ">" + to) {
                case "xlsx>pdf":
                    return xlsxToPdf.convert(in, out);
                case "xlsx>html":
                    return xlsxToHtml.convert(in, out);
                case "docx>pdf":
                    return docxConverter.toPdf(in, out);
                case "docx>html":
                    return docxConverter.toHtml(in, out);
                case "pptx>pdf":
                    return pptxConverter.toPdf(in, out);
                case "pptx>html":
                    return pptxConverter.toHtml(in, out);
                case "pdf>html":
                    return pdfConverter.toHtml(in, out);
                case "html>xlsx":
                case "htm>xlsx":
                    return htmlToXlsx.convert(in, out);
                default:
                    throw new InvalidRequestException(
                            "지원하지 않는 변환입니다: " + ext + " → " + to
                                    + " (xlsx·docx·pptx → pdf·html, pdf → html, html → xlsx)");
            }
        }
    }

    private static StoredResult store(HttpSession session, String fileName, ByteArrayOutputStream out) {
        StoredResult r = new StoredResult(fileName, out.toByteArray());
        session.setAttribute(RESULT_ATTR, r);
        return r;
    }

    private static StoredResult lastResult(HttpSession session) {
        Object r = session.getAttribute(RESULT_ATTR);
        if (!(r instanceof StoredResult)) {
            throw new InvalidRequestException("결과가 없습니다. 먼저 변환이나 양식 채우기를 실행하세요.");
        }
        return (StoredResult) r;
    }

    private static void send(StoredResult r, String disposition, HttpServletResponse response) throws IOException {
        response.setContentType(r.getContentType());
        response.setHeader("Content-Disposition", contentDisposition(disposition, r.getFileName()));
        response.setHeader("X-Content-Type-Options", "nosniff");
        response.setContentLength(r.getSize());
        response.getOutputStream().write(r.data());
    }

    /** 업로드 파일 이름 (경로 부분 제거, 빈 파일 거부) */
    private static String uploadName(MultipartFile file) {
        if (file == null || file.isEmpty()) {
            throw new InvalidRequestException("파일을 선택하세요.");
        }
        String name = file.getOriginalFilename();
        if (name == null) {
            name = "";
        }
        name = name.substring(Math.max(name.lastIndexOf('/'), name.lastIndexOf('\\')) + 1);
        name = name.replaceAll("[\\p{Cntrl}\"]", "").trim();
        if (name.isEmpty() || extension(name).isEmpty()) {
            throw new InvalidRequestException("확장자가 있는 파일을 선택하세요.");
        }
        return name;
    }

    private static String extension(String name) {
        int dot = name.lastIndexOf('.');
        return dot < 0 ? "" : name.substring(dot + 1).toLowerCase(Locale.ROOT);
    }

    private static String baseName(String name) {
        int dot = name.lastIndexOf('.');
        return dot <= 0 ? "result" : name.substring(0, dot);
    }

    private static FieldLocator.Format format(String name) {
        FieldLocator.Format f = FieldLocator.Format.ofFileName(name);
        if (f == null) {
            throw new InvalidRequestException("xlsx, docx, pptx, pdf 파일만 사용할 수 있습니다.");
        }
        return f;
    }

    private static FieldLocator locator(String text) {
        try {
            return FieldLocator.parse(text);
        } catch (IllegalArgumentException e) {
            throw new InvalidRequestException(e.getMessage());
        }
    }

    /** 빈 줄·# 주석을 건너뛰고 [왼쪽, 오른쪽]으로 나눔 ('='가 없으면 왼쪽은 null) */
    private static List<String[]> lines(String text) {
        List<String[]> result = new ArrayList<String[]>();
        if (text == null) {
            return result;
        }
        for (String line : text.split("\\r?\\n")) {
            String s = line.trim();
            if (s.isEmpty() || s.startsWith("#")) {
                continue;
            }
            int eq = s.indexOf('=');
            if (eq < 0) {
                result.add(new String[] { null, s });
            } else {
                result.add(new String[] { s.substring(0, eq).trim(), s.substring(eq + 1).trim() });
            }
        }
        if (result.size() > 500) {
            throw new InvalidRequestException("한 번에 500줄까지 입력할 수 있습니다.");
        }
        return result;
    }

    private static String blankToNull(String s) {
        return s == null || s.trim().isEmpty() ? null : s.trim();
    }

    private static void logReport(String action, String name, ConversionReport report) {
        if (report != null && (!report.getRemovedItems().isEmpty() || !report.getWarnings().isEmpty())) {
            log.info(action + ": name=" + name + ", " + report);
        }
    }

    /** RFC 6266/5987: ASCII 대체 이름 + UTF-8 이름 (헤더 주입 방지) */
    static String contentDisposition(String type, String fileName) {
        String ascii = fileName.replaceAll("[^A-Za-z0-9._-]", "_");
        try {
            String utf8 = URLEncoder.encode(fileName, "UTF-8").replace("+", "%20");
            return type + "; filename=\"" + ascii + "\"; filename*=UTF-8''" + utf8;
        } catch (UnsupportedEncodingException e) {
            throw new IllegalStateException(e);
        }
    }
}
