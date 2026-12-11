package com.samsung.docgen.convert.html;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.ByteBuffer;
import java.nio.charset.CharacterCodingException;
import java.nio.charset.Charset;
import java.nio.charset.CodingErrorAction;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.Locale;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.security.OoxmlSanitizer;
import com.samsung.docgen.core.XlsxSecurityException;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * HTML → xlsx 변환기.
 *
 * <ul>
 * <li>{@link XlsxToHtmlConverter}가 만든 HTML: 시트·셀 주소·원래 값·수식·표시 형식·열 너비·병합·그림·인쇄 설정을 복원.
 * 숨긴 행·열의 내용, 조건부 서식 규칙(결과 색은 고정 서식으로), 차트·도형(그림으로)은 원래대로 돌아오지 않음</li>
 * <li>일반 HTML 표: 표 하나를 시트 하나로 (병합, 글꼴, 채우기, 테두리, 맞춤, 링크, data URI 그림).
 * 숫자·백분율·날짜(yyyy-mm-dd)는 값으로 변환</li>
 * <li>외부 파일·네트워크는 읽지 않음 (스타일시트 링크·외부 그림 주소 무시). 위험한 함수가 든 수식은 값만 가져옴</li>
 * <li>만든 xlsx는 {@link OoxmlSanitizer}로 다시 검사한 뒤 내보냄</li>
 * </ul>
 *
 * 스레드 안전하므로 싱글톤으로 사용합니다.
 */
public class HtmlToXlsxConverter {

    private static final Pattern META_CHARSET = Pattern.compile(
            "<meta[^>]*charset\\s*=\\s*[\"']?\\s*([a-zA-Z0-9_.:-]+)", Pattern.CASE_INSENSITIVE);
    private static final int MAX_DEPTH = 512;

    /** 글꼴 목록·설정·동시 실행 제한을 가진 엑셀 변환기 (공유 가능) */
    private final XlsxToPdfConverter engine;

    /** 기본 설정으로 생성 (서버 글꼴 폴더를 검색하므로 시간이 걸림: 한 번만 만들어 재사용) */
    public HtmlToXlsxConverter() throws IOException {
        this(new ConversionOptions());
    }

    /** 지정한 설정으로 생성 */
    public HtmlToXlsxConverter(ConversionOptions options) throws IOException {
        this(new XlsxToPdfConverter(options));
    }

    /** PDF 변환기와 글꼴·설정·동시 실행 제한을 공유합니다. */
    public HtmlToXlsxConverter(XlsxToPdfConverter shared) {
        if (shared == null) {
            throw new IllegalArgumentException("변환기가 없습니다.");
        }
        this.engine = shared;
    }

    /** 파일 → 파일. 실패하면 대상 파일을 만들지 않습니다. */
    public ConversionReport convert(File html, File xlsx) throws IOException {
        Path tmp = Files.createTempFile(xlsx.getAbsoluteFile().getParentFile().toPath(), "html2xlsx", ".tmp");
        try {
            ConversionReport report;
            try (InputStream in = Files.newInputStream(html.toPath());
                 OutputStream out = Files.newOutputStream(tmp)) {
                report = convert(in, out);
            }
            Files.move(tmp, xlsx.toPath(), StandardCopyOption.REPLACE_EXISTING);
            return report;
        } finally {
            Files.deleteIfExists(tmp);
        }
    }

    /**
     * 스트림 → 스트림 (스트림은 호출한 쪽에서 닫습니다).
     *
     * @throws XlsxSecurityException    입력이 너무 크거나 결과가 보안 검사를 통과하지 못함
     * @throws ConversionLimitException 셀·시간·요소 수 제한 초과 (메시지를 사용자에게 보여 줘도 됨)
     */
    public ConversionReport convert(final InputStream html, final OutputStream xlsx) throws IOException {
        final ConversionOptions o = engine.options();
        return engine.processOther(new XlsxToPdfConverter.Work() {
            @Override
            public void run(Path dir, ConversionReport report) throws IOException {
                byte[] bytes = readLimited(html, o.getHtmlMaxBytes());
                String text = decode(bytes);
                bytes = null;
                long maxNodes = Math.min(20000000L, o.getMaxCells() * 4L + 200000L);
                HtmlDom.Node root = HtmlDom.parse(text, (int) maxNodes, MAX_DEPTH);
                text = null;
                Path raw = dir.resolve("raw.xlsx");
                try (OutputStream out = Files.newOutputStream(raw)) {
                    new HtmlXlsxBuilder(engine, report).build(root, out);
                }
                // 만든 파일도 업로드 파일과 같은 검사를 통과해야 함
                Path clean = dir.resolve("clean.xlsx");
                OoxmlSanitizer.Report sr = o.getSanitizer().sanitize(raw, clean);
                for (String item : sr.getRemoved()) {
                    report.warn("저장 검사에서 제거한 항목: " + item);
                }
                Files.copy(clean, xlsx);
            }
        });
    }

    /** 입력을 최대 limit바이트까지만 읽음 (넘으면 거부: 매우 큰 HTML로 메모리를 고갈시키는 공격 방지) */
    private static byte[] readLimited(InputStream in, long limit) throws IOException {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        byte[] b = new byte[65536];
        long total = 0;
        int n;
        while ((n = in.read(b)) >= 0) {
            total += n;
            if (total > limit) {
                throw new XlsxSecurityException("HTML 파일 크기가 제한(" + (limit >> 20) + "MB)을 초과합니다.");
            }
            out.write(b, 0, n);
        }
        return out.toByteArray();
    }

    /** 문자 인코딩: BOM → meta charset → UTF-8 (UTF-8로 읽을 수 없으면 MS949) */
    static String decode(byte[] b) {
        if (b.length >= 3 && (b[0] & 0xFF) == 0xEF && (b[1] & 0xFF) == 0xBB && (b[2] & 0xFF) == 0xBF) {
            return new String(b, 3, b.length - 3, StandardCharsets.UTF_8);
        }
        if (b.length >= 2 && (b[0] & 0xFF) == 0xFE && (b[1] & 0xFF) == 0xFF) {
            return new String(b, 2, b.length - 2, StandardCharsets.UTF_16BE);
        }
        if (b.length >= 2 && (b[0] & 0xFF) == 0xFF && (b[1] & 0xFF) == 0xFE) {
            return new String(b, 2, b.length - 2, StandardCharsets.UTF_16LE);
        }
        String head = new String(b, 0, Math.min(b.length, 4096), StandardCharsets.ISO_8859_1);
        Matcher m = META_CHARSET.matcher(head);
        Charset cs = null;
        if (m.find()) {
            String name = m.group(1).toLowerCase(Locale.ROOT);
            if (name.equals("euc-kr") || name.equals("ks_c_5601-1987") || name.equals("cp949") || name.equals("ms949")
                    || name.equals("x-windows-949") || name.equals("uhc")) {
                name = "x-windows-949";
            } else if (name.equals("iso-8859-1") || name.equals("latin1") || name.equals("us-ascii")) {
                name = "windows-1252";
            }
            try {
                if (Charset.isSupported(name)) {
                    cs = Charset.forName(name);
                }
            } catch (RuntimeException ignore) {
                cs = null;
            }
        }
        if (cs == null) {
            try {
                return StandardCharsets.UTF_8.newDecoder().onMalformedInput(CodingErrorAction.REPORT)
                        .onUnmappableCharacter(CodingErrorAction.REPORT).decode(ByteBuffer.wrap(b)).toString();
            } catch (CharacterCodingException e) {
                cs = Charset.isSupported("x-windows-949") ? Charset.forName("x-windows-949") : StandardCharsets.UTF_8;
            }
        }
        return new String(b, cs);
    }
}
