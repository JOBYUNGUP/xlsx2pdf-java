package com.example.export;

import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.Date;
import java.util.LinkedHashMap;
import java.util.Locale;
import java.util.Map;

import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/**
 * 양식 파일의 "출력 좌표"에 값을 넣어 산출물 파일을 만듭니다.
 *
 * <pre>
 * DocumentFiller filler = new DocumentFiller(converter);   // 변환기와 같이 싱글톤으로
 * Map&lt;FieldLocator, String&gt; values = ...;   // 출력 좌표 → 값 (추출 결과 또는 화면 입력값)
 * OutputOptions out = new OutputOptions().setReadOnly(true).setCreator("user01").setCreatorSystem("평가시스템");
 * filler.fill(templateFile, resultFile, values, out);
 * </pre>
 *
 * <ul>
 * <li>양식 파일도 보안 검사(XlsxSanitizer)를 거칩니다. 결과 파일 형식은 양식 파일과 같습니다
 * (PDF가 필요하면 결과를 각 변환기의 toPdf/convert에 OutputOptions와 함께 넘김).</li>
 * <li>엑셀: 셀 서식은 그대로 두고 값만 바꿉니다. 숫자·날짜 모양의 값은 숫자·날짜로 넣고
 * (셀 표시 형식이 텍스트 "@"이면 글자로), 앞에 0이 붙은 코드 값("007")은 글자로 넣습니다. null이면 값을 지웁니다.</li>
 * <li>좌표가 가리키는 시트가 없으면 오류입니다 (양식과 기준정보가 맞지 않음).</li>
 * </ul>
 * 스레드 안전합니다.
 */
public final class DocumentFiller {

    private final XlsxToPdfConverter engine;

    /** @param engine 애플리케이션에서 하나만 만들어 쓰는 변환기 (설정·제한·동시 실행 수를 공유) */
    public DocumentFiller(XlsxToPdfConverter engine) {
        if (engine == null) {
            throw new IllegalArgumentException("변환기가 없습니다.");
        }
        this.engine = engine;
    }

    /**
     * 파일 → 파일. 문서 형식은 양식 파일 확장자로 판단합니다. 실패하면 결과 파일을 만들지 않습니다.
     *
     * @param values 출력 좌표 → 값
     * @param output 보호·생성 이력 (null이면 없음)
     * @throws XlsxSecurityException 보안 검사 불통과, 손상된 파일, 양식과 맞지 않는 좌표 (메시지를 사용자에게 보여 줘도 됨)
     */
    public ConversionReport fill(File template, File result, Map<FieldLocator, String> values, OutputOptions output)
            throws IOException {
        FieldLocator.Format f = DocumentValueReader.formatOf(template);
        Path tmp = Files.createTempFile(result.getAbsoluteFile().getParentFile().toPath(), "fill", ".tmp");
        try {
            ConversionReport report;
            try (InputStream in = Files.newInputStream(template.toPath());
                 OutputStream out = Files.newOutputStream(tmp)) {
                report = fill(in, f, values, out, output);
            }
            Files.move(tmp, result.toPath(), StandardCopyOption.REPLACE_EXISTING);
            return report;
        } finally {
            Files.deleteIfExists(tmp);
        }
    }

    /** 스트림 → 스트림 (스트림은 호출한 쪽에서 닫음) */
    public ConversionReport fill(InputStream template, FieldLocator.Format format, Map<FieldLocator, String> values,
            final OutputStream result, final OutputOptions output) throws IOException {
        if (values == null) {
            throw new IllegalArgumentException("값이 필요합니다.");
        }
        DocumentValueReader.check(format, values.keySet());
        final Map<FieldLocator, String> todo = new LinkedHashMap<FieldLocator, String>(values);
        switch (format) {
            case XLSX:
                return engine.process(template, XlsxSanitizer.Kind.XLSX, new XlsxToPdfConverter.Job() {
                    @Override
                    public void run(Path clean, ConversionReport report) throws IOException {
                        fillXlsx(clean, todo, result, output);
                    }
                });
            default:
                throw new XlsxSecurityException(format.prefix() + " 양식 채우기는 아직 지원하지 않습니다.");
        }
    }

    // ================================================================== 형식별

    /** xlsx: 셀 값 넣기 → 보호·이력 적용해 저장 */
    private static void fillXlsx(Path clean, Map<FieldLocator, String> values, OutputStream out, OutputOptions output)
            throws IOException {
        try (XSSFWorkbook wb = DocumentValueReader.openXlsx(clean)) {
            XlsxEditor ed = XlsxEditor.of(wb);
            for (Map.Entry<FieldLocator, String> e : values.entrySet()) {
                FieldLocator l = e.getKey();
                if (wb.getSheet(l.getSheet()) == null) {
                    throw new XlsxSecurityException("양식에 없는 시트입니다: " + l.getSheet());
                }
                ed.selectSheet(l.getSheet());
                putXlsx(ed, l.getCell(), e.getValue());
            }
            ed.write(out, output);
        }
    }

    /** 셀 하나에 값 넣기 (숫자·날짜·논리값 판단, 텍스트 형식 셀은 글자 그대로) */
    static void putXlsx(XlsxEditor ed, String cell, String v) {
        if (v == null) {
            ed.clear(cell);
            return;
        }
        String fmt = ed.formatOf(cell);
        if (!"@".equals(fmt)) {
            Date d = FieldValues.parseDate(v);
            if (d != null) {
                ed.setDate(cell, d);
                return;
            }
            Double n = FieldValues.parseNumber(v);
            if (n != null) {
                ed.setNumber(cell, n);
                return;
            }
            String u = v.trim().toUpperCase(Locale.ROOT);
            if (u.equals("TRUE") || u.equals("FALSE")) {
                ed.setBoolean(cell, u.equals("TRUE"));
                return;
            }
        }
        ed.setText(cell, v);
    }
}
