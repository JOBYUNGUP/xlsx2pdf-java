package com.samsung.docgen;

import java.awt.Color;
import java.awt.Graphics2D;
import java.awt.RenderingHints;
import java.awt.image.BufferedImage;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.IOException;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.List;

import javax.imageio.ImageIO;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.FontUnderline;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import com.samsung.docgen.template.xlsx.CellFormat;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.template.xlsx.XlsxEditor;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * XlsxEditor 동작 확인 (SampleRunner에서 호출). 기본 샘플을 편집해 xlsx/PDF로 저장하고,
 * 저장한 xlsx를 다시 열어 값·서식·병합·그림이 들어갔는지, 위험한 입력이 거부되는지 확인합니다.
 */
final class EditorCheck {

    private final List<String> failures = new ArrayList<String>();
    private int passed;

    static EditorCheck run(File basicXlsx, File outDir, XlsxToPdfConverter converter) throws Exception {
        EditorCheck c = new EditorCheck();
        c.check(basicXlsx, outDir, converter);
        System.out.println("편집기 확인: 통과 " + c.passed + "건, 실패 " + c.failures.size() + "건");
        return c;
    }

    int passed() {
        return passed;
    }

    List<String> failures() {
        return failures;
    }

    /** 편집 → 저장 → 다시 읽기 확인과 거부되어야 하는 입력 확인 */
    private void check(File basicXlsx, File outDir, XlsxToPdfConverter converter) throws Exception {
        File xlsx = new File(outDir, "edited.xlsx");
        File pdf = new File(outDir, "edited.pdf");
        byte[] png = samplePng();

        CellFormat header = new CellFormat().fontName("맑은 고딕").fontSize(12).bold(true).fontColor("#FFFFFF")
                .background("#4472C4").align(HorizontalAlignment.CENTER).verticalAlign(VerticalAlignment.CENTER)
                .border(BorderStyle.THIN, "#1F3864");

        try (XlsxEditor ed = XlsxEditor.open(basicXlsx)) {
            ed.selectSheet("기본");
            ed.setText("F3", "고객명").setText("G3", "홍길동");
            ed.setDate("F4", LocalDate.of(2026, 12, 8));
            ed.setNumber("F5", 0.125).setFormat("F5", new CellFormat().numberFormat("0.0%"));
            ed.setFormula("F6", "=SUM(D4:D7)*1.1").setFormat("F6", new CellFormat().numberFormat("#,##0")
                    .italic(true).underline(FontUnderline.DOUBLE).fontColor("#C00000"));
            ed.setHyperlink("F7", "https://example.com/견적", "견적 안내");

            ed.merge("F9:H9", header).setText("F9", "병합 머리글");
            ed.setText("F10", "줄 바꿈이 필요한 긴 텍스트입니다. 셀 너비에 맞춰 줄을 바꿉니다.")
                    .merge("F10:H11", new CellFormat().wrapText(true).verticalAlign(VerticalAlignment.TOP));
            ed.setOutline("F9:H11", BorderStyle.MEDIUM, "#000000");
            ed.setColumnWidth("F", 14).setRowHeight(9, 24);

            ed.addImage("J3", png, 60, 0);
            ed.addImageInRange("J8:K12", png, true);

            ed.addSheet("추가 시트").setText("A1", "새 시트").setFormula("A2", "'기본'!D8");
            ed.selectSheet("기본").setFitToPage(1, 0);

            expectRejected("위험 함수", () -> ed.setFormula("A20", "WEBSERVICE(\"http://example.com\")"));
            expectRejected("외부 참조", () -> ed.setFormula("A20", "[1]Sheet1!A1"));
            expectRejected("file 링크", () -> ed.setHyperlink("A20", "file:///C:/Windows/win.ini", null));
            expectRejected("잘못된 주소", () -> ed.setText("1A", "x"));
            expectRejected("너무 큰 범위", () -> ed.setFormat("A1:Z10000", new CellFormat().bold(true)));
            expectRejected("겹치는 병합", () -> ed.merge("G9:G10"));
            expectRejected("그림 아님", () -> ed.addImage("A20", "not image".getBytes("UTF-8")));
            expectRejected("잘못된 색", () -> new CellFormat().background("red"));

            ed.saveAs(xlsx);
            ConversionReport report = ed.saveAsPdf(pdf, converter);
            ok("PDF 저장 (" + report.getPageCount() + "쪽)", pdf.isFile() && report.getPageCount() >= 1);
            ok("수식 계산 경고 없음 " + ed.getWarnings(), ed.getWarnings().isEmpty());
            ok("표시 텍스트 " + ed.getText("F5"), "12.5%".equals(ed.getText("F5")));
        }

        // 저장한 파일을 POI로 직접 열어 확인
        try (XSSFWorkbook wb = new XSSFWorkbook(xlsx)) {
            XSSFSheet s = wb.getSheet("기본");
            ok("텍스트", "홍길동".equals(s.getRow(2).getCell(6).getStringCellValue()));
            XSSFCell date = s.getRow(3).getCell(5);
            ok("날짜 형식", "yyyy-mm-dd".equals(date.getCellStyle().getDataFormatString()));
            XSSFCell f = s.getRow(5).getCell(5);
            ok("수식 계산값 " + f.getNumericCellValue(), Math.abs(f.getNumericCellValue() - 132000) < 0.001);
            ok("수식 서식(기울임·이중 밑줄·빨강)", f.getCellStyle().getFont().getItalic()
                    && f.getCellStyle().getFont().getUnderline() == FontUnderline.DOUBLE.getByteValue()
                    && "C00000".equals(f.getCellStyle().getFont().getXSSFColor().getARGBHex().substring(2)));
            ok("링크", s.getRow(6).getCell(5).getHyperlink() != null);
            ok("병합 (기존 1개 + 추가 2개)", s.getNumMergedRegions() == 3);
            XSSFCellStyle h = s.getRow(8).getCell(5).getCellStyle();
            ok("머리글 서식", h.getFont().getBold() && h.getAlignment() == HorizontalAlignment.CENTER
                    && "4472C4".equals(h.getFillForegroundXSSFColor().getARGBHex().substring(2))
                    && "맑은 고딕".equals(h.getFont().getFontName()));
            ok("바깥 테두리", s.getRow(10).getCell(7).getCellStyle().getBorderRight() == BorderStyle.MEDIUM
                    && s.getRow(10).getCell(7).getCellStyle().getBorderBottom() == BorderStyle.MEDIUM);
            ok("기존 서식 유지(합계 셀 천 단위)", "#,##0".equals(s.getRow(7).getCell(3).getCellStyle()
                    .getDataFormatString()));
            ok("그림 2개", wb.getAllPictures().size() == 2 && s.getDrawingPatriarch().getShapes().size() == 2);
            ok("시트 추가·시트 간 수식", Math.abs(wb.getSheet("추가 시트").getRow(1).getCell(0)
                    .getNumericCellValue() - 120000) < 0.001);
        }

        // 저장한 파일도 보안 검사를 통과해야 함
        try (XlsxEditor again = XlsxEditor.open(xlsx)) {
            ok("저장 파일 재검사 통과", again.getRemovedItems().isEmpty());
        }
    }

    private interface Action {
        void run() throws Exception;
    }

    private void expectRejected(String name, Action a) {
        try {
            a.run();
            ok("거부: " + name, false);
        } catch (IllegalArgumentException e) {
            ok("거부: " + name + " (" + e.getMessage() + ")", true);
        } catch (Exception e) {
            ok("거부: " + name + " - 예상하지 못한 예외 " + e, false);
        }
    }

    private void ok(String name, boolean condition) {
        if (condition) {
            passed++;
            System.out.println("[통과] 편집기 " + name);
        } else {
            failures.add("편집기 " + name);
            System.out.println("[실패] 편집기 " + name);
        }
    }

    /** 120x80 도장 모양 PNG */
    private static byte[] samplePng() throws IOException {
        BufferedImage img = new BufferedImage(120, 80, BufferedImage.TYPE_INT_ARGB);
        Graphics2D g = img.createGraphics();
        try {
            g.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
            g.setColor(new Color(200, 30, 30));
            g.setStroke(new java.awt.BasicStroke(5));
            g.drawRoundRect(4, 4, 112, 72, 20, 20);
            g.fillOval(45, 25, 30, 30);
        } finally {
            g.dispose();
        }
        ByteArrayOutputStream bos = new ByteArrayOutputStream();
        ImageIO.write(img, "png", bos);
        return bos.toByteArray();
    }
}
