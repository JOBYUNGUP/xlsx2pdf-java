package com.samsung.docgen;

import java.io.File;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.convert.html.HtmlToXlsxConverter;
import com.samsung.docgen.convert.pptx.PptxConverter;
import com.samsung.docgen.convert.html.XlsxToHtmlConverter;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;

/**
 * 개발용: xlsx → HTML / HTML → xlsx 변환을 명령줄에서 실행합니다.
 *
 * 사용법: HtmlTool to-html 입력.xlsx 출력.html | HtmlTool to-xlsx 입력.html 출력.xlsx | HtmlTool to-pdf 입력.xlsx 출력.pdf
 */
public final class HtmlTool {

    private HtmlTool() {
    }

    /** 사용법은 클래스 주석 참고 */
    public static void main(String[] args) throws Exception {
        java.util.logging.Logger.getLogger("org.apache.fontbox").setLevel(java.util.logging.Level.SEVERE);
        java.util.logging.Logger.getLogger("org.apache.pdfbox").setLevel(java.util.logging.Level.SEVERE);
        if (args.length != 3) {
            System.out.println("사용법: HtmlTool to-html|to-xlsx|to-pdf 입력 출력");
            System.exit(2);
        }
        XlsxToPdfConverter pdf = new XlsxToPdfConverter();
        long t = System.currentTimeMillis();
        ConversionReport report;
        if (args[0].equals("to-html")) {
            report = new XlsxToHtmlConverter(pdf).convert(new File(args[1]), new File(args[2]));
        } else if (args[0].equals("to-xlsx")) {
            report = new HtmlToXlsxConverter(pdf).convert(new File(args[1]), new File(args[2]));
        } else if (args[0].equals("pptx-pdf")) {
            report = new PptxConverter(pdf).toPdf(new File(args[1]), new File(args[2]));
        } else if (args[0].equals("pptx-html")) {
            report = new PptxConverter(pdf).toHtml(new File(args[1]), new File(args[2]));
        } else {
            report = pdf.convert(new File(args[1]), new File(args[2]));
        }
        System.out.println(args[2] + " (" + new File(args[2]).length() + " bytes, "
                + (System.currentTimeMillis() - t) + "ms) " + report);
    }
}
