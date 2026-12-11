package com.samsung.docgen.template.pptx;

import java.util.List;

import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFGroupShape;
import org.apache.poi.xslf.usermodel.XSLFShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTable;
import org.apache.poi.xslf.usermodel.XSLFTableCell;
import org.apache.poi.xslf.usermodel.XSLFTextParagraph;
import org.apache.poi.xslf.usermodel.XSLFTextRun;
import org.apache.poi.xslf.usermodel.XSLFTextShape;
import org.openxmlformats.schemas.drawingml.x2006.main.CTRegularTextRun;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextCharacterProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextParagraph;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextParagraphProperties;
import com.samsung.docgen.template.FieldLocator;

/**
 * PowerPoint 슬라이드에서 {@link FieldLocator} 위치의 글자 도형을 찾고, 글자를 읽거나 바꿉니다.
 *
 * <ul>
 * <li>슬라이드 번호는 프레젠테이션 순서대로 1부터 (숨긴 슬라이드도 셈: HTML·PDF에서 빠져도 번호는 같음)</li>
 * <li>도형은 도형 ID(cNvPr id)로 찾음 (그룹 안 도형 포함). 마스터·레이아웃의 도형은 대상이 아님</li>
 * <li>표 칸은 표 도형의 행·칸 번호 (병합으로 가려진 칸도 번호는 있음)</li>
 * </ul>
 */
public final class PptxFields {

    /** 칸 하나에 넣을 수 있는 글자 수 */
    static final int MAX_TEXT = 32767;

    private PptxFields() {
    }

    /** 위치의 글자 도형 (글상자·도형 글자·표 칸, 없거나 글자를 넣을 수 없는 도형이면 null) */
    public static XSLFTextShape find(XMLSlideShow ppt, FieldLocator l) {
        List<XSLFSlide> slides = ppt.getSlides();
        if (l.getIndex() > slides.size()) {
            return null;
        }
        XSLFShape s = byId(slides.get(l.getIndex() - 1).getShapes(), l.getShapeId(), 0);
        if (l.getKind() == FieldLocator.Kind.SHAPE) {
            return s instanceof XSLFTextShape ? (XSLFTextShape) s : null;
        }
        if (l.getKind() != FieldLocator.Kind.SHAPE_TABLE_CELL || !(s instanceof XSLFTable)) {
            return null;
        }
        XSLFTable t = (XSLFTable) s;
        if (l.getRow() > t.getNumberOfRows() || l.getColumn() > t.getNumberOfColumns()) {
            return null;
        }
        XSLFTableCell c = t.getCell(l.getRow() - 1, l.getColumn() - 1);
        return c;
    }

    /** 도형 ID로 찾기 (그룹 안까지, 깊이 제한) */
    private static XSLFShape byId(List<XSLFShape> shapes, int id, int depth) {
        if (depth > 20) {
            return null;
        }
        for (XSLFShape s : shapes) {
            if (s.getShapeId() == id) {
                return s;
            }
            if (s instanceof XSLFGroupShape) {
                XSLFShape found = byId(((XSLFGroupShape) s).getShapes(), id, depth + 1);
                if (found != null) {
                    return found;
                }
            }
        }
        return null;
    }

    /** 도형 글자 (문단 사이 줄 바꿈, 앞뒤 공백 제거, 비었으면 null) */
    public static String text(XSLFTextShape s) {
        String t = s.getText();
        if (t == null) {
            return null;
        }
        t = t.replace("\r\n", "\n").replace('\r', '\n').replace('\u000B', '\n').trim();
        return t.isEmpty() ? null : t;
    }

    /**
     * 도형 글자를 값으로 바꿈. 글자가 있는 첫 문단의 문단 서식과 첫 글자 조각의 글자 서식을 모든 새 문단에 씀
     * (글자가 하나도 없으면 POI setText: 첫 문단 서식).
     * 값의 \n은 새 문단, 제어 문자(탭 제외)는 버림. null이면 글자를 지움.
     */
    public static void setText(XSLFTextShape s, String value) {
        if (value != null && value.length() > MAX_TEXT) {
            throw new IllegalArgumentException("값은 " + MAX_TEXT + "자를 넘을 수 없습니다.");
        }
        StringBuilder sb = new StringBuilder();
        if (value != null) {
            for (int i = 0; i < value.length(); i++) {
                char ch = value.charAt(i);
                if (ch == '\r') {
                    continue;
                }
                if (ch == '\n' || ch == '\t' || !Character.isISOControl(ch)) {
                    sb.append(ch);
                }
            }
        }
        // 글자가 있는 첫 문단·첫 조각의 서식 (POI setText는 빈 첫 문단의 서식을 써서 굵게·크기 등이 사라질 수 있음)
        CTTextParagraphProperties pPr = null;
        CTTextCharacterProperties rPr = null;
        for (XSLFTextParagraph p : s.getTextParagraphs()) {
            for (XSLFTextRun r : p.getTextRuns()) {
                if (r.getRawText() != null && !r.getRawText().isEmpty()
                        && r.getXmlObject() instanceof CTRegularTextRun) {
                    CTRegularTextRun x = (CTRegularTextRun) r.getXmlObject();
                    rPr = x.isSetRPr() ? (CTTextCharacterProperties) x.getRPr().copy() : null;
                    CTTextParagraph xp = p.getXmlObject();
                    pPr = xp.isSetPPr() ? (CTTextParagraphProperties) xp.getPPr().copy() : null;
                    break;
                }
            }
            if (rPr != null || pPr != null) {
                break;
            }
        }
        if (rPr == null && pPr == null) {
            s.setText(sb.toString());
            return;
        }
        s.clearText();
        for (String line : sb.toString().split("\n", -1)) {
            XSLFTextParagraph p = s.addNewTextParagraph();
            if (pPr != null) {
                p.getXmlObject().setPPr((CTTextParagraphProperties) pPr.copy());
            }
            XSLFTextRun r = p.addNewTextRun();
            r.setText(line);
            if (rPr != null && r.getXmlObject() instanceof CTRegularTextRun) {
                ((CTRegularTextRun) r.getXmlObject()).setRPr((CTTextCharacterProperties) rPr.copy());
            }
        }
    }
}
