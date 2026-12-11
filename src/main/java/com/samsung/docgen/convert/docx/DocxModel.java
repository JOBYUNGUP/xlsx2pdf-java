package com.samsung.docgen.convert.docx;

import java.awt.Color;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.openxml4j.opc.PackagePart;
import com.samsung.docgen.render.pdf.Colors;
import com.samsung.docgen.template.FieldLocator;

/**
 * 읽어 들인 Word 문서 (스타일을 모두 풀어 놓은 상태).
 * 길이 단위는 pt.
 */
final class DocxModel {

    // ------------------------------------------------------------------ 블록

    abstract static class Block {
    }

    /** 문단: 문단 속성, 글자 조각들, 번호 */
    static final class Para extends Block {
        DocxProps.ParaProps pp;
        /** 본문 위치 ({@link FieldLocator} 문자열: 본문 문단이면 para[n], 표 안이면 바깥 표 칸, 그 밖은 null) */
        String loc;
        /** 문단 기호 글자 속성 (빈 문단 높이, 번호 글자 바탕) */
        DocxProps.RunProps mark;
        final List<Inline> items = new ArrayList<Inline>();
        /** 번호 글자 (없으면 null) */
        String numText;
        /** 글머리 기호 원래 글자와 기호 글꼴 (글꼴이 있으면 그대로 그림) */
        String numRaw;
        String numRawFont;
        DocxProps.RunProps numRun;
        String numJc = "left";
        String numSuff = "tab";
        /** 이 문단으로 끝나는 구역 (없으면 null) */
        Section endsSection;
    }

    static final class Table extends Block {
        DocxProps.TableProps tp = new DocxProps.TableProps();
        float[] grid = new float[0];
        final List<Row> rows = new ArrayList<Row>();
    }

    /** 표의 행: 셀, 높이(규칙: 최소/정확히), 머리글 행 반복, 쪽 나눔 금지 */
    static final class Row {
        final List<Cell> cells = new ArrayList<Cell>();
        float height;
        boolean exact;
        boolean header;
        boolean cantSplit;
        int gridBefore;
        int gridAfter;
    }

    /** 표의 셀: 안의 블록(문단·표), 격자 위치·병합, 테두리·음영·여백·세로 맞춤 */
    static final class Cell {
        final List<Block> blocks = new ArrayList<Block>();
        int col;          // 시작 격자 열
        int span = 1;
        int vMerge;       // 0 없음, 1 시작, 2 이어짐
        int rowSpan = 1;  // 시작 셀에서 계산
        DocxProps.CellProps cp = new DocxProps.CellProps();
    }

    // ------------------------------------------------------------------ 글자 등 줄 안 요소

    abstract static class Inline {
        DocxProps.RunProps rp;
    }

    static final class Text extends Inline {
        String text;
    }

    static final class Tab extends Inline {
    }

    /** 절대 위치 탭 (w:ptab) */
    static final class PTab extends Inline {
        String alignment;   // left, center, right
        String relativeTo;  // margin, indent
        char leader;
    }

    static final class Break extends Inline {
        static final int LINE = 0;
        static final int PAGE = 1;
        static final int COLUMN = 2;
        int kind;
    }

    /** 쪽 번호 등 쪽마다 바뀌는 필드 */
    static final class Field extends Inline {
        String kind;      // PAGE, NUMPAGES, SECTIONPAGES
        String format;    // \* 형식 (Arabic, ROMAN, roman, ALPHABETIC, alphabetic) 또는 null
        String cached;
    }

    /** 본문의 각주·미주 참조 */
    static final class NoteRef extends Inline {
        int id;
        boolean endnote;
        String custom;
    }

    /** 각주 내용 앞의 번호 */
    static final class NoteMark extends Inline {
        boolean endnote;
    }

    /** 줄 안 그림 */
    static final class InlineObj extends Inline {
        Drawing d;
    }

    /** 떠 있는 개체 */
    static final class AnchorObj extends Inline {
        Drawing d;
    }

    // ------------------------------------------------------------------ 그림·도형

    /** 그림 데이터 (형식과 화소 크기) */
    static final class Image {
        byte[] data;
        String kind;      // png, jpeg, gif, bmp, tiff, emf, wmf
        int pw;
        int ph;
        float cropL;
        float cropT;
        float cropR;
        float cropB;
    }

    /** 도형 (모양, 채우기, 선, 글상자 내용) */
    static final class Shape {
        String geom = "rect";
        Color fill;          // null 없음
        Color line;          // null 없음
        float lineW = 0.75f;
        String dash;         // null 실선
        float alpha = 1f;
        List<Block> text;    // 글상자 내용 (없으면 null)
        float insL = 7.2f;
        float insT = 3.6f;
        float insR = 7.2f;
        float insB = 3.6f;
        String anchor = "t";
        boolean autoFit;     // 글자에 맞춰 크기 조정 (spAutoFit)
        float[] adj;         // 모양 조절값 (둥근 사각형 등)
        boolean headEnd;
        boolean tailEnd;
        /** 선 끝 모양 (triangle, stealth, diamond, oval, arrow) */
        String headType;
        String tailType;
        /** 선 끝 폭·길이 배수 (sm 2, med 3, lg 5 × 선 두께, 두께는 최소 2pt로 셈) */
        float headW = 3;
        float headLen = 3;
        float tailW = 3;
        float tailLen = 3;
    }

    /** 그림·도형·차트·그룹 개체 (크기, 줄 안/떠 있음, 위치 기준, 텍스트 배치) */
    static final class Drawing {
        float w;
        float h;
        Image image;
        Shape shape;
        /** 그룹: 자식 그림 (x, y 는 그룹 안 위치 pt) */
        List<Drawing> children;
        float x;
        float y;
        PackagePart chart;
        float rot;
        boolean flipH;
        boolean flipV;
        String name;
        // 떠 있는 개체 배치
        boolean behind;
        String wrap = "none";        // none, square, tight, through, topAndBottom
        String wrapText = "bothSides";
        float distT;
        float distB;
        float distL;
        float distR;
        String hRel = "column";
        String hAlign;
        float hOff;
        String vRel = "paragraph";
        String vAlign;
        float vOff;
        long z;
        boolean inCell = true;
    }

    // ------------------------------------------------------------------ 구역

    /** 구역: 용지 크기·방향, 여백, 머리글·바닥글, 단, 구역 시작 종류 */
    static final class Section {
        float pageW = 595.3f;
        float pageH = 841.9f;
        float top = 72;
        float bottom = 72;
        float left = 72;
        float right = 72;
        float header = 36;
        float footer = 36;
        float gutter;
        int cols = 1;
        float colSpace = 36;
        float[] colWidths;
        float[] colSpaces;
        boolean colSep;
        boolean titlePg;
        String type = "nextPage";
        final Map<String, List<Block>> headers = new HashMap<String, List<Block>>();
        final Map<String, List<Block>> footers = new HashMap<String, List<Block>>();
        int pageStart = -1;
        String pageFmt = "decimal";
        String gridType;
        float linePitch;
        String vAlign;
        final List<Block> blocks = new ArrayList<Block>();
        // 쪽 테두리
        DocxProps.Border pgTop;
        DocxProps.Border pgBottom;
        DocxProps.Border pgLeft;
        DocxProps.Border pgRight;
        boolean pgBorderFromText;
    }

    // ------------------------------------------------------------------ 문서

    final List<Section> sections = new ArrayList<Section>();
    final Map<Integer, List<Block>> footnotes = new HashMap<Integer, List<Block>>();
    final Map<Integer, List<Block>> endnotes = new HashMap<Integer, List<Block>>();
    float defaultTab = 36;
    boolean evenAndOdd;
    /** 문단 끝 쪽 나누기 뒤 문단 기호를 다음 쪽에 둠 (호환 설정, 없으면 같은 줄: Word 측정) */
    boolean splitPgBreakAndParaMark;
    int compatMode = 15;
    String footnoteFmt = "decimal";
    int footnoteStart = 1;
    String endnoteFmt = "lowerRoman";
    int endnoteStart = 1;
    DocxStyles styles;
    String title;
    Color background;
    /** 차트·도형 색 해석 (테마) */
    Colors colors;
}
