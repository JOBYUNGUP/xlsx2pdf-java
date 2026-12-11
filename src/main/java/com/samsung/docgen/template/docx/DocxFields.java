package com.samsung.docgen.template.docx;

import java.util.ArrayList;
import java.util.List;

import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;
import com.samsung.docgen.convert.docx.DocxXml;
import com.samsung.docgen.template.FieldLocator;
import com.samsung.docgen.convert.docx.DocxReader;
import com.samsung.docgen.core.XlsxSecurityException;

/**
 * Word 본문 XML(document.xml)에서 {@link FieldLocator} 위치를 찾고, 글자를 읽거나 바꿉니다.
 *
 * <p>번호 규칙은 HTML의 data-loc을 만드는 {@code DocxReader.locate}와 같습니다.
 * <ul>
 * <li>본문 최상위의 문단(w:p)과 표(w:tbl)를 나온 순서대로 각각 1부터 셈.
 * 내용 컨트롤(sdt)·customXml·삽입 표시(ins)·이동(moveTo)·mc:AlternateContent 안은 펼쳐서 셈 (DocxReader.collect와 같음)</li>
 * <li>표의 행·칸은 w:tr·w:tc 순서 (내용 컨트롤에 싸인 것 포함, 옛 가로 병합 hMerge="continue" 칸은 앞 칸에 합쳐 세지 않음).
 * 가로 병합(gridSpan) 칸은 한 칸, 세로 병합 칸은 각 행에서 따로 셈</li>
 * </ul>
 * 원래 XML의 접두어를 바꾸지 않도록 이름공간 주소로 비교합니다 (DocxXml.is).
 */
public final class DocxFields {

    static final String W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    /** 칸 하나에 넣을 수 있는 글자 수 */
    static final int MAX_TEXT = 32767;

    private final List<Element> paras = new ArrayList<Element>();
    private final List<Element> tables = new ArrayList<Element>();

    /** @param doc document.xml (보안 설정한 파서로 읽은 DOM) */
    public DocxFields(Document doc) throws XlsxSecurityException {
        Element body = DocxXml.child(doc.getDocumentElement(), "w", "body");
        if (body == null) {
            throw new XlsxSecurityException("문서 본문이 없습니다.");
        }
        collect(body, 0);
    }

    /** 본문 최상위 문단·표 모으기 */
    private void collect(Element container, int depth) {
        if (container == null || depth > 20) {
            return;
        }
        for (Element e : DocxXml.children(container)) {
            String p = DocxXml.px(e);
            String n = DocxXml.name(e);
            if (p.equals("w")) {
                switch (n) {
                    case "p":
                        paras.add(e);
                        break;
                    case "tbl":
                        tables.add(e);
                        break;
                    case "sdt":
                        collect(DocxXml.child(e, "w", "sdtContent"), depth + 1);
                        break;
                    case "customXml":
                    case "ins":
                    case "moveTo":
                        collect(e, depth + 1);
                        break;
                    default:
                        break;
                }
            } else if (p.equals("mc") && n.equals("AlternateContent")) {
                collect(DocxReader.choose(e), depth + 1);
            }
        }
    }

    /** 위치의 요소 (문단이면 w:p, 표 칸이면 w:tc, 문서에 없으면 null) */
    public Element find(FieldLocator l) {
        if (l.getKind() == FieldLocator.Kind.PARAGRAPH) {
            return l.getIndex() <= paras.size() ? paras.get(l.getIndex() - 1) : null;
        }
        if (l.getKind() != FieldLocator.Kind.TABLE_CELL || l.getIndex() > tables.size()) {
            return null;
        }
        List<Element> rows = new ArrayList<Element>();
        DocxReader.rowsOf(tables.get(l.getIndex() - 1), rows, 0);
        if (l.getRow() > rows.size()) {
            return null;
        }
        List<Element> cells = cells(rows.get(l.getRow() - 1));
        return l.getColumn() <= cells.size() ? cells.get(l.getColumn() - 1) : null;
    }

    /** 행의 칸 (옛 가로 병합의 이어지는 칸 제외) */
    private static List<Element> cells(Element tr) {
        List<Element> all = new ArrayList<Element>();
        DocxReader.cellsOf(tr, all, 0);
        List<Element> out = new ArrayList<Element>();
        for (Element tc : all) {
            if (!"continue".equals(DocxXml.val(DocxXml.child(tc, "w", "tcPr"), "hMerge"))) {
                out.add(tc);
            }
        }
        return out;
    }

    // ================================================================== 읽기

    /**
     * 요소 안 글자 (문단은 줄 바꿈 없이, 표 칸은 문단 사이를 줄 바꿈으로). 탭은 \t, 줄 나눔은 \n.
     * 지운 글자(w:del), 필드 명령(instrText)은 빼고, 앞뒤 공백을 자름. 비었으면 null.
     */
    public static String text(Element e) {
        StringBuilder sb = new StringBuilder();
        if (DocxXml.is(e, "w", "tc")) {
            boolean first = true;
            for (Element p : descendants(e, "p")) {
                if (!first) {
                    sb.append('\n');
                }
                first = false;
                runs(p, sb, 0);
            }
        } else {
            runs(e, sb, 0);
        }
        String s = sb.toString().trim();
        return s.isEmpty() ? null : s;
    }

    /** 문단 안 글자 모으기 (하이퍼링크·필드 결과·내용 컨트롤 안 포함, 그림·글상자·지운 글자 제외) */
    private static void runs(Element e, StringBuilder sb, int depth) {
        if (depth > 20 || sb.length() > MAX_TEXT) {
            return;
        }
        for (Element c : DocxXml.children(e)) {
            if (!"w".equals(DocxXml.px(c))) {
                if ("mc".equals(DocxXml.px(c)) && "AlternateContent".equals(DocxXml.name(c))) {
                    Element ch = DocxReader.choose(c);
                    if (ch != null) {
                        runs(ch, sb, depth + 1);
                    }
                }
                continue;
            }
            switch (DocxXml.name(c)) {
                case "t":
                    sb.append(c.getTextContent());
                    break;
                case "tab":
                    sb.append('\t');
                    break;
                case "br":
                case "cr":
                    sb.append('\n');
                    break;
                case "noBreakHyphen":
                    sb.append('-');
                    break;
                case "del":
                case "moveFrom":
                case "instrText":
                case "drawing":
                case "pict":
                case "pPr":
                case "rPr":
                    break;
                default:
                    runs(c, sb, depth + 1);
            }
        }
    }

    /** 이름이 같은 자손 w: 요소 (문서 순서, 그림·글상자 안 제외) */
    private static List<Element> descendants(Element e, String local) {
        List<Element> out = new ArrayList<Element>();
        descend(e, local, out, 0);
        return out;
    }

    private static void descend(Element e, String local, List<Element> out, int depth) {
        if (depth > 30) {
            return;
        }
        for (Element c : DocxXml.children(e)) {
            if (DocxXml.is(c, "w", local)) {
                out.add(c);
            } else if (!DocxXml.is(c, "w", "drawing") && !DocxXml.is(c, "w", "pict")) {
                descend(c, local, out, depth + 1);
            }
        }
    }

    // ================================================================== 쓰기

    /**
     * 요소의 글자를 값으로 바꿈. 서식은 첫 글자 조각(w:r)의 글자 속성(rPr)을 이어받고, 문단 속성(pPr)·책갈피는 유지.
     * 표 칸은 첫 문단에 값을 넣고 나머지 문단은 지움 (안쪽 표 등 문단이 아닌 내용은 유지). null이면 글자만 지움.
     * 값의 \n은 줄 나눔(w:br), \t는 탭(w:tab).
     */
    public static void setText(Element target, String value) {
        if (value != null && value.length() > MAX_TEXT) {
            throw new IllegalArgumentException("값은 " + MAX_TEXT + "자를 넘을 수 없습니다.");
        }
        Element p;
        if (DocxXml.is(target, "w", "tc")) {
            List<Element> ps = new ArrayList<Element>();
            for (Element c : DocxXml.children(target)) {
                if (DocxXml.is(c, "w", "p")) {
                    ps.add(c);
                }
            }
            if (ps.isEmpty()) {
                p = target.getOwnerDocument().createElementNS(W, prefixed(target, "p"));
                target.appendChild(p);
            } else {
                p = ps.get(0);
                for (int i = 1; i < ps.size(); i++) {
                    target.removeChild(ps.get(i));
                }
            }
        } else {
            p = target;
        }
        Element rPr = firstRunProps(p, 0);
        // 문단 속성·책갈피·주석 범위 표시 외에는 지움
        for (Element c : DocxXml.children(p)) {
            if (DocxXml.is(c, "w", "pPr") || DocxXml.is(c, "w", "bookmarkStart") || DocxXml.is(c, "w", "bookmarkEnd")
                    || DocxXml.is(c, "w", "commentRangeStart") || DocxXml.is(c, "w", "commentRangeEnd")) {
                continue;
            }
            p.removeChild(c);
        }
        if (value == null || value.isEmpty()) {
            return;
        }
        Document d = p.getOwnerDocument();
        Element r = d.createElementNS(W, prefixed(p, "r"));
        if (rPr != null) {
            r.appendChild(rPr.cloneNode(true));
        }
        StringBuilder chunk = new StringBuilder();
        for (int i = 0; i <= value.length(); i++) {
            char ch = i < value.length() ? value.charAt(i) : '\0';
            if (i == value.length() || ch == '\n' || ch == '\t' || ch == '\r') {
                if (chunk.length() > 0) {
                    Element t = d.createElementNS(W, prefixed(p, "t"));
                    t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
                    t.setTextContent(chunk.toString());
                    r.appendChild(t);
                    chunk.setLength(0);
                }
                if (ch == '\n') {
                    r.appendChild(d.createElementNS(W, prefixed(p, "br")));
                } else if (ch == '\t') {
                    r.appendChild(d.createElementNS(W, prefixed(p, "tab")));
                }
            } else if (!Character.isISOControl(ch)) {
                chunk.append(ch);   // XML에 넣을 수 없는 제어 문자는 버림
            }
        }
        p.appendChild(r);
    }

    /** 문단 안 첫 글자 조각의 글자 속성 (하이퍼링크·내용 컨트롤 안 포함, 없으면 문단 기호 속성 pPr/rPr) */
    private static Element firstRunProps(Element e, int depth) {
        if (depth > 10) {
            return null;
        }
        for (Element c : DocxXml.children(e)) {
            if (DocxXml.is(c, "w", "r")) {
                Element rp = DocxXml.child(c, "w", "rPr");
                if (rp != null) {
                    return rp;
                }
                if (DocxXml.child(c, "w", "t") != null) {
                    return null;   // 서식 없는 첫 글자: 서식 없음
                }
            } else if (!DocxXml.is(c, "w", "pPr") && !DocxXml.is(c, "w", "del")) {
                Element found = firstRunProps(c, depth + 1);
                if (found != null) {
                    return found;
                }
            }
        }
        if (depth == 0) {
            Element mark = DocxXml.child(DocxXml.child(e, "w", "pPr"), "w", "rPr");
            if (mark != null) {
                // 문단 기호 속성을 글자 속성으로 (변경 추적 표시는 빼고)
                Element copy = (Element) mark.cloneNode(true);
                for (Element c : DocxXml.children(copy)) {
                    if (DocxXml.is(c, "w", "ins") || DocxXml.is(c, "w", "del") || DocxXml.is(c, "w", "rPrChange")) {
                        copy.removeChild(c);
                    }
                }
                return copy;
            }
        }
        return null;
    }

    /** 같은 이름공간을 쓰는 이웃 요소의 접두어로 새 요소 이름 (문서마다 w 접두어가 다를 수 있음) */
    private static String prefixed(Node near, String local) {
        String px = near.getPrefix();
        return px == null || px.isEmpty() ? local : px + ":" + local;
    }
}
