package com.samsung.docgen.convert.pptx;

import java.awt.geom.Rectangle2D;
import java.io.IOException;
import java.io.InputStream;

import javax.xml.parsers.DocumentBuilderFactory;
import javax.xml.parsers.ParserConfigurationException;

import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.openxml4j.opc.PackagePart;
import org.apache.poi.openxml4j.opc.PackageRelationship;
import org.apache.poi.openxml4j.opc.PackageRelationshipCollection;
import org.apache.poi.util.Units;
import org.apache.poi.xslf.usermodel.XSLFGraphicFrame;
import org.apache.poi.xslf.usermodel.XSLFGroupShape;
import org.apache.poi.xslf.usermodel.XSLFSheet;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlException;
import org.apache.xmlbeans.XmlOptions;
import org.openxmlformats.schemas.presentationml.x2006.main.CTGroupShape;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;
import com.samsung.docgen.convert.xlsx.ChartPainter;

/**
 * SmartArt: PowerPoint가 저장해 둔 그림 부분(ppt/diagrams/drawingN.xml)을 슬라이드 도형 묶음으로 바꿔 그림.
 * 그림 부분의 도형(dsp:sp)은 슬라이드 도형(p:sp)과 구조가 같아 이름공간만 바꾸면 됨.
 * 글자 영역(dsp:txXfrm)이 도형과 다르면 글자만 담은 투명 사각형을 따로 만듦.
 */
final class SlideDiagram {

    static final String P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    static final String A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static final String R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static final String DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram";
    static final String DRAWING_REL = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";

    /** 그림 부분 크기·도형 수 제한 */
    private static final long MAX_PART = 8L * 1024 * 1024;
    private static final int MAX_SHAPES = 3000;

    /** 결과: 도형 묶음 (그릴 수 없으면 null), 그림 채우기를 뺐는지 */
    static final class Result {
        XSLFGroupShape group;
        boolean droppedPictures;
    }

    /** POI의 보호된 생성자로 묶음 도형 만들기 */
    private static final class Group extends XSLFGroupShape {
        Group(CTGroupShape shape, XSLFSheet sheet) {
            super(shape, sheet);
        }
    }

    private int shapes;
    private int ids = 100000;
    private boolean dropped;
    private Document out;

    private SlideDiagram() {
    }

    /** SmartArt 틀의 그림 부분을 찾아 도형 묶음으로 만듦. 그림 부분이 없거나 읽을 수 없으면 null */
    static Result build(XSLFGraphicFrame frame) {
        try {
            PackagePart drawing = drawingPart(frame);
            if (drawing == null || drawing.getSize() > MAX_PART) {
                return null;
            }
            Document src;
            try (InputStream in = drawing.getInputStream()) {
                src = ChartPainter.parse(in);
            }
            Element root = src.getDocumentElement();
            Element tree = ChartPainter.child(root, "spTree");
            if (tree == null) {
                return null;
            }
            SlideDiagram d = new SlideDiagram();
            Element grp = d.convert(tree, frame.getAnchor());
            if (grp == null) {
                return null;
            }
            XmlOptions o = new XmlOptions().setLoadReplaceDocumentElement(null);
            CTGroupShape ct = CTGroupShape.Factory.parse(grp, o);
            Result r = new Result();
            r.group = new Group(ct, frame.getSheet());
            r.droppedPictures = d.dropped;
            return r;
        } catch (IOException | XmlException | InvalidFormatException | ParserConfigurationException
                | RuntimeException e) {
            return null;
        }
    }

    /** 틀의 dgm:relIds r:dm → 데이터 부분 → dsp:dataModelExt relId → 슬라이드 관계 → 그림 부분 */
    private static PackagePart drawingPart(XSLFGraphicFrame frame) throws InvalidFormatException, IOException {
        PackagePart slide = frame.getSheet().getPackagePart();
        String dm = null;
        XmlCursor c = frame.getXmlObject().newCursor();
        try {
            if (c.toChild(new javax.xml.namespace.QName(A, "graphic"))
                    && c.toChild(new javax.xml.namespace.QName(A, "graphicData")) && c.toFirstChild()) {
                dm = c.getAttributeText(new javax.xml.namespace.QName(R, "dm"));
            }
        } finally {
            c.dispose();
        }
        if (dm != null) {
            PackageRelationship rel = slide.getRelationship(dm);
            PackagePart data = rel == null ? null : slide.getRelatedPart(rel);
            if (data != null && data.getSize() <= MAX_PART) {
                Document doc;
                try (InputStream in = data.getInputStream()) {
                    doc = ChartPainter.parse(in);
                }
                Element ext = ChartPainter.descendant(doc.getDocumentElement(), "dataModelExt");
                String id = ext == null ? null : ext.getAttribute("relId");
                if (id != null && !id.isEmpty()) {
                    PackageRelationship dr = slide.getRelationship(id);
                    if (dr != null && DRAWING_REL.equals(dr.getRelationshipType())) {
                        return slide.getRelatedPart(dr);
                    }
                }
            }
        }
        // 슬라이드에 그림 부분이 하나뿐이면 그것
        PackageRelationshipCollection all = slide.getRelationshipsByType(DRAWING_REL);
        return all.size() == 1 ? slide.getRelatedPart(all.getRelationship(0)) : null;
    }

    /** SmartArt 그림 부분(drawing.xml)의 도형 트리를 슬라이드 그룹 도형 XML로 바꿈 (위치는 그래픽 틀에 맞춤) */
    private Element convert(Element tree, Rectangle2D anchor) throws ParserConfigurationException {
        DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
        f.setNamespaceAware(true);
        out = f.newDocumentBuilder().newDocument();
        Element g = p("grpSp");
        g.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:p", P);
        g.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:a", A);
        out.appendChild(g);
        g.appendChild(nvGrp("SmartArt"));
        // 묶음 좌표: 그림 부분의 좌표는 틀 왼쪽 위 기준 EMU
        Element gsp = p("grpSpPr");
        Element x = a("xfrm");
        long w = Units.toEMU(anchor.getWidth());
        long h = Units.toEMU(anchor.getHeight());
        x.appendChild(pt("off", Units.toEMU(anchor.getX()), Units.toEMU(anchor.getY())));
        x.appendChild(ext("ext", w, h));
        x.appendChild(pt("chOff", 0, 0));
        x.appendChild(ext("chExt", w, h));
        gsp.appendChild(x);
        g.appendChild(gsp);
        children(tree, g);
        return shapes == 0 ? null : g;
    }

    /** 묶음 안의 도형들 */
    private void children(Element from, Element to) {
        for (Element e : ChartPainter.children(from)) {
            if (shapes >= MAX_SHAPES) {
                return;
            }
            String n = e.getLocalName();
            if (n.equals("sp")) {
                shape(e, to);
            } else if (n.equals("grpSp")) {
                Element g = p("grpSp");
                g.appendChild(nvGrp(""));
                Element gp = ChartPainter.child(e, "grpSpPr");
                g.appendChild(copyAs(gp, "grpSpPr"));
                children(e, g);
                to.appendChild(g);
            }
        }
    }

    /** 도형 하나 복사 (서식·스타일·글자 포함) */
    private void shape(Element sp, Element to) {
        Element spPr = ChartPainter.child(sp, "spPr");
        Element style = ChartPainter.child(sp, "style");
        Element body = ChartPainter.child(sp, "txBody");
        Element txXfrm = ChartPainter.child(sp, "txXfrm");
        boolean separate = body != null && txXfrm != null && !sameBox(ChartPainter.child(spPr, "xfrm"), txXfrm);

        Element s = p("sp");
        s.appendChild(nvSp());
        s.appendChild(copyAs(spPr, "spPr"));
        if (style != null) {
            s.appendChild(copyAs(style, "style"));
        }
        if (body != null && !separate) {
            s.appendChild(copyAs(body, "txBody"));
        }
        to.appendChild(s);
        shapes++;

        if (separate) {
            // 글자 영역: 채우기·선 없는 사각형
            Element t = p("sp");
            t.appendChild(nvSp());
            Element pr = p("spPr");
            Element x = a("xfrm");
            for (String at : new String[] {"rot", "flipH", "flipV"}) {
                if (txXfrm.hasAttribute(at)) {
                    x.setAttribute(at, txXfrm.getAttribute(at));
                }
            }
            for (Element c : ChartPainter.children(txXfrm)) {
                x.appendChild(out.importNode(c, true));
            }
            pr.appendChild(x);
            Element geom = a("prstGeom");
            geom.setAttribute("prst", "rect");
            geom.appendChild(a("avLst"));
            pr.appendChild(geom);
            pr.appendChild(a("noFill"));
            Element ln = a("ln");
            ln.appendChild(a("noFill"));
            pr.appendChild(ln);
            t.appendChild(pr);
            if (style != null) {
                t.appendChild(copyAs(style, "style"));
            }
            t.appendChild(copyAs(body, "txBody"));
            to.appendChild(t);
            shapes++;
        }
    }

    /** 두 도형의 위치·크기가 같은지 */
    private static boolean sameBox(Element a, Element b) {
        if (a == null || b == null) {
            return false;
        }
        String[] k = {"off", "ext"};
        for (String n : k) {
            Element x = ChartPainter.child(a, n);
            Element y = ChartPainter.child(b, n);
            if (x == null || y == null) {
                return false;
            }
            String a1 = n.equals("off") ? "x" : "cx";
            String a2 = n.equals("off") ? "y" : "cy";
            if (!x.getAttribute(a1).equals(y.getAttribute(a1)) || !x.getAttribute(a2).equals(y.getAttribute(a2))) {
                return false;
            }
        }
        return a.getAttribute("rot").equals(b.getAttribute("rot"));
    }

    /** dsp 요소를 p 이름공간 요소로 복사 (자식 a: 요소는 그대로). 그림 채우기는 빼고 채우기 없음으로 */
    private Element copyAs(Element src, String name) {
        Element e = p(name);
        if (src == null) {
            return e;
        }
        for (Element c : ChartPainter.children(src)) {
            if (c.getLocalName().equals("blipFill") && A.equals(c.getNamespaceURI())) {
                // 관계 번호가 그림 부분 기준이라 슬라이드에서 풀면 다른 그림이 됨
                dropped = true;
                e.appendChild(a("noFill"));
                continue;
            }
            if (DSP.equals(c.getNamespaceURI())) {
                continue;
            }
            Node n = out.importNode(c, true);
            stripBlips(n);
            e.appendChild(n);
        }
        return e;
    }

    /** 깊은 곳의 그림 채우기(a:blipFill)도 제거 */
    private void stripBlips(Node n) {
        for (Node c = n.getFirstChild(); c != null;) {
            Node next = c.getNextSibling();
            if (c instanceof Element && "blipFill".equals(c.getLocalName())) {
                dropped = true;
                n.replaceChild(a("noFill"), c);
            } else {
                stripBlips(c);
            }
            c = next;
        }
    }

    /** 도형 비시각 속성 (번호는 차례로) */
    private Element nvSp() {
        Element nv = p("nvSpPr");
        Element c = p("cNvPr");
        c.setAttribute("id", String.valueOf(ids++));
        c.setAttribute("name", "");
        nv.appendChild(c);
        nv.appendChild(p("cNvSpPr"));
        nv.appendChild(p("nvPr"));
        return nv;
    }

    /** 그룹 비시각 속성 */
    private Element nvGrp(String name) {
        Element nv = p("nvGrpSpPr");
        Element c = p("cNvPr");
        c.setAttribute("id", String.valueOf(ids++));
        c.setAttribute("name", name);
        nv.appendChild(c);
        nv.appendChild(p("cNvGrpSpPr"));
        nv.appendChild(p("nvPr"));
        return nv;
    }

    private Element pt(String name, long x, long y) {
        Element e = a(name);
        e.setAttribute("x", String.valueOf(x));
        e.setAttribute("y", String.valueOf(y));
        return e;
    }

    private Element ext(String name, long cx, long cy) {
        Element e = a(name);
        e.setAttribute("cx", String.valueOf(cx));
        e.setAttribute("cy", String.valueOf(cy));
        return e;
    }

    private Element p(String name) {
        return out.createElementNS(P, "p:" + name);
    }

    private Element a(String name) {
        return out.createElementNS(A, "a:" + name);
    }
}
