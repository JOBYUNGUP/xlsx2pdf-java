package com.samsung.docgen.convert.docx;

import java.awt.Color;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.net.URI;
import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Deque;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;

import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackagePart;
import org.apache.poi.openxml4j.opc.PackageRelationship;
import org.apache.poi.openxml4j.opc.PackagingURIHelper;
import org.apache.poi.openxml4j.opc.TargetMode;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;
import com.samsung.docgen.convert.xlsx.ChartPainter;
import com.samsung.docgen.render.pdf.Colors;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.convert.xlsx.Dml;
import com.samsung.docgen.template.docx.DocxFields;
import com.samsung.docgen.template.FieldLocator;
import com.samsung.docgen.render.html.Html;
import com.samsung.docgen.security.OoxmlSanitizer;
import com.samsung.docgen.core.XlsxSecurityException;
import com.samsung.docgen.convert.pptx.SlideRenderer;

/**
 * 보안 검사를 통과한 docx 패키지를 DocxModel 로 읽습니다.
 * XML 은 보안 설정한 파서(DOCTYPE·외부 개체 금지)로만 읽고, 외부 관계는 따라가지 않습니다.
 */
public final class DocxReader {

    private static final String REL_STYLES = "/styles";
    private static final String REL_NUMBERING = "/numbering";
    private static final String REL_SETTINGS = "/settings";
    private static final String REL_THEME = "/theme";
    private static final String REL_FOOTNOTES = "/footnotes";
    private static final String REL_ENDNOTES = "/endnotes";
    private static final int MAX_DEPTH = 12;
    private static final int MAX_PART_BYTES = 64 * 1024 * 1024;

    private final OPCPackage pkg;
    private final ConversionOptions options;
    private final ConversionReport report;
    private final long deadline;
    private final Set<String> warned = new HashSet<String>();
    private final Map<String, DocxModel.Image> imageCache = new HashMap<String, DocxModel.Image>();
    private DocxStyles styles;
    private DocxNumbering numbering;
    private DocxModel model;
    private Colors dml;
    private int imageCount;
    private long items;
    private final long maxItems;

    DocxReader(OPCPackage pkg, ConversionOptions options, ConversionReport report, long deadline) {
        this.pkg = pkg;
        this.options = options;
        this.report = report;
        this.deadline = deadline;
        this.maxItems = Math.max(100000L, options.getMaxCells());
    }

    void warnOnce(String msg) {
        if (warned.add(msg)) {
            report.warn(msg);
        }
    }

    /** 문서 본문 항목 */
    public static PackagePart mainPart(OPCPackage pkg) {
        for (PackageRelationship r : pkg.getRelationshipsByType(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument")) {
            PackagePart p = target(pkg, null, r);
            if (p != null) {
                return p;
            }
        }
        for (PackageRelationship r : pkg.getRelationshipsByType(
                "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument")) {
            PackagePart p = target(pkg, null, r);
            if (p != null) {
                return p;
            }
        }
        return null;
    }

    /** 관계 대상 부분 (외부 관계·없는 부분이면 null: 외부 연결은 절대 따라가지 않음) */
    private static PackagePart target(OPCPackage pkg, PackagePart from, PackageRelationship r) {
        if (r == null || r.getTargetMode() == TargetMode.EXTERNAL) {
            return null;
        }
        try {
            URI base = from == null ? PackagingURIHelper.PACKAGE_ROOT_URI : from.getPartName().getURI();
            URI u = PackagingURIHelper.resolvePartUri(base, r.getTargetURI());
            return pkg.getPart(PackagingURIHelper.createPartName(u));
        } catch (Exception e) {
            return null;
        }
    }

    /** 관계 종류(끝부분 일치)로 찾은 첫 대상 부분 */
    private PackagePart related(PackagePart from, String typeSuffix) {
        try {
            for (PackageRelationship r : from.getRelationships()) {
                if (r.getRelationshipType() != null && r.getRelationshipType().endsWith(typeSuffix)) {
                    PackagePart p = target(pkg, from, r);
                    if (p != null) {
                        return p;
                    }
                }
            }
        } catch (Exception e) {
            return null;
        }
        return null;
    }

    /** 관계 ID(r:id, r:embed)로 찾은 대상 부분 */
    private PackagePart byId(PackagePart from, String id) {
        if (from == null || id == null) {
            return null;
        }
        try {
            return target(pkg, from, from.getRelationship(id));
        } catch (Exception e) {
            return null;
        }
    }

    /** 외부 하이퍼링크 주소 (안전한 주소만) */
    private String hyperlink(PackagePart from, String id) {
        if (from == null || id == null || !options.isHyperlinks()) {
            return null;
        }
        try {
            PackageRelationship r = from.getRelationship(id);
            if (r == null || r.getTargetMode() != TargetMode.EXTERNAL) {
                return null;
            }
            String t = r.getTargetURI().toString();
            return OoxmlSanitizer.isSafeHyperlink(t) ? t : null;
        } catch (Exception e) {
            return null;
        }
    }

    public static Document parse(PackagePart part) throws IOException {
        if (part == null) {
            return null;
        }
        try (InputStream in = part.getInputStream()) {
            return ChartPainter.parse(in);
        }
    }

    private void check() throws ConversionLimitException {
        if (System.currentTimeMillis() > deadline) {
            throw new ConversionLimitException("변환 시간이 제한(" + options.getTimeoutSeconds() + "초)을 초과했습니다.");
        }
    }

    private void count() throws ConversionLimitException {
        if (++items > maxItems) {
            throw new ConversionLimitException("문서 내용이 너무 많아 변환할 수 없습니다.");
        }
        if ((items & 1023) == 0) {
            check();
        }
    }

    // ------------------------------------------------------------------ 문서

    /** 본문(document.xml)부터 스타일·번호·테마·설정·각주·미주·구역까지 읽어 모델을 만듦 */
    DocxModel read(PackagePart main) throws IOException {
        model = new DocxModel();
        Document settingsDoc = parseQuiet(related(main, REL_SETTINGS));
        Element settings = settingsDoc == null ? null : settingsDoc.getDocumentElement();
        Document themeDoc = parseQuiet(related(main, REL_THEME));
        styles = new DocxStyles(parseQuiet(related(main, REL_STYLES)), themeDoc, settings);
        numbering = new DocxNumbering(parseQuiet(related(main, REL_NUMBERING)), styles);
        model.styles = styles;
        boolean korean = options.getLocale() == null || "ko".equals(options.getLocale().getLanguage());
        String minor = styles.minorFont(korean);
        String major = styles.majorFont(korean);
        dml = new Colors(styles.chartColors(), minor == null ? "Calibri" : minor, major == null ? minor : major);
        model.colors = dml;
        readSettings(settings);

        Document doc = parse(main);
        Element body = DocxXml.child(doc.getDocumentElement(), "w", "body");
        if (body == null) {
            throw new XlsxSecurityException("문서 본문이 없습니다.");
        }
        Story story = new Story(main);
        DocxModel.Section current = null;
        List<DocxModel.Block> blocks = blocks(body, story, null, 0);
        if (options.isHtmlFieldLocators()) {
            locate(blocks);
        }
        // 구역 나누기: 문단의 sectPr 로 끝나는 구역
        DocxModel.Section sec = new DocxModel.Section();
        for (DocxModel.Block b : blocks) {
            sec.blocks.add(b);
            if (b instanceof DocxModel.Para && ((DocxModel.Para) b).endsSection != null) {
                DocxModel.Section done = ((DocxModel.Para) b).endsSection;
                done.blocks.addAll(sec.blocks);
                model.sections.add(done);
                sec = new DocxModel.Section();
            }
        }
        current = section(DocxXml.child(body, "w", "sectPr"), main);
        current.blocks.addAll(sec.blocks);
        model.sections.add(current);
        inheritHeaders();

        PackagePart fn = related(main, REL_FOOTNOTES);
        if (fn != null) {
            notes(fn, model.footnotes, "footnote");
        }
        PackagePart en = related(main, REL_ENDNOTES);
        if (en != null) {
            notes(en, model.endnotes, "endnote");
        }
        return model;
    }

    /**
     * 본문 블록에 위치 문자열 붙이기 ({@link FieldLocator}, HTML data-loc 용).
     * 번호는 {@link DocxFields}와 같은 규칙: 본문 최상위 문단·표를 각각 1부터, 표는 행·칸 순서 (옛 가로 병합 칸 제외).
     */
    private static void locate(List<DocxModel.Block> blocks) {
        int para = 0;
        int table = 0;
        for (DocxModel.Block b : blocks) {
            if (b instanceof DocxModel.Para) {
                ((DocxModel.Para) b).loc = FieldLocator.docxParagraph(++para).toString();
            } else if (b instanceof DocxModel.Table) {
                table++;
                List<DocxModel.Row> rows = ((DocxModel.Table) b).rows;
                for (int r = 0; r < rows.size(); r++) {
                    List<DocxModel.Cell> cells = rows.get(r).cells;
                    for (int c = 0; c < cells.size(); c++) {
                        String loc = FieldLocator.docxTableCell(table, r + 1, c + 1).toString();
                        locateAll(cells.get(c).blocks, loc, 0);
                    }
                }
            }
        }
    }

    /** 표 칸 안 모든 문단(안쪽 표 포함)에 같은 위치 */
    private static void locateAll(List<DocxModel.Block> blocks, String loc, int depth) {
        if (depth > 20) {
            return;
        }
        for (DocxModel.Block b : blocks) {
            if (b instanceof DocxModel.Para) {
                ((DocxModel.Para) b).loc = loc;
            } else if (b instanceof DocxModel.Table) {
                for (DocxModel.Row row : ((DocxModel.Table) b).rows) {
                    for (DocxModel.Cell cell : row.cells) {
                        locateAll(cell.blocks, loc, depth + 1);
                    }
                }
            }
        }
    }

    private Document parseQuiet(PackagePart p) {
        try {
            return parse(p);
        } catch (IOException e) {
            warnOnce("문서의 일부 설정을 읽을 수 없어 기본값을 사용함");
            return null;
        }
    }

    /** settings.xml: 기본 탭 간격, 짝수·홀수 머리글, 각주·미주 번호 형식, 호환 모드 */
    private void readSettings(Element s) {
        if (s == null) {
            return;
        }
        Element dt = DocxXml.child(s, "w", "defaultTabStop");
        if (dt != null) {
            float v = DocxXml.twipsPt(DocxXml.attr(dt, "val"), 36);
            model.defaultTab = v >= 1 ? Math.min(v, 1584) : 36;
        }
        model.evenAndOdd = Boolean.TRUE.equals(DocxXml.onOff(s, "evenAndOddHeaders"));
        Element compat = DocxXml.child(s, "w", "compat");
        model.splitPgBreakAndParaMark = compat != null
                && Boolean.TRUE.equals(DocxXml.onOff(compat, "splitPgBreakAndParaMark"));
        model.compatMode = 12;
        for (Element c : DocxXml.children(compat, "w", "compatSetting")) {
            if ("compatibilityMode".equals(DocxXml.attr(c, "name"))) {
                model.compatMode = DocxXml.integer(DocxXml.attr(c, "val"), 12);
            }
        }
        Element fp = DocxXml.child(s, "w", "footnotePr");
        if (fp != null) {
            String f = DocxXml.val(fp, "numFmt");
            if (f != null) {
                model.footnoteFmt = f;
            }
            model.footnoteStart = DocxXml.integer(DocxXml.val(fp, "numStart"), 1);
        }
        Element ep = DocxXml.child(s, "w", "endnotePr");
        if (ep != null) {
            String f = DocxXml.val(ep, "numFmt");
            if (f != null) {
                model.endnoteFmt = f;
            }
            model.endnoteStart = DocxXml.integer(DocxXml.val(ep, "numStart"), 1);
        }
    }

    /** 각주·미주 부분 읽기 (번호 → 블록, 구분선 등 normal이 아닌 항목은 제외) */
    private void notes(PackagePart part, Map<Integer, List<DocxModel.Block>> out, String tag) throws IOException {
        Document d = parse(part);
        Story st = new Story(part);
        for (Element n : DocxXml.children(d.getDocumentElement(), "w", tag)) {
            String type = DocxXml.attr(n, "type");
            if (type != null && !type.equals("normal")) {
                continue;   // 구분선 등
            }
            int id = DocxXml.integer(DocxXml.attr(n, "id"), Integer.MIN_VALUE);
            if (id == Integer.MIN_VALUE) {
                continue;
            }
            out.put(id, blocks(n, st, null, 1));
        }
    }

    /** 머리글·바닥글이 없는 구역은 앞 구역 것을 이어받음 */
    private void inheritHeaders() {
        DocxModel.Section prev = null;
        for (DocxModel.Section s : model.sections) {
            if (prev != null) {
                for (String t : new String[] {"default", "first", "even"}) {
                    if (!s.headers.containsKey(t) && prev.headers.containsKey(t)) {
                        s.headers.put(t, prev.headers.get(t));
                    }
                    if (!s.footers.containsKey(t) && prev.footers.containsKey(t)) {
                        s.footers.put(t, prev.footers.get(t));
                    }
                }
            }
            prev = s;
        }
    }

    // ------------------------------------------------------------------ 구역

    /** w:sectPr → 구역 (용지, 여백, 단, 머리글·바닥글, 쪽 번호, 문서 격자, 쪽 테두리) */
    private DocxModel.Section section(Element sp, PackagePart part) throws IOException {
        DocxModel.Section s = new DocxModel.Section();
        if (sp == null) {
            return s;
        }
        Element sz = DocxXml.child(sp, "w", "pgSz");
        if (sz != null) {
            s.pageW = clamp(DocxXml.twipsPt(DocxXml.attr(sz, "w"), s.pageW), 36, 1584);
            s.pageH = clamp(DocxXml.twipsPt(DocxXml.attr(sz, "h"), s.pageH), 36, 1584);
            String orient = DocxXml.attr(sz, "orient");
            if ("landscape".equals(orient) && s.pageW < s.pageH) {
                float t = s.pageW;
                s.pageW = s.pageH;
                s.pageH = t;
            }
        }
        Element mar = DocxXml.child(sp, "w", "pgMar");
        if (mar != null) {
            s.top = DocxXml.twipsPt(DocxXml.attr(mar, "top"), s.top);
            s.bottom = DocxXml.twipsPt(DocxXml.attr(mar, "bottom"), s.bottom);
            s.left = clamp(DocxXml.twipsPt(DocxXml.attr(mar, "left"), s.left), 0, s.pageW / 2);
            s.right = clamp(DocxXml.twipsPt(DocxXml.attr(mar, "right"), s.right), 0, s.pageW / 2);
            s.header = clamp(DocxXml.twipsPt(DocxXml.attr(mar, "header"), s.header), 0, s.pageH / 2);
            s.footer = clamp(DocxXml.twipsPt(DocxXml.attr(mar, "footer"), s.footer), 0, s.pageH / 2);
            s.gutter = clamp(DocxXml.twipsPt(DocxXml.attr(mar, "gutter"), 0), 0, s.pageW / 3);
            s.top = clamp(s.top, -s.pageH / 2, s.pageH / 2);
            s.bottom = clamp(s.bottom, -s.pageH / 2, s.pageH / 2);
        }
        s.left += s.gutter;
        if (s.pageW - s.left - s.right < 36) {
            s.left = s.right = Math.max(0, (s.pageW - 36) / 2);
        }
        if (s.pageH - Math.abs(s.top) - Math.abs(s.bottom) < 36) {
            s.top = s.bottom = Math.max(0, (s.pageH - 36) / 2);
        }
        Element cols = DocxXml.child(sp, "w", "cols");
        if (cols != null) {
            s.cols = Math.max(1, Math.min(10, DocxXml.integer(DocxXml.attr(cols, "num"), 1)));
            s.colSpace = clamp(DocxXml.twipsPt(DocxXml.attr(cols, "space"), 36), 0, 300);
            s.colSep = "1".equals(DocxXml.attr(cols, "sep")) || "true".equals(DocxXml.attr(cols, "sep"));
            String eq = DocxXml.attr(cols, "equalWidth");
            List<Element> list = DocxXml.children(cols, "w", "col");
            if (("0".equals(eq) || "false".equals(eq)) && !list.isEmpty()) {
                s.cols = Math.min(10, list.size());
                s.colWidths = new float[s.cols];
                s.colSpaces = new float[s.cols];
                for (int i = 0; i < s.cols; i++) {
                    s.colWidths[i] = Math.max(10, DocxXml.twipsPt(DocxXml.attr(list.get(i), "w"), 100));
                    s.colSpaces[i] = clamp(DocxXml.twipsPt(DocxXml.attr(list.get(i), "space"), 0), 0, 300);
                }
            }
        }
        s.titlePg = Boolean.TRUE.equals(DocxXml.onOff(sp, "titlePg"));
        String type = DocxXml.val(sp, "type");
        if (type != null) {
            s.type = type;
        }
        Element pn = DocxXml.child(sp, "w", "pgNumType");
        if (pn != null) {
            String st = DocxXml.attr(pn, "start");
            if (st != null) {
                s.pageStart = Math.max(0, DocxXml.integer(st, 1));
            }
            String f = DocxXml.attr(pn, "fmt");
            if (f != null) {
                s.pageFmt = f;
            }
        }
        Element grid = DocxXml.child(sp, "w", "docGrid");
        if (grid != null) {
            s.gridType = DocxXml.attr(grid, "type");
            s.linePitch = clamp(DocxXml.twipsPt(DocxXml.attr(grid, "linePitch"), 0), 0, 300);
        }
        s.vAlign = DocxXml.val(sp, "vAlign");
        Element pb = DocxXml.child(sp, "w", "pgBorders");
        if (pb != null) {
            s.pgTop = DocxProps.Border.parse(DocxXml.child(pb, "w", "top"), styles);
            s.pgBottom = DocxProps.Border.parse(DocxXml.child(pb, "w", "bottom"), styles);
            s.pgLeft = DocxProps.Border.parse(DocxXml.child(pb, "w", "left"), styles);
            s.pgRight = DocxProps.Border.parse(DocxXml.child(pb, "w", "right"), styles);
            s.pgBorderFromText = "text".equals(DocxXml.attr(pb, "offsetFrom"));
        }
        for (Element hr : DocxXml.children(sp, "w", "headerReference")) {
            headerFooter(hr, part, s.headers);
        }
        for (Element fr : DocxXml.children(sp, "w", "footerReference")) {
            headerFooter(fr, part, s.footers);
        }
        return s;
    }

    /** 머리글·바닥글 참조 → 해당 부분의 블록 (종류: default, first, even) */
    private void headerFooter(Element ref, PackagePart part, Map<String, List<DocxModel.Block>> out)
            throws IOException {
        String type = DocxXml.attr(ref, "type");
        String id = DocxXml.attr(ref, "r", "id");
        PackagePart p = byId(part, id);
        if (p == null) {
            return;
        }
        Document d = parse(p);
        out.put(type == null ? "default" : type, blocks(d.getDocumentElement(), new Story(p), null, 1));
    }

    private static float clamp(float v, float lo, float hi) {
        return Float.isNaN(v) ? lo : Math.max(lo, Math.min(hi, v));
    }

    // ------------------------------------------------------------------ 블록

    /** 한 이야기(본문·머리글·각주 등) 읽기 상태: 관계 기준 항목과 필드 */
    private static final class Story {
        final PackagePart part;
        final Deque<FieldState> fields = new ArrayDeque<FieldState>();

        Story(PackagePart part) {
            this.part = part;
        }
    }

    private static final class FieldState {
        final StringBuilder instr = new StringBuilder();
        boolean result;
        String kind;          // PAGE, NUMPAGES, SECTIONPAGES (동적 필드)
        String href;
        DocxModel.Field field;
    }

    /** 요소 안의 블록(문단·표)들 (깊이 제한) */
    List<DocxModel.Block> blocks(Element container, Story st, DocxStyles.TableText tt, int depth)
            throws IOException {
        List<DocxModel.Block> out = new ArrayList<DocxModel.Block>();
        if (depth > MAX_DEPTH) {
            warnOnce("너무 깊이 겹친 표·글상자는 생략함");
            return out;
        }
        collect(container, st, tt, depth, out);
        return out;
    }

    /** 블록 모으기: 문단, 표, 내용 컨트롤(sdt)·customXml·삽입 표시 안쪽, mc:AlternateContent 대체 내용 */
    private void collect(Element container, Story st, DocxStyles.TableText tt, int depth, List<DocxModel.Block> out)
            throws IOException {
        for (Element e : DocxXml.children(container)) {
            String p = DocxXml.px(e);
            String n = DocxXml.name(e);
            if (p.equals("w")) {
                switch (n) {
                    case "p":
                        out.add(paragraph(e, st, tt, depth));
                        break;
                    case "tbl":
                        out.add(table(e, st, depth + 1));
                        break;
                    case "sdt":
                        collect(DocxXml.child(e, "w", "sdtContent"), st, tt, depth, out);
                        break;
                    case "customXml":
                    case "ins":
                    case "moveTo":
                        collect(e, st, tt, depth, out);
                        break;
                    case "altChunk":
                        warnOnce("문서에 포함된 다른 형식 문서(altChunk)는 생략함");
                        break;
                    default:
                        break;
                }
            } else if (p.equals("mc") && n.equals("AlternateContent")) {
                Element ch = choose(e);
                if (ch != null) {
                    collect(ch, st, tt, depth, out);
                }
            }
        }
    }

    /** mc:AlternateContent 에서 이해하는 Choice, 없으면 Fallback */
    public static Element choose(Element ac) {
        for (Element c : DocxXml.children(ac, "mc", "Choice")) {
            String req = c.getAttribute("Requires");
            boolean ok = true;
            for (String r : req.trim().split("\\s+")) {
                if (r.isEmpty()) {
                    continue;
                }
                String uri = c.lookupNamespaceURI(r);
                String prefix = uri == null ? r : DocxXml.px(fakeNode(c, uri));
                if (!DocxXml.understood(prefix) && !DocxXml.understood(r)) {
                    ok = false;
                }
            }
            if (ok) {
                return c;
            }
        }
        return DocxXml.child(ac, "mc", "Fallback");
    }

    /** 이름공간 주소로 접두어를 얻기 위한 임시 요소 */
    private static Node fakeNode(Element ctx, String uri) {
        return ctx.getOwnerDocument().createElementNS(uri, "x");
    }

    // ------------------------------------------------------------------ 문단

    /** 문단 하나 (스타일 상속을 합친 문단·글자 속성, 번호, 줄 안 요소) */
    private DocxModel.Para paragraph(Element p, Story st, DocxStyles.TableText tt, int depth) throws IOException {
        count();
        DocxModel.Para para = new DocxModel.Para();
        Element pPr = DocxXml.child(p, "w", "pPr");
        String styleId = DocxXml.val(pPr, "pStyle");
        DocxProps.ParaProps base = styles.paragraph(styleId, tt);
        DocxProps.ParaProps probe = base.copy();
        probe.apply(pPr, styles);
        DocxNumbering.Level lvl = numbering.level(probe.numId, probe.ilvl);
        DocxProps.ParaProps pp = base;
        if (lvl != null) {
            pp.apply(lvl.pPr, styles);
            pp.apply(pPr, styles);
        } else {
            pp = probe;
        }
        para.pp = pp;
        DocxProps.RunProps runBase = styles.paragraphRun(pp.styleId, tt);
        Element markRPr = DocxXml.child(pPr, "w", "rPr");
        DocxProps.RunProps mark = styles.run(runBase, null, markRPr);
        if (lvl != null && !"0".equals(pp.numId)) {
            String text = numbering.next(pp.numId, pp.ilvl);
            if (!text.isEmpty() && !mark.vanish) {
                DocxProps.RunProps nr = mark.copy();
                nr.underline = null;   // 번호에는 문단 기호의 밑줄을 쓰지 않음
                nr.highlight = null;
                nr.shading = null;
                nr.apply(lvl.rPr, styles);
                styles.finishFonts(nr);
                if ("bullet".equals(lvl.fmt)) {
                    para.numRaw = numbering.lastRaw;
                    para.numRawFont = nr.ascii != null ? nr.ascii : nr.hAnsi;
                    // 기호 글꼴을 유니코드로 바꿨으므로 일반 글꼴로 (기호 글꼴이 있으면 배치에서 원래 글자 사용)
                    DocxProps.RunProps fonts = mark.copy();
                    styles.finishFonts(fonts);
                    nr.ascii = fonts.ascii;
                    nr.hAnsi = fonts.hAnsi;
                    nr.eastAsia = fonts.eastAsia;
                    nr.cs = fonts.cs;
                }
                para.numText = text;
                para.numRun = nr;
                para.numJc = lvl.jc;
                para.numSuff = lvl.suff;
            }
        }
        styles.finishFonts(mark);
        para.mark = mark;
        inlines(p, para, runBase, null, st, depth);
        Element sp = DocxXml.child(pPr, "w", "sectPr");
        if (sp != null && depth == 0) {
            para.endsSection = section(sp, st.part);
        }
        return para;
    }

    /** 문단 안 요소: 글자 조각, 링크, 단순 필드, 내용 컨트롤, 수식(글자만), 삽입 표시 등 */
    private void inlines(Element parent, DocxModel.Para para, DocxProps.RunProps runBase, String href, Story st,
            int depth) throws IOException {
        for (Element e : DocxXml.children(parent)) {
            String p = DocxXml.px(e);
            String n = DocxXml.name(e);
            if (p.equals("w")) {
                switch (n) {
                    case "r":
                        run(e, para, runBase, href, st, depth);
                        break;
                    case "hyperlink": {
                        String h = hyperlink(st.part, DocxXml.attr(e, "r", "id"));
                        inlines(e, para, runBase, h != null ? h : href, st, depth);
                        break;
                    }
                    case "fldSimple":
                        simpleField(e, para, runBase, href, st, depth);
                        break;
                    case "ins":
                    case "moveTo":
                    case "smartTag":
                    case "customXml":
                    case "dir":
                    case "bdo":
                        inlines(e, para, runBase, href, st, depth);
                        break;
                    case "sdt":
                        inlines(DocxXml.child(e, "w", "sdtContent"), para, runBase, href, st, depth);
                        break;
                    default:
                        break;   // del, moveFrom, bookmark, proofErr, pPr 등
                }
            } else if (p.equals("m") && (n.equals("oMath") || n.equals("oMathPara"))) {
                math(e, para, runBase);
            } else if (p.equals("mc") && n.equals("AlternateContent")) {
                Element ch = choose(e);
                if (ch != null) {
                    inlines(ch, para, runBase, href, st, depth);
                }
            }
        }
    }

    /** 수식: 글자만 (기울임) */
    private void math(Element e, DocxModel.Para para, DocxProps.RunProps runBase) throws ConversionLimitException {
        StringBuilder sb = new StringBuilder();
        for (Element t : allMathText(e)) {
            sb.append(t.getTextContent());
        }
        if (sb.length() == 0) {
            return;
        }
        warnOnce("수식은 글자만 표시함");
        DocxProps.RunProps rp = runBase.copy();
        rp.italic = true;
        styles.finishFonts(rp);
        add(para, text(rp, sb.toString()));
    }

    /** 수식 안의 모든 글자 요소 (m:t) */
    private static List<Element> allMathText(Element e) {
        List<Element> out = new ArrayList<Element>();
        Deque<Element> stack = new ArrayDeque<Element>();
        stack.push(e);
        int guard = 0;
        while (!stack.isEmpty() && guard++ < 20000) {
            Element c = stack.pop();
            if (DocxXml.is(c, "m", "t")) {
                out.add(c);
                continue;
            }
            List<Element> ch = DocxXml.children(c);
            for (int i = ch.size() - 1; i >= 0; i--) {
                stack.push(ch.get(i));
            }
        }
        return out;
    }

    private static DocxModel.Text text(DocxProps.RunProps rp, String s) {
        DocxModel.Text t = new DocxModel.Text();
        t.rp = rp;
        t.text = s;
        return t;
    }

    private void add(DocxModel.Para para, DocxModel.Inline in) throws ConversionLimitException {
        count();
        para.items.add(in);
    }

    /** w:fldSimple: 쪽 번호·전체 쪽 수 등은 배치 때 채우고, 그 밖은 저장된 결과 글자를 씀 */
    private void simpleField(Element e, DocxModel.Para para, DocxProps.RunProps runBase, String href, Story st,
            int depth) throws IOException {
        String instr = DocxXml.attr(e, "instr");
        String kind = dynamicKind(instr);
        if (kind != null) {
            Element r = DocxXml.child(e, "w", "r");
            DocxProps.RunProps rp = styles.run(runBase, DocxXml.val(DocxXml.child(r, "w", "rPr"), "rStyle"),
                    DocxXml.child(r, "w", "rPr"));
            styles.finishFonts(rp);
            DocxModel.Field f = new DocxModel.Field();
            f.rp = rp;
            f.kind = kind;
            f.format = format(instr);
            f.cached = DocxXml.text(e);
            add(para, f);
            return;
        }
        String h = fieldHref(instr);
        inlines(e, para, runBase, h != null ? h : href, st, depth);
    }

    /** 쪽마다 값이 바뀌는 필드 종류 */
    private static String dynamicKind(String instr) {
        if (instr == null) {
            return null;
        }
        String t = instr.trim();
        int sp = 0;
        while (sp < t.length() && !Character.isWhitespace(t.charAt(sp)) && t.charAt(sp) != '\\') {
            sp++;
        }
        String w = t.substring(0, sp).toUpperCase(Locale.ROOT);
        if (w.equals("PAGE") || w.equals("NUMPAGES") || w.equals("SECTIONPAGES")) {
            return w;
        }
        return null;
    }

    /** 필드 명령의 \* 형식 스위치 값 (예: ROMAN, Arabic) */
    private static String format(String instr) {
        int i = instr.indexOf("\\*");
        if (i < 0) {
            return null;
        }
        String rest = instr.substring(i + 2).trim();
        int sp = 0;
        while (sp < rest.length() && !Character.isWhitespace(rest.charAt(sp))) {
            sp++;
        }
        return rest.substring(0, sp);
    }

    /** HYPERLINK 필드 → 링크 주소 (안전한 주소만, 문서 안 책갈피·링크 끔 설정이면 null) */
    private String fieldHref(String instr) {
        if (instr == null || !options.isHyperlinks()) {
            return null;
        }
        String t = instr.trim();
        if (!t.toUpperCase(Locale.ROOT).startsWith("HYPERLINK")) {
            return null;
        }
        int q1 = t.indexOf('"');
        int q2 = q1 < 0 ? -1 : t.indexOf('"', q1 + 1);
        if (q1 < 0 || q2 < 0) {
            return null;
        }
        String url = t.substring(q1 + 1, q2);
        if (t.contains("\\l") && t.indexOf("\\l") < q1) {
            return null;   // 문서 안 책갈피
        }
        return OoxmlSanitizer.isSafeHyperlink(url) ? url : null;
    }

    /** 필드 지시문·동적 필드의 저장 결과를 숨길지 */
    private static boolean suppressed(Story st) {
        for (FieldState f : st.fields) {
            if (!f.result || f.kind != null) {
                return true;
            }
        }
        return false;
    }

    private static String fieldLinkOf(Story st) {
        for (FieldState f : st.fields) {
            if (f.result && f.href != null) {
                return f.href;
            }
        }
        return null;
    }

    /** 글자 조각 w:r (조각 속성을 합친 뒤 안의 요소 처리) */
    private void run(Element r, DocxModel.Para para, DocxProps.RunProps runBase, String href, Story st, int depth)
            throws IOException {
        Element rPr = DocxXml.child(r, "w", "rPr");
        DocxProps.RunProps rp = styles.run(runBase, DocxXml.val(rPr, "rStyle"), rPr);
        styles.finishFonts(rp);
        String fh = fieldLinkOf(st);
        rp.href = fh != null ? fh : href;
        runChildren(r, para, rp, st, depth);
    }

    /** 조각 안 요소: 글자, 탭, 줄·쪽·단 나누기, 기호, 그림, 필드 문자, 각주 참조 … */
    private void runChildren(Element r, DocxModel.Para para, DocxProps.RunProps rp, Story st, int depth)
            throws IOException {
        for (Element c : DocxXml.children(r)) {
            String p = DocxXml.px(c);
            String n = DocxXml.name(c);
            if (p.equals("mc") && n.equals("AlternateContent")) {
                Element ch = choose(c);
                if (ch != null) {
                    runChildren(ch, para, rp, st, depth);
                }
                continue;
            }
            if (!p.equals("w")) {
                continue;
            }
            if (n.equals("fldChar")) {
                fieldChar(c, para, rp, st);
                continue;
            }
            if (n.equals("instrText")) {
                FieldState f = st.fields.peek();
                if (f != null && !f.result && f.instr.length() < 4096) {
                    f.instr.append(c.getTextContent());
                }
                continue;
            }
            if (suppressed(st)) {
                FieldState f = st.fields.peek();
                if (f != null && f.field != null && n.equals("t") && f.field.cached.length() < 64) {
                    f.field.cached += c.getTextContent();
                }
                continue;
            }
            if (rp.vanish) {
                continue;
            }
            switch (n) {
                case "t": {
                    String s = c.getTextContent();
                    if (!s.isEmpty()) {
                        add(para, text(rp, s));
                    }
                    break;
                }
                case "tab": {
                    DocxModel.Tab t = new DocxModel.Tab();
                    t.rp = rp;
                    add(para, t);
                    break;
                }
                case "ptab": {
                    DocxModel.PTab t = new DocxModel.PTab();
                    t.rp = rp;
                    t.alignment = DocxXml.attr(c, "alignment");
                    t.relativeTo = DocxXml.attr(c, "relativeTo");
                    String ld = DocxXml.attr(c, "leader");
                    t.leader = "dot".equals(ld) ? '.' : "hyphen".equals(ld) ? '-' : "underscore".equals(ld) ? '_'
                            : "middleDot".equals(ld) ? '·' : 0;
                    add(para, t);
                    break;
                }
                case "br": {
                    DocxModel.Break b = new DocxModel.Break();
                    b.rp = rp;
                    String type = DocxXml.attr(c, "type");
                    b.kind = "page".equals(type) ? DocxModel.Break.PAGE
                            : "column".equals(type) ? DocxModel.Break.COLUMN : DocxModel.Break.LINE;
                    add(para, b);
                    break;
                }
                case "cr": {
                    DocxModel.Break b = new DocxModel.Break();
                    b.rp = rp;
                    add(para, b);
                    break;
                }
                case "noBreakHyphen":
                    add(para, text(rp, "‑"));
                    break;
                case "sym": {
                    int code = 0;
                    try {
                        code = Integer.parseInt(DocxXml.attr(c, "char").trim(), 16);
                    } catch (RuntimeException e) {
                        code = 0;
                    }
                    if (code > 0 && code < 0x10000) {
                        char ch = DocxNumbering.symbol((char) code, DocxXml.attr(c, "font"));
                        if (ch >= 0xF000 && ch <= 0xF0FF) {
                            ch = (char) (ch - 0xF000);
                        }
                        add(para, text(rp, String.valueOf(ch)));
                    }
                    break;
                }
                case "drawing":
                    drawingElement(c, para, rp, st, depth);
                    break;
                case "pict":
                case "object":
                    vml(c, para, rp, st, depth);
                    break;
                case "footnoteReference":
                case "endnoteReference": {
                    DocxModel.NoteRef nr = new DocxModel.NoteRef();
                    nr.rp = rp;
                    nr.id = DocxXml.integer(DocxXml.attr(c, "id"), 0);
                    nr.endnote = n.startsWith("endnote");
                    if (Boolean.TRUE.equals(DocxXml.onOff(c, "customMarkFollows"))
                            || "1".equals(DocxXml.attr(c, "customMarkFollows"))) {
                        nr.custom = "";
                    }
                    add(para, nr);
                    break;
                }
                case "footnoteRef":
                case "endnoteRef": {
                    DocxModel.NoteMark m = new DocxModel.NoteMark();
                    m.rp = rp;
                    m.endnote = n.startsWith("endnote");
                    add(para, m);
                    break;
                }
                default:
                    break;
            }
        }
    }

    /** 복합 필드(begin → instrText → separate → 결과 → end) 상태 처리 */
    private void fieldChar(Element c, DocxModel.Para para, DocxProps.RunProps rp, Story st)
            throws ConversionLimitException {
        String type = DocxXml.attr(c, "fldCharType");
        if ("begin".equals(type)) {
            if (st.fields.size() < 32) {
                st.fields.push(new FieldState());
            }
        } else if ("separate".equals(type)) {
            FieldState f = st.fields.peek();
            if (f == null || f.result) {
                return;
            }
            String instr = f.instr.toString();
            // 바깥 필드가 지시문 단계면 이 필드도 숨김
            boolean outerHidden = false;
            boolean first = true;
            for (FieldState o : st.fields) {
                if (first) {
                    first = false;
                    continue;
                }
                if (!o.result || o.kind != null) {
                    outerHidden = true;
                }
            }
            f.result = true;
            f.kind = dynamicKind(instr);
            f.href = fieldHref(instr);
            if (f.kind != null && !outerHidden && !rp.vanish) {
                DocxModel.Field fd = new DocxModel.Field();
                fd.rp = rp;
                fd.kind = f.kind;
                fd.format = format(instr);
                fd.cached = "";
                f.field = fd;
                add(para, fd);
            }
        } else if ("end".equals(type)) {
            FieldState f = st.fields.poll();
            if (f == null) {
                return;
            }
            if (!f.result) {
                // 결과 없는 필드: 동적 필드면 지금 넣음
                String kind = dynamicKind(f.instr.toString());
                if (kind != null && !suppressed(st) && !rp.vanish) {
                    DocxModel.Field fd = new DocxModel.Field();
                    fd.rp = rp;
                    fd.kind = kind;
                    fd.format = format(f.instr.toString());
                    fd.cached = "";
                    add(para, fd);
                }
            }
        }
    }

    // ------------------------------------------------------------------ 표

    /** 표 (격자 열 너비, 표 스타일 조건부 서식, 셀 병합, 행 속성) */
    private DocxModel.Table table(Element tbl, Story st, int depth) throws IOException {
        count();
        DocxModel.Table t = new DocxModel.Table();
        if (depth > MAX_DEPTH) {
            warnOnce("너무 깊이 겹친 표·글상자는 생략함");
            return t;
        }
        Element tblPr = DocxXml.child(tbl, "w", "tblPr");
        DocxStyles.TableStyle ts = styles.tableStyle(DocxXml.val(tblPr, "tblStyle"));
        for (Element e : ts.tblPr) {
            t.tp.apply(e, styles);
        }
        t.tp.apply(tblPr, styles);
        // 표 모양 옵션
        Element look = DocxXml.child(tblPr, "w", "tblLook");
        int lookVal = 0x04A0;
        if (look != null) {
            String v = DocxXml.attr(look, "val");
            if (v != null) {
                try {
                    lookVal = Integer.parseInt(v.trim(), 16);
                } catch (NumberFormatException e) {
                    lookVal = 0x04A0;
                }
            }
            lookVal = flag(look, "firstRow", lookVal, 0x0020);
            lookVal = flag(look, "lastRow", lookVal, 0x0040);
            lookVal = flag(look, "firstColumn", lookVal, 0x0080);
            lookVal = flag(look, "lastColumn", lookVal, 0x0100);
            lookVal = flag(look, "noHBand", lookVal, 0x0200);
            lookVal = flag(look, "noVBand", lookVal, 0x0400);
        }
        // 격자
        List<Float> grid = new ArrayList<Float>();
        for (Element gc : DocxXml.children(DocxXml.child(tbl, "w", "tblGrid"), "w", "gridCol")) {
            grid.add(Math.max(0f, Math.min(1584f, DocxXml.twipsPt(DocxXml.attr(gc, "w"), 0))));
            if (grid.size() > 200) {
                break;
            }
        }
        // 행·셀 모으기 (sdt 등으로 감싼 행 포함)
        List<Element> trs = new ArrayList<Element>();
        rowsOf(tbl, trs, 0);
        List<List<Element>> tcs = new ArrayList<List<Element>>();
        int maxCols = grid.size();
        for (Element tr : trs) {
            List<Element> cells = new ArrayList<Element>();
            cellsOf(tr, cells, 0);
            tcs.add(cells);
            Element trPr = DocxXml.child(tr, "w", "trPr");
            int cols = DocxXml.integer(DocxXml.val(trPr, "gridBefore"), 0)
                    + DocxXml.integer(DocxXml.val(trPr, "gridAfter"), 0);
            for (Element tc : cells) {
                cols += Math.max(1, DocxXml.integer(DocxXml.val(DocxXml.child(tc, "w", "tcPr"), "gridSpan"), 1));
            }
            maxCols = Math.max(maxCols, Math.min(200, cols));
        }
        while (grid.size() < maxCols) {
            grid.add(Float.NaN);
        }
        t.grid = new float[grid.size()];
        for (int i = 0; i < grid.size(); i++) {
            t.grid[i] = grid.get(i);
        }
        int nRows = trs.size();
        int nCols = Math.max(1, t.grid.length);
        boolean firstRow = (lookVal & 0x0020) != 0;
        boolean lastRow = (lookVal & 0x0040) != 0;
        boolean firstCol = (lookVal & 0x0080) != 0;
        boolean lastCol = (lookVal & 0x0100) != 0;
        boolean hBand = (lookVal & 0x0200) == 0;
        boolean vBand = (lookVal & 0x0400) == 0;

        for (int ri = 0; ri < nRows; ri++) {
            Element tr = trs.get(ri);
            DocxModel.Row row = new DocxModel.Row();
            Element trPr = DocxXml.child(tr, "w", "trPr");
            for (Element e : ts.trPr) {
                rowProps(row, e);
            }
            rowProps(row, trPr);
            int col = row.gridBefore;
            for (Element tc : tcs.get(ri)) {
                count();
                Element tcPr = DocxXml.child(tc, "w", "tcPr");
                DocxModel.Cell cell = new DocxModel.Cell();
                cell.col = col;
                cell.span = Math.max(1, Math.min(nCols, DocxXml.integer(DocxXml.val(tcPr, "gridSpan"), 1)));
                Element vm = DocxXml.child(tcPr, "w", "vMerge");
                if (vm != null) {
                    String v = DocxXml.attr(vm, "val");
                    cell.vMerge = "restart".equals(v) ? 1 : 2;
                }
                if ("continue".equals(DocxXml.val(tcPr, "hMerge"))) {
                    // 옛 가로 병합: 앞 셀에 합침
                    if (!row.cells.isEmpty()) {
                        row.cells.get(row.cells.size() - 1).span += cell.span;
                    }
                    col += cell.span;
                    continue;
                }
                boolean isFirstRow = ri == 0;
                boolean isLastRow = ri == nRows - 1;
                boolean isFirstCol = col == 0;
                boolean isLastCol = col + cell.span >= nCols;
                // 조건부 서식 종류 (적용 순서)
                List<String> conds = new ArrayList<String>();
                conds.add("wholeTable");
                if (vBand) {
                    int ci = col - (firstCol ? 1 : 0);
                    if (ci >= 0 && !(firstCol && isFirstCol) && !(lastCol && isLastCol)) {
                        conds.add((ci / t.tp.colBand) % 2 == 0 ? "band1Vert" : "band2Vert");
                    }
                }
                if (hBand) {
                    int rIdx = ri - (firstRow ? 1 : 0);
                    if (rIdx >= 0 && !(firstRow && isFirstRow) && !(lastRow && isLastRow) && !row.header) {
                        conds.add((rIdx / t.tp.rowBand) % 2 == 0 ? "band1Horz" : "band2Horz");
                    }
                }
                if (firstCol && isFirstCol) {
                    conds.add("firstCol");
                }
                if (lastCol && isLastCol) {
                    conds.add("lastCol");
                }
                if (firstRow && isFirstRow) {
                    conds.add("firstRow");
                }
                if (lastRow && isLastRow) {
                    conds.add("lastRow");
                }
                if (firstRow && isFirstRow && firstCol && isFirstCol) {
                    conds.add("nwCell");
                }
                if (firstRow && isFirstRow && lastCol && isLastCol) {
                    conds.add("neCell");
                }
                if (lastRow && isLastRow && firstCol && isFirstCol) {
                    conds.add("swCell");
                }
                if (lastRow && isLastRow && lastCol && isLastCol) {
                    conds.add("seCell");
                }
                DocxStyles.TableText text = new DocxStyles.TableText();
                text.pPr.addAll(ts.pPr);
                text.rPr.addAll(ts.rPr);
                DocxProps.CellProps cp = cell.cp;
                // 표 수준 테두리·음영
                cp.top = isFirstRow ? t.tp.top : t.tp.insideH;
                cp.bottom = isLastRow ? t.tp.bottom : t.tp.insideH;
                cp.left = isFirstCol ? t.tp.left : t.tp.insideV;
                cp.right = isLastCol ? t.tp.right : t.tp.insideV;
                cp.shading = t.tp.shading;
                for (Element e : ts.tcPr) {
                    cp.apply(e, styles);
                }
                for (String c : conds) {
                    List<Element> list = ts.conditional.get(c);
                    if (list == null) {
                        continue;
                    }
                    for (Element cond : list) {
                        Element cpPr = DocxXml.child(cond, "w", "pPr");
                        Element crPr = DocxXml.child(cond, "w", "rPr");
                        if (cpPr != null) {
                            text.pPr.add(cpPr);
                        }
                        if (crPr != null) {
                            text.rPr.add(crPr);
                        }
                        conditionalCell(cp, DocxXml.child(cond, "w", "tcPr"), c, isFirstRow, isLastRow,
                                isFirstCol, isLastCol);
                    }
                }
                cp.apply(tcPr, styles);
                cell.blocks.addAll(blocks(tc, st, text, depth));
                if (cell.blocks.isEmpty()) {
                    DocxModel.Para empty = new DocxModel.Para();
                    empty.pp = styles.paragraph(null, text);
                    empty.mark = styles.paragraphRun(empty.pp.styleId, text);
                    styles.finishFonts(empty.mark);
                    cell.blocks.add(empty);
                }
                row.cells.add(cell);
                col += cell.span;
            }
            t.rows.add(row);
        }
        // 세로 병합 길이
        for (int ri = 0; ri < t.rows.size(); ri++) {
            for (DocxModel.Cell c : t.rows.get(ri).cells) {
                if (c.vMerge != 1) {
                    continue;
                }
                int span = 1;
                for (int rj = ri + 1; rj < t.rows.size(); rj++) {
                    DocxModel.Cell below = cellAt(t.rows.get(rj), c.col);
                    if (below == null || below.vMerge != 2) {
                        break;
                    }
                    span++;
                }
                c.rowSpan = span;
            }
        }
        // 이어지는 셀인데 위에 시작 셀이 없으면 보통 셀로
        for (int ri = 0; ri < t.rows.size(); ri++) {
            for (DocxModel.Cell c : t.rows.get(ri).cells) {
                if (c.vMerge == 2) {
                    DocxModel.Cell above = ri == 0 ? null : cellAt(t.rows.get(ri - 1), c.col);
                    if (above == null || above.vMerge == 0) {
                        c.vMerge = 0;
                    }
                }
            }
        }
        return t;
    }

    static DocxModel.Cell cellAt(DocxModel.Row row, int col) {
        for (DocxModel.Cell c : row.cells) {
            if (c.col == col) {
                return c;
            }
        }
        return null;
    }

    private static int flag(Element look, String name, int val, int bit) {
        String v = DocxXml.attr(look, name);
        if (v == null) {
            return val;
        }
        boolean on = v.equals("1") || v.equalsIgnoreCase("true") || v.equalsIgnoreCase("on");
        return on ? val | bit : val & ~bit;
    }

    /** w:trPr: 행 높이·규칙, 머리글 행 반복, 쪽 나눔 금지, 앞뒤 빈 격자 열 */
    private static void rowProps(DocxModel.Row row, Element trPr) {
        if (trPr == null) {
            return;
        }
        Element h = DocxXml.child(trPr, "w", "trHeight");
        if (h != null) {
            row.height = Math.max(0, Math.min(1584, DocxXml.twipsPt(DocxXml.attr(h, "val"), 0)));
            row.exact = "exact".equals(DocxXml.attr(h, "hRule"));
            if ("auto".equals(DocxXml.attr(h, "hRule"))) {
                row.height = 0;
            }
        }
        if (DocxXml.child(trPr, "w", "tblHeader") != null) {
            row.header = DocxXml.onOff(trPr, "tblHeader");
        }
        if (DocxXml.child(trPr, "w", "cantSplit") != null) {
            row.cantSplit = DocxXml.onOff(trPr, "cantSplit");
        }
        String gb = DocxXml.val(trPr, "gridBefore");
        if (gb != null) {
            row.gridBefore = Math.max(0, Math.min(200, DocxXml.integer(gb, 0)));
        }
        String ga = DocxXml.val(trPr, "gridAfter");
        if (ga != null) {
            row.gridAfter = Math.max(0, Math.min(200, DocxXml.integer(ga, 0)));
        }
    }

    /** 조건부 서식의 셀 속성: 테두리는 영역(행·열) 기준으로 바깥/안쪽을 나눠 적용 */
    private void conditionalCell(DocxProps.CellProps cp, Element tcPr, String cond, boolean fr, boolean lr,
            boolean fc, boolean lc) {
        if (tcPr == null) {
            return;
        }
        DocxProps.Border t0 = cp.top;
        DocxProps.Border b0 = cp.bottom;
        DocxProps.Border l0 = cp.left;
        DocxProps.Border r0 = cp.right;
        cp.apply(tcPr, styles);
        cp.top = t0;
        cp.bottom = b0;
        cp.left = l0;
        cp.right = r0;
        Element bd = DocxXml.child(tcPr, "w", "tcBorders");
        if (bd == null) {
            return;
        }
        DocxProps.Border top = DocxProps.Border.parse(DocxXml.child(bd, "w", "top"), styles);
        DocxProps.Border bottom = DocxProps.Border.parse(DocxXml.child(bd, "w", "bottom"), styles);
        DocxProps.Border left = DocxProps.Border.parse(first(bd, "left", "start"), styles);
        DocxProps.Border right = DocxProps.Border.parse(first(bd, "right", "end"), styles);
        DocxProps.Border ih = DocxProps.Border.parse(DocxXml.child(bd, "w", "insideH"), styles);
        DocxProps.Border iv = DocxProps.Border.parse(DocxXml.child(bd, "w", "insideV"), styles);
        boolean rowRegion = cond.equals("firstRow") || cond.equals("lastRow") || cond.endsWith("Horz");
        boolean colRegion = cond.equals("firstCol") || cond.equals("lastCol") || cond.endsWith("Vert");
        boolean corner = cond.endsWith("Cell");
        DocxProps.Border nt;
        DocxProps.Border nb;
        DocxProps.Border nl;
        DocxProps.Border nr;
        if (corner || rowRegion) {
            nt = top;
            nb = bottom;
        } else {
            nt = fr ? top : ih;
            nb = lr ? bottom : ih;
        }
        if (corner || colRegion) {
            nl = left;
            nr = right;
        } else {
            nl = fc ? left : iv;
            nr = lc ? right : iv;
        }
        if (nt != null) {
            cp.top = nt;
        }
        if (nb != null) {
            cp.bottom = nb;
        }
        if (nl != null) {
            cp.left = nl;
        }
        if (nr != null) {
            cp.right = nr;
        }
    }

    private static Element first(Element e, String a, String b) {
        Element x = DocxXml.child(e, "w", a);
        return x != null ? x : DocxXml.child(e, "w", b);
    }

    /** 표의 행들 (내용 컨트롤 등에 싸인 행 포함) */
    public static void rowsOf(Element e, List<Element> out, int depth) {
        if (depth > 4) {
            return;
        }
        for (Element c : DocxXml.children(e)) {
            if (DocxXml.is(c, "w", "tr")) {
                out.add(c);
            } else if (DocxXml.is(c, "w", "sdt")) {
                rowsOf(DocxXml.child(c, "w", "sdtContent"), out, depth + 1);
            } else if (DocxXml.is(c, "w", "customXml") || DocxXml.is(c, "w", "ins")) {
                rowsOf(c, out, depth + 1);
            }
        }
    }

    /** 행의 셀들 (내용 컨트롤 등에 싸인 셀 포함) */
    public static void cellsOf(Element e, List<Element> out, int depth) {
        if (depth > 4) {
            return;
        }
        for (Element c : DocxXml.children(e)) {
            if (DocxXml.is(c, "w", "tc")) {
                out.add(c);
            } else if (DocxXml.is(c, "w", "sdt")) {
                cellsOf(DocxXml.child(c, "w", "sdtContent"), out, depth + 1);
            } else if (DocxXml.is(c, "w", "customXml")) {
                cellsOf(c, out, depth + 1);
            }
        }
    }

    // ------------------------------------------------------------------ 그림 (DrawingML)

    /** w:drawing: 줄 안(inline) 또는 떠 있는(anchor) 개체 */
    private void drawingElement(Element drawing, DocxModel.Para para, DocxProps.RunProps rp, Story st, int depth)
            throws IOException {
        for (Element c : DocxXml.children(drawing)) {
            boolean anchor = DocxXml.is(c, "wp", "anchor");
            if (!anchor && !DocxXml.is(c, "wp", "inline")) {
                continue;
            }
            Element docPr = DocxXml.child(c, "wp", "docPr");
            String hidden = docPr == null ? null : docPr.getAttribute("hidden");
            if ("1".equals(hidden) || "true".equals(hidden)) {
                continue;
            }
            Element ext = DocxXml.child(c, "wp", "extent");
            float w = DocxXml.emuPt(ext == null ? null : ext.getAttribute("cx"), 0);
            float h = DocxXml.emuPt(ext == null ? null : ext.getAttribute("cy"), 0);
            if (!(w > 0) && !(h > 0)) {
                continue;
            }
            w = clamp(w, 0, 5000);
            h = clamp(h, 0, 5000);
            Element gd = DocxXml.path(c, "a:graphic", "a:graphicData");
            DocxModel.Drawing d = graphic(gd, w, h, st, depth);
            if (d == null) {
                continue;
            }
            d.name = docPr == null ? null : docPr.getAttribute("descr");
            if (anchor) {
                anchorProps(d, c);
                DocxModel.AnchorObj a = new DocxModel.AnchorObj();
                a.rp = rp;
                a.d = d;
                add(para, a);
            } else {
                DocxModel.InlineObj o = new DocxModel.InlineObj();
                o.rp = rp;
                o.d = d;
                add(para, o);
            }
        }
    }

    /** a:graphicData → 그림, 도형, 그룹, 차트 */
    private DocxModel.Drawing graphic(Element gd, float w, float h, Story st, int depth) throws IOException {
        if (gd == null) {
            return null;
        }
        for (Element g : DocxXml.children(gd)) {
            String p = DocxXml.px(g);
            String n = DocxXml.name(g);
            DocxModel.Drawing d = null;
            if (p.equals("pic") && n.equals("pic")) {
                d = picture(g, st);
            } else if (p.equals("wps") && n.equals("wsp")) {
                d = shape(g, st, depth);
            } else if ((p.equals("wpg") && n.equals("wgp")) || (p.equals("wpc") && n.equals("wpc"))
                    || (p.equals("lc") && n.equals("lockedCanvas"))) {
                d = group(g, w, h, st, depth, true);
            } else if (p.equals("c") && n.equals("chart")) {
                if (options.isRenderCharts()) {
                    PackagePart cp = byId(st.part, DocxXml.attr(g, "r", "id"));
                    if (cp != null) {
                        d = new DocxModel.Drawing();
                        d.chart = cp;
                    }
                } else {
                    warnOnce("차트는 설정에 따라 생략함");
                }
            } else if (p.equals("dgm")) {
                warnOnce("SmartArt 는 생략함");
            } else if (p.equals("mc") && n.equals("AlternateContent")) {
                Element ch = choose(g);
                if (ch != null) {
                    d = graphic(ch, w, h, st, depth);
                }
            }
            if (d != null) {
                d.w = w;
                d.h = h;
                return d;
            }
        }
        return null;
    }

    /** 떠 있는 개체 배치 속성 (글 뒤, 텍스트 배치, 위치 기준·맞춤·간격, z 순서) */
    private void anchorProps(DocxModel.Drawing d, Element a) {
        d.behind = "1".equals(a.getAttribute("behindDoc")) || "true".equals(a.getAttribute("behindDoc"));
        d.distT = DocxXml.emuPt(a.getAttribute("distT"), 0);
        d.distB = DocxXml.emuPt(a.getAttribute("distB"), 0);
        d.distL = DocxXml.emuPt(a.getAttribute("distL"), 0);
        d.distR = DocxXml.emuPt(a.getAttribute("distR"), 0);
        d.z = DocxXml.longValue(a.getAttribute("relativeHeight"), 0);
        String lic = a.getAttribute("layoutInCell");
        d.inCell = !("0".equals(lic) || "false".equals(lic));
        boolean simple = "1".equals(a.getAttribute("simplePos")) || "true".equals(a.getAttribute("simplePos"));
        if (simple) {
            Element sp = DocxXml.child(a, "wp", "simplePos");
            d.hRel = "page";
            d.vRel = "page";
            d.hOff = DocxXml.emuPt(sp == null ? null : sp.getAttribute("x"), 0);
            d.vOff = DocxXml.emuPt(sp == null ? null : sp.getAttribute("y"), 0);
        } else {
            Element ph = DocxXml.child(a, "wp", "positionH");
            if (ph != null) {
                d.hRel = ph.getAttribute("relativeFrom");
                Element al = DocxXml.child(ph, "wp", "align");
                Element off = DocxXml.child(ph, "wp", "posOffset");
                if (al != null) {
                    d.hAlign = al.getTextContent().trim();
                } else if (off != null) {
                    d.hOff = clamp(DocxXml.emuPt(off.getTextContent(), 0), -5000, 5000);
                }
            }
            Element pv = DocxXml.child(a, "wp", "positionV");
            if (pv != null) {
                d.vRel = pv.getAttribute("relativeFrom");
                Element al = DocxXml.child(pv, "wp", "align");
                Element off = DocxXml.child(pv, "wp", "posOffset");
                if (al != null) {
                    d.vAlign = al.getTextContent().trim();
                } else if (off != null) {
                    d.vOff = clamp(DocxXml.emuPt(off.getTextContent(), 0), -5000, 5000);
                }
            }
        }
        for (Element c : DocxXml.children(a)) {
            if (!"wp".equals(DocxXml.px(c))) {
                continue;
            }
            switch (DocxXml.name(c)) {
                case "wrapNone":
                    d.wrap = "none";
                    break;
                case "wrapSquare":
                case "wrapTight":
                case "wrapThrough":
                    d.wrap = "square";
                    String wt = c.getAttribute("wrapText");
                    d.wrapText = wt == null || wt.isEmpty() ? "bothSides" : wt;
                    break;
                case "wrapTopAndBottom":
                    d.wrap = "topAndBottom";
                    break;
                default:
                    break;
            }
        }
    }

    /** 그림 개체 (blip 관계 → 그림 데이터, 자르기·회전) */
    private DocxModel.Drawing picture(Element pic, Story st) throws IOException {
        Element blipFill = DocxXml.child(pic, "pic", "blipFill");
        Element blip = DocxXml.child(blipFill, "a", "blip");
        DocxModel.Drawing d = new DocxModel.Drawing();
        Element spPr = DocxXml.child(pic, "pic", "spPr");
        xfrm(d, DocxXml.child(spPr, "a", "xfrm"));
        DocxModel.Image img = blip == null ? null : image(st.part, DocxXml.attr(blip, "r", "embed"));
        if (img != null) {
            Element src = DocxXml.child(blipFill, "a", "srcRect");
            if (src != null) {
                DocxModel.Image c = new DocxModel.Image();
                c.data = img.data;
                c.kind = img.kind;
                c.pw = img.pw;
                c.ph = img.ph;
                c.cropL = pct(src.getAttribute("l"));
                c.cropT = pct(src.getAttribute("t"));
                c.cropR = pct(src.getAttribute("r"));
                c.cropB = pct(src.getAttribute("b"));
                img = c;
            }
            d.image = img;
        }
        // 그림 테두리
        if (spPr != null) {
            String xml = dmlXml(spPr);
            Object[] ln = Dml.line(xml, dml);
            if (ln[0] instanceof Color && ln[0] != Dml.NONE) {
                DocxModel.Shape s = new DocxModel.Shape();
                s.line = (Color) ln[0];
                s.lineW = ln[1] == null ? 0.75f : (Float) ln[1];
                s.fill = null;
                d.shape = s;
            }
        }
        return d.image == null && d.shape == null ? null : d;
    }

    private static float pct(String v) {
        if (v == null || v.isEmpty()) {
            return 0;
        }
        return Math.max(-1f, Math.min(1f, DocxXml.integer(v, 0) / 100000f));
    }

    private static void xfrm(DocxModel.Drawing d, Element xfrm) {
        if (xfrm == null) {
            return;
        }
        d.rot = DocxXml.integer(xfrm.getAttribute("rot"), 0) / 60000f;
        d.flipH = "1".equals(xfrm.getAttribute("flipH"));
        d.flipV = "1".equals(xfrm.getAttribute("flipV"));
    }

    /** Word 도형 wps:wsp (모양, 채우기, 선, 글상자 내용) */
    private DocxModel.Drawing shape(Element wsp, Story st, int depth) throws IOException {
        DocxModel.Drawing d = new DocxModel.Drawing();
        DocxModel.Shape s = new DocxModel.Shape();
        d.shape = s;
        Element spPr = DocxXml.child(wsp, "wps", "spPr");
        xfrm(d, DocxXml.child(spPr, "a", "xfrm"));
        Element geom = DocxXml.child(spPr, "a", "prstGeom");
        if (geom != null) {
            s.geom = geom.getAttribute("prst");
            List<Element> gds = DocxXml.children(DocxXml.child(geom, "a", "avLst"), "a", "gd");
            if (!gds.isEmpty()) {
                s.adj = new float[gds.size()];
                for (int i = 0; i < gds.size(); i++) {
                    String f = gds.get(i).getAttribute("fmla");
                    s.adj[i] = f != null && f.startsWith("val ") ? DocxXml.integer(f.substring(4), 0) : Float.NaN;
                }
            }
        } else if (DocxXml.child(spPr, "a", "custGeom") != null) {
            s.geom = "rect";
        }
        String xml = spPr == null ? null : dmlXml(spPr);
        Element style = DocxXml.child(wsp, "wps", "style");
        Color fill = Dml.fill(xml, dml);
        if (fill == null && style != null) {
            Element fr = DocxXml.child(style, "a", "fillRef");
            if (fr != null && DocxXml.integer(fr.getAttribute("idx"), 0) > 0) {
                fill = Dml.color(dmlXml(fr), dml);
            }
        }
        s.fill = fill == Dml.NONE ? null : fill;
        Object[] ln = Dml.line(xml, dml);
        Color line = (Color) ln[0];
        if (line == null && style != null) {
            Element lr = DocxXml.child(style, "a", "lnRef");
            if (lr != null && DocxXml.integer(lr.getAttribute("idx"), 0) > 0) {
                line = Dml.color(dmlXml(lr), dml);
            }
        }
        s.line = line == Dml.NONE ? null : line;
        if (ln[1] != null) {
            s.lineW = Math.max(0.25f, Math.min(20f, (Float) ln[1]));
        }
        Element lnEl = DocxXml.child(spPr, "a", "ln");
        Element dash = DocxXml.child(lnEl, "a", "prstDash");
        if (dash != null && !"solid".equals(dash.getAttribute("val"))) {
            s.dash = dash.getAttribute("val");
        }
        Element he = DocxXml.child(lnEl, "a", "headEnd");
        Element te = DocxXml.child(lnEl, "a", "tailEnd");
        s.headEnd = he != null && he.hasAttribute("type") && !"none".equals(he.getAttribute("type"));
        s.tailEnd = te != null && te.hasAttribute("type") && !"none".equals(te.getAttribute("type"));
        if (s.headEnd) {
            s.headType = he.getAttribute("type");
            s.headW = endSize(he.getAttribute("w"));
            s.headLen = endSize(he.getAttribute("len"));
        }
        if (s.tailEnd) {
            s.tailType = te.getAttribute("type");
            s.tailW = endSize(te.getAttribute("w"));
            s.tailLen = endSize(te.getAttribute("len"));
        }
        Element body = DocxXml.child(wsp, "wps", "bodyPr");
        if (body != null) {
            s.insL = DocxXml.emuPt(attrOr(body, "lIns"), 7.2f);
            s.insT = DocxXml.emuPt(attrOr(body, "tIns"), 3.6f);
            s.insR = DocxXml.emuPt(attrOr(body, "rIns"), 7.2f);
            s.insB = DocxXml.emuPt(attrOr(body, "bIns"), 3.6f);
            String an = body.getAttribute("anchor");
            if (an != null && !an.isEmpty()) {
                s.anchor = an;
            }
            s.autoFit = DocxXml.child(body, "a", "spAutoFit") != null;
            String vert = body.getAttribute("vert");
            if (vert != null && !vert.isEmpty() && !"horz".equals(vert)) {
                warnOnce("세로 쓰기 글상자는 가로로 표시함");
            }
        }
        Element txbx = DocxXml.path(wsp, "wps:txbx", "w:txbxContent");
        if (txbx != null) {
            s.text = blocks(txbx, st, null, depth + 1);
        }
        return d;
    }

    /** 선 끝 크기 배수 (Word 측정: sm 2, med 3, lg 5) */
    private static float endSize(String v) {
        return "sm".equals(v) ? 2 : "lg".equals(v) ? 5 : 3;
    }

    private static String attrOr(Element e, String name) {
        String v = e.getAttribute(name);
        return v == null || v.isEmpty() ? null : v;
    }

    /** 그룹 wpg:wgp (자식 좌표를 그룹 좌표계에서 pt로 환산) */
    private DocxModel.Drawing group(Element g, float w, float h, Story st, int depth, boolean top)
            throws IOException {
        if (depth > MAX_DEPTH) {
            return null;
        }
        DocxModel.Drawing d = new DocxModel.Drawing();
        d.children = new ArrayList<DocxModel.Drawing>();
        Element gp = DocxXml.child(g, "wpg", "grpSpPr");
        Element xfrm = DocxXml.child(gp, "a", "xfrm");
        float chX = 0;
        float chY = 0;
        float chW = w;
        float chH = h;
        if (xfrm != null) {
            Element chOff = DocxXml.child(xfrm, "a", "chOff");
            Element chExt = DocxXml.child(xfrm, "a", "chExt");
            if (chOff != null && chExt != null) {
                chX = DocxXml.emuPt(chOff.getAttribute("x"), 0);
                chY = DocxXml.emuPt(chOff.getAttribute("y"), 0);
                chW = DocxXml.emuPt(chExt.getAttribute("cx"), w);
                chH = DocxXml.emuPt(chExt.getAttribute("cy"), h);
            }
        }
        float sx = chW > 0 ? w / chW : 1;
        float sy = chH > 0 ? h / chH : 1;
        int n = 0;
        for (Element c : DocxXml.children(g)) {
            String p = DocxXml.px(c);
            String nm = DocxXml.name(c);
            DocxModel.Drawing child = null;
            Element cx = null;
            if (nm.equals("wsp")) {
                child = shape(c, st, depth + 1);
                cx = DocxXml.path(c, "wps:spPr", "a:xfrm");
            } else if (p.equals("pic") && nm.equals("pic")) {
                child = picture(c, st);
                cx = DocxXml.path(c, "pic:spPr", "a:xfrm");
            } else if (nm.equals("grpSp")) {
                cx = DocxXml.path(c, "wpg:grpSpPr", "a:xfrm");
                float[] r = rect(cx);
                if (r != null) {
                    child = group(c, r[2] * sx, r[3] * sy, st, depth + 1, false);
                }
            } else if (p.equals("mc") && nm.equals("AlternateContent")) {
                warnOnce("일부 그룹 도형 요소는 생략함");
            }
            float[] r = rect(cx);
            if (child == null || r == null) {
                continue;
            }
            child.x = (r[0] - chX) * sx;
            child.y = (r[1] - chY) * sy;
            child.w = r[2] * sx;
            child.h = r[3] * sy;
            d.children.add(child);
            if (++n > 2000) {
                warnOnce("그룹 도형이 너무 많아 일부를 생략함");
                break;
            }
        }
        return d.children.isEmpty() ? null : d;
    }

    /** a:xfrm → {x, y, 폭, 높이} (EMU) */
    private static float[] rect(Element xfrm) {
        if (xfrm == null) {
            return null;
        }
        Element off = DocxXml.child(xfrm, "a", "off");
        Element ext = DocxXml.child(xfrm, "a", "ext");
        if (off == null || ext == null) {
            return null;
        }
        return new float[] {DocxXml.emuPt(off.getAttribute("x"), 0), DocxXml.emuPt(off.getAttribute("y"), 0),
            DocxXml.emuPt(ext.getAttribute("cx"), 0), DocxXml.emuPt(ext.getAttribute("cy"), 0)};
    }

    /** DrawingML 요소 → 'a:' 접두어로 통일한 XML 글 (Dml 도우미용) */
    static String dmlXml(Element e) {
        StringBuilder sb = new StringBuilder();
        dmlXml(e, sb, 0);
        return sb.toString();
    }

    /** 요소를 XML 문자열로 (깊이 30, 20만 자 제한) */
    private static void dmlXml(Element e, StringBuilder sb, int depth) {
        if (depth > 30 || sb.length() > 200000) {
            return;
        }
        String p = DocxXml.px(e);
        String q = (p.isEmpty() || p.equals("?") ? "" : p + ":") + DocxXml.name(e);
        sb.append('<').append(q);
        org.w3c.dom.NamedNodeMap m = e.getAttributes();
        for (int i = 0; i < m.getLength(); i++) {
            Node a = m.item(i);
            String an = a.getLocalName() == null ? a.getNodeName() : a.getLocalName();
            if (a.getNodeName().startsWith("xmlns")) {
                continue;
            }
            sb.append(' ').append(an).append("=\"");
            Html.attr(sb, a.getNodeValue());
            sb.append('"');
        }
        List<Element> ch = DocxXml.children(e);
        if (ch.isEmpty()) {
            sb.append("/>");
            return;
        }
        sb.append('>');
        for (Element c : ch) {
            dmlXml(c, sb, depth + 1);
        }
        sb.append("</").append(q).append('>');
    }

    // ------------------------------------------------------------------ 그림 (VML)

    /** 옛 VML 개체 w:pict (그림·사각형·글상자 일부만) */
    private void vml(Element pict, DocxModel.Para para, DocxProps.RunProps rp, Story st, int depth)
            throws IOException {
        for (Element c : DocxXml.children(pict)) {
            if (!"v".equals(DocxXml.px(c))) {
                if (DocxXml.is(c, "w", "control")) {
                    warnOnce("ActiveX 컨트롤은 생략함");
                }
                continue;
            }
            String n = DocxXml.name(c);
            if (n.equals("shapetype")) {
                continue;
            }
            if (n.equals("group")) {
                warnOnce("VML 그룹 도형은 생략함");
                continue;
            }
            DocxModel.Drawing d = vmlShape(c, st, depth);
            if (d == null) {
                continue;
            }
            Map<String, String> css = DocxXml.css(c.getAttribute("style"));
            if ("hidden".equals(css.get("visibility"))) {
                continue;
            }
            boolean absolute = "absolute".equals(css.get("position"));
            if (absolute) {
                vmlAnchor(d, c, css);
                DocxModel.AnchorObj a = new DocxModel.AnchorObj();
                a.rp = rp;
                a.d = d;
                add(para, a);
            } else {
                DocxModel.InlineObj o = new DocxModel.InlineObj();
                o.rp = rp;
                o.d = d;
                add(para, o);
            }
        }
    }

    /** VML 도형 하나 (CSS style 속성으로 크기·위치) */
    private DocxModel.Drawing vmlShape(Element v, Story st, int depth) throws IOException {
        Map<String, String> css = DocxXml.css(v.getAttribute("style"));
        float w = clamp(DocxXml.cssLength(css.get("width"), 0), 0, 5000);
        float h = clamp(DocxXml.cssLength(css.get("height"), 0), 0, 5000);
        String n = DocxXml.name(v);
        if (n.equals("line")) {
            warnOnce("VML 선은 생략함");
            return null;
        }
        if (w <= 0 && h <= 0) {
            return null;
        }
        DocxModel.Drawing d = new DocxModel.Drawing();
        d.w = w;
        d.h = h;
        Element id = DocxXml.child(v, "v", "imagedata");
        if (id != null) {
            String rid = DocxXml.attr(id, "r", "id");
            if (rid == null) {
                rid = DocxXml.attr(id, "r", "pict");
            }
            d.image = image(st.part, rid);
        }
        boolean filled = !"f".equals(v.getAttribute("filled")) && !"false".equals(v.getAttribute("filled"));
        boolean stroked = !"f".equals(v.getAttribute("stroked")) && !"false".equals(v.getAttribute("stroked"));
        Element tb = DocxXml.child(v, "v", "textbox");
        Element content = DocxXml.child(tb, "w", "txbxContent");
        if (d.image == null || content != null) {
            DocxModel.Shape s = new DocxModel.Shape();
            s.geom = n.equals("oval") ? "ellipse" : n.equals("roundrect") ? "roundRect" : "rect";
            if (d.image == null) {
                String fc = v.getAttribute("fillcolor");
                s.fill = filled ? (fc == null || fc.isEmpty() ? Color.WHITE : vmlColor(fc, Color.WHITE)) : null;
                String sc = v.getAttribute("strokecolor");
                s.line = stroked ? (sc == null || sc.isEmpty() ? Color.BLACK : vmlColor(sc, Color.BLACK)) : null;
                String sw = v.getAttribute("strokeweight");
                if (sw != null && !sw.isEmpty()) {
                    s.lineW = clamp(DocxXml.cssLength(sw.matches("[0-9.]+") ? sw + "pt" : sw, 0.75f), 0.25f, 20f);
                }
            }
            if (content != null) {
                s.text = blocks(content, st, null, depth + 1);
                String inset = tb.getAttribute("inset");
                if (inset != null && !inset.isEmpty()) {
                    String[] parts = inset.split(",");
                    float[] ins = {7.2f, 3.6f, 7.2f, 3.6f};
                    for (int i = 0; i < Math.min(4, parts.length); i++) {
                        if (!parts[i].trim().isEmpty()) {
                            ins[i] = DocxXml.cssLength(parts[i].trim(), ins[i]);
                        }
                    }
                    s.insL = ins[0];
                    s.insT = ins[1];
                    s.insR = ins[2];
                    s.insB = ins[3];
                }
            }
            d.shape = s;
        }
        if (d.image == null && d.shape == null) {
            return null;
        }
        return d;
    }

    /** VML 위치 (mso-position-* CSS) */
    private void vmlAnchor(DocxModel.Drawing d, Element v, Map<String, String> css) {
        String hr = css.get("mso-position-horizontal-relative");
        String vr = css.get("mso-position-vertical-relative");
        d.hRel = hr == null ? "column" : hr.equals("page") ? "page" : hr.equals("margin") ? "margin"
                : hr.equals("char") ? "character" : hr.equals("left-margin-area") ? "leftMargin"
                : hr.equals("right-margin-area") ? "rightMargin" : "column";
        d.vRel = vr == null ? "paragraph" : vr.equals("page") ? "page" : vr.equals("margin") ? "margin"
                : vr.equals("line") ? "line" : vr.equals("top-margin-area") ? "topMargin" : "paragraph";
        String ha = css.get("mso-position-horizontal");
        String va = css.get("mso-position-vertical");
        if (ha != null && !ha.equals("absolute")) {
            d.hAlign = ha;
        }
        if (va != null && !va.equals("absolute")) {
            d.vAlign = va;
        }
        d.hOff = DocxXml.cssLength(css.get("margin-left"), 0) + DocxXml.cssLength(css.get("left"), 0);
        d.vOff = DocxXml.cssLength(css.get("margin-top"), 0) + DocxXml.cssLength(css.get("top"), 0);
        int z = DocxXml.integer(css.get("z-index"), 0);
        d.z = z;
        d.behind = z < 0;
        Element wrap = null;
        for (Element c : DocxXml.children(v)) {
            if ("w10".equals(DocxXml.px(c)) && "wrap".equals(DocxXml.name(c))) {
                wrap = c;
            }
        }
        if (wrap == null) {
            d.wrap = "none";
        } else {
            String t = wrap.getAttribute("type");
            d.wrap = "topAndBottom".equals(t) ? "topAndBottom"
                    : "square".equals(t) || "tight".equals(t) || "through".equals(t) ? "square" : "none";
            String side = wrap.getAttribute("side");
            d.wrapText = side == null || side.isEmpty() || "both".equals(side) ? "bothSides" : side;
        }
        d.distL = DocxXml.cssLength(css.get("mso-wrap-distance-left"), 9);
        d.distR = DocxXml.cssLength(css.get("mso-wrap-distance-right"), 9);
        d.distT = DocxXml.cssLength(css.get("mso-wrap-distance-top"), 0);
        d.distB = DocxXml.cssLength(css.get("mso-wrap-distance-bottom"), 0);
    }

    /** VML 색 (#RGB·#RRGGBB, 색 이름, 공백 뒤 덧붙은 부분은 무시) */
    private static Color vmlColor(String s, Color def) {
        String t = s.trim();
        int sp = t.indexOf(' ');
        if (sp > 0) {
            t = t.substring(0, sp);
        }
        if (t.startsWith("#")) {
            String h = t.substring(1);
            if (h.length() == 3) {
                h = "" + h.charAt(0) + h.charAt(0) + h.charAt(1) + h.charAt(1) + h.charAt(2) + h.charAt(2);
            }
            Color c = DocxXml.hex(h);
            return c == null ? def : c;
        }
        switch (t.toLowerCase(Locale.ROOT)) {
            case "black":
                return Color.BLACK;
            case "white":
                return Color.WHITE;
            case "red":
                return Color.RED;
            case "green":
                return new Color(0x008000);
            case "blue":
                return Color.BLUE;
            case "yellow":
                return Color.YELLOW;
            case "gray":
            case "grey":
                return Color.GRAY;
            case "silver":
                return new Color(0xC0C0C0);
            case "navy":
                return new Color(0x000080);
            default:
                return def;
        }
    }

    // ------------------------------------------------------------------ 그림 자료

    /** 관계 ID → 그림 (같은 부분은 한 번만 읽음) */
    private DocxModel.Image image(PackagePart from, String relId) {
        PackagePart p = byId(from, relId);
        if (p == null) {
            return null;
        }
        String key = p.getPartName().getName();
        if (imageCache.containsKey(key)) {
            return imageCache.get(key);
        }
        DocxModel.Image img = null;
        try {
            img = loadImage(p);
        } catch (IOException | RuntimeException e) {
            warnOnce("그림을 읽을 수 없어 생략함");
        }
        imageCache.put(key, img);
        return img;
    }

    /** 그림 데이터 읽기: 개수·크기 제한, 지원 형식 확인, EMF/WMF 설정 (넘거나 못 읽으면 생략 + 경고) */
    private DocxModel.Image loadImage(PackagePart p) throws IOException {
        if (++imageCount > options.getMaxImages()) {
            warnOnce("그림 수가 제한(" + options.getMaxImages() + "개)을 넘어 나머지 그림은 생략함");
            return null;
        }
        byte[] data;
        try (InputStream in = p.getInputStream()) {
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            byte[] buf = new byte[65536];
            int n;
            while ((n = in.read(buf)) > 0) {
                out.write(buf, 0, n);
                if (out.size() > MAX_PART_BYTES) {
                    warnOnce("너무 큰 그림은 생략함");
                    return null;
                }
            }
            data = out.toByteArray();
        }
        String kind = SlideRenderer.kind(data);
        if (kind == null) {
            warnOnce("지원하지 않는 그림 형식은 생략함 (" + p.getContentType() + ")");
            return null;
        }
        DocxModel.Image img = new DocxModel.Image();
        img.data = data;
        img.kind = kind;
        if (kind.equals("emf") || kind.equals("wmf")) {
            if (!options.isRenderVectorImages()) {
                warnOnce("EMF/WMF 그림은 설정에 따라 생략함");
                return null;
            }
            return img;
        }
        int[] dim = SlideRenderer.dimensions(data);
        if (dim == null || dim[0] <= 0 || dim[1] <= 0) {
            warnOnce("그림을 읽을 수 없어 생략함");
            return null;
        }
        if ((long) dim[0] * dim[1] > options.getMaxImagePixels()) {
            warnOnce("그림 화소 수가 제한을 넘어 생략함 (" + dim[0] + "x" + dim[1] + ")");
            return null;
        }
        img.pw = dim[0];
        img.ph = dim[1];
        return img;
    }
}
