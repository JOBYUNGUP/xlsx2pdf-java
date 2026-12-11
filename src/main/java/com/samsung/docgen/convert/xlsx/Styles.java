package com.samsung.docgen.convert.xlsx;

import java.awt.Color;
import java.util.HashMap;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import org.apache.poi.ss.usermodel.BorderFormatting;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.PatternFormatting;
import org.apache.poi.xssf.model.StylesTable;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xssf.usermodel.extensions.XSSFCellBorder;
import org.apache.poi.xssf.usermodel.extensions.XSSFCellFill;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTBorder;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTBorderPr;
import com.samsung.docgen.render.pdf.Colors;

/**
 * 셀 서식(xf) → {@link CellLook} 변환기.
 * <p>엑셀의 셀 서식은 styles.xml에 번호로 저장되고 셀은 번호만 가리킵니다. 서식 번호마다 한 번만 해석해
 * 캐시하며({@link #base(XSSFCellStyle)}), 돌려준 객체는 여러 셀이 공유하므로 고칠 때는 반드시 복사합니다.
 * <p>조건부 서식·표 스타일이 쓰는 "차등 서식(dxf)"을 겹쳐 적용하는 메서드({@link #applyFill}, {@link #applyBorders})도 둡니다.
 */
final class Styles {

    /*
     * 그라데이션 채우기는 POI 경량 스키마에서 다루기 어려워 채우기 XML 문자열을 정규식으로 직접 읽음
     * (gradientFill 요소, stop 위치·색, 속성 목록).
     */
    private static final Pattern GRADIENT = Pattern.compile("gradientFill([^>]*)>(.*?)</[\\w:]*gradientFill", Pattern.DOTALL);
    private static final Pattern STOP = Pattern.compile("<[\\w:]*stop[^>]*position=\"([0-9.]+)\"[^>]*>\\s*<[\\w:]*color([^>]*)/?>",
            Pattern.DOTALL);
    private static final Pattern ATTR = Pattern.compile("(\\w+)=\"([^\"]*)\"");

    /** 서식 원본 통합 문서 */
    private final XSSFWorkbook wb;
    private final StylesTable styles;
    private final Colors colors;
    /** 셀 서식 번호 → 해석한 서식 (같은 서식을 쓰는 셀이 많으므로 한 번만 계산) */
    private final Map<Integer, CellLook> cache = new HashMap<Integer, CellLook>();

    /** @param colors 테마 색 해석기 (변환 1건이 공유) */
    Styles(XSSFWorkbook wb, Colors colors) {
        this.wb = wb;
        this.styles = wb.getStylesSource();
        this.colors = colors;
    }

    /** 색 해석기 */
    Colors colors() {
        return colors;
    }

    /** 공유 객체이므로 수정하려면 copy() */
    CellLook base(XSSFCellStyle s) {
        int idx = s == null ? 0 : s.getIndex();
        CellLook look = cache.get(idx);
        if (look == null) {
            look = build(s == null ? wb.getCellStyleAt(0) : s);
            cache.put(idx, look);
        }
        return look;
    }

    /** 셀 서식(xf) 하나 → 채우기·테두리·글꼴·맞춤·회전·들여쓰기를 모두 담은 서식 */
    private CellLook build(XSSFCellStyle s) {
        CellLook l = new CellLook();
        l.font = TextStyle.of(s.getFont(), colors);
        l.h = s.getAlignment();
        l.v = s.getVerticalAlignment();
        l.wrap = s.getWrapText();
        l.shrink = s.getShrinkToFit();
        l.indent = s.getIndention();
        l.rotation = s.getRotation();

        fill(l, s);

        // Excel은 셀 서식의 applyBorder 값과 관계없이 테두리를 표시하므로 테두리 표를 직접 읽음
        try {
            if (s.getCoreXf().isSetBorderId()) {
                XSSFCellBorder cb = styles.getBorderAt((int) s.getCoreXf().getBorderId());
                l.top = line(cb.getBorderStyle(XSSFCellBorder.BorderSide.TOP), cb.getBorderColor(XSSFCellBorder.BorderSide.TOP));
                l.bottom = line(cb.getBorderStyle(XSSFCellBorder.BorderSide.BOTTOM),
                        cb.getBorderColor(XSSFCellBorder.BorderSide.BOTTOM));
                l.left = line(cb.getBorderStyle(XSSFCellBorder.BorderSide.LEFT), cb.getBorderColor(XSSFCellBorder.BorderSide.LEFT));
                l.right = line(cb.getBorderStyle(XSSFCellBorder.BorderSide.RIGHT),
                        cb.getBorderColor(XSSFCellBorder.BorderSide.RIGHT));
                CTBorder b = cb.getCTBorder();
                if ((b.getDiagonalUp() || b.getDiagonalDown()) && b.isSetDiagonal()) {
                    CTBorderPr d = b.getDiagonal();
                    if (d.isSetStyle()) {
                        BorderStyle bs = BorderStyle.valueOf((short) (d.getStyle().intValue() - 1));
                        XSSFColor c = d.isSetColor() ? XSSFColor.from(d.getColor(), styles.getIndexedColors()) : null;
                        l.diagonal = line(bs, c);
                        l.diagonalUp = b.getDiagonalUp();
                        l.diagonalDown = b.getDiagonalDown();
                    }
                }
            }
        } catch (RuntimeException ignore) {
            // 대각선 정보 없음
        }
        return l;
    }

    /**
     * 채우기: 단색, 무늬(18종), 그라데이션(선형). 무늬는 POI의 채우기 종류와 앞·뒤 색으로,
     * 그라데이션은 채우기 XML을 직접 읽어 처음·끝 색과 각도만 사용 (가운데 정지점·경로형은 근사).
     */
    private void fill(CellLook l, XSSFCellStyle s) {
        // applyFill 값과 관계없이 채우기 표를 직접 읽음
        XSSFCellFill cf = null;
        try {
            cf = styles.getFillAt((int) s.getCoreXf().getFillId());
        } catch (RuntimeException ignore) {
            // 채우기 없음
        }
        FillPatternType p = FillPatternType.NO_FILL;
        XSSFColor fgc = null;
        XSSFColor bgc = null;
        if (cf != null) {
            try {
                if (cf.getPatternType() != null) {
                    p = FillPatternType.forInt(cf.getPatternType().intValue() - 1);
                }
            } catch (RuntimeException ignore) {
                // 알 수 없는 무늬
            }
            fgc = cf.getFillForegroundColor();
            bgc = cf.getFillBackgroundColor();
        }
        if (p == FillPatternType.SOLID_FOREGROUND) {
            l.fill = colors.rgb(fgc);
            if (l.fill == null && fgc != null && fgc.isAuto()) {
                l.fill = Color.BLACK;
            }
            if (l.fill == null && fgc == null) {
                l.fill = Color.BLACK;
            }
            return;
        }
        if (p != null && p != FillPatternType.NO_FILL) {
            Color fg = colors.rgb(fgc);
            Color bg = colors.rgb(bgc);
            l.pattern = p;
            l.patternColor = fg == null ? Color.BLACK : fg;
            l.fill = bg == null ? Color.WHITE : bg;
            return;
        }
        // 그라데이션 채우기 (XML에서 직접 읽음)
        try {
            int fillId = (int) s.getCoreXf().getFillId();
            XSSFCellFill f = styles.getFillAt(fillId);
            String xml = f.getCTFill().xmlText();
            Matcher m = GRADIENT.matcher(xml);
            if (m.find()) {
                double degree = 0;
                Matcher a = ATTR.matcher(m.group(1));
                while (a.find()) {
                    if (a.group(1).equals("degree")) {
                        degree = Double.parseDouble(a.group(2));
                    }
                }
                Matcher st = STOP.matcher(m.group(2));
                Color first = null;
                Color last = null;
                while (st.find()) {
                    Color c = colorFromAttrs(st.group(2));
                    if (first == null) {
                        first = c;
                    }
                    last = c;
                }
                if (first != null && last != null) {
                    l.fill = first;
                    l.gradientEnd = last;
                    l.gradientAngle = degree;
                }
            }
        } catch (RuntimeException ignore) {
            // 채우기 없음
        }
    }

    /** XML color 요소 속성 → 색 */
    Color colorFromAttrs(String attrs) {
        String rgb = null;
        Integer theme = null;
        double tint = 0;
        Integer indexed = null;
        Matcher a = ATTR.matcher(attrs);
        while (a.find()) {
            String k = a.group(1);
            String v = a.group(2);
            try {
                if (k.equals("rgb")) {
                    rgb = v;
                } else if (k.equals("theme")) {
                    theme = Integer.parseInt(v);
                } else if (k.equals("tint")) {
                    tint = Double.parseDouble(v);
                } else if (k.equals("indexed")) {
                    indexed = Integer.parseInt(v);
                }
            } catch (NumberFormatException ignore) {
                // 무시
            }
        }
        if (theme != null) {
            return colors.themeColor(theme, tint);
        }
        if (rgb != null) {
            Color c = Colors.parseHex(rgb);
            return c == null ? null : (tint == 0 ? c : Colors.tint(new byte[] {(byte) c.getRed(), (byte) c.getGreen(), (byte) c.getBlue()}, tint));
        }
        if (indexed != null) {
            XSSFColor x = new XSSFColor(new byte[] {0, 0, 0}, styles.getIndexedColors());
            x.setIndexed(indexed);
            return colors.rgb(x);
        }
        return null;
    }

    /** 테두리 모양 + POI 색 → 선 (없음이면 공유 상수 NONE) */
    CellLook.Line line(BorderStyle style, org.apache.poi.ss.usermodel.Color color) {
        if (style == null || style == BorderStyle.NONE) {
            return CellLook.NONE;
        }
        return new CellLook.Line(style, colors.rgb(color));
    }

    // ------------------------------------------------------------------ 차등 서식(dxf) 적용

    /** 조건부 서식·표 스타일의 채우기 */
    void applyFill(CellLook l, PatternFormatting pf) {
        if (pf == null) {
            return;
        }
        Color bg = colors.rgb(pf.getFillBackgroundColorColor());
        Color fg = colors.rgb(pf.getFillForegroundColorColor());
        short pattern = pf.getFillPattern();
        // dxf의 단색 채우기는 bgColor에 저장됨
        if (pattern <= 1) {
            Color c = bg != null ? bg : fg;
            if (c != null) {
                l.fill = c;
                l.pattern = FillPatternType.NO_FILL;
                l.gradientEnd = null;
            }
        } else {
            FillPatternType t = FillPatternType.forInt(pattern);
            l.pattern = t;
            l.patternColor = fg == null ? Color.BLACK : fg;
            l.fill = bg == null ? Color.WHITE : bg;
            l.gradientEnd = null;
        }
    }

    /**
     * 조건부 서식·표 스타일의 테두리 덮어쓰기.
     * 표 스타일은 "전체 표" 테두리를 바깥(top/left...)과 안쪽(horizontal/vertical) 선으로 나눠 정의하므로,
     * 셀이 표의 바깥쪽 끝에 있으면 바깥 선을, 아니면 안쪽 선을 씀.
     *
     * @param top        셀이 영역 맨 위인지 (true면 위쪽 바깥 선, 아니면 안쪽 가로선)
     * @param bottom     셀이 영역 맨 아래인지
     * @param left       셀이 영역 맨 왼쪽인지
     * @param right      셀이 영역 맨 오른쪽인지
     * @param onlyIfNone 셀에 이미 테두리가 있으면 바꾸지 않음 (표 스타일은 셀 서식보다 우선순위가 낮음)
     */
    void applyBorders(CellLook l, BorderFormatting bf, boolean top, boolean bottom, boolean left, boolean right,
            boolean onlyIfNone) {
        if (bf == null) {
            return;
        }
        try {
            CellLook.Line t = line(top ? bf.getBorderTop() : bf.getBorderHorizontal(),
                    top ? bf.getTopBorderColorColor() : bf.getHorizontalBorderColorColor());
            CellLook.Line b = line(bottom ? bf.getBorderBottom() : bf.getBorderHorizontal(),
                    bottom ? bf.getBottomBorderColorColor() : bf.getHorizontalBorderColorColor());
            CellLook.Line le = line(left ? bf.getBorderLeft() : bf.getBorderVertical(),
                    left ? bf.getLeftBorderColorColor() : bf.getVerticalBorderColorColor());
            CellLook.Line r = line(right ? bf.getBorderRight() : bf.getBorderVertical(),
                    right ? bf.getRightBorderColorColor() : bf.getVerticalBorderColorColor());
            if (t.visible() && (!onlyIfNone || !l.top.visible())) {
                l.top = t;
            }
            if (b.visible() && (!onlyIfNone || !l.bottom.visible())) {
                l.bottom = b;
            }
            if (le.visible() && (!onlyIfNone || !l.left.visible())) {
                l.left = le;
            }
            if (r.visible() && (!onlyIfNone || !l.right.visible())) {
                l.right = r;
            }
        } catch (RuntimeException ignore) {
            // 테두리 일부 미지정
        }
    }
}
