package com.samsung.docgen.convert.xlsx;

import java.awt.Color;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import javax.xml.namespace.QName;

import org.apache.poi.ss.formula.ConditionalFormattingEvaluator;
import org.apache.poi.ss.formula.EvaluationConditionalFormatRule;
import org.apache.poi.ss.usermodel.ColorScaleFormatting;
import org.apache.poi.ss.usermodel.ConditionType;
import org.apache.poi.ss.usermodel.ConditionalFormattingRule;
import org.apache.poi.ss.usermodel.ConditionalFormattingThreshold;
import org.apache.poi.ss.usermodel.ConditionalFormattingThreshold.RangeType;
import org.apache.poi.ss.usermodel.ExcelNumberFormat;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFDataBarFormatting;
import org.apache.poi.xssf.usermodel.XSSFIconMultiStateFormatting;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.xmlbeans.XmlCursor;
import com.samsung.docgen.render.pdf.Colors;
import com.samsung.docgen.core.ConversionReport;

/**
 * 조건부 서식: 셀 값/수식/상위 N/평균 등은 POI 평가기로 판정하고,
 * 색조·데이터 막대·아이콘 집합은 범위 값으로 직접 계산합니다 (Excel 2010 확장(x14) 정보 포함).
  * <p>두 종류로 나눠 처리합니다.
  * <ul>
  * <li>차등 서식(dxf) 규칙 (셀 값 비교, 수식, 상위/하위 N, 평균 초과, 중복 값, 텍스트 포함 …): 조건이 맞으면
  * 글꼴·채우기·테두리·표시 형식을 덮어씀. 판정은 POI ConditionalFormattingEvaluator에 맡김</li>
  * <li>값 크기에 따른 규칙 (색조, 데이터 막대, 아이콘 집합): 범위 안 숫자들의 최솟값·최댓값·백분위수를 미리 구해
  * 셀 값의 위치로 색·막대 길이·아이콘 번호를 계산</li>
  * </ul>
  * Excel 2010 이후 기능(막대 테두리·음수 색·축, 새 아이콘 집합, 사용자 지정 아이콘)은 시트의 extLst(x14) XML을
  * 직접 읽습니다. 평가기가 실패하면 dxf 규칙은 건너뛰고 경고만 남깁니다.
 */
final class CondFormats {

    /** 시트 XML 이름공간 (extLst 찾기용) */
    private static final String MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /** 색조/막대/아이콘 규칙 하나 (범위 값 통계 포함) */
    private static final class ScaleRule {
        ConditionType type;
        CellRangeAddress[] regions;
        double[] sorted;
        double min;
        double max;
        // 색조
        ColorScaleFormatting colorScale;
        // 막대
        XSSFDataBarFormatting bar;
        ExtBar ext;
        // 아이콘
        String iconSet;
        int iconCount;
        boolean reverse;
        boolean iconOnly;
        RangeType[] iconTypes;
        Double[] iconValues;
        boolean[] iconGte;
        String[] customIcons; // "세트:번호"
    }

    /** x14 데이터 막대 확장 정보 */
    private static final class ExtBar {
        float minLength = 0;
        float maxLength = 100;
        boolean gradient = true;
        boolean border;
        Color borderColor;
        Color negativeColor;
        Color axisColor;
        boolean axisNone;
    }

    private final XSSFSheet sheet;
    private final CellValues values;
    private final Styles styles;
    /** POI 조건부 서식 평가기 (만들 수 없으면 null) */
    private final ConditionalFormattingEvaluator evaluator;
    /** 색조·막대·아이콘 규칙 */
    private final List<ScaleRule> scales = new ArrayList<ScaleRule>();
    /** dxf 규칙이 걸린 범위 (이 밖의 셀은 평가기를 부르지 않아 빠름) */
    private final List<CellRangeAddress> dxfRegions = new ArrayList<CellRangeAddress>();
    private final ConversionReport report;
    /** 평가기가 한 번 실패하면 이후 호출하지 않음 (같은 오류 반복 방지) */
    private boolean evaluatorBroken;

    /** 시트의 조건부 서식 규칙을 읽고, 색조·막대·아이콘 규칙의 범위 통계를 미리 계산 */
    CondFormats(XSSFSheet sheet, CellValues values, Styles styles, ConversionReport report) {
        this.sheet = sheet;
        this.values = values;
        this.styles = styles;
        this.report = report;
        ConditionalFormattingEvaluator ev = null;
        List<EvaluationConditionalFormatRule> rules = new ArrayList<EvaluationConditionalFormatRule>();
        if (sheet.getSheetConditionalFormatting().getNumConditionalFormattings() > 0) {
            try {
                ev = new ConditionalFormattingEvaluator(sheet.getWorkbook(), values.evaluator());
                rules = ev.getFormatRulesForSheet(sheet);
            } catch (RuntimeException e) {
                report.warn("조건부 서식을 읽을 수 없음: " + sheet.getSheetName());
            }
        }
        this.evaluator = ev;

        Map<String, ExtBar> extBars = new HashMap<String, ExtBar>();
        List<ScaleRule> extIcons = new ArrayList<ScaleRule>();
        readExtensions(extBars, extIcons);

        for (EvaluationConditionalFormatRule r : rules) {
            ConditionType t = r.getType();
            ConditionalFormattingRule rule = r.getRule();
            if (t == ConditionType.COLOR_SCALE || t == ConditionType.DATA_BAR || t == ConditionType.ICON_SET) {
                ScaleRule s = new ScaleRule();
                s.type = t;
                s.regions = r.getRegions();
                if (t == ConditionType.COLOR_SCALE) {
                    s.colorScale = rule.getColorScaleFormatting();
                } else if (t == ConditionType.DATA_BAR) {
                    s.bar = (XSSFDataBarFormatting) rule.getDataBarFormatting();
                    s.ext = extBars.get(key(s.regions));
                } else {
                    XSSFIconMultiStateFormatting ic = (XSSFIconMultiStateFormatting) rule.getMultiStateFormatting();
                    s.iconSet = ic.getIconSet().name;
                    s.iconCount = ic.getIconSet().num;
                    s.reverse = ic.isReversed();
                    s.iconOnly = ic.isIconOnly();
                    ConditionalFormattingThreshold[] th = ic.getThresholds();
                    s.iconTypes = new RangeType[th.length];
                    s.iconValues = new Double[th.length];
                    s.iconGte = new boolean[th.length];
                    for (int i = 0; i < th.length; i++) {
                        s.iconTypes[i] = th[i].getRangeType();
                        s.iconValues[i] = thresholdValue(th[i]);
                        s.iconGte[i] = true;
                    }
                }
                stats(s);
                scales.add(s);
            } else {
                dxfRegions.addAll(Arrays.asList(r.getRegions()));
            }
        }
        for (ScaleRule s : extIcons) {
            stats(s);
            scales.add(s);
        }
    }

    boolean isEmpty() {
        return scales.isEmpty() && dxfRegions.isEmpty();
    }

    /** 셀에 조건부 서식 적용 */
    void apply(CellLook look, int r, int c) {
        if (!dxfRegions.isEmpty() && evaluator != null && !evaluatorBroken && inside(dxfRegions, r, c)) {
            try {
                List<EvaluationConditionalFormatRule> list = evaluator.getConditionalFormattingForCell(
                        new CellReference(sheet.getSheetName(), r, c, false, false));
                // 우선순위가 높은(번호가 작은) 규칙이 마지막에 덮어쓰도록 역순 적용
                for (int i = list.size() - 1; i >= 0; i--) {
                    EvaluationConditionalFormatRule er = list.get(i);
                    ConditionType t = er.getType();
                    if (t == ConditionType.COLOR_SCALE || t == ConditionType.DATA_BAR || t == ConditionType.ICON_SET) {
                        continue;
                    }
                    ConditionalFormattingRule rule = er.getRule();
                    java.awt.Color before = look.font.color;
                    look.font.apply(rule.getFontFormatting(), styles.colors(), false);
                    if (look.font.color != null && !look.font.color.equals(before)) {
                        look.cfFontColor = true;
                    }
                    styles.applyFill(look, rule.getPatternFormatting());
                    styles.applyBorders(look, rule.getBorderFormatting(), true, true, true, true, false);
                    ExcelNumberFormat nf = er.getNumberFormat();
                    if (nf != null && nf.getFormat() != null) {
                        look.numberFormat = nf.getFormat();
                        look.numberFormatIndex = nf.getIdx();
                    }
                }
            } catch (RuntimeException | StackOverflowError e) {
                evaluatorBroken = true;
                report.warn("일부 조건부 서식을 계산할 수 없음: " + sheet.getSheetName());
            }
        }
        if (scales.isEmpty()) {
            return;
        }
        Double v = null;
        boolean loaded = false;
        for (ScaleRule s : scales) {
            if (!inside(Arrays.asList(s.regions), r, c)) {
                continue;
            }
            if (!loaded) {
                v = number(r, c);
                loaded = true;
            }
            if (v == null) {
                continue;
            }
            if (s.type == ConditionType.COLOR_SCALE) {
                Color col = colorScale(s, v);
                if (col != null) {
                    look.fill = col;
                    look.pattern = org.apache.poi.ss.usermodel.FillPatternType.NO_FILL;
                    look.gradientEnd = null;
                }
            } else if (s.type == ConditionType.DATA_BAR) {
                look.dataBar = dataBar(s, v);
                if (s.bar.isIconOnly()) {
                    look.hideValue = true;
                }
            } else {
                look.icon = icon(s, v);
                if (s.iconOnly) {
                    look.hideValue = true;
                }
            }
        }
    }

    // ------------------------------------------------------------------ 계산

    /** 셀 숫자 값 (숫자가 아니면 null) */
    private Double number(int r, int c) {
        XSSFRow row = sheet.getRow(r);
        XSSFCell cell = row == null ? null : row.getCell(c);
        return values.numericValue(cell);
    }

    /** 규칙 범위의 숫자를 모아 최솟값·최댓값·정렬 배열(백분위수용) 계산 (최대 100만 셀) */
    private void stats(ScaleRule s) {
        List<Double> list = new ArrayList<Double>();
        long count = 0;
        for (CellRangeAddress a : s.regions) {
            for (int r = a.getFirstRow(); r <= a.getLastRow() && count < 1000000; r++) {
                XSSFRow row = sheet.getRow(r);
                if (row == null) {
                    continue;
                }
                for (int c = a.getFirstColumn(); c <= a.getLastColumn() && c <= row.getLastCellNum(); c++) {
                    count++;
                    Double v = values.numericValue(row.getCell(c));
                    if (v != null) {
                        list.add(v);
                    }
                }
            }
        }
        s.sorted = new double[list.size()];
        for (int i = 0; i < list.size(); i++) {
            s.sorted[i] = list.get(i);
        }
        Arrays.sort(s.sorted);
        s.min = s.sorted.length == 0 ? 0 : s.sorted[0];
        s.max = s.sorted.length == 0 ? 0 : s.sorted[s.sorted.length - 1];
    }

    /** 기준점(최소/최대/백분율/백분위수/숫자/수식)의 실제 값 */
    private double resolve(ScaleRule s, RangeType type, Double value, boolean isMax) {
        if (type == null) {
            return isMax ? s.max : s.min;
        }
        double v = value == null ? (isMax ? 100 : 0) : value;
        switch (type) {
            case MIN:
                return s.min;
            case MAX:
                return s.max;
            case PERCENT:
                return s.min + (s.max - s.min) * v / 100.0;
            case PERCENTILE:
                return percentile(s.sorted, v / 100.0);
            case NUMBER:
            case FORMULA:
                return value == null ? (isMax ? s.max : s.min) : value;
            default:
                return isMax ? s.max : s.min;
        }
    }

    /** 백분위수 (Excel PERCENTILE.INC와 같은 선형 보간, p: 0~1) */
    private static double percentile(double[] sorted, double p) {
        if (sorted.length == 0) {
            return 0;
        }
        double rank = Math.max(0, Math.min(1, p)) * (sorted.length - 1);
        int lo = (int) Math.floor(rank);
        int hi = (int) Math.ceil(rank);
        return sorted[lo] + (sorted[hi] - sorted[lo]) * (rank - lo);
    }

    /** 기준점의 숫자 값 (수식이면 숫자 상수 또는 셀 참조만 해석) */
    private Double thresholdValue(ConditionalFormattingThreshold t) {
        try {
            if (t.getValue() != null) {
                return t.getValue();
            }
            String f = t.getFormula();
            if (f == null || f.isEmpty()) {
                return null;
            }
            try {
                return Double.parseDouble(f);
            } catch (NumberFormatException ignore) {
                // 셀 참조
            }
            CellReference ref = new CellReference(f.replace("$", ""));
            XSSFSheet s = ref.getSheetName() == null ? sheet : sheet.getWorkbook().getSheet(ref.getSheetName());
            if (s == null || s.getRow(ref.getRow()) == null) {
                return null;
            }
            return values.numericValue(s.getRow(ref.getRow()).getCell(ref.getCol()));
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** 색조: 값이 놓인 두 기준점 사이에서 두 색을 비율대로 섞음 (2색·3색) */
    private Color colorScale(ScaleRule s, double v) {
        ConditionalFormattingThreshold[] th = s.colorScale.getThresholds();
        org.apache.poi.ss.usermodel.Color[] cs = s.colorScale.getColors();
        int n = Math.min(th.length, cs.length);
        if (n < 2) {
            return null;
        }
        double[] points = new double[n];
        Color[] colors = new Color[n];
        for (int i = 0; i < n; i++) {
            points[i] = resolve(s, th[i].getRangeType(), thresholdValue(th[i]), i == n - 1);
            colors[i] = styles.colors().rgb(cs[i]);
            if (colors[i] == null) {
                colors[i] = Color.WHITE;
            }
        }
        if (v <= points[0]) {
            return colors[0];
        }
        for (int i = 1; i < n; i++) {
            if (v <= points[i]) {
                double span = points[i] - points[i - 1];
                float t = span <= 0 ? 1f : (float) ((v - points[i - 1]) / span);
                return Colors.mix(colors[i - 1], colors[i], t);
            }
        }
        return colors[n - 1];
    }

    /** 데이터 막대: 최소~최대 사이 값의 비율로 길이 계산 (음수·축 위치·최소/최대 길이 반영) */
    private CellLook.DataBar dataBar(ScaleRule s, double v) {
        XSSFDataBarFormatting b = s.bar;
        double lo = resolve(s, b.getMinThreshold().getRangeType(), thresholdValue(b.getMinThreshold()), false);
        double hi = resolve(s, b.getMaxThreshold().getRangeType(), thresholdValue(b.getMaxThreshold()), true);
        CellLook.DataBar d = new CellLook.DataBar();
        d.color = styles.colors().rgb(b.getColor());
        if (d.color == null) {
            d.color = new Color(0x63, 0x8E, 0xC6);
        }
        float minLen;
        float maxLen;
        if (s.ext != null) {
            minLen = s.ext.minLength / 100f;
            maxLen = s.ext.maxLength / 100f;
            d.gradient = s.ext.gradient;
            d.border = s.ext.border ? (s.ext.borderColor != null ? s.ext.borderColor : d.color) : null;
            d.negativeColor = s.ext.negativeColor != null ? s.ext.negativeColor : new Color(255, 0, 0);
        } else {
            minLen = b.getWidthMin() / 100f;
            maxLen = b.getWidthMax() / 100f;
            d.gradient = true;
            d.negativeColor = d.color;
        }
        if (s.ext != null && lo < 0 && !s.ext.axisNone) {
            // 음수 포함: 0을 축으로 좌우 막대 (자동 축)
            double span = Math.max(hi, 0) - Math.min(lo, 0);
            float axis = span <= 0 ? 0 : (float) (-Math.min(lo, 0) / span);
            d.axis = axis;
            double clamped = Math.max(lo, Math.min(hi, v));
            float len = span <= 0 ? 0 : (float) (Math.abs(clamped) / span);
            d.negative = v < 0;
            d.start = d.negative ? axis - len : axis;
            d.length = len;
            if (d.negative) {
                d.color = d.negativeColor;
                d.border = s.ext.border ? d.negativeColor : null;
            }
            return d;
        }
        double clamped = Math.max(lo, Math.min(hi, v));
        float t = hi - lo <= 0 ? 1f : (float) ((clamped - lo) / (hi - lo));
        d.start = 0;
        d.length = minLen + (maxLen - minLen) * t;
        return d;
    }

    /** 아이콘 번호: 기준점을 차례로 넘을 때마다 하나씩 올라감 (거꾸로 설정이면 뒤집음) */
    private CellLook.Icon icon(ScaleRule s, double v) {
        int n = s.iconCount;
        int idx = 0;
        for (int i = 1; i < Math.min(n, s.iconTypes.length); i++) {
            double t = resolve(s, s.iconTypes[i], s.iconValues[i], false);
            boolean pass = s.iconGte[i] ? v >= t : v > t;
            if (pass) {
                idx = i;
            }
        }
        if (s.reverse) {
            idx = n - 1 - idx;
        }
        CellLook.Icon ic = new CellLook.Icon();
        ic.set = s.iconSet;
        ic.index = idx;
        ic.count = n;
        if (s.customIcons != null && idx < s.customIcons.length && s.customIcons[idx] != null) {
            String[] p = s.customIcons[idx].split(":");
            if (p[0].equals("NoIcons")) {
                return null;
            }
            ic.set = p[0];
            ic.index = Integer.parseInt(p[1]);
            ic.count = Icons.count(p[0]);
        }
        return ic;
    }

    // ------------------------------------------------------------------ 영역

    /** 셀이 범위들 중 하나에 들어가는지 */
    private static boolean inside(List<CellRangeAddress> regions, int r, int c) {
        for (CellRangeAddress a : regions) {
            if (a.isInRange(r, c)) {
                return true;
            }
        }
        return false;
    }

    /** 범위 목록 → 비교용 문자열 (기본 규칙과 x14 확장 규칙을 범위로 짝지음) */
    private static String key(CellRangeAddress[] regions) {
        List<String> list = new ArrayList<String>();
        for (CellRangeAddress a : regions) {
            list.add(a.formatAsString().replace("$", ""));
        }
        java.util.Collections.sort(list);
        return String.join(" ", list);
    }

    // ------------------------------------------------------------------ x14 확장

    private static final Pattern CF_BLOCK = Pattern.compile(
            "<x14:conditionalFormatting\\b.*?</x14:conditionalFormatting>", Pattern.DOTALL);
    private static final Pattern SQREF = Pattern.compile("<xm:sqref>([^<]+)</xm:sqref>");
    private static final Pattern RULE = Pattern.compile("<x14:cfRule\\b([^>]*)>(.*?)</x14:cfRule>", Pattern.DOTALL);
    private static final Pattern DATABAR = Pattern.compile("<x14:dataBar\\b([^>]*)>(.*?)</x14:dataBar>", Pattern.DOTALL);
    private static final Pattern ICONSET = Pattern.compile("<x14:iconSet\\b([^>]*)>(.*?)</x14:iconSet>", Pattern.DOTALL);
    private static final Pattern CFVO = Pattern.compile("<x14:cfvo\\b([^>]*?)(?:/>|>(.*?)</x14:cfvo>)", Pattern.DOTALL);
    private static final Pattern FORMULA = Pattern.compile("<xm:f>([^<]*)</xm:f>");
    private static final Pattern CFICON = Pattern.compile("<x14:cfIcon\\b([^>]*)/>");
    private static final Pattern ATTR = Pattern.compile("([\\w:]+)=\"([^\"]*)\"");
    private static final Pattern ELEMENT_COLOR = Pattern.compile("<x14:(borderColor|negativeFillColor|axisColor)\\b([^>]*)/>");

    /** 시트 extLst의 x14 조건부 서식 읽기 (데이터 막대 확장 정보, x14 전용 아이콘 집합) */
    private void readExtensions(Map<String, ExtBar> bars, List<ScaleRule> icons) {
        String xml;
        XmlCursor cur = sheet.getCTWorksheet().newCursor();
        try {
            if (!cur.toChild(new QName(MAIN_NS, "extLst"))) {
                return;
            }
            xml = cur.xmlText(Drawings.prefixes());
        } finally {
            cur.dispose();
        }
        if (xml == null || xml.length() > 5000000) {
            return;
        }
        Matcher block = CF_BLOCK.matcher(xml);
        while (block.find()) {
            String b = block.group();
            Matcher sq = SQREF.matcher(b);
            if (!sq.find()) {
                continue;
            }
            List<CellRangeAddress> regions = new ArrayList<CellRangeAddress>();
            for (String ref : sq.group(1).trim().split("\\s+")) {
                try {
                    regions.add(CellRangeAddress.valueOf(ref));
                } catch (RuntimeException ignore) {
                    // 잘못된 범위
                }
            }
            if (regions.isEmpty()) {
                continue;
            }
            CellRangeAddress[] arr = regions.toArray(new CellRangeAddress[0]);
            Matcher rule = RULE.matcher(b);
            while (rule.find()) {
                Map<String, String> ra = attrs(rule.group(1));
                String type = ra.get("type");
                if ("dataBar".equals(type)) {
                    Matcher db = DATABAR.matcher(rule.group(2));
                    if (db.find()) {
                        bars.put(key(arr), extBar(db.group(1), db.group(2)));
                    }
                } else if ("iconSet".equals(type)) {
                    Matcher is = ICONSET.matcher(rule.group(2));
                    if (is.find()) {
                        ScaleRule s = extIcon(is.group(1), is.group(2));
                        if (s != null) {
                            s.regions = arr;
                            icons.add(s);
                        }
                    }
                }
            }
        }
    }

    /** x14:dataBar 요소 → 확장 정보 */
    private ExtBar extBar(String attrText, String body) {
        Map<String, String> a = attrs(attrText);
        ExtBar e = new ExtBar();
        e.minLength = parse(a.get("minLength"), 0);
        e.maxLength = parse(a.get("maxLength"), 100);
        e.gradient = !"0".equals(a.get("gradient")) && !"false".equals(a.get("gradient"));
        e.border = "1".equals(a.get("border")) || "true".equals(a.get("border"));
        e.axisNone = "none".equals(a.get("axisPosition"));
        Matcher m = ELEMENT_COLOR.matcher(body);
        while (m.find()) {
            Color c = styles.colorFromAttrs(m.group(2));
            if (m.group(1).equals("borderColor")) {
                e.borderColor = c;
            } else if (m.group(1).equals("negativeFillColor")) {
                e.negativeColor = c;
            } else {
                e.axisColor = c;
            }
        }
        return e;
    }

    /** x14:iconSet 요소 → 아이콘 규칙 (사용자 지정 아이콘 cfIcon 포함) */
    private ScaleRule extIcon(String attrText, String body) {
        Map<String, String> a = attrs(attrText);
        String set = a.containsKey("iconSet") ? a.get("iconSet") : "3TrafficLights1";
        int count = Icons.count(set);
        if (count <= 0) {
            return null;
        }
        ScaleRule s = new ScaleRule();
        s.type = ConditionType.ICON_SET;
        s.iconSet = set;
        s.iconCount = count;
        s.reverse = "1".equals(a.get("reverse"));
        s.iconOnly = "0".equals(a.get("showValue"));
        List<RangeType> types = new ArrayList<RangeType>();
        List<Double> vals = new ArrayList<Double>();
        List<Boolean> gte = new ArrayList<Boolean>();
        Matcher m = CFVO.matcher(body);
        while (m.find()) {
            Map<String, String> va = attrs(m.group(1));
            types.add(rangeType(va.get("type")));
            Double v = null;
            if (m.group(2) != null) {
                Matcher f = FORMULA.matcher(m.group(2));
                if (f.find()) {
                    try {
                        v = Double.parseDouble(f.group(1).trim());
                    } catch (NumberFormatException ignore) {
                        // 수식은 지원하지 않음
                    }
                }
            }
            vals.add(v);
            gte.add(!"0".equals(va.get("gte")));
        }
        s.iconTypes = types.toArray(new RangeType[0]);
        s.iconValues = vals.toArray(new Double[0]);
        s.iconGte = new boolean[gte.size()];
        for (int i = 0; i < gte.size(); i++) {
            s.iconGte[i] = gte.get(i);
        }
        if ("1".equals(a.get("custom"))) {
            List<String> custom = new ArrayList<String>();
            Matcher ci = CFICON.matcher(body);
            while (ci.find()) {
                Map<String, String> ia = attrs(ci.group(1));
                custom.add(ia.get("iconSet") + ":" + ia.get("iconId"));
            }
            s.customIcons = custom.toArray(new String[0]);
        }
        return s;
    }

    /** x14 기준점 종류 문자열 → POI 상수 */
    private static RangeType rangeType(String t) {
        if (t == null) {
            return RangeType.PERCENT;
        }
        switch (t.toLowerCase(Locale.ROOT)) {
            case "num":
                return RangeType.NUMBER;
            case "percent":
                return RangeType.PERCENT;
            case "percentile":
                return RangeType.PERCENTILE;
            case "min":
            case "automin":
                return RangeType.MIN;
            case "max":
            case "automax":
                return RangeType.MAX;
            case "formula":
                return RangeType.FORMULA;
            default:
                return RangeType.PERCENT;
        }
    }

    /** 숫자 문자열 (틀리면 기본값) */
    private static float parse(String s, float d) {
        try {
            return s == null ? d : Float.parseFloat(s);
        } catch (NumberFormatException e) {
            return d;
        }
    }

    /** 태그 글자 → 속성 맵 */
    private static Map<String, String> attrs(String text) {
        Map<String, String> m = new HashMap<String, String>();
        Matcher a = ATTR.matcher(text);
        while (a.find()) {
            m.put(a.group(1), a.group(2));
        }
        return m;
    }

    static Set<String> supportedIconSets() {
        return new HashSet<String>(Arrays.asList(Icons.NAMES));
    }
}
