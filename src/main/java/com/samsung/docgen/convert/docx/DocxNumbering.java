package com.samsung.docgen.convert.docx;

import java.util.HashMap;
import java.util.HashSet;
import java.util.Map;
import java.util.Set;

import org.w3c.dom.Document;
import org.w3c.dom.Element;

/**
 * Word 번호 매기기(numbering.xml): 수준 정의, 번호 세기, 번호 글자 만들기.
 */
final class DocxNumbering {

    /** 번호 수준 */
    static final class Level {
        int start = 1;
        String fmt = "decimal";
        String text = "%1.";
        String jc = "left";
        String suff = "tab";
        boolean legal;
        int restart = -1;     // lvlRestart (-1: 기본)
        Element pPr;
        Element rPr;
        String picBullet;     // 그림 글머리 (사용 안 함, 기호로 대체)
    }

    private static final class Num {
        String abstractId;
        final Map<Integer, Element> overrides = new HashMap<Integer, Element>();
        final Map<Integer, Integer> startOverride = new HashMap<Integer, Integer>();
    }

    private final Map<String, Element> abstracts = new HashMap<String, Element>();
    private final Map<String, Num> nums = new HashMap<String, Num>();
    private final DocxStyles styles;
    /** 추상 번호별 수준 계수기 */
    private final Map<String, int[]> counters = new HashMap<String, int[]>();
    /** startOverride 를 이미 적용한 번호 id */
    private final Set<String> overridden = new HashSet<String>();

    /** numbering.xml 읽기 (추상 번호 정의, 번호 인스턴스와 수준 재정의) */
    DocxNumbering(Document xml, DocxStyles styles) {
        this.styles = styles;
        if (xml == null) {
            return;
        }
        Element root = xml.getDocumentElement();
        for (Element a : DocxXml.children(root, "w", "abstractNum")) {
            String id = DocxXml.attr(a, "abstractNumId");
            if (id != null) {
                abstracts.put(id, a);
            }
        }
        for (Element n : DocxXml.children(root, "w", "num")) {
            String id = DocxXml.attr(n, "numId");
            if (id == null) {
                continue;
            }
            Num num = new Num();
            num.abstractId = DocxXml.val(n, "abstractNumId");
            for (Element o : DocxXml.children(n, "w", "lvlOverride")) {
                int il = DocxXml.integer(DocxXml.attr(o, "ilvl"), -1);
                if (il < 0 || il > 8) {
                    continue;
                }
                Element lvl = DocxXml.child(o, "w", "lvl");
                if (lvl != null) {
                    num.overrides.put(il, lvl);
                }
                String so = DocxXml.val(o, "startOverride");
                if (so != null) {
                    num.startOverride.put(il, DocxXml.integer(so, 1));
                }
            }
            nums.put(id, num);
        }
    }

    /** numStyleLink 를 따라 실제 추상 번호 찾기 */
    private Element abstractOf(String numId) {
        Num n = nums.get(numId);
        if (n == null) {
            return null;
        }
        Element a = abstracts.get(n.abstractId);
        int guard = 0;
        while (a != null && guard++ < 5) {
            String link = DocxXml.val(a, "numStyleLink");
            if (link == null) {
                break;
            }
            Element st = styles.style(link);
            String linked = st == null ? null : DocxXml.val(DocxXml.path(st, "w:pPr", "w:numPr"), "numId");
            Num ln = linked == null ? null : nums.get(linked);
            Element next = ln == null ? null : abstracts.get(ln.abstractId);
            if (next == null || next == a) {
                break;
            }
            a = next;
        }
        return a;
    }

    private String abstractKey(String numId) {
        Element a = abstractOf(numId);
        return a == null ? null : DocxXml.attr(a, "abstractNumId");
    }

    /** 수준 정의 (없으면 null) */
    Level level(String numId, int ilvl) {
        if (numId == null || "0".equals(numId)) {
            return null;
        }
        Num n = nums.get(numId);
        Element a = abstractOf(numId);
        if (n == null || a == null) {
            return null;
        }
        Element lvl = null;
        for (Element l : DocxXml.children(a, "w", "lvl")) {
            if (DocxXml.integer(DocxXml.attr(l, "ilvl"), -1) == ilvl) {
                lvl = l;
                break;
            }
        }
        Element over = n.overrides.get(ilvl);
        if (lvl == null && over == null) {
            return null;
        }
        Level L = new Level();
        read(L, lvl);
        read(L, over);
        return L;
    }

    /** 수준 하나의 설정 (시작 번호, 번호 형식, 번호 문자열 lvlText, 맞춤, 들여쓰기, 글꼴) */
    private static void read(Level L, Element lvl) {
        if (lvl == null) {
            return;
        }
        String v;
        if ((v = DocxXml.val(lvl, "start")) != null) {
            L.start = DocxXml.integer(v, 1);
        }
        if ((v = DocxXml.val(lvl, "numFmt")) != null) {
            L.fmt = v;
        }
        Element lt = DocxXml.child(lvl, "w", "lvlText");
        if (lt != null) {
            String t = DocxXml.attr(lt, "val");
            L.text = t == null ? "" : t;
        }
        if ((v = DocxXml.val(lvl, "lvlJc")) != null) {
            L.jc = v.equals("start") ? "left" : v.equals("end") ? "right" : v;
        }
        if ((v = DocxXml.val(lvl, "suff")) != null) {
            L.suff = v;
        }
        if (DocxXml.child(lvl, "w", "isLgl") != null) {
            L.legal = DocxXml.onOff(DocxXml.child(lvl, "w", "isLgl"));
        }
        if ((v = DocxXml.val(lvl, "lvlRestart")) != null) {
            L.restart = DocxXml.integer(v, -1);
        }
        if ((v = DocxXml.val(lvl, "lvlPicBulletId")) != null) {
            L.picBullet = v;
        }
        Element p = DocxXml.child(lvl, "w", "pPr");
        if (p != null) {
            L.pPr = p;
        }
        Element r = DocxXml.child(lvl, "w", "rPr");
        if (r != null) {
            L.rPr = r;
        }
    }

    /** 마지막 next() 가 글머리 기호였으면 바꾸기 전 글자 */
    String lastRaw;

    /** 이 문단의 번호 글자 (세기를 진행함). 글자가 없으면 "" */
    String next(String numId, int ilvl) {
        String key = abstractKey(numId);
        if (key == null) {
            return "";
        }
        int[] c = counters.get(key);
        Level[] levels = new Level[9];
        for (int i = 0; i < 9; i++) {
            levels[i] = level(numId, i);
        }
        if (c == null) {
            c = new int[9];
            for (int i = 0; i < 9; i++) {
                c[i] = (levels[i] == null ? 1 : levels[i].start) - 1;
            }
            counters.put(key, c);
        }
        Num n = nums.get(numId);
        if (n != null && !n.startOverride.isEmpty() && overridden.add(numId)) {
            for (Map.Entry<Integer, Integer> e : n.startOverride.entrySet()) {
                c[e.getKey()] = e.getValue() - 1;
                for (int i = e.getKey() + 1; i < 9; i++) {
                    c[i] = (levels[i] == null ? 1 : levels[i].start) - 1;
                }
            }
        }
        c[ilvl]++;
        // 하위 수준 다시 시작
        for (int i = ilvl + 1; i < 9; i++) {
            Level L = levels[i];
            int restart = L == null ? -1 : L.restart;
            // lvlRestart N: N번째(1부터) 이상의 상위 수준이 나오면 다시 시작, 0 이면 다시 시작하지 않음
            if (restart != 0 && (restart < 0 || ilvl <= restart - 1)) {
                c[i] = (L == null ? 1 : L.start) - 1;
            }
        }
        Level cur = levels[ilvl];
        if (cur == null) {
            return "";
        }
        StringBuilder sb = new StringBuilder();
        String t = cur.text;
        for (int i = 0; i < t.length(); i++) {
            char ch = t.charAt(i);
            if (ch == '%' && i + 1 < t.length() && t.charAt(i + 1) >= '1' && t.charAt(i + 1) <= '9') {
                int lv = t.charAt(i + 1) - '1';
                Level L = levels[lv];
                int value = Math.max(0, c[lv]);
                if (lv < ilvl && value == 0 && L != null) {
                    value = L.start;   // 상위 수준이 아직 안 나왔으면 시작 값
                }
                String fmt = L == null ? "decimal" : L.fmt;
                if (cur.legal && !"bullet".equals(fmt)) {
                    fmt = "decimal";
                }
                sb.append(format(value, fmt));
                i++;
            } else {
                sb.append(ch);
            }
        }
        if ("bullet".equals(cur.fmt)) {
            lastRaw = sb.toString();
            return bullet(lastRaw, cur.rPr);
        }
        lastRaw = null;
        if ("none".equals(cur.fmt) && t.indexOf('%') < 0) {
            return t;
        }
        return sb.toString();
    }

    /** 기호 글꼴(Symbol, Wingdings)의 글머리 기호를 유니코드로 */
    static String bullet(String text, Element rPr) {
        String font = DocxXml.attr(DocxXml.child(rPr, "w", "rFonts"), "ascii");
        if (font == null) {
            font = DocxXml.attr(DocxXml.child(rPr, "w", "rFonts"), "hAnsi");
        }
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < text.length(); i++) {
            sb.append(symbol(text.charAt(i), font));
        }
        return sb.toString();
    }

    /** 기호 글꼴 글자 → 비슷한 유니코드 글자 */
    static char symbol(char ch, String font) {
        String f = font == null ? "" : font.toLowerCase(java.util.Locale.ROOT);
        boolean symbolFont = f.startsWith("wingdings") || f.equals("symbol");
        int c = ch;
        if (c >= 0xF000 && c <= 0xF0FF) {
            c -= 0xF000;
        } else if (!symbolFont || c >= 0x100) {
            return ch;
        }
        if (f.startsWith("wingdings")) {
            switch (c) {
                case 0x6C:
                    return '●';   // ●
                case 0x6E:
                    return '■';   // ■
                case 0x6F:
                    return '□';   // □
                case 0x71:
                    return '□';
                case 0x75:
                    return '◆';   // ◆
                case 0x76:
                    return '❖';   // ❖
                case 0xA7:
                    return '▪';   // ▪
                case 0xA8:
                    return '◻';
                case 0xD8:
                    return '➢';   // ➢
                case 0xE0:
                    return '→';
                case 0xE8:
                    return '➔';
                case 0xFC:
                    return '✓';   // ✓
                case 0xFE:
                    return '☑';
                case 0x9F:
                    return '•';
                default:
                    return '●';
            }
        }
        if (f.equals("symbol")) {
            switch (c) {
                case 0xB7:
                    return '•';   // •
                case 0x2D:
                    return '−';
                case 0xAE:
                    return '→';
                case 0xA8:
                    return '♣';
                case 0xE0:
                    return '◊';
                default:
                    return c >= 0x20 && c < 0x7F ? (char) c : '•';
            }
        }
        return ch;
    }

    // ------------------------------------------------------------------ 번호 형식

    private static final String GANADA = "가나다라마바사아자차카타파하";
    private static final String CHOSUNG = "ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ";
    private static final String CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳";
    private static final String KOREAN_DIGIT = "영일이삼사오육칠팔구";
    private static final String HANJA_DIGIT = "〇一二三四五六七八九";

    /** 번호 → 번호 형식(decimal, upperRoman, ganada, chosung …)의 글자 */
    static String format(int n, String fmt) {
        if (fmt == null) {
            return Integer.toString(n);
        }
        switch (fmt) {
            case "decimal":
                return Integer.toString(n);
            case "decimalZero":
                return n < 10 && n >= 0 ? "0" + n : Integer.toString(n);
            case "upperRoman":
                return roman(n).toUpperCase(java.util.Locale.ROOT);
            case "lowerRoman":
                return roman(n);
            case "upperLetter":
                return letters(n, false);
            case "lowerLetter":
                return letters(n, true);
            case "ordinal":
                return ordinal(n);
            case "ganada":
                return cycle(n, GANADA);
            case "chosung":
                return cycle(n, CHOSUNG);
            case "decimalEnclosedCircle":
            case "decimalEnclosedCircleChinese":
                return n >= 1 && n <= 20 ? String.valueOf(CIRCLED.charAt(n - 1)) : Integer.toString(n);
            case "decimalEnclosedParen":
                return n >= 1 && n <= 20 ? String.valueOf((char) (0x2474 + n - 1)) : "(" + n + ")";
            case "decimalEnclosedFullstop":
                return n >= 1 && n <= 20 ? String.valueOf((char) (0x2488 + n - 1)) : n + ".";
            case "decimalFullWidth":
            case "decimalFullWidth2":
                return fullWidth(Integer.toString(n));
            case "decimalHalfWidth":
                return Integer.toString(n);
            case "koreanDigital":
                return digits(n, KOREAN_DIGIT);
            case "koreanDigital2":
            case "ideographDigital":
            case "japaneseDigitalTenThousand":
                return digits(n, HANJA_DIGIT);
            case "koreanCounting":
                return koreanCounting(n);
            case "koreanLegal":
                return sinoKorean(n, "일이삼사오육칠팔구", "십", "백", "천");
            case "ideographTraditional":
                return n >= 1 && n <= 10 ? String.valueOf("甲乙丙丁戊己庚辛壬癸".charAt(n - 1)) : Integer.toString(n);
            case "ideographZodiac":
                return n >= 1 && n <= 12 ? String.valueOf("子丑寅卯辰巳午未申酉戌亥".charAt(n - 1)) : Integer.toString(n);
            case "chineseCounting":
            case "japaneseCounting":
            case "chineseCountingThousand":
            case "ideographLegalTraditional":
            case "taiwaneseCounting":
                return sinoKorean(n, "一二三四五六七八九", "十", "百", "千");
            case "aiueo":
                return cycle(n, "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン");
            case "iroha":
                return cycle(n, "イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセス");
            case "hex":
                return Integer.toHexString(n).toUpperCase(java.util.Locale.ROOT);
            case "none":
            case "bullet":
                return "";
            case "cardinalText":
            case "ordinalText":
            default:
                return Integer.toString(n);
        }
    }

    /** 글자 집합을 돌아가며 (가, 나, … 다 쓰면 같은 글자를 겹쳐 씀: 가가, 나나 … 최대 5번) */
    private static String cycle(int n, String set) {
        if (n <= 0) {
            return Integer.toString(n);
        }
        int len = set.length();
        int idx = (n - 1) % len;
        int rep = (n - 1) / len + 1;
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < Math.min(rep, 5); i++) {
            sb.append(set.charAt(idx));
        }
        return sb.toString();
    }

    /** 로마 숫자 (소문자, 1~3999) */
    private static String roman(int n) {
        if (n <= 0 || n >= 4000) {
            return Integer.toString(n);
        }
        int[] v = {1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1};
        String[] s = {"m", "cm", "d", "cd", "c", "xc", "l", "xl", "x", "ix", "v", "iv", "i"};
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < v.length; i++) {
            while (n >= v[i]) {
                sb.append(s[i]);
                n -= v[i];
            }
        }
        return sb.toString();
    }

    /** a..z, aa..zz (Word 방식: 같은 글자 반복) */
    private static String letters(int n, boolean lower) {
        if (n <= 0) {
            return Integer.toString(n);
        }
        char c = (char) ((lower ? 'a' : 'A') + (n - 1) % 26);
        int rep = Math.min(10, (n - 1) / 26 + 1);
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < rep; i++) {
            sb.append(c);
        }
        return sb.toString();
    }

    private static String ordinal(int n) {
        int m100 = Math.abs(n) % 100;
        int m10 = Math.abs(n) % 10;
        String suf = m100 >= 11 && m100 <= 13 ? "th" : m10 == 1 ? "st" : m10 == 2 ? "nd" : m10 == 3 ? "rd" : "th";
        return n + suf;
    }

    /** 숫자를 전각 숫자로 */
    private static String fullWidth(String s) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            sb.append(c >= '0' && c <= '9' ? (char) (0xFF10 + c - '0') : c);
        }
        return sb.toString();
    }

    /** 각 자리 숫자를 다른 숫자 글자 집합으로 (한자 숫자 등) */
    private static String digits(int n, String set) {
        String d = Integer.toString(Math.abs(n));
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < d.length(); i++) {
            sb.append(set.charAt(d.charAt(i) - '0'));
        }
        return sb.toString();
    }

    /** 한자어 수 읽기 (일, 이 … 십, 백, 천) */
    private static String sinoKorean(int n, String ones, String ten, String hundred, String thousand) {
        if (n <= 0 || n >= 10000) {
            return Integer.toString(n);
        }
        StringBuilder sb = new StringBuilder();
        int th = n / 1000;
        int h = n / 100 % 10;
        int t = n / 10 % 10;
        int o = n % 10;
        if (th > 0) {
            sb.append(th > 1 ? String.valueOf(ones.charAt(th - 1)) : "").append(thousand);
        }
        if (h > 0) {
            sb.append(h > 1 ? String.valueOf(ones.charAt(h - 1)) : "").append(hundred);
        }
        if (t > 0) {
            sb.append(t > 1 ? String.valueOf(ones.charAt(t - 1)) : "").append(ten);
        }
        if (o > 0) {
            sb.append(ones.charAt(o - 1));
        }
        return sb.toString();
    }

    /** 고유어 수 (하나, 둘 … 아흔아홉) */
    private static String koreanCounting(int n) {
        String[] ones = {"", "하나", "둘", "셋", "넷", "다섯", "여섯", "일곱", "여덟", "아홉"};
        String[] tens = {"", "열", "스물", "서른", "마흔", "쉰", "예순", "일흔", "여든", "아흔"};
        if (n <= 0 || n >= 100) {
            return Integer.toString(n);
        }
        return tens[n / 10] + ones[n % 10];
    }
}
