package com.samsung.docgen.render.pdf;

import java.io.ByteArrayInputStream;
import java.io.File;
import java.io.IOException;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.concurrent.ConcurrentHashMap;

import org.apache.fontbox.ttf.NameRecord;
import org.apache.fontbox.ttf.OS2WindowsMetricsTable;
import org.apache.fontbox.ttf.TTFParser;
import org.apache.fontbox.ttf.TrueTypeCollection;
import org.apache.fontbox.ttf.TrueTypeFont;

/**
 * 서버에 설치된 TrueType 글꼴 목록 (변환기 생성 시 한 번 검색, 스레드 안전).
 * 글꼴은 설정된 폴더에서만 읽으며, 통합 문서에 포함된 글꼴은 사용하지 않습니다.
  * <p>동작:
  * <ol>
  * <li>설정된 폴더(하위 6단계까지)에서 .ttf·.ttc 파일을 찾아 이름 표(name table)의 글꼴 이름으로 색인</li>
  * <li>글꼴 이름은 대소문자·공백을 무시하고 비교 ({@link #key(String)}): "Malgun Gothic"과 "맑은 고딕" 모두 등록됨
  * (이름 표에 영문·한글 이름이 모두 있으므로)</li>
  * <li>같은 이름의 굵게·기울임 변형 중 요청한 스타일에 가장 가까운 것을 고름 ({@link #find})</li>
  * </ol>
  * 제외하는 글꼴: CFF 윤곽(OTF) 글꼴, 삽입 금지(fsType Restricted) 글꼴, 64MB를 넘는 파일. 파일 수는 3000개까지만 봄.
  * 글꼴 파일 내용은 처음 사용할 때 읽어 캐시합니다 (여러 변환이 공유).
 */
public final class FontRegistry {

    /** 글꼴 파일 하나 안의 글꼴 하나 */
    public static final class Face {
        /** 글꼴 파일 */
        public final File file;
        public final String postScriptName; // TTC 안에서 찾을 때 사용
        /** .ttc(여러 글꼴을 담은 파일)인지 */
        public final boolean collection;
        public final boolean bold;
        public final boolean italic;

        Face(File file, String postScriptName, boolean collection, boolean bold, boolean italic) {
            this.file = file;
            this.postScriptName = postScriptName;
            this.collection = collection;
            this.bold = bold;
            this.italic = italic;
        }
    }

    /** 검색할 글꼴 파일 수 상한 (잘못된 폴더 설정으로 오래 걸리지 않게) */
    private static final int MAX_FONT_FILES = 3000;
    /** 글꼴 파일 하나의 크기 상한 (64MB) */
    private static final long MAX_FONT_FILE_BYTES = 64L << 20;

    /** 정규화한 글꼴 이름 → 그 이름의 글꼴들 (생성자에서만 채우고 이후 읽기만 하므로 스레드 안전) */
    private final Map<String, List<Face>> families = new HashMap<String, List<Face>>();
    /** 글꼴 파일 내용 캐시 (변환 여러 건이 동시에 읽을 수 있어 ConcurrentHashMap) */
    private final Map<File, byte[]> bytes = new ConcurrentHashMap<File, byte[]>();

    /** @param directories 글꼴을 찾을 폴더 목록 (없는 폴더는 무시) */
    public FontRegistry(List<String> directories) {
        int[] count = {0};
        for (String dir : directories) {
            File d = new File(dir);
            if (d.isDirectory()) {
                scan(d, 0, count);
            }
        }
    }

    /** 그 이름의 글꼴이 설치되어 있는지 */
    public boolean contains(String family) {
        return family != null && families.containsKey(key(family));
    }

    /** 가장 가까운 스타일의 글꼴. 없으면 null */
    public Face find(String family, boolean bold, boolean italic) {
        if (family == null) {
            return null;
        }
        List<Face> list = families.get(key(family));
        if (list == null) {
            return null;
        }
        Face best = null;
        int bestScore = -1;
        for (Face f : list) {
            // 굵기 일치를 기울임 일치보다 우선 (굵기가 다르면 글자 폭이 크게 달라짐)
            int score = (f.bold == bold ? 2 : 0) + (f.italic == italic ? 1 : 0);
            if (score > bestScore) {
                best = f;
                bestScore = score;
            }
        }
        return best;
    }

    /** 글꼴 파일 내용 (처음 한 번만 디스크에서 읽음) */
    public byte[] data(File file) throws IOException {
        byte[] b = bytes.get(file);
        if (b == null) {
            b = Files.readAllBytes(file.toPath());
            bytes.put(file, b);
        }
        return b;
    }

    /** 등록된 글꼴 이름 목록 (정렬, 진단용) */
    List<String> familyNames() {
        List<String> names = new ArrayList<String>(families.keySet());
        Collections.sort(names);
        return names;
    }

    /** 비교용 글꼴 이름: 앞뒤 공백 제거, 소문자, 공백 제거 */
    public static String key(String family) {
        return family.trim().toLowerCase(Locale.ROOT).replace(" ", "");
    }

    // ------------------------------------------------------------------ 검색

    /** 폴더를 재귀로 검색 (깊이 6 제한, count[0]은 지금까지 본 글꼴 파일 수) */
    private void scan(File dir, int depth, int[] count) {
        File[] files = dir.listFiles();
        if (files == null || depth > 6) {
            return;
        }
        for (File f : files) {
            if (count[0] >= MAX_FONT_FILES) {
                return;
            }
            if (f.isDirectory()) {
                scan(f, depth + 1, count);
                continue;
            }
            String n = f.getName().toLowerCase(Locale.ROOT);
            if (f.length() > MAX_FONT_FILE_BYTES) {
                continue;
            }
            try {
                if (n.endsWith(".ttf")) {
                    count[0]++;
                    TrueTypeFont ttf = new TTFParser().parse(new ByteArrayInputStream(Files.readAllBytes(f.toPath())));
                    try {
                        register(f, ttf, false);
                    } finally {
                        ttf.close();
                    }
                } else if (n.endsWith(".ttc")) {
                    count[0]++;
                    final File file = f;
                    TrueTypeCollection ttc = new TrueTypeCollection(f);
                    try {
                        ttc.processAllFonts(new TrueTypeCollection.TrueTypeFontProcessor() {
                            @Override
                            public void process(TrueTypeFont ttf) throws IOException {
                                register(file, ttf, true);
                            }
                        });
                    } finally {
                        ttc.close();
                    }
                }
            } catch (Exception | LinkageError e) {
                // 읽을 수 없는 글꼴은 건너뜀
            }
        }
    }

    /**
     * 글꼴 하나를 이름 표의 패밀리 이름(nameID 1)과 대표 패밀리 이름(nameID 16)으로 등록.
     * 이름 표에는 언어별 이름(영문·한글 등)이 따로 들어 있어 모두 등록됨.
     */
    private void register(File file, TrueTypeFont ttf, boolean collection) throws IOException {
        // PDF에 넣을 수 있는 TrueType 윤곽 글꼴만 사용 (CFF 기반 OpenType 제외)
        if (!ttf.getTableMap().containsKey("glyf")) {
            return;
        }
        OS2WindowsMetricsTable os2 = ttf.getOS2Windows();
        if (os2 != null && (os2.getFsType() & 0x000F) == 0x0002) {
            return; // 삽입 금지(Restricted License) 글꼴
        }
        int macStyle = ttf.getHeader().getMacStyle();
        // 굵기: head 표 macStyle 또는 OS/2 굵기 600(SemiBold) 이상
        boolean bold = (macStyle & 1) != 0 || (os2 != null && os2.getWeightClass() >= 600);
        boolean italic = (macStyle & 2) != 0;
        Face face = new Face(file, ttf.getName(), collection, bold, italic);

        if (ttf.getNaming() == null) {
            return;
        }
        for (NameRecord r : ttf.getNaming().getNameRecords()) {
            int id = r.getNameId();
            if ((id == 1 || id == 16) && r.getString() != null && !r.getString().trim().isEmpty()) {
                String k = key(r.getString());
                List<Face> list = families.get(k);
                if (list == null) {
                    list = new ArrayList<Face>();
                    families.put(k, list);
                }
                boolean dup = false;
                for (Face f : list) {
                    if (f.file.equals(file) && eq(f.postScriptName, face.postScriptName)) {
                        dup = true;
                    }
                }
                if (!dup) {
                    list.add(face);
                }
            }
        }
    }

    private static boolean eq(String a, String b) {
        return a == null ? b == null : a.equals(b);
    }
}
