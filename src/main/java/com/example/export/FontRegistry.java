package com.example.export;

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
 */
final class FontRegistry {

    /** 글꼴 파일 하나 안의 글꼴 하나 */
    static final class Face {
        final File file;
        final String postScriptName; // TTC 안에서 찾을 때 사용
        final boolean collection;
        final boolean bold;
        final boolean italic;

        Face(File file, String postScriptName, boolean collection, boolean bold, boolean italic) {
            this.file = file;
            this.postScriptName = postScriptName;
            this.collection = collection;
            this.bold = bold;
            this.italic = italic;
        }
    }

    private static final int MAX_FONT_FILES = 3000;
    private static final long MAX_FONT_FILE_BYTES = 64L << 20;

    private final Map<String, List<Face>> families = new HashMap<String, List<Face>>();
    private final Map<File, byte[]> bytes = new ConcurrentHashMap<File, byte[]>();

    FontRegistry(List<String> directories) {
        int[] count = {0};
        for (String dir : directories) {
            File d = new File(dir);
            if (d.isDirectory()) {
                scan(d, 0, count);
            }
        }
    }

    boolean contains(String family) {
        return family != null && families.containsKey(key(family));
    }

    /** 가장 가까운 스타일의 글꼴. 없으면 null */
    Face find(String family, boolean bold, boolean italic) {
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
            int score = (f.bold == bold ? 2 : 0) + (f.italic == italic ? 1 : 0);
            if (score > bestScore) {
                best = f;
                bestScore = score;
            }
        }
        return best;
    }

    byte[] data(File file) throws IOException {
        byte[] b = bytes.get(file);
        if (b == null) {
            b = Files.readAllBytes(file.toPath());
            bytes.put(file, b);
        }
        return b;
    }

    List<String> familyNames() {
        List<String> names = new ArrayList<String>(families.keySet());
        Collections.sort(names);
        return names;
    }

    static String key(String family) {
        return family.trim().toLowerCase(Locale.ROOT).replace(" ", "");
    }

    // ------------------------------------------------------------------ 검색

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
