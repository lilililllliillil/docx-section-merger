package com.docxmerger.gui;

import java.io.File;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

/**
 * 最近打开文件记录（源/目标各一组），持久化到用户主目录的 JSON 文件。
 * 手写最小 JSON，无第三方依赖，设计为可在无显示器环境独立验证。
 */
public final class RecentsStore {

    private static final Path FILE =
        Paths.get(System.getProperty("user.home"), ".docxmerger", "recent_files.json");
    private static final int MAX = 10;

    public static class Entry {
        public String path;
        public long ts;
        public Entry() {}
        public Entry(String path, long ts) { this.path = path; this.ts = ts; }
    }

    private RecentsStore() {}

    public static synchronized void addSource(String p) { add("sources", p); }
    public static synchronized void addTarget(String p) { add("targets", p); }

    private static void add(String key, String p) {
        if (p == null || p.isEmpty()) return;
        Map<String, List<Entry>> all = load();
        List<Entry> list = new ArrayList<>(all.getOrDefault(key, new ArrayList<>()));
        list.removeIf(e -> e.path.equals(p));
        list.add(0, new Entry(p, System.currentTimeMillis()));
        if (list.size() > MAX) list = new ArrayList<>(list.subList(0, MAX));
        all.put(key, list);
        save(all);
    }

    public static synchronized List<Entry> getSources() {
        return new ArrayList<>(load().getOrDefault("sources", new ArrayList<>()));
    }

    public static synchronized List<Entry> getTargets() {
        return new ArrayList<>(load().getOrDefault("targets", new ArrayList<>()));
    }

    private static Map<String, List<Entry>> load() {
        Map<String, List<Entry>> all = new LinkedHashMap<>();
        all.put("sources", new ArrayList<>());
        all.put("targets", new ArrayList<>());
        try {
            if (Files.exists(FILE)) {
                String content = new String(Files.readAllBytes(FILE), StandardCharsets.UTF_8);
                all.put("sources", parseArr(content, "sources"));
                all.put("targets", parseArr(content, "targets"));
            }
        } catch (Exception e) {
            // 文件损坏：返回空记录，不阻塞主流程
        }
        return all;
    }

    private static List<Entry> parseArr(String content, String key) {
        List<Entry> out = new ArrayList<>();
        int keyIdx = content.indexOf("\"" + key + "\"");
        if (keyIdx < 0) return out;
        int b = content.indexOf('[', keyIdx);
        int e = content.indexOf(']', b);
        if (b < 0 || e < b) return out;
        String arr = content.substring(b + 1, e);
        int i = 0;
        while (i < arr.length()) {
            int ob = arr.indexOf('{', i);
            if (ob < 0) break;
            int cb = matchingBrace(arr, ob);
            if (cb < 0) break;
            String obj = arr.substring(ob + 1, cb);
            String path = between(obj, "\"path\"", '"');
            long ts = 0;
            String tsStr = between(obj, "\"ts\"", '\0');
            if (tsStr != null) {
                try { ts = Long.parseLong(tsStr.trim()); } catch (NumberFormatException ignored) {}
            }
            if (path != null) out.add(new Entry(path, ts));
            i = cb + 1;
        }
        return out;
    }

    /** 取 key 之后第一个引号串（endMarker 为 '"'）或数字字面量（endMarker 为 '\0'） */
    private static String between(String obj, String key, char endMarker) {
        int k = obj.indexOf(key);
        if (k < 0) return null;
        int colon = obj.indexOf(':', k);
        if (colon < 0) return null;
        if (endMarker == '"') {
            int q = obj.indexOf('"', colon);
            if (q < 0) return null;
            int q2 = obj.indexOf('"', q + 1);
            if (q2 < 0) return null;
            return obj.substring(q + 1, q2);
        } else {
            int s = colon + 1;
            while (s < obj.length() && Character.isWhitespace(obj.charAt(s))) s++;
            int e = s;
            while (e < obj.length() && (Character.isDigit(obj.charAt(e)))) e++;
            return e > s ? obj.substring(s, e) : null;
        }
    }

    private static int matchingBrace(String s, int openIdx) {
        int depth = 0;
        boolean inStr = false;
        char sep = 0;
        for (int i = openIdx; i < s.length(); i++) {
            char c = s.charAt(i);
            if (inStr) {
                if (c == '\\') { i++; continue; }
                if (c == sep) inStr = false;
            } else {
                if (c == '"') { inStr = true; sep = c; }
                else if (c == '{') depth++;
                else if (c == '}') { depth--; if (depth == 0) return i; }
            }
        }
        return -1;
    }

    private static void save(Map<String, List<Entry>> all) {
        StringBuilder sb = new StringBuilder("{\n");
        sb.append("  \"sources\": [\n").append(arrToStr(all.get("sources"))).append("  ],\n");
        sb.append("  \"targets\": [\n").append(arrToStr(all.get("targets"))).append("  ]\n}\n");
        try {
            FILE.toFile().getParentFile().mkdirs();
            Files.write(FILE, sb.toString().getBytes(StandardCharsets.UTF_8));
        } catch (Exception e) {
            // 写入失败（如只读主目录）：忽略，不影响合并
        }
    }

    private static String arrToStr(List<Entry> list) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < list.size(); i++) {
            Entry e = list.get(i);
            sb.append("    {\"path\":").append(esc(e.path))
              .append(",\"ts\":").append(e.ts).append("}");
            if (i < list.size() - 1) sb.append(",");
            sb.append("\n");
        }
        return sb.toString();
    }

    private static String esc(String s) {
        StringBuilder b = new StringBuilder("\"");
        for (char c : s.toCharArray()) {
            if (c == '"') b.append("\\\"");
            else if (c == '\\') b.append("\\\\");
            else if (c == '\n') b.append("\\n");
            else b.append(c);
        }
        return b.append("\"").toString();
    }
}
