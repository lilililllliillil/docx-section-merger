package com.docxmerger.gui;

import java.io.File;
import java.io.FileWriter;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * 合并规则的 JSON 读写工具（无第三方依赖，手写最小 JSON）。
 * 设计为可在无显示器的环境下独立测试。
 */
public final class RuleConfigIO {

    /** 单条规则的可序列化形态 */
    public static class RuleEntry {
        public String sourceNumber;
        public String sourceTitle;
        public String targetNumber;
        public String targetTitle;
        public String mode; // "SIBLING" / "CHILD"

        public RuleEntry() {}

        public RuleEntry(String sourceNumber, String sourceTitle,
                         String targetNumber, String targetTitle, String mode) {
            this.sourceNumber = sourceNumber;
            this.sourceTitle = sourceTitle;
            this.targetNumber = targetNumber;
            this.targetTitle = targetTitle;
            this.mode = mode;
        }
    }

    /** 一次保存的完整配置 */
    public static class RuleConfig {
        public String sourceFile;
        public String targetFile;
        public List<RuleEntry> rules = new ArrayList<>();
    }

    private RuleConfigIO() {}

    public static String toJson(List<RuleEntry> rules, String sourceFile, String targetFile) {
        StringBuilder sb = new StringBuilder("{\n");
        sb.append("  \"sourceFile\": ").append(esc(sourceFile)).append(",\n");
        sb.append("  \"targetFile\": ").append(esc(targetFile)).append(",\n");
        sb.append("  \"rules\": [\n");
        for (int i = 0; i < rules.size(); i++) {
            RuleEntry r = rules.get(i);
            sb.append("    {")
              .append("\"sourceNumber\":").append(esc(r.sourceNumber))
              .append(",\"sourceTitle\":").append(esc(r.sourceTitle))
              .append(",\"targetNumber\":").append(esc(r.targetNumber))
              .append(",\"targetTitle\":").append(esc(r.targetTitle))
              .append(",\"mode\":").append(esc(r.mode))
              .append("}");
            if (i < rules.size() - 1) sb.append(",");
            sb.append("\n");
        }
        sb.append("  ]\n}\n");
        return sb.toString();
    }

    public static RuleConfig fromJson(File file) throws Exception {
        String content = new String(Files.readAllBytes(file.toPath()), StandardCharsets.UTF_8);
        RuleConfig cfg = new RuleConfig();

        Map<String, String> meta = parseObj(content);
        cfg.sourceFile = meta.get("sourceFile");
        cfg.targetFile = meta.get("targetFile");
        if (cfg.sourceFile != null && cfg.sourceFile.isEmpty()) cfg.sourceFile = null;
        if (cfg.targetFile != null && cfg.targetFile.isEmpty()) cfg.targetFile = null;

        int arrKey = content.indexOf("\"rules\"");
        if (arrKey >= 0) {
            int b = content.indexOf('[', arrKey);
            int e = content.indexOf(']', b);
            if (b >= 0 && e > b) {
                String arr = content.substring(b + 1, e);
                int i = 0;
                int n = arr.length();
                while (i < n) {
                    if (arr.charAt(i) == '{') {
                        int end = matchingBrace(arr, i);
                        if (end < 0) break;
                        Map<String, String> kv = parseObj(arr.substring(i + 1, end));
                        String sn = kv.get("sourceNumber");
                        String tn = kv.get("targetNumber");
                        if (sn != null && tn != null) {
                            cfg.rules.add(new RuleEntry(
                                sn,
                                nullToEmpty(kv.get("sourceTitle")),
                                tn,
                                nullToEmpty(kv.get("targetTitle")),
                                nullToEmpty(kv.get("mode"))));
                        }
                        i = end + 1;
                    } else {
                        i++;
                    }
                }
            }
        }
        return cfg;
    }

    // ===================== 手写 JSON 解析辅助 =====================

    private static final Pattern KV = Pattern.compile(
        "\"([^\"]+)\"\\s*:\\s*(\"(?:[^\"\\\\]|\\\\.)*\"|\\w+)");

    private static Map<String, String> parseObj(String obj) {
        Map<String, String> m = new LinkedHashMap<>();
        Matcher mt = KV.matcher(obj);
        while (mt.find()) {
            String key = mt.group(1);
            String val = mt.group(2);
            if (val.startsWith("\"")) {
                val = unescape(val.substring(1, val.length() - 1));
            }
            m.put(key, val);
        }
        return m;
    }

    /** 从 openIdx 处的 '{' 找到匹配的 '}'，忽略字符串字面量内的括号 */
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
                if (c == '"' || c == '\'') { inStr = true; sep = c; }
                else if (c == '{') depth++;
                else if (c == '}') { depth--; if (depth == 0) return i; }
            }
        }
        return -1;
    }

    private static String unescape(String s) {
        if (s.indexOf('\\') < 0) return s;
        StringBuilder b = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (c == '\\' && i + 1 < s.length()) {
                char n = s.charAt(++i);
                switch (n) {
                    case 'n': b.append('\n'); break;
                    case 'r': b.append('\r'); break;
                    case 't': b.append('\t'); break;
                    case '"': b.append('"'); break;
                    case '\\': b.append('\\'); break;
                    default: b.append(n);
                }
            } else {
                b.append(c);
            }
        }
        return b.toString();
    }

    private static String esc(String s) {
        if (s == null) return "\"\"";
        StringBuilder b = new StringBuilder("\"");
        for (char c : s.toCharArray()) {
            switch (c) {
                case '"': b.append("\\\""); break;
                case '\\': b.append("\\\\"); break;
                case '\n': b.append("\\n"); break;
                case '\r': b.append("\\r"); break;
                case '\t': b.append("\\t"); break;
                default: b.append(c);
            }
        }
        b.append("\"");
        return b.toString();
    }

    private static String nullToEmpty(String s) {
        return s == null ? "" : s;
    }
}
