package demo;

import java.io.*;
import java.nio.charset.StandardCharsets;
import java.nio.file.*;
import java.util.*;
import java.util.regex.*;

/**
 * 大文件合并测试用例（独立可运行）。
 *
 * 复刻 RealDocContentMergeTest 的 7 个场景"形状"（S1~S7 均为 SIBLING 插入，
 * 区别在源章节深度/是否子树/是否区间），但对源/目标的章节号做"随机"挑选，
 * 把 1.docx 的某些目录随机插入到 2.docx 中。每次合并记录耗时，并把生成的
 * docx 与耗时报告写到固定目录，便于人工在 Word 中打开验证。
 *
 * 关键事实（已探测）：
 *   - 1.docx 原始文档没有可识别的标题（扁平 TOC），必须先 --normalize 才能定位章节；
 *     规范化产物落在 work/large/ 下（相对路径，避免规则源路径出现盘符冒号）。
 *   - 2.docx 已有可识别标题（3516 个一级章节），无需规范化，直接作为目标。
 *   - 大文件会触发 POI ZipSecureFile 上限，DocxMergerApp 已放宽（见 main 顶部）。
 *   - 通过直接 spawn `java`（Java-direct，不走 bash 启动器）避免 MSYS 路径改写，
 *     输出路径用原生 C:/... 形式，与 MCP 服务一致。
 *
 * 用法：
 *   java -cp target/tools LargeFileRandomMerge <source> <target> <outputDir> [seed]
 *   例：java -cp target/tools LargeFileRandomMerge /data/1.docx /data/2.docx /data/out
 *
 * 环境变量（可选）：MERGER_JAVA（JDK java 路径，默认走 PATH）、
 *   MERGER_REPO（Maven 仓库根，需含 poi-ooxml-full-5.2.5.jar）、
 *   MERGER_CP（主模块依赖 classpath 文件）。
 */
public class LargeFileRandomMerge {

    static final String JAVA    = System.getenv().getOrDefault("MERGER_JAVA", "java");
    static final String CLASSES = "target/classes";
    static final String REPO    = System.getenv().getOrDefault("MERGER_REPO", "");
    static final String FULL_JAR = REPO + "/org/apache/poi/poi-ooxml-full/5.2.5/poi-ooxml-full-5.2.5.jar";
    static final String CP_FILE  = System.getenv().getOrDefault("MERGER_CP", "");
    static final String HEAP     = "-Xmx8g";

    // 章节行： "  3.4.3 3.4.3. 系统边界 [level=3, elements=0, children=3]"
    static final Pattern SEC_RE = Pattern.compile(
        "^\\s*(\\d+(?:\\.\\d+)*)\\s+(.*?)\\s+\\[level=(\\d+), elements=(\\d+), children=(\\d+)\\]");

    static class Sec {
        final String num; final String text; final int level; final int children;
        Sec(String num, String text, int level, int children) {
            this.num = num; this.text = text; this.level = level; this.children = children;
        }
    }

    public static void main(String[] args) throws Exception {
        if (args.length < 3) {
            System.err.println("用法: java -cp target/tools LargeFileRandomMerge <source> <target> <outputDir> [seed]");
            System.exit(1);
        }
        String source  = args[0];
        String target  = args[1];
        String outDir  = args[2];
        long   seed    = args.length > 3 ? Long.parseLong(args[3]) : System.nanoTime();
        Random rnd = new Random(seed);

        Files.createDirectories(Paths.get(outDir));

        System.out.println("===== 大文件随机合并测试用例 =====");
        System.out.println("source  = " + source);
        System.out.println("target  = " + target);
        System.out.println("outDir  = " + outDir);
        System.out.println("seed    = " + seed);
        System.out.println("heap    = " + HEAP);

        // 1) 规范化源文档（扁平 TOC -> 真实 Heading 样式），落到 work/large/ 下相对路径
        String normName = "work/large/" + baseName(source) + "_norm.docx";
        System.out.println("\n[setup] 规范化源文档: " + source + " -> " + normName);
        int ne = runApp(Arrays.asList("--normalize", source, "-o", normName),
                        Paths.get("work/large/normalize.log").toFile());
        if (ne != 0) { System.err.println("规范化失败，退出。"); System.exit(1); }

        // 2) 列章节，得到随机挑选所需的章节树
        List<Sec> srcSecs = listSections(normName);
        List<Sec> tgtSecs = listSections(target);
        System.out.println("[setup] 源章节数=" + srcSecs.size() + "，目标章节数=" + tgtSecs.size());
        if (srcSecs.isEmpty() || tgtSecs.isEmpty()) {
            System.err.println("章节树为空，无法构造随机规则。"); System.exit(1);
        }

        // 3) 逐个场景：随机挑选源章节 + 目标锚点，合并并计时
        List<String[]> report = new ArrayList<>();   // scenario, srcNum, tgtNum, rule, sec, outFile, size, status
        for (int s = 1; s <= 7; s++) {
            String[] pick = pickRule(s, srcSecs, tgtSecs, rnd);
            String rule = normName + ":" + pick[0] + "->" + pick[1] + ":sibling";
            String outPath = outDir + "/merge_S" + s + ".docx";
            System.out.println("\n[S" + s + "] 源=" + pick[0] + " 目标锚点=" + pick[1] + " 规则=" + rule);

            long t0 = System.nanoTime();
            int ec = runApp(Arrays.asList("-t", target, "-o", outPath, "--rules", rule),
                            Paths.get("work/large/merge_S" + s + ".log").toFile());
            long ms = (System.nanoTime() - t0) / 1_000_000;
            boolean ok = ec == 0 && Files.exists(Paths.get(outPath));
            long size = ok ? Files.size(Paths.get(outPath)) : -1;
            System.out.println("    -> exit=" + ec + "  耗时=" + ms + "ms (" + (ms/1000.0) + "s)  产物="
                    + (ok ? size + " bytes" : "缺失"));
            report.add(new String[]{ "S" + s, pick[0], pick[1], rule,
                    String.valueOf(ms), outPath, String.valueOf(size), ok ? "OK" : "FAIL" });
        }

        // 4) 写耗时报告
        writeReport(outDir, source, target, seed, report);
        System.out.println("\n===== 完成，耗时报告已写入 " + outDir + "/timing_report.txt =====");
    }

    /** 按场景形状随机挑 (源章节号, 目标锚点号) */
    static String[] pickRule(int s, List<Sec> src, List<Sec> tgt, Random rnd) {
        String tgtNum = pickRandom(tgt, rnd).num; // 目标全是扁平一级章节
        switch (s) {
            case 1: { // 单章：源一级 -> 目标一级
                Sec x = pickByLevel(src, 1, rnd); if (x == null) x = pickRandom(src, rnd);
                return new String[]{ x.num, tgtNum };
            }
            case 2: { // 任意源章节 -> 目标一级（保持目标子节点在后）
                return new String[]{ pickRandom(src, rnd).num, tgtNum };
            }
            case 3: { // 源二级 -> 目标一级（同级插入形）
                Sec x = pickByLevel(src, 2, rnd); if (x == null) x = pickRandom(src, rnd);
                return new String[]{ x.num, tgtNum };
            }
            case 4: { // 源深层子树(>=3 且有子节点) -> 目标一级
                Sec x = pickDeep(src, 3, true, rnd); if (x == null) x = pickRandom(src, rnd);
                return new String[]{ x.num, tgtNum };
            }
            case 5: { // 源更深层(>=4) -> 目标一级
                Sec x = pickDeep(src, 4, false, rnd); if (x == null) x = pickRandom(src, rnd);
                return new String[]{ x.num, tgtNum };
            }
            case 6: { // 源二级提升插入 -> 目标一级（与 S3 不同随机实例）
                Sec x = pickByLevel(src, 2, rnd); if (x == null) x = pickRandom(src, rnd);
                return new String[]{ x.num, tgtNum };
            }
            case 7: { // 源连续兄弟区间 -> 目标一级
                String range = pickRange(src, rnd);
                if (range != null) return new String[]{ range, tgtNum };
                return new String[]{ pickRandom(src, rnd).num, tgtNum }; // 退化：单章
            }
            default:
                return new String[]{ pickRandom(src, rnd).num, tgtNum };
        }
    }

    static Sec pickRandom(List<Sec> list, Random rnd) { return list.get(rnd.nextInt(list.size())); }

    static Sec pickByLevel(List<Sec> list, int level, Random rnd) {
        List<Sec> f = new ArrayList<>();
        for (Sec s : list) if (s.level == level) f.add(s);
        return f.isEmpty() ? null : f.get(rnd.nextInt(f.size()));
    }

    static Sec pickDeep(List<Sec> list, int minLevel, boolean requireChildren, Random rnd) {
        List<Sec> f = new ArrayList<>();
        for (Sec s : list) if (s.level >= minLevel && (!requireChildren || s.children > 0)) f.add(s);
        return f.isEmpty() ? null : f.get(rnd.nextInt(f.size()));
    }

    /** 找一个一级父章节，取其连续子章节区间（3~5 个）返回 "P.a-P.b" */
    static String pickRange(List<Sec> list, Random rnd) {
        for (int tries = 0; tries < 50; tries++) {
            Sec parent = pickByLevel(list, 1, rnd);
            if (parent == null) return null;
            List<Sec> kids = new ArrayList<>();
            for (Sec s : list)
                if (s.level == 2 && s.num.startsWith(parent.num + ".")) kids.add(s);
            if (kids.size() >= 3) {
                int maxLen = Math.min(5, kids.size());
                int len = 3 + rnd.nextInt(maxLen - 2);          // 3..maxLen
                int start = rnd.nextInt(kids.size() - len + 1);
                return kids.get(start).num + "-" + kids.get(start + len - 1).num;
            }
        }
        return null;
    }

    // ---------- 基础设施 ----------

    static String baseName(String p) {
        int i = p.lastIndexOf('/');
        String s = (i >= 0 ? p.substring(i + 1) : p);
        return s.replaceAll("(?i)\\.docx$", "");
    }

    static String buildClasspath() throws IOException {
        if (CP_FILE.isEmpty()) throw new IOException("未设置 MERGER_CP（主模块依赖 classpath 文件）");
        String cp = new String(Files.readAllBytes(Paths.get(CP_FILE)), StandardCharsets.UTF_8)
                        .replace('\\', '/');
        return CLASSES + ";" + FULL_JAR + ";" + cp;
    }

    static int runApp(List<String> appArgs, File log) throws Exception {
        List<String> cmd = new ArrayList<>();
        cmd.add(JAVA); cmd.add(HEAP); cmd.add("-cp"); cmd.add(buildClasspath());
        cmd.add("com.docxmerger.DocxMergerApp");
        cmd.addAll(appArgs);
        ProcessBuilder pb = new ProcessBuilder(cmd);
        pb.environment().put("MSYS_NO_PATHCONV", "1");
        pb.redirectOutput(log);
        pb.redirectErrorStream(true);
        Process p = pb.start();
        return p.waitFor();
    }

    static List<Sec> listSections(String path) throws Exception {
        File log = File.createTempFile("secs", ".txt");
        int ec = runApp(Arrays.asList("--list-sections", path), log);
        if (ec != 0) throw new IOException("list-sections 失败: " + path + " (exit " + ec + ")");
        List<Sec> out = new ArrayList<>();
        // 子进程日志按系统默认编码(GBK)写出，用 ISO_8859_1 读取可避免 MalformedInputException；
        // 我们只需解析 ASCII 的章节号与 level，中文标题文本是否被转义不影响规则构造。
        for (String line : Files.readAllLines(log.toPath(), StandardCharsets.ISO_8859_1)) {
            Matcher m = SEC_RE.matcher(line);
            if (m.find()) {
                out.add(new Sec(m.group(1), m.group(2).trim(),
                                Integer.parseInt(m.group(3)), Integer.parseInt(m.group(5))));
            }
        }
        return out;
    }

    static void writeReport(String outDir, String source, String target, long seed,
                             List<String[]> rows) throws IOException {
        StringBuilder sb = new StringBuilder();
        sb.append("大文件随机合并测试用例 - 耗时报告\n");
        sb.append("生成时间: ").append(new java.util.Date()).append("\n");
        sb.append("source  : ").append(source).append(" (已规范化后合并)\n");
        sb.append("target  : ").append(target).append("\n");
        sb.append("seed    : ").append(seed).append("  (相同 seed 可复现本次随机挑选)\n");
        sb.append("heap    : ").append(HEAP).append("\n");
        sb.append("=========================================================\n");
        sb.append(String.format("%-5s | %-12s | %-10s | %-10s | %-10s | %-8s | %s%n",
                "场景", "源章节", "目标锚点", "耗时(ms)", "产物(bytes)", "状态", "产物路径"));
        long total = 0; int ok = 0;
        for (String[] r : rows) {
            sb.append(String.format("%-5s | %-12s | %-10s | %-10s | %-10s | %-8s | %s%n",
                    r[0], r[1], r[2], r[4], r[6], r[7], r[5]));
            total += Long.parseLong(r[4]);
            if ("OK".equals(r[7])) ok++;
        }
        sb.append("---------------------------------------------------------\n");
        sb.append(String.format("合计: %d/%d 成功, 总耗时 %dms (%.1fs)%n", ok, rows.size(), total, total/1000.0));
        sb.append("\n各场景规则:\n");
        for (String[] r : rows) sb.append("  ").append(r[0]).append(": ").append(r[3]).append("\n");
        sb.append("\n说明: 源文档(1.docx)为扁平 TOC，需先规范化；目标(2.docx)自带标题。\n");
        sb.append("验证方式: 在 Word 打开 merge_S1..S7.docx，Ctrl+A 后 F9 刷新目录，\n");
        sb.append("        确认被插入的源章节出现在目标对应锚点之后且编号/正文正确。\n");
        Files.writeString(Paths.get(outDir + "/timing_report.txt"), sb.toString(), StandardCharsets.UTF_8);
    }
}
