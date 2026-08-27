package com.docxmerger.mcp;

import io.modelcontextprotocol.json.McpJsonMapper;
import io.modelcontextprotocol.json.jackson3.JacksonMcpJsonMapper;
import io.modelcontextprotocol.server.McpServer;
import io.modelcontextprotocol.server.McpSyncServer;
import io.modelcontextprotocol.server.McpSyncServerExchange;
import io.modelcontextprotocol.server.transport.StdioServerTransportProvider;
import io.modelcontextprotocol.server.transport.WebFluxSseServerTransportProvider;
import io.modelcontextprotocol.spec.McpSchema;
import io.modelcontextprotocol.spec.McpSchema.CallToolResult;
import io.modelcontextprotocol.spec.McpSchema.JsonSchema;
import io.modelcontextprotocol.spec.McpSchema.ServerCapabilities;
import io.modelcontextprotocol.spec.McpSchema.TextContent;
import io.modelcontextprotocol.spec.McpSchema.Tool;
import io.modelcontextprotocol.spec.McpServerTransportProvider;
import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;
import org.springframework.context.annotation.Bean;
import org.springframework.web.reactive.function.server.RouterFunction;
import reactor.core.publisher.Mono;
import tools.jackson.databind.json.JsonMapper;

import java.io.BufferedReader;
import java.io.File;
import java.io.InputStreamReader;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardOpenOption;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;
import java.util.Map;
import java.util.concurrent.CountDownLatch;

/**
 * MCP server wrapping the docx-section-merger.
 *
 * <p>Transports (user-selectable via {@code --transport}):
 * <ul>
 *   <li>{@code stdio} (default) — for local clients such as Claude Desktop / Cursor.</li>
 *   <li>{@code http}  — Spring WebFlux HTTP + SSE endpoint at {@code /mcp}.</li>
 * </ul>
 *
 * <p>Each tool shells out to {@code tools/merge.sh} (or {@code tools/merge.bat} on Windows),
 * reusing the exact classpath / JDK wiring that is already verified for the merger.
 */
public class DocxMergerMcpApp {

    /** Holds the WebFlux transport so the Spring config can expose its router function. */
    private static WebFluxSseServerTransportProvider httpTransport;

    /** MCP 调用诊断日志：记录 qoder/客户端实际传入的参数与子进程输出，便于排查传参问题。
     *  位置可用 -Ddocx.merger.log 覆盖，默认落在项目根 work/ 下（由 jar 位置向上探测）。 */
    private static final Path MCP_LOG = Path.of(
            System.getProperty("docx.merger.log", defaultMcpLogPath()));

    private static String defaultMcpLogPath() {
        File root = findProjectRoot();
        return root != null ? new File(root, "work/mcp-server.log").getPath() : "work/mcp-server.log";
    }

    private static synchronized void mlog(String fmt, Object... args) {
        try {
            String ts = LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss.SSS"));
            String line = "[" + ts + "] " + String.format(fmt, args) + System.lineSeparator();
            Files.writeString(MCP_LOG, line, StandardCharsets.UTF_8,
                    StandardOpenOption.CREATE, StandardOpenOption.APPEND);
        } catch (Exception ignored) { /* 日志失败不影响主流程 */ }
    }

    public static void main(String[] args) throws Exception {
        String transport = "stdio";
        int port = 8080;
        for (int i = 0; i < args.length; i++) {
            if ("--transport".equals(args[i]) && i + 1 < args.length) {
                transport = args[++i];
            } else if ("--port".equals(args[i]) && i + 1 < args.length) {
                port = Integer.parseInt(args[++i]);
            }
        }

        McpJsonMapper mapper = new JacksonMcpJsonMapper(JsonMapper.builder().build());

        Tool mergeTool = tool(
                "merge_documents",
                "合并文档",
                "将源文档的一个或多个章节按规则插入到目标文档中，输出合并后的 .docx。"
                        + "rules 形如 \"src.docx:3.1-3.8->2.2:sibling\"（逗号分隔多条；支持区间 3.1-3.8）。"
                        + "Windows 上源/目标路径支持多种写法（C:/Users/...、/Users/...、C/Users/... 均会自动纠正），"
                        + "也可使用相对项目根的路径或正斜杠绝对路径。",
                Map.of(
                        "target", Map.of("type", "string",
                                "description", "目标 .docx 路径（建议相对项目根，或正斜杠绝对路径）"),
                        "output", Map.of("type", "string",
                                "description", "输出 .docx 路径"),
                        "rules", Map.of("type", "string",
                                "description", "合并规则 source:section->target[:mode]，逗号分隔，支持区间"),
                        "normalizeSources", Map.of("type", "boolean",
                                "description", "（可选）合并前在内存中规范化各源文档的展平目录，默认 false")
                ),
                List.of("target", "output", "rules"));

        Tool listTool = tool(
                "list_sections",
                "列出章节",
                "打印指定 .docx 的章节树（编号 / 标题 / 层级），用于确认插入锚点。",
                Map.of("file", Map.of("type", "string",
                        "description", "要分析的 .docx 路径")),
                List.of("file"));

        Tool normalizeTool = tool(
                "normalize_document",
                "规范化文档",
                "将展平目录（TOC 文本与正文不匹配）的 .docx 规范化为带真实 Heading 样式的文档，"
                        + "输出新文件。供后续按章节互插前使用。",
                Map.of(
                        "file", Map.of("type", "string", "description", "要规范化的 .docx 路径"),
                        "output", Map.of("type", "string", "description", "规范化后的输出 .docx 路径")
                ),
                List.of("file", "output"));

        if ("http".equalsIgnoreCase(transport)) {
            // 注意：WebFluxSseServerTransportProvider 的路由用 messageEndpoint/sseEndpoint
            // 直接作路径模式，而发给客户端的 endpoint 事件 = baseUrl + messageEndpoint。
            // 因此 baseUrl 必须设为 "/"（或空），且端点用绝对路径，否则事件地址与路由不匹配（404）。
            httpTransport = WebFluxSseServerTransportProvider.builder()
                    .basePath("/")
                    .messageEndpoint("/mcp/message")
                    .sseEndpoint("/mcp/sse")
                    .jsonMapper(mapper)
                    .build();

            McpSyncServer server = buildServer(httpTransport, mapper, mergeTool, listTool, normalizeTool);

            SpringApplication app = new SpringApplication(WebConfig.class);
            app.run("--server.port=" + port);

            Runtime.getRuntime().addShutdownHook(new Thread(server::closeGracefully));
            // Spring Boot keeps the process alive; closeGracefully on SIGTERM.
        } else {
            StdioServerTransportProvider transportProvider = new StdioServerTransportProvider(mapper);
            McpSyncServer server = buildServer(transportProvider, mapper, mergeTool, listTool, normalizeTool);

            CountDownLatch latch = new CountDownLatch(1);
            Runtime.getRuntime().addShutdownHook(new Thread(() -> {
                server.closeGracefully();
                latch.countDown();
            }));
            latch.await();
        }
    }

    private static McpSyncServer buildServer(McpServerTransportProvider transportProvider,
                                             McpJsonMapper mapper,
                                             Tool mergeTool, Tool listTool, Tool normalizeTool) {
        return McpServer.sync(transportProvider)
                .serverInfo("docx-merger-mcp", "1.0.0")
                .capabilities(ServerCapabilities.builder().tools(true).build())
                .tool(mergeTool, DocxMergerMcpApp::handleMerge)
                .tool(listTool, DocxMergerMcpApp::handleList)
                .tool(normalizeTool, DocxMergerMcpApp::handleNormalize)
                .build();
    }

    // ------------------------------------------------------------------ tools

    private static CallToolResult handleMerge(McpSyncServerExchange exchange, Map<String, Object> req) {
        String target = fixInputPath(str(req, "target"), "");
        String output = normPath(str(req, "output"));
        String peerDir = target != null ? new File(target).getParent() : "";
        String rules = str(req, "rules");
        String fixedRules = fixRulePaths(rules, peerDir);
        boolean normalizeSources = bool(req, "normalizeSources");

        List<String> cargs = new ArrayList<>();
        cargs.add("--target");
        cargs.add(target);
        cargs.add("--output");
        cargs.add(output);
        cargs.add("--rules");
        cargs.add(fixedRules);
        if (normalizeSources) {
            cargs.add("--normalize-sources");
        }
        if (!rules.equals(fixedRules)) {
            mlog("  [path-fix] 原始 rules=[%s]", rules);
            mlog("  [path-fix] 纠正后 rules=[%s]", fixedRules);
        }
        mlog("merge_documents target=[%s] output=[%s] rules=[%s] normalizeSources=%s",
                target, output, fixedRules, normalizeSources);
        return runLauncher(cargs);
    }

    private static CallToolResult handleList(McpSyncServerExchange exchange, Map<String, Object> req) {
        List<String> cargs = new ArrayList<>();
        cargs.add("--list-sections");
        String file = fixInputPath(str(req, "file"), "");
        cargs.add(file);
        mlog("list_sections file=[%s]", file);
        return runLauncher(cargs);
    }

    private static CallToolResult handleNormalize(McpSyncServerExchange exchange, Map<String, Object> req) {
        List<String> cargs = new ArrayList<>();
        cargs.add("--normalize");
        String file = fixInputPath(str(req, "file"), "");
        cargs.add(file);
        cargs.add("--output");
        cargs.add(normPath(str(req, "output")));
        mlog("normalize_document file=[%s] output=[%s]",
                file, normPath(str(req, "output")));
        return runLauncher(cargs);
    }

    // -------------------------------------------------------------- launcher

    private static CallToolResult runLauncher(List<String> toolArgs) {
        try {
            List<String> cmd = buildCommand(toolArgs);
            mlog("launch cmd: %s", String.join(" ", cmd));
            ProcessBuilder pb = new ProcessBuilder(cmd);
            pb.directory(findProjectRoot());
            pb.redirectErrorStream(true);
            Process p = pb.start();

            StringBuilder sb = new StringBuilder();
            try (BufferedReader r = new BufferedReader(
                    new InputStreamReader(p.getInputStream(), StandardCharsets.UTF_8))) {
                String line;
                while ((line = r.readLine()) != null) {
                    sb.append(line).append('\n');
                }
            }
            int code = p.waitFor();
            boolean ok = code == 0;
            String out = sb.toString();
            mlog("launch exit=%d ok=%s output:\n%s", code, ok, out);
            if (out.isBlank()) {
                out = ok ? "操作完成（无输出）。" : "进程退出码 " + code + "（无输出）。";
            }
            return new CallToolResult(List.of(new TextContent(out)), !ok);
        } catch (Exception e) {
            return new CallToolResult(
                    List.of(new TextContent("执行合并启动器失败: " + e)), true);
        }
    }

    /**
     * Builds the OS process command for a tool invocation.
     *
     * <p>Default: invoke the merger directly via {@code java -cp <classpath> com.docxmerger.DocxMergerApp}
     * (no shell needed, works identically on Windows/Linux/macOS). This avoids the trap where a
     * Windows JVM's {@code CreateProcess} resolves {@code bash} to a WSL/Linux bash that cannot run
     * Windows-style {@code D:/...} paths.
     *
     * <p>If {@code DOCX_MERGER_LAUNCHER} (or {@code -Ddocx.merger.launcher}) is set, it is used verbatim
     * (e.g. {@code "bash tools/merge.sh"}) for environments that prefer the shell launcher.
     */
    private static List<String> buildCommand(List<String> toolArgs) {
        String launcher = firstNonBlank(
                System.getProperty("docx.merger.launcher"),
                System.getenv("DOCX_MERGER_LAUNCHER"));
        if (launcher != null && !launcher.isBlank()) {
            List<String> cmd = new ArrayList<>(Arrays.asList(launcher.trim().split("\\s+")));
            cmd.addAll(toolArgs);
            return cmd;
        }
        return buildJavaCommand(toolArgs);
    }

    private static List<String> buildJavaCommand(List<String> toolArgs) {
        File root = findProjectRoot();
        String java = firstNonBlank(System.getProperty("docx.merger.java"),
                System.getenv("DOCX_MERGER_JAVA"), "java");
        String repo = firstNonBlank(System.getProperty("docx.merger.repo"),
                System.getenv("DOCX_MERGER_REPO"), "");
        String cpFile = firstNonBlank(System.getProperty("docx.merger.cp"),
                System.getenv("DOCX_MERGER_CP"), "");
        String classes = firstNonBlank(System.getProperty("docx.merger.classes"),
                System.getenv("DOCX_MERGER_CLASSES"),
                new File(root, "target/classes").getAbsolutePath());

        String full = repo.isEmpty() ? null : findPoiFull(repo);
        String baseCp = cpFile.isEmpty() ? null : readCpFile(cpFile);
        if (full == null) {
            throw new IllegalStateException("找不到 poi-ooxml-full jar"
                    + (repo.isEmpty()
                    ? "：未配置 Maven 仓库，请通过 DOCX_MERGER_REPO / -Ddocx.merger.repo 指定"
                    : "（在 " + repo + " 下）")
                    + "，要求仓库含 org/apache/poi/poi-ooxml-full/5.2.5/poi-ooxml-full-5.2.5.jar");
        }
        if (baseCp == null) {
            throw new IllegalStateException("classpath 文件不可用"
                    + (cpFile.isEmpty()
                    ? "：未配置，请通过 DOCX_MERGER_CP / -Ddocx.merger.cp 指定主模块依赖 classpath 文件"
                    : "：" + cpFile)
                    + "（可由主模块 mvn compile 生成）");
        }
        String fullCp = (classes + ";" + full + ";" + baseCp).replace('\\', '/');

        List<String> cmd = new ArrayList<>();
        cmd.add(java);
        cmd.add("-Dfile.encoding=UTF-8");
        cmd.add("-Dsun.stdout.encoding=UTF-8");
        cmd.add("-Dsun.stderr.encoding=UTF-8");
        cmd.add("-cp");
        cmd.add(fullCp);
        cmd.add("com.docxmerger.DocxMergerApp");
        cmd.addAll(toolArgs);
        return cmd;
    }

    private static String findPoiFull(String repo) {
        File dir = new File(repo, "org/apache/poi/poi-ooxml-full/5.2.5");
        File[] jars = dir.listFiles((d, n) -> n.endsWith(".jar"));
        if (jars != null && jars.length > 0) {
            return jars[0].getAbsolutePath();
        }
        return null;
    }

    private static String readCpFile(String cpFile) {
        try {
            Path p = new File(cpFile).toPath();
            if (!Files.exists(p)) {
                return null;
            }
            return new String(Files.readAllBytes(p), StandardCharsets.UTF_8).replace('\\', '/').trim();
        } catch (Exception e) {
            return null;
        }
    }

    private static String firstNonBlank(String... vals) {
        for (String v : vals) {
            if (v != null && !v.isBlank()) {
                return v;
            }
        }
        return null;
    }

    private static File findProjectRoot() {
        String home = System.getProperty("docx.merger.home") != null
                ? System.getProperty("docx.merger.home")
                : System.getenv("DOCX_MERGER_HOME");
        if (home != null && !home.isBlank()) {
            File f = new File(home);
            if (new File(f, "tools/merge.sh").isFile() || new File(f, "tools/merge.bat").isFile()) {
                return f;
            }
        }
        try {
            File jar = new File(DocxMergerMcpApp.class.getProtectionDomain()
                    .getCodeSource().getLocation().toURI());
            File dir = jar.isFile() ? jar.getParentFile() : jar;
            for (File cur = dir; cur != null; cur = cur.getParentFile()) {
                if (new File(cur, "tools/merge.sh").isFile()
                        || new File(cur, "tools/merge.bat").isFile()) {
                    return cur;
                }
            }
        } catch (Exception ignored) {
            // fall through to user.dir
        }
        return new File(System.getProperty("user.dir"));
    }

    // ------------------------------------------------------------- helpers

    private static Tool tool(String name, String title, String desc,
                             Map<String, Object> props, List<String> required) {
        JsonSchema schema = new JsonSchema("object", props, required, false, null, null);
        return Tool.builder()
                .name(name)
                .title(title)
                .description(desc)
                .inputSchema(schema)
                .build();
    }

    private static String str(Map<String, Object> r, String k) {
        Object v = r.get(k);
        return v == null ? null : v.toString();
    }

    private static boolean bool(Map<String, Object> r, String k) {
        Object v = r.get(k);
        return v instanceof Boolean && (Boolean) v;
    }

    /**
     * 规范化文件路径：反斜杠转正斜杠，并修复 Windows 上常见的几种 LLM/客户端生成的畸形路径：
     * <ul>
     *   <li>{@code C/Users/...} → {@code C:/Users/...}（盘符后缺冒号）</li>
     *   <li>{@code /Users/...}  → {@code C:/Users/...}（Unix 风格家目录，按 C 盘处理）</li>
     * </ul>
     * 仅在 Windows 上做盘符修复，避免影响非 Windows 客户端。
     */
    private static String normPath(String p) {
        if (p == null) return null;
        String s = p.replace('\\', '/');
        boolean isWindows = System.getProperty("os.name", "").toLowerCase().contains("win");
        if (!isWindows) return s;
        // 盘符后缺冒号：C/Users/... -> C:/Users/...
        s = s.replaceAll("^([A-Za-z])/", "$1:/");
        // Unix 风格家目录：/Users/... -> C:/Users/...
        if (s.startsWith("/Users/") || s.equals("/Users")) {
            s = "C:" + s;
        }
        return s;
    }

    /** 对 rules 字符串中每条规则的「源文件路径」部分做 Windows 路径纠正（目标侧仅含章节号，不动）。 */
    private static String fixRulePaths(String rules, String peerDir) {
        if (rules == null) return null;
        String[] rulesArr = rules.split(",", -1);
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < rulesArr.length; i++) {
            if (i > 0) sb.append(',');
            sb.append(fixOneRule(rulesArr[i], peerDir));
        }
        return sb.toString();
    }

    private static String fixOneRule(String rule, String peerDir) {
        String[] sides = rule.split("->", -1);
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < sides.length; i++) {
            if (i > 0) sb.append("->");
            if (i == 0) {
                // 源侧形如 file:section（或 file:start-end）；只修正文件路径部分，保留章节号
                String src = sides[i];
                int sep = indexOfPathSectionColon(src);
                if (sep < 0) {
                    sb.append(fixInputPath(src, peerDir));
                } else {
                    String file = src.substring(0, sep);
                    String section = src.substring(sep); // 含前导 ':'
                    sb.append(fixInputPath(file, peerDir)).append(section);
                }
            } else {
                sb.append(sides[i]);
            }
        }
        return sb.toString();
    }

    /**
     * 盘符感知地定位「文件路径 : 章节号」分隔冒号：跳过 Windows 盘符冒号（X:），
     * 取第一个后接数字的冒号作为分隔符。与主模块 MergeRule.indexOfPathSectionColon 保持一致。
     */
    private static int indexOfPathSectionColon(String s) {
        int i = 0;
        if (s.length() >= 2 && Character.isLetter(s.charAt(0)) && s.charAt(1) == ':') {
            i = 2; // 跳过盘符冒号
        }
        int idx = s.indexOf(':', i);
        while (idx >= 0) {
            if (idx + 1 < s.length() && Character.isDigit(s.charAt(idx + 1))) {
                return idx;
            }
            idx = s.indexOf(':', idx + 1);
        }
        return -1;
    }

    /** 输入文件路径：先做 Windows 格式纠正，若仍不存在则回退到同级目录/桌面/用户主目录/项目根尝试解析。 */
    private static String fixInputPath(String p, String peerDir) {
        String fixed = normPath(p);
        if (fixed == null) return null;
        if (new File(fixed).isFile()) return fixed;
        String home = System.getProperty("user.home", "");
        String[] bases = { peerDir, home + "/Desktop", home,
                findProjectRoot() != null ? findProjectRoot().toString() : "" };
        for (String b : bases) {
            if (b == null || b.isEmpty()) continue;
            File cand = new File(b, fixed);
            if (cand.isFile()) {
                return cand.getPath().replace('\\', '/');
            }
        }
        return fixed;
    }

    // ----------------------------------------------------------- spring cfg

    @SpringBootApplication
    public static class WebConfig {
        @Bean
        public RouterFunction<?> mcpRouter() {
            return httpTransport.getRouterFunction();
        }
    }
}
