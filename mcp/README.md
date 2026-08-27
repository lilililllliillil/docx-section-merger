# docx-merger-mcp — 文档章节合并的 MCP 服务

把 `docx-section-merger` 的合并能力暴露为 **MCP（Model Context Protocol）** 服务，
让 Claude Desktop / Cursor / 任意支持 MCP 的客户端（本地 stdio 或远程 HTTP+SSE）直接调用。

## 提供的工具（3 个）

| 工具 | 参数 | 说明 |
| --- | --- | --- |
| `merge_documents` | `target`(目标 docx)、`output`(输出 docx)、`rules`(合并规则)、可选 `normalizeSources`(bool) | 按规则把源文档章节插入目标文档。 |
| `list_sections` | `file`(docx 路径) | 打印章节树（编号/标题/层级），用于确认插入锚点。 |
| `normalize_document` | `file`(docx 路径)、`output`(输出 docx) | 把展平目录（TOC 与正文不匹配）的文档规范化为带真实 Heading 样式的文档，供后续按章节互插前使用。 |

`rules` 形如 `"src.docx:3.1-3.8->2.2:sibling"`（逗号分隔多条；支持区间 `3.1-3.8`）。
**注意：`rules` 中的源文件路径不要含盘符冒号（如 `C:`）**，建议用相对项目根的路径或正斜杠绝对路径（如 `fixtures/A.docx`）。

## 构建

```bash
# 在项目根目录执行
bash tools/mvn.sh -f mcp/pom.xml package -B
# 产物： mcp/target/docx-merger-mcp-server.jar  (自包含 fat jar，约 27MB)
```

> 主合并器模块需先编译（`target/classes` 存在），并且需要一份主模块依赖的 classpath 文件
> （由主模块构建生成，路径可通过 `DOCX_MERGER_CP` / `-Ddocx.merger.cp` 指定）。

## 合并器 classpath 接线（重要）

MCP 服务本身是 Java，它**不会**把整个 docx 合并器打进 fat jar；执行工具时，服务会用
`ProcessBuilder` 调起：

```
<JAVA> -cp <target/classes>;<poi-ooxml-full>;<cp.txt> com.docxmerger.DocxMergerApp <工具参数>
```

以下环境变量 / JVM 系统属性控制这条命令（均可选；找不到时回退到默认值）：

| 变量 | 默认 | 作用 |
| --- | --- | --- |
| `DOCX_MERGER_JAVA` / `-Ddocx.merger.java` | `java` | 用来跑合并器的 JDK `java` 路径 |
| `DOCX_MERGER_REPO` / `-Ddocx.merger.repo` | `<MAVEN_REPOSITORY>` | Maven 仓库（用于定位 `poi-ooxml-full`） |
| `DOCX_MERGER_CP` / `-Ddocx.merger.cp` | `<CLASS_PATH_FILE>` | 主模块依赖 classpath 文件 |
| `DOCX_MERGER_CLASSES` / `-Ddocx.merger.classes` | `<项目根>/target/classes` | 主模块编译产物目录 |
| `DOCX_MERGER_HOME` / `-Ddocx.merger.home` | 自动探测（从 jar 位置向上找含 `tools/merge.sh` 的目录） | 项目根（工具的工作目录） |
| `DOCX_MERGER_LAUNCHER` / `-Ddocx.merger.launcher` | 空（走上面 Java-direct 模式） | 若设置，则直接用它调起（如 `"bash tools/merge.sh"`） |

> 默认 **Java-direct 模式** 直接拼 `java -cp ...`，避免 Windows JVM 的 `CreateProcess` 把
> `bash` 解析成 WSL/Linux bash 导致路径错误。
>
> 表格中 `<...>` 占位符请按你的环境替换；代码内置的默认路径指向开发者本机，
> 公开发布时建议通过环境变量 / 系统属性显式指定。

## 用法一：stdio（本地客户端，如 Claude Desktop / Cursor）

在客户端的 `mcpServers` 配置中加入（把 `<...>` 占位符换成你的本机路径，与根目录
`.mcp.json.example` 一致）：

```json
{
  "mcpServers": {
    "docx-merger": {
      "command": "<JDK17>/bin/java",
      "args": [
        "-Ddocx.merger.java=<JDK17>/bin/java",
        "-Ddocx.merger.repo=<MAVEN_REPOSITORY>",
        "-Ddocx.merger.cp=<CLASS_PATH_FILE>",
        "-Ddocx.merger.classes=<PROJECT>/target/classes",
        "-jar",
        "<PROJECT>/mcp/target/docx-merger-mcp-server.jar",
        "--transport", "stdio"
      ]
    }
  }
}
```

| 占位符 | 含义 |
| --- | --- |
| `<JDK17>` | JDK 17 的 `bin` 目录（如 `C:/Program Files/Java/jdk-17`） |
| `<MAVEN_REPOSITORY>` | 本地 Maven 仓库根（需含 `poi-ooxml-full-5.2.5.jar`） |
| `<CLASS_PATH_FILE>` | 主模块依赖 classpath 文件路径 |
| `<PROJECT>` | 项目根目录绝对路径 |

也可在命令行手动验证：

```bash
printf '%s\n' '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{},"clientInfo":{"name":"c","version":"1"}}}' \
  | java -Ddocx.merger.java=... -Ddocx.merger.cp=... -Ddocx.merger.classes=... -jar mcp/target/docx-merger-mcp-server.jar --transport stdio
```

## 用法二：HTTP + SSE（远程 / 多客户端）

启动服务（默认端口 8080，可用 `--port` 指定）：

```bash
java -Ddocx.merger.java=... -Ddocx.merger.cp=... -Ddocx.merger.classes=... \
  -jar mcp/target/docx-merger-mcp-server.jar --transport http --port 18080
```

- SSE 端点： `http://<host>:<port>/mcp/sse`
- 消息端点： `http://<host>:<port>/mcp/message?sessionId=<id>`（由 SSE 握手时返回的 `endpoint` 事件给出，客户端据此 POST JSON-RPC 请求）

客户端（如支持 SSE 的 MCP 客户端）连接到 SSE 端点，收到 `endpoint` 事件后向其中的 `message` URL POST 请求，
响应通过 SSE 流回传。已用 curl + Python 客户端验证 `initialize` / `tools/list` / 三个 `tools/call` 全部 HTTP 200、结果正确。

## 已知事项

- 合并时控制台可能打印一行 `WARN ... getStyles() is null` 的非致命告警（目标文档缺 `styles.xml` 时），
  不影响合并结果与正确性（已正确重编号）。
- 源文件路径在 `rules` 中不要带 `C:` 冒号（首冒号会被当成 source:section 分隔符）。
