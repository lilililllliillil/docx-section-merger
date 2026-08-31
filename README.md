[English](README_EN.md) | 简体中文

# docx-section-merger

面向**超大 Word 文档（.docx）**的按章节结构化合并工具。把一个或多个源文档的指定章节
（按编号或区间）插入目标文档的锚点章节之后，自动重编号、自动处理层级偏移，并内置
**章节膨胀防护**、**双重编号检测**与**目录规范化**，可稳定处理 **243MB / 4000+ 页**级别的大文件。

基于 Java 17 + Apache POI 5.2.5 实现，提供 CLI、图形界面（GUI）与 **MCP 服务**（stdio / HTTP+SSE）三种使用方式。

## 核心能力

- **按章节精确插入**：支持 `同级（sibling）` 与 `子章节（child）` 两种模式，锚点由目标章节编号定位；
  区间规则（`3.1-3.8`）自动展开并按逆序插入以保持正序，避免后插覆盖前插。
- **自动重编号**：新插入标题按目标位置重编号，被位移的原有兄弟章节**整棵子树**同步重编号，
  深层（4 级+）编号同样正确。
- **章节膨胀防护（lint 预检）**：合并前对源文档做 lint，识别"用 Heading 样式标记正文"等不规范用法，
  自动降级（`outlineLvl=9`），防止合并后目录/导航里凭空多出大量条目。
- **双重编号检测**：识别"文本手打编号 + 样式自动编号"叠加的标题，避免输出出现 `1.1.1 1.1.1` 之类问题。
- **目录规范化（normalize）**：把目录（TOC）与正文标题不匹配的文档，规范化为带真实 Heading 样式的文档。
- **流式性能**：大文件走 StAX 流式抽取/插入，243MB 文档总合并约 **58s**（较纯 DOM 基线 74.5s 快约 22%）。

## 快速开始

要求：JDK 17+、Maven 3.8+。

```bash
# 构建
mvn -o compile -DskipTests          # 主模块（target/classes）
mvn -o -f mcp/pom.xml package -DskipTests   # MCP fat jar（可选，仅用 MCP 时需要）

# 列出章节树（先确认锚点编号；用你自己的 docx，fixtures 样例不入库）
mvn -o exec:java -Dexec.mainClass=com.docxmerger.DocxMergerApp \
  -Dexec.args="--list-sections <你的docx路径>"
```

### CLI 合并

```bash
# 单条规则：把 source.docx 的 1.1 插到 target.docx 的 3.1 之后（默认子章节）
java -jar docx-section-merger.jar -t target.docx -o merged.docx --rules "source.docx:1.1->3.1"

# 同级插入
java -jar docx-section-merger.jar -t target.docx -o merged.docx --rules "source.docx:1.1->3.1:sibling"

# 区间 + 多条规则（逗号分隔）
java -jar docx-section-merger.jar -t target.docx -o merged.docx \
  --rules "a.docx:3.1-3.8->2.2:sibling,b.docx:2->5:child"
```

### 统一启动脚本（tools/merge.sh）

`tools/merge.sh` 是封装好的统一启动器，git-bash / Linux / macOS 通用，自动处理
classpath 顺序（`poi-ooxml-full` 必须排在 `poi-ooxml-lite` 之前）、JDK 路径与
git-bash 路径改写（`MSYS_NO_PATHCONV`）等坑，CLI / GUI / MCP 均可复用。

```bash
./tools/merge.sh --target base.docx --output out.docx --rules "src.docx:1->3:sibling"
./tools/merge.sh --list-sections doc.docx
./tools/merge.sh --normalize doc.docx --output norm.docx
./tools/merge.sh --target base.docx --output out.docx \
  --rules "src.docx:3.1-3.8->2.2:sibling" --normalize-sources
```

脚本内置的默认路径指向开发者本机，**换机器后必须用环境变量覆盖**，
否则会因找不到 jar / classpath 报错（表内默认值按你的环境替换）：

| 环境变量 | 含义 | 默认值（本机示例） |
| --- | --- | --- |
| `MERGER_JAVA` | JDK 的 java 可执行文件 | `java`（走 PATH，或 `<JDK17>/bin/java`） |
| `MERGER_REPO` | 本地 Maven 仓库根（需含 `poi-ooxml-full-5.2.5.jar`） | `<MAVEN_REPOSITORY>`（如 `~/.m2/repository`） |
| `MERGER_CP` | classpath 文件（分号分隔、Windows 反斜杠） | `<CLASS_PATH_FILE>` |
| `MERGER_CLASSES` | 已编译主类目录 | `<项目根>/target/classes` |

例如：

```bash
MERGER_JAVA=/usr/lib/jvm/java-17/bin/java \
MERGER_REPO=$HOME/.m2/repository \
MERGER_CP=/tmp/cp.txt \
./tools/merge.sh --target base.docx --output out.docx --rules "src.docx:1->3:sibling"
```

### rules 语法

```
source.docx:源章节->目标章节[:模式]
```

- `源章节`：单个编号（`3.3`）或区间（`3.1-3.8`）
- `目标章节`：目标文档中的锚点章节编号
- `模式`：`sibling`（插到锚点之后、同级）/ `child`（插到锚点之下、作为末位子章节），省略默认 `child`
- 多条规则以逗号分隔，按书写顺序执行

## 图形界面（GUI）

```bash
java -cp "$(cat <CLASS_PATH_FILE>)" com.docxmerger.gui.MergeGuiApp   # <CLASS_PATH_FILE> 见下节环境变量说明
```

GUI（`MergeGuiApp`）内置：

- 源文件选择 + 章节区间配置，规则可视化编辑（`RuleConfigIO`）
- 合并前 **DocxLinter 预检**，可配置"检测到不规范时自动降级（防章节膨胀）"
- 近期文件记录（`RecentsStore`）、日志实时回显（`GuiLogAppender`）
- **多语言**：支持简体中文 / English，菜单「语言」即时切换（默认跟随系统语言，
  切换后保留已打开的文档与规则）；资源包位于 `src/main/resources/i18n/`

## MCP 服务（Claude / Cursor / qoder 等客户端）

把合并能力暴露为标准 MCP 服务，支持 `stdio`（本地）与 `HTTP+SSE`（远程）两种传输。

提供 3 个工具：

| 工具 | 说明 |
| --- | --- |
| `merge_documents` | 按规则合并：`target`、`output`、`rules`，可选 `normalizeSources` |
| `list_sections` | 打印章节树（编号/标题/层级），用于确认锚点 |
| `normalize_document` | 规范化展平目录的文档为真实 Heading 样式 |

详细接入方式（含 `.mcp.json` 配置、Windows 路径注意事项）见 [`mcp/README.md`](mcp/README.md)。

> MCP server 对 Windows 路径做了自动纠正（`C:/`、`/Users/`、`C/Users/`、相对路径均可），
> 并会将每次调用的原始 `rules`、子进程命令与输出落盘到 `work/mcp-server.log` 便于排查。

仓库根目录提供**脱敏配置模板** [`.mcp.json.example`](.mcp.json.example)（不含本机路径），
复制为 `.mcp.json` 后按占位符替换即可：

| 占位符 | 含义 | 示例值 |
| --- | --- | --- |
| `<JDK17>` | JDK 17 的 `bin` 目录 | `C:/Program Files/Java/jdk-17`（Windows）／`/usr/lib/jvm/java-17`（Linux） |
| `<MAVEN_REPOSITORY>` | 本地 Maven 仓库根（需含 `poi-ooxml-full-5.2.5.jar`） | `~/.m2/repository` |
| `<CLASS_PATH_FILE>` | classpath 文件路径（分号分隔、Windows 反斜杠） | `<PROJECT>/cp.txt` |
| `<PROJECT>` | 项目根目录绝对路径 | `C:/dev/docx-section-merger` |

注意：

- `-Dfile.encoding=UTF-8` 等三个参数强制 UTF-8 输出，避免 Windows JVM 默认 GBK
  导致 `list_sections` 等返回中文乱码。
- 各 `-Ddocx.merger.*` 系统属性会传给 MCP 内部启动的合并子进程，与
  `tools/merge.sh` 的环境变量一一对应。
- 真实的 `.mcp.json`（含本机路径）已被 `.gitignore` 忽略，不会误提交到公开仓库。

## 目录结构

```
src/main/java/com/docxmerger/
├── DocxMergerApp.java      # CLI 入口
├── Launcher.java           # 启动器
├── parser/                 # 规则解析（MergeRule：rules 字符串 -> 结构化规则）
├── extractor/              # 源章节抽取（DOM / StAX 流式）
├── merger/                 # 合并执行（MergeExecutor）
├── renumberer/             # 章节重编号（HeadingRenumberer）
├── normalizer/             # 目录规范化
├── lint/                   # 预检（DocxLinter / DocxNumberingValidator / LintFinding）
├── copier/                 # 元素复制
├── gui/                    # 图形界面（MergeGuiApp 等）
├── model/                  # 数据模型
└── util/                   # 工具类
mcp/                        # MCP 服务模块（独立 pom，产出 fat jar）
tools/                      # 构建/诊断脚本、示例（merge.sh、mcp_stdio_client.py 等）
fixtures/                   # 测试样例 docx（不入库；由 tools/make_*_fixture.py / FixturePrinter 生成）
```

## 测试

```bash
mvn -o test
```

共 **120+ 个测试用例**（当前 124），覆盖：基础/深层/顶层 SIBLING 与 CHILD 合并、多规则与区间（76 节）逆序保序、
章节膨胀回归、双重编号、TOC 规范化、盘符路径解析、大文档端到端合并等场景。
依赖本机真实大文件（如桌面 243MB 文档）的集成/诊断用例在文件缺失时自动跳过（SKIPPED），
不会阻塞 CI；本机验证可加 `-Dtest.docN=<路径>` 传入真实文件。

## 技术栈

- Java 17、Maven
- Apache POI 5.2.5（`poi-ooxml-full`，含 XWPF + XMLBeans 5.2.0）
- StAX 流式处理（大文件路径）
- JUnit 5（测试）
- Spring Boot WebFlux（仅 MCP HTTP 传输）

## 注意事项

- 合并大文件建议先对源文档做 `normalize_document` 或启用 `--normalize-sources`，可显著降低章节膨胀风险。
- Word 打开合并产物后，按 `Ctrl+A` 再 `F9` 刷新目录（TOC）以显示最新的章节编号。
