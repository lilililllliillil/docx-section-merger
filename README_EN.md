English | [简体中文](README.md)

# docx-section-merger

A structured, section-based merging tool for **very large Word documents (.docx)**. Insert one or more specified sections (by number or range) from source document(s) after an anchor section in a target document, with automatic renumbering, automatic level-offset handling, plus built-in **section-bloat protection**, **dual-numbering detection**, and **table-of-contents (TOC) normalization**. Handles large files at the **243MB / 4000+ page** level stably.

Built on Java 17 + Apache POI 5.2.5. Provides three usage modes: CLI, graphical UI (GUI), and **MCP server** (stdio / HTTP+SSE).

## Core Capabilities

- **Precise section insertion**: supports both `sibling` and `child` modes; the anchor is located by the target section number. Range rules (`3.1-3.8`) auto-expand and are inserted in reverse order to preserve forward order and avoid later inserts overwriting earlier ones.
- **Automatic renumbering**: newly inserted headings are renumbered to their target position; the **entire subtree** of displaced sibling sections is renumbered in sync, including deep (level 4+) numbering.
- **Section-bloat protection (lint pre-check)**: before merging, lint the source document to detect non-standard usage such as marking body text with Heading styles, and auto-downgrade (`outlineLvl=9`) to prevent a flood of spurious entries appearing in the merged TOC/navigation.
- **Dual-numbering detection**: detects headings where "hand-typed text numbering + style auto-numbering" overlap, avoiding outputs like `1.1.1 1.1.1`.
- **TOC normalization**: normalizes documents whose TOC and body headings don't match into documents with real Heading styles.
- **Streaming performance**: large files use StAX streaming extraction/insertion; a 243MB document merges in about **58s** (≈22% faster than the pure-DOM baseline of 74.5s).

## Quick Start

Requirements: JDK 17+, Maven 3.8+.

```bash
# Build
mvn -o compile -DskipTests          # main module (target/classes)
mvn -o -f mcp/pom.xml package -DskipTests   # MCP fat jar (optional, only needed for MCP)

# List the section tree (confirm the anchor number first; use your own docx — fixtures samples are not in the repo)
mvn -o exec:java -Dexec.mainClass=com.docxmerger.DocxMergerApp \
  -Dexec.args="--list-sections <path-to-your-docx>"
```

### CLI Merge

```bash
# Single rule: insert 1.1 of source.docx after 3.1 of target.docx (default: child)
java -jar docx-section-merger.jar -t target.docx -o merged.docx --rules "source.docx:1.1->3.1"

# Sibling insertion
java -jar docx-section-merger.jar -t target.docx -o merged.docx --rules "source.docx:1.1->3.1:sibling"

# Range + multiple rules (comma-separated)
java -jar docx-section-merger.jar -t target.docx -o merged.docx \
  --rules "a.docx:3.1-3.8->2.2:sibling,b.docx:2->5:child"
```

### Unified launcher (tools/merge.sh)

`tools/merge.sh` is a packaged unified launcher, compatible with git-bash / Linux / macOS. It automatically handles classpath ordering (`poi-ooxml-full` must come before `poi-ooxml-lite`), the JDK path, and git-bash path rewriting (`MSYS_NO_PATHCONV`) pitfalls. Reusable for CLI / GUI / MCP.

```bash
./tools/merge.sh --target base.docx --output out.docx --rules "src.docx:1->3:sibling"
./tools/merge.sh --list-sections doc.docx
./tools/merge.sh --normalize doc.docx --output norm.docx
./tools/merge.sh --target base.docx --output out.docx \
  --rules "src.docx:3.1-3.8->2.2:sibling" --normalize-sources
```

The script's built-in default paths point to the developer's local machine, **so you must override them with environment variables after switching machines** — otherwise it errors out (cannot find jar / classpath). Replace the default values in the table with your own environment:

| Environment Variable | Meaning | Default (local example) |
| --- | --- | --- |
| `MERGER_JAVA` | JDK's `java` executable | `java` (uses PATH, or `<JDK17>/bin/java`) |
| `MERGER_REPO` | local Maven repository root (must contain `poi-ooxml-full-5.2.5.jar`) | `<MAVEN_REPOSITORY>` (e.g. `~/.m2/repository`) |
| `MERGER_CP` | classpath file (semicolon-separated, Windows backslashes) | `<CLASS_PATH_FILE>` |
| `MERGER_CLASSES` | compiled main-class directory | `<PROJECT_ROOT>/target/classes` |

Example:

```bash
MERGER_JAVA=/usr/lib/jvm/java-17/bin/java \
MERGER_REPO=$HOME/.m2/repository \
MERGER_CP=/tmp/cp.txt \
./tools/merge.sh --target base.docx --output out.docx --rules "src.docx:1->3:sibling"
```

### rules syntax

```
source.docx:source-section->target-section[:mode]
```

- `source-section`: a single number (`3.3`) or a range (`3.1-3.8`)
- `target-section`: the anchor section number in the target document
- `mode`: `sibling` (insert after the anchor, same level) / `child` (insert under the anchor, as the last child section); omitted defaults to `child`
- multiple rules are comma-separated and executed in written order

## Graphical UI (GUI)

```bash
java -cp "$(cat <CLASS_PATH_FILE>)" com.docxmerger.gui.MergeGuiApp   # <CLASS_PATH_FILE> see environment-variable notes above
```

The GUI (`MergeGuiApp`) has built-in:

- Source file selection + section-range configuration, with visual rule editing (`RuleConfigIO`)
- **DocxLinter pre-check** before merging, configurable to "auto-downgrade on detecting non-standard usage (prevent section bloat)"
- Recent files (`RecentsStore`), real-time log echo (`GuiLogAppender`)
- **Multi-language**: Simplified Chinese / English, instant switch via the "Language" menu (defaults to system language; preserves opened documents and rules after switching); resource bundles live in `src/main/resources/i18n/`

## MCP Server (for clients like Claude / Cursor / qoder)

Exposes the merging capability as a standard MCP server, supporting both `stdio` (local) and `HTTP+SSE` (remote) transports.

Provides 3 tools:

| Tool | Description |
| --- | --- |
| `merge_documents` | merge by rules: `target`, `output`, `rules`, optional `normalizeSources` |
| `list_sections` | print the section tree (number/title/level), for confirming anchors |
| `normalize_document` | normalize a document whose TOC was flattened into real Heading styles |

For detailed setup (including `.mcp.json` config and Windows path notes), see [`mcp/README.md`](mcp/README.md).

> The MCP server auto-corrects Windows paths (`C:/`, `/Users/`, `C/Users/`, relative paths all work), and persists the raw `rules`, subprocess commands, and output of each call to `work/mcp-server.log` for troubleshooting.

The repo root provides a **desensitized config template** [`.mcp.json.example`](.mcp.json.example) (no local paths). Copy it to `.mcp.json` and replace the placeholders:

| Placeholder | Meaning | Example value |
| --- | --- | --- |
| `<JDK17>` | JDK 17's `bin` directory | `C:/Program Files/Java/jdk-17` (Windows) / `/usr/lib/jvm/java-17` (Linux) |
| `<MAVEN_REPOSITORY>` | local Maven repository root (must contain `poi-ooxml-full-5.2.5.jar`) | `~/.m2/repository` |
| `<CLASS_PATH_FILE>` | classpath file path (semicolon-separated, Windows backslashes) | `<PROJECT>/cp.txt` |
| `<PROJECT>` | project root absolute path | `C:/dev/docx-section-merger` |

Notes:

- The three parameters including `-Dfile.encoding=UTF-8` force UTF-8 output, avoiding Chinese garbling in returns like `list_sections` caused by the Windows JVM's default GBK encoding.
- Each `-Ddocx.merger.*` system property is passed to the merge subprocess launched internally by the MCP, mapping one-to-one with the environment variables in `tools/merge.sh`.
- The real `.mcp.json` (containing local paths) is ignored by `.gitignore` and will not be mistakenly committed to the public repo.

## Directory Structure

```
src/main/java/com/docxmerger/
├── DocxMergerApp.java      # CLI entry
├── Launcher.java           # Launcher
├── parser/                 # rule parsing (MergeRule: rules string -> structured rule)
├── extractor/              # source section extraction (DOM / StAX streaming)
├── merger/                 # merge execution (MergeExecutor)
├── renumberer/             # section renumbering (HeadingRenumberer)
├── normalizer/             # TOC normalization
├── lint/                   # pre-check (DocxLinter / DocxNumberingValidator / LintFinding)
├── copier/                 # element copying
├── gui/                    # graphical UI (MergeGuiApp, etc.)
├── model/                  # data model
└── util/                   # utilities
mcp/                        # MCP server module (standalone pom, produces fat jar)
tools/                      # build/diagnostic scripts, examples (merge.sh, mcp_stdio_client.py, etc.)
fixtures/                   # test sample docx (not committed to the repo; generated by tools/make_*_fixture.py / FixturePrinter)
```

## Testing

```bash
mvn -o test
```

**120+ test cases** (currently 124), covering: basic / deep / top-level SIBLING and CHILD merges, multi-rule and range (76 sections) reverse-order preservation, section-bloat regression, dual numbering, TOC normalization, drive-letter path parsing, large-document end-to-end merge, and more.
Integration / diagnostic cases that depend on real large local files (e.g. a 243MB desktop document) auto-skip (SKIPPED) when the file is absent and won't block CI; pass real files locally with `-Dtest.docN=<path>`.

## Tech Stack

- Java 17, Maven
- Apache POI 5.2.5 (`poi-ooxml-full`, with XWPF + XMLBeans 5.2.0)
- StAX streaming (large-file path)
- JUnit 5 (testing)
- Spring Boot WebFlux (MCP HTTP transport only)

## Notes

- When merging large files, it is recommended to run `normalize_document` on the source documents first or enable `--normalize-sources`, which significantly reduces the section-bloat risk.
- After opening the merge output in Word, press `Ctrl+A` then `F9` to refresh the table of contents (TOC) so it shows the latest section numbers.
