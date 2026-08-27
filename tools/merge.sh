#!/usr/bin/env bash
#
# 统一合并启动器（git-bash / Linux / macOS）
# 封装 Apache POI 合并器的 classpath / JDK / 路径坑，供 MCP 与 GUI 复用。
#
# 用法：
#   ./tools/merge.sh --target base.docx --output out.docx --rules "src.docx:1->3:sibling"
#   ./tools/merge.sh --list-sections doc.docx
#   ./tools/merge.sh --normalize doc.docx --output norm.docx
#   ./tools/merge.sh --target base.docx --output out.docx --rules "src.docx:3.1-3.8->2.2:sibling" --normalize-sources
#
# 环境变量（均可覆盖；默认值已通用化，换环境请按需设置）：
#   MERGER_JAVA   JDK 的 java 路径（默认 java，走 PATH）
#   MERGER_REPO   本地 Maven 仓库根（默认 ~/.m2/repository）
#   MERGER_CP     classpath 文件（必填，分号分隔、Windows 反斜杠）
#   MERGER_CLASSES 已编译主类目录（默认 <项目根>/target/classes）
#
set -euo pipefail

# 定位脚本所在项目的根目录（tools/ 的上一级）
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
# git-bash 的 pwd 返回 MSYS 路径（/k/...），Java（Windows 程序）在 MSYS_NO_PATHCONV=1
# 下无法识别；转成 Windows 混合路径（K:/...）才能进 classpath。
PROJECT_DIR="$(cygpath -m "$PROJECT_DIR" 2>/dev/null || echo "$PROJECT_DIR")"
cd "$PROJECT_DIR"

JAVA="${MERGER_JAVA:-java}"
REPO="${MERGER_REPO:-$HOME/.m2/repository}"
CP_FILE="${MERGER_CP:-}"
CLASSES="${MERGER_CLASSES:-$PROJECT_DIR/target/classes}"

# poi-ooxml-full 必须排在 poi-ooxml-lite 之前，否则 lite 的精简 schema 会遮蔽
# CTFtnEdn / CTHdrFtrRef 等完整 schema 类（编译/运行均受影响）。
FULL=$(ls "$REPO"/org/apache/poi/poi-ooxml-full/5.2.5/poi-ooxml-full-5.2.5.jar 2>/dev/null | head -1)
if [ -z "$FULL" ]; then
  echo "错误：找不到 poi-ooxml-full jar（在 $REPO/org/apache/poi/poi-ooxml-full/5.2.5/）" >&2
  exit 1
fi

if [ -z "$CP_FILE" ] || [ ! -f "$CP_FILE" ]; then
  echo "错误：classpath 文件不可用（请用环境变量 MERGER_CP 指定，可由主模块 mvn compile 生成）" >&2
  exit 1
fi

# 把 Windows 反斜杠转成正斜杠，保留 ';' 作分隔符（盘符冒号 K: 使 : 不能做分隔符）
CP=$(cat "$CP_FILE" | tr '\\' '/')

# 最终 classpath 顺序：已编译类 -> poi-ooxml-full -> 其余依赖
FULL_CP="$CLASSES;$FULL;$CP"

if [ "$#" -eq 0 ]; then
  echo "用法: ./tools/merge.sh [选项]" >&2
  echo "  --target <file>       目标 .docx" >&2
  echo "  --output <file>       输出 .docx" >&2
  echo "  --rules <rules>       合并规则 source:sec->target[:mode]，逗号分隔，支持区间 3.1-3.8" >&2
  echo "  --list-sections <file> 打印章节树" >&2
  echo "  --normalize <file>    独立规范化（需配合 --output）" >&2
  echo "  --normalize-sources   合并前在内存规范化各源" >&2
  echo "  --dry-run             试运行" >&2
  echo "  --help                帮助" >&2
  exit 1
fi

# git-bash 下必须关闭路径改写，否则 K:/... 被改写导致 java 找不到 jar
MSYS_NO_PATHCONV=1 "$JAVA" -cp "$FULL_CP" com.docxmerger.DocxMergerApp "$@"
