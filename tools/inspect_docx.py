#!/usr/bin/env python3
"""读取 docx 前 N 个段落的文本与样式，用于诊断目录/标题识别问题。"""
import sys
from docx import Document


def main():
    if len(sys.argv) < 2:
        print("用法: python tools/inspect_docx.py <file.docx> [limit]")
        sys.exit(1)
    path = sys.argv[1]
    limit = int(sys.argv[2]) if len(sys.argv) > 2 else 80

    try:
        doc = Document(path)
    except Exception as e:
        print(f"无法打开 {path}: {e}")
        sys.exit(1)

    print(f"文件: {path}")
    print(f"总段落数: {len(doc.paragraphs)}")
    print(f"前 {limit} 个段落：")
    print("-" * 80)
    for i, p in enumerate(doc.paragraphs[:limit]):
        text = p.text.strip()
        if not text:
            continue
        style = p.style.name if p.style else "<无>"
        print(f"[{i:4d}] style={style!r:30s} | {text!r}")
    print("-" * 80)


if __name__ == "__main__":
    main()
