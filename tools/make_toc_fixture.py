#!/usr/bin/env python3
"""生成一个包含“页码前缀”目录条目的测试 docx，用于验证 HeadingDetector 不把目录误判为标题。"""
import sys
from docx import Document
from docx.shared import Inches


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else "fixtures/toc_page_first.docx"
    doc = Document()

    # 目录区域（页码前缀格式：页码 + 章节编号 + 标题）
    doc.add_paragraph("目录")
    doc.add_paragraph("1 1. 简介")
    doc.add_paragraph("3 1.1. 项目背景")
    doc.add_paragraph("5 1.2. 目标")
    doc.add_paragraph("10 2. 方法")
    doc.add_paragraph("15 2.1. 设计")

    # 正文真实标题（使用标准 Heading 样式）
    doc.add_heading("1. 简介", level=1)
    doc.add_paragraph("这是简介正文。")
    doc.add_heading("1.1. 项目背景", level=2)
    doc.add_paragraph("背景说明。")
    doc.add_heading("1.2. 目标", level=2)
    doc.add_paragraph("目标说明。")
    doc.add_heading("2. 方法", level=1)
    doc.add_paragraph("方法正文。")
    doc.add_heading("2.1. 设计", level=2)
    doc.add_paragraph("设计说明。")

    doc.save(out)
    print(f"已生成: {out}")


if __name__ == "__main__":
    main()
