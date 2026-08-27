#!/usr/bin/env python3
"""生成一个“扁平样式”测试 docx：正文标题无 Heading 样式，层级只存在于页码前缀 TOC。"""
import sys
from docx import Document


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else "fixtures/flat_page_first.docx"
    doc = Document()

    # 目录区域：页码前缀格式
    doc.add_paragraph("目录")
    doc.add_paragraph("1 1. 简介")
    doc.add_paragraph("3 1.1. 项目背景")
    doc.add_paragraph("5 1.2. 目标")
    doc.add_paragraph("10 2. 方法")
    doc.add_paragraph("15 2.1. 设计")

    # 正文：普通段落，仅用文本编号表示层级
    doc.add_paragraph("1. 简介")
    doc.add_paragraph("这是简介正文。")
    doc.add_paragraph("1.1. 项目背景")
    doc.add_paragraph("背景说明。")
    doc.add_paragraph("1.2. 目标")
    doc.add_paragraph("目标说明。")
    doc.add_paragraph("2. 方法")
    doc.add_paragraph("方法正文。")
    doc.add_paragraph("2.1. 设计")
    doc.add_paragraph("设计说明。")

    doc.save(out)
    print(f"已生成: {out}")


if __name__ == "__main__":
    main()
