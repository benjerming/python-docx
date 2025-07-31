#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
文本框功能示例

演示如何使用扩展的文本框功能来创建和操作文本框内容。
"""

from io import BytesIO
from pathlib import Path

import requests

from docx import Document
from docx.shared import Pt, RGBColor


def main():
    doc = Document()

    paragraph = doc.add_paragraph("文本框功能演示：")

    textbox = paragraph.add_textbox(
        left=Pt(0),
        top=Pt(0),
        width=Pt(300),
        height=Pt(300),
    )

    print("🔧 开始向文本框添加段落...")

    textbox.add_paragraph("文本框功能演示")
    textbox.add_paragraph("这是第一个内容段落")
    textbox.add_paragraph("这是第二个内容段落")
    textbox.add_paragraph("支持添加多个段落")

    for p in textbox.paragraphs:
        for r in p.runs:
            r.font.name = "Microsoft YaHei"
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(255, 0, 0)

    print(f"📊 文本框段落数量: {len(textbox.paragraphs)}")

    print("📄 各段落内容:")
    for i, para in enumerate(textbox.paragraphs, 1):
        print(f"  {i}. {para.text}")

    textbox2 = paragraph.add_textbox(
        left=Pt(300),
        top=Pt(300),
        width=Pt(600),
        height=Pt(600),
    )

    table = textbox2.add_table(rows=3, cols=3, width=Pt(100))
    for r, row in enumerate(table.rows):
        for c, cell in enumerate(row.cells):
            run = cell.paragraphs[0].add_run()
            run.text = f"{r},{c}"
            run.font.name = "Microsoft YaHei"
            run.font.size = Pt(12)
            run.font.color.rgb = RGBColor(0, 0, 255)

    textbox3 = paragraph.add_textbox(
        left=Pt(100),
        top=Pt(600),
        width=Pt(300),
        height=Pt(1),
    )

    print(f"初始文本框填充颜色为{textbox3.fill}，透明度为{textbox3.alpha}")
    textbox3.fill = RGBColor(255, 0, 0)
    textbox3.alpha = 0.1
    print(f"设置文本框填充颜色为{textbox3.fill}，透明度为{textbox3.alpha}")

    # 矩形上边框
    paragraph.add_stroke_shape(
        start=(Pt(100), Pt(610)),
        end=(Pt(400), Pt(610)),
        linewidth=Pt(1),
        color=RGBColor(255, 0, 0),
        opacity=0.8,
    )

    # 矩形左边框
    paragraph.add_stroke_shape(
        start=(Pt(100), Pt(610)),
        end=(Pt(100), Pt(640)),
        linewidth=Pt(1),
        color=RGBColor(0, 255, 0),
        opacity=0.8,
    )

    # 矩形下边框
    paragraph.add_stroke_shape(
        start=(Pt(100), Pt(640)),
        end=(Pt(400), Pt(640)),
        linewidth=Pt(1),
        color=RGBColor(0, 0, 255),
        opacity=0.8,
    )

    # 矩形右边框
    paragraph.add_stroke_shape(
        start=(Pt(400), Pt(610)),
        end=(Pt(400), Pt(640)),
        linewidth=Pt(1),
        color=RGBColor(0, 0, 0),
        opacity=0.8,
    )

    # 矩形填充
    paragraph.add_fill_shape(
        rect=(Pt(100), Pt(610), Pt(400), Pt(640)),
        color=RGBColor(128, 128, 128),
        opacity=0.5,
    )

    paragraph.add_hyperlink(text="百度", url="https://www.baidu.com", underline=True)

    image = requests.get("https://www.baidu.com/img/PCtm_d9c8750bed0b3c7d089fa7d55720d6cf.png")
    paragraph.add_picture_anchor(
        image_path_or_stream=BytesIO(image.content), left=Pt(20), top=Pt(300), behind_doc=True
    )

    filepaths = [
        Path("C:/Users/atlas/Desktop/watchdoc/examples/textbox_example.docx"),
        Path("textbox_example.docx"),
    ]
    for filepath in filepaths:
        filepath.unlink(missing_ok=True)
        filepath.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(filepath))
        print(f"💾 文档已保存为 {filepath}")
    print("🎉 现在可以打开Word文档查看文本框内容了！")


if __name__ == "__main__":
    print("🚀 文本框功能演示")
    print("=" * 50)

    main()
