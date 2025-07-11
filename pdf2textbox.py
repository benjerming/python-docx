#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
文本框功能示例

演示如何使用扩展的文本框功能来创建和操作文本框内容。
"""

import fire
import pymupdf
from pymupdf.utils import get_text

import docx
from docx.enum.section import WD_SECTION
from docx.oxml.ns import nsdecls
from docx.oxml.parser import parse_xml
from docx.shared import Pt


def reset_paragraph_format(p, line_spacing: float = 1.05):
    """Reset paragraph format, especially line spacing.

    Two kinds of line spacing, corresponding to the setting in MS Office Word:

    * line_spacing=1.05: single or multiple
    * line_spacing=Pt(1): exactly

    Args:
        p (Paragraph): ``python-docx`` paragraph instance.
        line_spacing (float, optional): Line spacing. Defaults to 1.05.

    Returns:
        paragraph_format: Paragraph format.
    """
    pf = p.paragraph_format
    pf.line_spacing = line_spacing  # single by default
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.left_indent = Pt(0)
    pf.right_indent = Pt(0)
    pf.widow_control = True

    # do not adjust spacing between Chinese and Latin/number
    xml = r'<w:autoSpaceDE {} w:val="0"/>'.format(nsdecls("w"))
    p._p.get_or_add_pPr().insert(0, parse_xml(xml))

    xml = r'<w:autoSpaceDN {} w:val="0"/>'.format(nsdecls("w"))
    p._p.get_or_add_pPr().insert(0, parse_xml(xml))

    return pf

def pdf2textbox(pdf_path: str, docx_path: str):
    """将pdf文本转换为docx文本框"""

    word = docx.Document()
    with pymupdf.Document(pdf_path) as pdf:
        for page_idx, page in enumerate(pdf):
            _, _, w, h = page.rect

            if page_idx:
                section = word.add_section(WD_SECTION.NEW_PAGE)
            else:
                section = word.sections[0]

            section.page_width = Pt(w)
            section.page_height = Pt(h)


            def create_dummy_paragraph_for_section():
                LINE_HEIGHT = 11
                height_used = 0
                while True:
                    # 每至多11像素创建一个段落
                    height_remains = 0 - height_used
                    line_height = min(height_remains, LINE_HEIGHT)
                    p = word.add_paragraph()
                    pf = reset_paragraph_format(p, line_spacing=Pt(line_height))
                    height_used += line_height

                    # 第一个段落就不足11像素，直接结束循环
                    if line_height < LINE_HEIGHT:
                        break

                    # 剩余高度不足一行时，使用行后间距补齐就行了
                    if height_used + LINE_HEIGHT > 0:
                        pf.space_before = Pt(0 - height_used)
                        break

            create_dummy_paragraph_for_section()

            text = get_text(page, option="dict", flags=pymupdf.TEXTFLAGS_BLOCKS)
            for block in text["blocks"]:
                for line in block["lines"]:
                    x0, y0, x1, y1 = line["bbox"]
                    textbox = word.add_paragraph().add_run().add_textbox(
                        left=x0, top=y0, width=(x1 - x0) * 1.2, height=y1 - y0, position_relative="page"
                    )
                    p = textbox.add_paragraph()
                    for span in line["spans"]:
                        r = p.add_run()
                        r.text = span["text"]
                        r.font.size = Pt(span["size"])
                        r.font.name = "Microsoft YaHei"

    word.save(docx_path)
    # # 创建新文档
    # doc = Document()
    # doc.add_heading("文本框功能演示", 0)

    # # 添加说明段落
    # doc.add_paragraph("这个文档演示了扩展的文本框功能。下面展示不同定位方式的文本框：")

    # # === 相对于段落的文本框 ===
    # paragraph_section = doc.add_paragraph()
    # paragraph_section.add_run("1. 相对于段落的文本框 → ")

    # # 创建相对于段落的文本框
    # textbox_paragraph = paragraph_section.add_run().add_textbox(
    #     left=150,  # 左边距 150 磅
    #     top=0,  # 上边距 0 磅
    #     width=280,  # 宽度 280 磅
    #     height=120,  # 高度 120 磅
    #     position_relative="paragraph",  # 相对于段落定位
    # )

    # # 添加标题段落
    # title_para = textbox_paragraph.add_paragraph()
    # title_run = title_para.add_run("📋 相对段落定位")
    # title_run.bold = True
    # title_run.font.size = Pt(14)

    # # 添加内容段落
    # content_para = textbox_paragraph.add_paragraph()
    # content_para.add_run("这个文本框相对于当前段落定位。")
    # content_para.add_run("当段落移动时，文本框也会跟着移动。")

    # # === 相对于页面的文本框 ===
    # page_section = doc.add_paragraph("\n\n\n2. 相对于页面的文本框（固定在页面上的位置）")

    # # 创建相对于页面的文本框
    # textbox_page = page_section.add_run().add_textbox(
    #     left=400,  # 距离页面左边 400 磅
    #     top=220,  # 距离页面顶部 200 磅
    #     width=280,  # 宽度 280 磅
    #     height=120,  # 高度 120 磅
    #     position_relative="page",  # 相对于页面定位
    # )

    # # 添加标题段落
    # page_title_para = textbox_page.add_paragraph()
    # page_title_run = page_title_para.add_run("🌐 相对页面定位")
    # page_title_run.bold = True
    # page_title_run.font.size = Pt(14)

    # # 添加内容段落
    # page_content_para = textbox_page.add_paragraph()
    # page_content_para.add_run("这个文本框相对于页面定位。")
    # page_content_para.add_run("位置固定，不受段落影响。")

    # # === 添加更多内容来测试定位效果 ===
    # doc.add_paragraph("\n添加更多内容来测试文本框定位效果：")

    # # 添加一些填充段落
    # for i in range(5):
    #     doc.add_paragraph(
    #         f"这是第 {i + 1} 个测试段落，用来展示文本框定位的区别。"
    #         f"相对于段落的文本框会跟随段落移动，而相对于页面的文本框位置固定。"
    #     )

    # # 显示文本框信息
    # print(f"✓ 文本框创建完成")
    # print(f"  - 相对段落文本框: ({textbox_paragraph.left}, {textbox_paragraph.top})")
    # print(f"  - 相对页面文本框: ({textbox_page.left}, {textbox_page.top})")
    # print(f"  - 段落数量: {len(textbox_paragraph.paragraphs)} / {len(textbox_page.paragraphs)}")

    # # 保存文档
    # filename = "textbox_example.docx"
    # doc.save(filename)
    # print(f"✓ 示例文档已保存: {filename}")

    # return filename


if __name__ == "__main__":
    fire.Fire(pdf2textbox)
