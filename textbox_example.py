#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
文本框功能示例

演示如何使用扩展的文本框功能来创建和操作文本框内容。
"""

from docx import Document
from docx.shared import Pt


def create_textbox_example():
    """创建一个展示文本框功能的示例文档"""

    # 创建新文档
    doc = Document()
    doc.add_heading("文本框功能演示", 0)

    # 添加说明段落
    doc.add_paragraph("这个文档演示了扩展的文本框功能。下面展示不同定位方式的文本框：")

    # === 相对于段落的文本框 ===
    paragraph_section = doc.add_paragraph()
    paragraph_section.add_run("1. 相对于段落的文本框 → ")

    # 创建相对于段落的文本框
    textbox_paragraph = paragraph_section.add_run().add_textbox(
        left=150,  # 左边距 150 磅
        top=0,  # 上边距 0 磅
        width=280,  # 宽度 280 磅
        height=120,  # 高度 120 磅
        position_relative="paragraph",  # 相对于段落定位
    )

    # 添加标题段落
    title_para = textbox_paragraph.add_paragraph()
    title_run = title_para.add_run("📋 相对段落定位")
    title_run.bold = True
    title_run.font.size = Pt(14)

    # 添加内容段落
    content_para = textbox_paragraph.add_paragraph()
    content_para.add_run("这个文本框相对于当前段落定位。")
    content_para.add_run("当段落移动时，文本框也会跟着移动。")

    # === 相对于页面的文本框 ===
    page_section = doc.add_paragraph("\n\n\n2. 相对于页面的文本框（固定在页面上的位置）")

    # 创建相对于页面的文本框
    textbox_page = page_section.add_run().add_textbox(
        left=400,  # 距离页面左边 400 磅
        top=220,  # 距离页面顶部 200 磅
        width=280,  # 宽度 280 磅
        height=120,  # 高度 120 磅
        position_relative="page",  # 相对于页面定位
    )

    # 添加标题段落
    page_title_para = textbox_page.add_paragraph()
    page_title_run = page_title_para.add_run("🌐 相对页面定位")
    page_title_run.bold = True
    page_title_run.font.size = Pt(14)

    # 添加内容段落
    page_content_para = textbox_page.add_paragraph()
    page_content_para.add_run("这个文本框相对于页面定位。")
    page_content_para.add_run("位置固定，不受段落影响。")

    # === 添加更多内容来测试定位效果 ===
    doc.add_paragraph("\n添加更多内容来测试文本框定位效果：")

    # 添加一些填充段落
    for i in range(5):
        doc.add_paragraph(
            f"这是第 {i + 1} 个测试段落，用来展示文本框定位的区别。"
            f"相对于段落的文本框会跟随段落移动，而相对于页面的文本框位置固定。"
        )

    # 显示文本框信息
    print(f"✓ 文本框创建完成")
    print(f"  - 相对段落文本框: ({textbox_paragraph.left}, {textbox_paragraph.top})")
    print(f"  - 相对页面文本框: ({textbox_page.left}, {textbox_page.top})")
    print(f"  - 段落数量: {len(textbox_paragraph.paragraphs)} / {len(textbox_page.paragraphs)}")

    # 保存文档
    filename = "textbox_example.docx"
    doc.save(filename)
    print(f"✓ 示例文档已保存: {filename}")

    return filename


def demonstrate_operations():
    """演示各种文本框操作"""
    print("\n" + "=" * 50)
    print("文本框操作演示")
    print("=" * 50)

    # 创建文档
    doc = Document()
    doc.add_heading("文本框操作示例", 0)

    para = doc.add_paragraph("")

    # 测试默认参数（相对于段落）
    textbox_default = para.add_run().add_textbox(left=0, top=0, width=200, height=80)

    # 测试显式指定相对于页面
    textbox_page = para.add_run().add_textbox(
        left=0, top=0, width=200, height=80, position_relative="page"
    )

    # 1. 添加段落
    print("1. 添加段落...")
    para1 = textbox_default.add_paragraph("默认定位（相对段落）")
    para2 = textbox_page.add_paragraph("页面定位")
    print(f"   当前段落数: {len(textbox_default.paragraphs)} / {len(textbox_page.paragraphs)}")

    # 2. 格式化文本
    print("2. 格式化文本...")
    format_para1 = textbox_default.add_paragraph()
    normal_run1 = format_para1.add_run("普通 ")
    bold_run1 = format_para1.add_run("粗体 ")
    bold_run1.bold = True
    italic_run1 = format_para1.add_run("斜体")
    italic_run1.italic = True

    format_para2 = textbox_page.add_paragraph()
    normal_run2 = format_para2.add_run("页面 ")
    bold_run2 = format_para2.add_run("固定 ")
    bold_run2.bold = True
    italic_run2 = format_para2.add_run("位置")
    italic_run2.italic = True

    # 3. 读取文本内容
    print("3. 读取文本内容...")
    content1 = textbox_default.text
    content2 = textbox_page.text
    print(f"   默认文本框内容: {repr(content1)}")
    print(f"   页面文本框内容: {repr(content2)}")

    # 4. 修改位置和大小
    print("4. 修改位置和大小...")
    textbox_default.left = 0
    textbox_default.top = 0
    textbox_default.width = 250
    textbox_default.height = 100
    print(f"   默认文本框新位置: ({textbox_default.left}, {textbox_default.top})")
    print(f"   默认文本框新大小: {textbox_default.width} x {textbox_default.height}")

    # 保存演示文档
    filename = "textbox_operations.docx"
    doc.save(filename)
    print(f"✓ 操作演示文档已保存: {filename}")


if __name__ == "__main__":
    print("🚀 文本框功能演示")
    print("=" * 50)

    # 创建示例
    create_textbox_example()

    # 演示操作
    demonstrate_operations()

    print("\n" + "=" * 50)
    print("✅ 演示完成！")
    print("\n📋 新功能总结:")
    print(
        "1. textbox = run.add_textbox(left, top, width, height, position_relative='paragraph')  # 相对段落"
    )
    print(
        "2. textbox = run.add_textbox(left, top, width, height, position_relative='page')       # 相对页面"
    )
    print("3. paragraphs = textbox.paragraphs                     # 获取段落列表")
    print("4. para = textbox.add_paragraph(text, style)           # 添加段落")
    print("5. textbox.text = 'content'                            # 设置文本")
    print("6. content = textbox.text                              # 读取文本")
    print("7. textbox.clear()                                     # 清空内容")

    print("\n📖 position_relative 参数说明:")
    print("• 'paragraph' (默认): 文本框相对于当前段落定位，跟随段落移动")
    print("• 'page': 文本框相对于页面定位，位置固定不受段落影响")
    print("\n💡 使用建议:")
    print("- 用于注释、说明等与文本相关的内容时，使用 'paragraph'")
    print("- 用于页眉、页脚、水印等固定位置的内容时，使用 'page'")
