"""
Markdown → Word (.docx) 转换脚本
用于将家教题目收集器的 Markdown 文件转换为 Word 文档。

用法：
    python generate_docx.py --input <input.md> --output <output.docx>

依赖：
    pip install python-docx
"""

import argparse
import re
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.style import WD_STYLE_TYPE
except ImportError:
    print("错误: 需要安装 python-docx 库，请运行: pip install python-docx")
    sys.exit(1)


def setup_styles(doc):
    """设置文档样式"""
    style = doc.styles['Normal']
    font = style.font
    font.name = '宋体'
    font.size = Pt(12)
    style.paragraph_format.line_spacing = 1.5
    style.paragraph_format.space_after = Pt(6)

    # 标题样式
    for i in range(1, 4):
        heading_style = doc.styles[f'Heading {i}']
        heading_style.font.name = '黑体'
        heading_style.font.color.rgb = RGBColor(0, 0, 0)
        if i == 1:
            heading_style.font.size = Pt(18)
            heading_style.paragraph_format.space_before = Pt(12)
            heading_style.paragraph_format.space_after = Pt(12)
        elif i == 2:
            heading_style.font.size = Pt(15)
            heading_style.paragraph_format.space_before = Pt(10)
            heading_style.paragraph_format.space_after = Pt(8)
        else:
            heading_style.font.size = Pt(13)
            heading_style.paragraph_format.space_before = Pt(8)
            heading_style.paragraph_format.space_after = Pt(6)

    # 页面设置
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)


def parse_line(line, doc):
    """解析单行 Markdown 并添加到文档"""
    stripped = line.strip()

    # 空行
    if not stripped:
        return

    # 水平分隔线
    if stripped == '---':
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run('─' * 50)
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(180, 180, 180)
        return

    # 标题 (注意: # 后面有空格)
    heading_match = re.match(r'^(#{1,3})\s+(.+)$', stripped)
    if heading_match:
        level = len(heading_match.group(1))
        text = heading_match.group(2)
        # 清除加粗标记用于标题
        text = re.sub(r'\*\*(.+?)\*\*', r'\1', text)
        doc.add_heading(text, level=level)
        return

    # 无序列表
    if re.match(r'^[\s]*[-*+]\s+', stripped):
        text = re.sub(r'^[\s]*[-*+]\s+', '', stripped)
        add_rich_paragraph(doc, text, style='List Bullet')
        return

    # 有序列表
    ordered_match = re.match(r'^[\s]*\d+[\.、]\s+(.+)$', stripped)
    if ordered_match:
        text = ordered_match.group(1)
        add_rich_paragraph(doc, text, style='List Number')
        return

    # 代码块标记忽略
    if stripped.startswith('```'):
        return

    # 普通段落
    add_rich_paragraph(doc, stripped)


def add_rich_paragraph(doc, text, style=None):
    """添加段落，支持加粗、行内代码"""
    p = doc.add_paragraph(style=style)

    # 解析行内加粗 **text**
    parts = re.split(r'(\*\*.+?\*\*)', text)
    for part in parts:
        bold_match = re.match(r'\*\*(.+?)\*\*', part)
        if bold_match:
            run = p.add_run(bold_match.group(1))
            run.bold = True
        else:
            # 检查行内代码 `code`
            code_parts = re.split(r'(`[^`]+`)', part)
            for cp in code_parts:
                code_match = re.match(r'`([^`]+)`', cp)
                if code_match:
                    run = p.add_run(code_match.group(1))
                    run.font.name = 'Consolas'
                    run.font.size = Pt(10)
                else:
                    p.add_run(cp)
    return p


def convert_markdown_to_docx(input_path, output_path):
    """主转换函数"""
    input_path = Path(input_path)
    output_path = Path(output_path)

    if not input_path.exists():
        print(f"错误: 输入文件不存在: {input_path}")
        return False

    # 确保输出目录存在
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with open(input_path, 'r', encoding='utf-8') as f:
        content = f.read()

    doc = Document()
    setup_styles(doc)

    lines = content.split('\n')
    in_code_block = False

    for line in lines:
        stripped = line.strip()

        # 处理代码块边界
        if stripped.startswith('```'):
            in_code_block = not in_code_block
            if not in_code_block:
                # 代码块结束，加一个空行
                pass
            continue

        if in_code_block:
            # 代码块内容用等宽字体
            p = doc.add_paragraph()
            run = p.add_run(line)
            run.font.name = 'Consolas'
            run.font.size = Pt(9)
            continue

        parse_line(line, doc)

    doc.save(str(output_path))
    print(f"Word 文档已生成: {output_path}")
    return True


def main():
    parser = argparse.ArgumentParser(description='Markdown → Word 文档转换工具')
    parser.add_argument('--input', '-i', required=True, help='输入 Markdown 文件路径')
    parser.add_argument('--output', '-o', required=True, help='输出 Word 文件路径')
    args = parser.parse_args()

    success = convert_markdown_to_docx(args.input, args.output)
    sys.exit(0 if success else 1)


if __name__ == '__main__':
    main()
