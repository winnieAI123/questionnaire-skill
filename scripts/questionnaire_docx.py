#!/usr/bin/env python3
"""
问卷 .docx 生成辅助函数库
用法：Claude 在生成问卷时 import 本模块，调用函数构建文档。

示例：
    import sys, os
    sys.path.insert(0, os.path.expanduser('~/.claude/skills/questionnaire/scripts'))
    from questionnaire_docx import *

    doc = create_doc("健康陪伴机器人使用偏好调研", "定量问卷", "2026-04-16")
    add_section(doc, "第一部分：甄别与基本情况")
    add_instruction(doc, "以下题目用于确认您是否符合本次调研的条件。")
    add_question(doc, "Q1", "单选", "您的身份是？", [
        "60岁及以上的老年人",
        "30-50岁的成年人，有60岁以上的父母",
    ])
    add_question(doc, "Q2", "单选", "您的年龄是？", [
        "30-40岁",
        "41-50岁",
    ], routing={"80岁以上": "终止"})
    add_terminate_note(doc)
    add_role_marker(doc, "问子女")
    add_matrix(doc, "Q10", "请为以下功能的帮助程度打分", [
        "药盒识别", "视频通话", "纸质书阅读"
    ], ["1", "2", "3", "4", "5"])
    add_likert_battery(doc, "Q11", "您对以下方面的满意度", [
        "外观设计", "操作便捷性", "语音识别准确度"
    ], ["非常不满意", "不满意", "一般", "满意", "非常满意"])
    add_closing(doc, "感谢您的宝贵时间！")
    save_doc(doc, "test_questionnaire.docx")
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import os
from datetime import datetime


# ──────────────────────────────────────────────
# 样式常量
# ──────────────────────────────────────────────
FONT_CN = "PingFang SC"
FONT_EN = "Arial"
COLOR_TITLE = RGBColor(0x1B, 0x3A, 0x5C)       # 深蓝 - 标题
COLOR_SECTION = RGBColor(0x2C, 0x5F, 0x8A)      # 中蓝 - 章节标题
COLOR_QID = RGBColor(0x33, 0x33, 0x33)           # 深灰 - 题号
COLOR_INSTRUCTION = RGBColor(0x66, 0x66, 0x66)   # 灰色 - 说明文字
COLOR_ROUTING = RGBColor(0xC0, 0x39, 0x2B)       # 红色 - 路由/终止
COLOR_ROLE = RGBColor(0x27, 0xAE, 0x60)          # 绿色 - 角色标记
SHADE_TERMINATE = "FADBD8"                        # 浅红底纹 - 终止条件
SHADE_ROLE = "D5F5E3"                             # 浅绿底纹 - 角色标记
SHADE_HEADER = "1B3A5C"                           # 深蓝底纹 - 表头
SHADE_ALT_ROW = "EBF5FB"                          # 浅蓝底纹 - 交替行


def _set_font(run, size=10.5, bold=False, color=None, italic=False):
    """设置run的字体属性"""
    run.font.name = FONT_EN
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = color
    # 设置中文字体
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), FONT_CN)


def _set_cell_shading(cell, color_hex):
    """设置单元格底色"""
    shading = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="{color_hex}" w:val="clear"/>'
    )
    cell._tc.get_or_add_tcPr().append(shading)


def _set_paragraph_spacing(para, before=0, after=4, line=1.15):
    """设置段落间距"""
    pf = para.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line:
        pf.line_spacing = line


# ──────────────────────────────────────────────
# 核心函数
# ──────────────────────────────────────────────

def create_doc(title, subtitle="定量问卷", date=None):
    """
    初始化问卷文档，设置页面布局和标题页。

    Args:
        title: 问卷主标题（如"健康陪伴机器人使用偏好调研"）
        subtitle: 副标题（如"定量问卷"/"访谈提纲"）
        date: 日期字符串，默认为今天
    Returns:
        Document 对象
    """
    doc = Document()

    # 页面设置
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.8)
    section.right_margin = Cm(2.8)

    if date is None:
        date = datetime.now().strftime("%Y-%m-%d")

    # 标题
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_paragraph_spacing(p_title, before=60, after=6)
    run = p_title.add_run(title)
    _set_font(run, size=22, bold=True, color=COLOR_TITLE)

    # 副标题
    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_paragraph_spacing(p_sub, before=0, after=4)
    run = p_sub.add_run(subtitle)
    _set_font(run, size=14, color=COLOR_SECTION)

    # 日期
    p_date = doc.add_paragraph()
    p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_paragraph_spacing(p_date, before=0, after=20)
    run = p_date.add_run(date)
    _set_font(run, size=10, color=COLOR_INSTRUCTION)

    # 分隔线
    p_line = doc.add_paragraph()
    p_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_paragraph_spacing(p_line, before=0, after=12)
    run = p_line.add_run("─" * 50)
    _set_font(run, size=8, color=COLOR_INSTRUCTION)

    return doc


def add_preamble(doc, text):
    """
    添加问卷开头的说明文字（问卷说明/填写指引）。

    Args:
        doc: Document 对象
        text: 说明文字
    """
    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=4, after=12)
    run = p.add_run(text)
    _set_font(run, size=10, color=COLOR_INSTRUCTION, italic=True)


def add_section(doc, title):
    """
    添加问卷大标题（如"第一部分：甄别与基本情况"）。

    Args:
        doc: Document 对象
        title: 章节标题
    """
    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=20, after=8)
    # 添加底部边框
    pPr = p._element.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="6" w:space="4" w:color="2C5F8A"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    run = p.add_run(title)
    _set_font(run, size=14, bold=True, color=COLOR_SECTION)


def add_instruction(doc, text):
    """
    添加段内说明文字（灰色斜体，如"以下功能均来自一款床头健康机器人…"）。

    Args:
        doc: Document 对象
        text: 说明文字
    """
    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=4, after=6)
    run = p.add_run(text)
    _set_font(run, size=9.5, color=COLOR_INSTRUCTION, italic=True)


def add_question(doc, qid, qtype, text, options=None, routing=None, max_select=None):
    """
    添加一道题目。

    Args:
        doc: Document 对象
        qid: 题号（如"Q1"、"S1"）
        qtype: 题型标签（"单选"/"多选"/"开放"/"量表"等）
        text: 题目正文
        options: 选项列表（开放题可省略）
        routing: 路由字典，key=选项文本, value="终止"或"跳至QX"
        max_select: 多选题最多选几项（如3）
    """
    # 题目行
    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=10, after=4)

    # 题号
    run_id = p.add_run(f"{qid}. ")
    _set_font(run_id, size=10.5, bold=True, color=COLOR_QID)

    # 题型标签
    run_type = p.add_run(f"【{qtype}】")
    _set_font(run_type, size=9, bold=True, color=COLOR_SECTION)

    # 题目正文
    run_text = p.add_run(f" {text}")
    _set_font(run_text, size=10.5)

    # 多选提示
    if max_select:
        run_hint = p.add_run(f"（最多选{max_select}项）")
        _set_font(run_hint, size=9, color=COLOR_INSTRUCTION)

    # 选项
    if options:
        for opt in options:
            p_opt = doc.add_paragraph()
            _set_paragraph_spacing(p_opt, before=1, after=1)
            p_opt.paragraph_format.left_indent = Cm(1.2)

            # 选项符号
            if qtype == "单选":
                symbol = "○  "
            elif qtype == "多选":
                symbol = "☐  "
            else:
                symbol = "·  "

            run_sym = p_opt.add_run(symbol)
            _set_font(run_sym, size=10)

            run_opt = p_opt.add_run(opt)
            _set_font(run_opt, size=10)

            # 路由标注
            if routing and opt in routing:
                route = routing[opt]
                if route == "终止":
                    run_route = p_opt.add_run(f"  → 不符合，结束问卷")
                    _set_font(run_route, size=9, color=COLOR_ROUTING, italic=True)
                else:
                    run_route = p_opt.add_run(f"  → {route}")
                    _set_font(run_route, size=9, color=COLOR_ROUTING, italic=True)

    # 开放题输入框
    if qtype == "开放":
        p_input = doc.add_paragraph()
        _set_paragraph_spacing(p_input, before=2, after=4)
        p_input.paragraph_format.left_indent = Cm(1.2)
        run_line = p_input.add_run("_______________________________________________")
        _set_font(run_line, size=10, color=COLOR_INSTRUCTION)


def add_matrix(doc, qid, text, rows, columns):
    """
    添加矩阵题（如功能×打分表格）。

    Args:
        doc: Document 对象
        qid: 题号
        text: 题目正文
        rows: 行标签列表（如["药盒识别", "视频通话"]）
        columns: 列标签列表（如["1", "2", "3", "4", "5"]）
    """
    # 题目行
    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=10, after=6)
    run_id = p.add_run(f"{qid}. ")
    _set_font(run_id, size=10.5, bold=True, color=COLOR_QID)
    run_type = p.add_run("【矩阵】")
    _set_font(run_type, size=9, bold=True, color=COLOR_SECTION)
    run_text = p.add_run(f" {text}")
    _set_font(run_text, size=10.5)

    # 创建表格
    table = doc.add_table(rows=len(rows) + 1, cols=len(columns) + 1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = 'Table Grid'

    # 设置列宽
    total_width = Cm(15.4)  # 可用宽度
    first_col_width = Cm(5)
    other_col_width = int((total_width - first_col_width) / len(columns))

    # 表头
    header_row = table.rows[0]
    header_row.cells[0].text = ""
    _set_cell_shading(header_row.cells[0], SHADE_HEADER)
    for ci, col_label in enumerate(columns):
        cell = header_row.cells[ci + 1]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(col_label)
        _set_font(run, size=9, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        _set_cell_shading(cell, SHADE_HEADER)

    # 数据行
    for ri, row_label in enumerate(rows):
        row = table.rows[ri + 1]
        # 行标签
        cell = row.cells[0]
        cell.text = ""
        p = cell.paragraphs[0]
        run = p.add_run(row_label)
        _set_font(run, size=9.5)
        # 交替行底色
        if ri % 2 == 1:
            _set_cell_shading(cell, SHADE_ALT_ROW)

        # 选择圆圈
        for ci in range(len(columns)):
            cell = row.cells[ci + 1]
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run("○")
            _set_font(run, size=10)
            if ri % 2 == 1:
                _set_cell_shading(cell, SHADE_ALT_ROW)

    # 表格后间距
    p_space = doc.add_paragraph()
    _set_paragraph_spacing(p_space, before=0, after=4)


def add_likert_battery(doc, qid, text, items, labels):
    """
    添加Likert量表题组（多个项目共用同一组量表标签）。

    Args:
        doc: Document 对象
        qid: 题号
        text: 题目总描述
        items: 评价项目列表（如["外观设计", "操作便捷性"]）
        labels: 量表标签列表（如["非常不满意", "不满意", "一般", "满意", "非常满意"]）
    """
    # 题目行
    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=10, after=6)
    run_id = p.add_run(f"{qid}. ")
    _set_font(run_id, size=10.5, bold=True, color=COLOR_QID)
    run_type = p.add_run("【量表】")
    _set_font(run_type, size=9, bold=True, color=COLOR_SECTION)
    run_text = p.add_run(f" {text}")
    _set_font(run_text, size=10.5)

    # 创建表格
    table = doc.add_table(rows=len(items) + 1, cols=len(labels) + 1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = 'Table Grid'

    # 表头
    header_row = table.rows[0]
    header_row.cells[0].text = ""
    _set_cell_shading(header_row.cells[0], SHADE_HEADER)
    for ci, label in enumerate(labels):
        cell = header_row.cells[ci + 1]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(label)
        _set_font(run, size=8, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        _set_cell_shading(cell, SHADE_HEADER)

    # 数据行
    for ri, item in enumerate(items):
        row = table.rows[ri + 1]
        cell = row.cells[0]
        cell.text = ""
        p = cell.paragraphs[0]
        run = p.add_run(item)
        _set_font(run, size=9.5)
        if ri % 2 == 1:
            _set_cell_shading(cell, SHADE_ALT_ROW)

        for ci in range(len(labels)):
            cell = row.cells[ci + 1]
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run("○")
            _set_font(run, size=10)
            if ri % 2 == 1:
                _set_cell_shading(cell, SHADE_ALT_ROW)

    p_space = doc.add_paragraph()
    _set_paragraph_spacing(p_space, before=0, after=4)


def add_role_marker(doc, role):
    """
    添加角色标记段落（如"【问子女】以下题目仅子女回答"）。

    Args:
        doc: Document 对象
        role: 角色名称（如"问老人"/"问子女"/"问双重角色"）
    """
    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=8, after=4)

    # 底纹效果通过段落底纹实现
    pPr = p._element.get_or_add_pPr()
    shading = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="{SHADE_ROLE}" w:val="clear"/>'
    )
    pPr.append(shading)

    run = p.add_run(f"  ▸ 【{role}】以下题目仅限「{role.replace('问', '')}」身份回答")
    _set_font(run, size=9.5, bold=True, color=COLOR_ROLE)


def add_terminate_note(doc, text=None):
    """
    添加终止提示段落（红色底纹）。

    Args:
        doc: Document 对象
        text: 自定义终止提示文字，默认为标准提示
    """
    if text is None:
        text = "感谢您的参与！很抱歉您不符合本次调研的条件，问卷到此结束。"

    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=4, after=8)

    pPr = p._element.get_or_add_pPr()
    shading = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="{SHADE_TERMINATE}" w:val="clear"/>'
    )
    pPr.append(shading)

    run = p.add_run(f"  ✕ {text}")
    _set_font(run, size=9, bold=True, color=COLOR_ROUTING)


def add_routing_note(doc, text):
    """
    添加路由说明（如"若Q1选A，跳至第三部分"）。

    Args:
        doc: Document 对象
        text: 路由说明文字
    """
    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=2, after=4)
    p.paragraph_format.left_indent = Cm(0.8)
    run = p.add_run(f"↳ {text}")
    _set_font(run, size=9, color=COLOR_ROUTING, italic=True)


def add_page_break(doc):
    """添加分页符"""
    doc.add_page_break()


def add_closing(doc, text):
    """
    添加问卷结束语。

    Args:
        doc: Document 对象
        text: 结束语文字
    """
    p_line = doc.add_paragraph()
    p_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_paragraph_spacing(p_line, before=20, after=8)
    run = p_line.add_run("─" * 50)
    _set_font(run, size=8, color=COLOR_INSTRUCTION)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_paragraph_spacing(p, before=8, after=4)
    run = p.add_run(text)
    _set_font(run, size=11, color=COLOR_SECTION, italic=True)


def save_doc(doc, filepath):
    """
    保存文档，自动创建目录。

    Args:
        doc: Document 对象
        filepath: 输出路径
    Returns:
        保存路径
    """
    os.makedirs(os.path.dirname(filepath), exist_ok=True)
    doc.save(filepath)
    return filepath


# ──────────────────────────────────────────────
# 定性访谈提纲专用函数
# ──────────────────────────────────────────────

def add_interview_phase(doc, phase_name, duration, description=None):
    """
    添加访谈阶段标题（如"暖场阶段 (5分钟)"）。

    Args:
        doc: Document 对象
        phase_name: 阶段名称（如"暖场阶段"）
        duration: 时长（如"5分钟"）
        description: 阶段目标说明
    """
    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=14, after=4)
    pPr = p._element.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="18" w:space="8" w:color="2C5F8A"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)

    run = p.add_run(f"{phase_name}")
    _set_font(run, size=12, bold=True, color=COLOR_SECTION)
    run_dur = p.add_run(f"  ({duration})")
    _set_font(run_dur, size=10, color=COLOR_INSTRUCTION)

    if description:
        p_desc = doc.add_paragraph()
        _set_paragraph_spacing(p_desc, before=2, after=6)
        p_desc.paragraph_format.left_indent = Cm(0.5)
        run = p_desc.add_run(f"目标：{description}")
        _set_font(run, size=9.5, color=COLOR_INSTRUCTION, italic=True)


def add_interview_question(doc, qid, text, probes=None, observation_note=None):
    """
    添加访谈问题（含追问提示和观察记录区）。

    Args:
        doc: Document 对象
        qid: 题号
        text: 主问题
        probes: 追问提示列表（如["能具体说说吗？", "当时是什么感受？"]）
        observation_note: 观察记录提示
    """
    # 主问题
    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=6, after=3)
    run_id = p.add_run(f"{qid}. ")
    _set_font(run_id, size=10.5, bold=True, color=COLOR_QID)
    run_text = p.add_run(text)
    _set_font(run_text, size=10.5)

    # 追问提示
    if probes:
        for probe in probes:
            p_probe = doc.add_paragraph()
            _set_paragraph_spacing(p_probe, before=1, after=1)
            p_probe.paragraph_format.left_indent = Cm(1.5)
            run = p_probe.add_run(f"↳ 追问：{probe}")
            _set_font(run, size=9, color=COLOR_INSTRUCTION, italic=True)

    # 观察记录区
    if observation_note:
        p_obs = doc.add_paragraph()
        _set_paragraph_spacing(p_obs, before=3, after=4)
        p_obs.paragraph_format.left_indent = Cm(1.5)
        pPr = p_obs._element.get_or_add_pPr()
        shading = parse_xml(
            f'<w:shd {nsdecls("w")} w:fill="FEF9E7" w:val="clear"/>'
        )
        pPr.append(shading)
        run = p_obs.add_run(f"📋 观察记录：{observation_note}")
        _set_font(run, size=8.5, color=RGBColor(0x7D, 0x6E, 0x08))


if __name__ == "__main__":
    # 快速测试
    doc = create_doc("测试问卷", "定量问卷", "2026-04-16")
    add_preamble(doc, "这是一份测试问卷，用于验证排版效果。")
    add_section(doc, "第一部分：甄别与基本情况")
    add_instruction(doc, "以下题目用于确认您是否符合本次调研的条件。")
    add_question(doc, "Q1", "单选", "您的身份是？", [
        "60岁及以上的老年人",
        "30-50岁的成年人",
    ])
    add_role_marker(doc, "问子女")
    add_question(doc, "Q2", "多选", "您关注哪些健康问题？", [
        "高血压", "糖尿病", "心血管疾病", "无慢性病"
    ], routing={"无慢性病": "终止"}, max_select=3)
    add_terminate_note(doc)
    add_section(doc, "第二部分：功能评价")
    add_matrix(doc, "Q3", "请为以下功能的帮助程度打分（1=完全没用，5=非常有用）", [
        "药盒识别", "视频通话", "纸质书阅读"
    ], ["1", "2", "3", "4", "5"])
    add_likert_battery(doc, "Q4", "您对以下方面的满意度", [
        "外观设计", "操作便捷性"
    ], ["非常不满意", "不满意", "一般", "满意", "非常满意"])
    add_question(doc, "Q5", "开放", "您对本次调研有任何其他想说的吗？")
    add_closing(doc, "感谢您的宝贵时间！祝您健康愉快！")
    filepath = save_doc(doc, "test_questionnaire.docx")
    print(f"测试文档已保存: {filepath}")
