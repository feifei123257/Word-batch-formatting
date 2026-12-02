#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""生成一份未排版的示例文档，用于演示 Word 排版助手。"""

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


def add_run(p, text, size=12, bold=False, font="宋体"):
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold
    run.font.name = font
    rfonts = run._element.get_or_add_rPr().find(qn("w:rFonts"))
    if rfonts is not None:
        rfonts.set(qn("w:eastAsia"), font)
    return run


def body(doc, text):
    p = doc.add_paragraph()
    add_run(p, text, 12, False, "宋体")
    p.paragraph_format.first_line_indent = Pt(24)
    return p


def plain_heading(doc, text, size=14, bold=True):
    p = doc.add_paragraph()
    add_run(p, text, size, bold, "宋体")
    return p


def build(path: Path) -> None:
    doc = Document()
    # 故意不套 Title / Heading 样式，模拟“从网页或旧文档复制过来的未排版稿”
    title = doc.add_paragraph()
    add_run(title, "城市更新项目前期策划报告", 18, True, "宋体")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    sub = doc.add_paragraph()
    add_run(sub, "规划发展部  ·  2026 年 11 月", 10.5, False, "楷体")
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

    body(doc, "为系统推进老城区更新工作，本项目围绕空间梳理、产业导入和民生改善三条主线开展前期策划，形成本报告。")

    plain_heading(doc, "一、项目背景")
    body(doc, "项目位于城市中心片区，现状建成年代较早，公共服务设施缺口明显。片区内共有老旧小区 12 个，涉及居民约 1.8 万人。")
    body(doc, "近年来，市级层面陆续出台城市更新行动方案，为片区整体提升提供了政策依据和资金渠道。")

    plain_heading(doc, "（一）现状问题", 13)
    body(doc, "一是建筑老化严重，部分房屋存在结构安全隐患；二是公共空间不足，居民活动场地匮乏；三是业态低端，土地利用效率有待提升。")

    plain_heading(doc, "1.1 建筑与设施", 12.5)
    body(doc, "片区内 2000 年以前建成的住宅占比超过 65%，其中 8 栋房屋经鉴定为 C 级危房。")

    plain_heading(doc, "1.1.1 结构安全", 12)
    body(doc, "建议优先启动危房加固和消防通道改造，同步完善雨污分流、燃气和强弱电管线。")

    plain_heading(doc, "二、更新策略")
    body(doc, "按照“留改拆”并举的思路，采取小规模、渐进式更新，避免大拆大建。")

    plain_heading(doc, "（一）空间策略", 13)
    body(doc, "梳理存量空间，打通三条慢行通道，新增两处口袋公园和一处社区服务中心。")

    plain_heading(doc, "（二）产业策略", 13)
    body(doc, "结合周边高校资源，导入设计办公、社区商业和文化展示等轻量业态，形成 24 小时活力街区。")

    pic = doc.add_paragraph()
    add_run(pic, "图 1  项目区位与更新范围示意图", 10.5, False, "楷体")
    pic.alignment = WD_ALIGN_PARAGRAPH.CENTER

    table = doc.add_table(rows=5, cols=4)
    table.style = "Table Grid"
    data = [
        ("指标", "现状", "目标", "备注"),
        ("老旧小区", "12 个", "12 个", "全部完成改造"),
        ("危房", "8 栋", "0 栋", "加固或拆除"),
        ("公共空间", "0.6 万㎡", "1.5 万㎡", "含口袋公园"),
        ("社区服务设施", "2 处", "5 处", "含托幼、养老"),
    ]
    widths = [Cm(4.2), Cm(3.2), Cm(3.2), Cm(4.2)]
    for r, row_data in enumerate(data):
        for c, value in enumerate(row_data):
            cell = table.cell(r, c)
            cell.width = widths[c]
            cell.text = ""
            p = cell.paragraphs[0]
            add_run(p, value, 10.5, r == 0, "宋体")
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    body(doc, "下一步，将会同相关部门深化实施方案，完善资金平衡方案和群众参与机制，按程序报批后组织实施。")
    doc.save(str(path))
    print(f"已生成：{path}")


if __name__ == "__main__":
    build(Path(__file__).resolve().parent / "示例_未排版.docx")
