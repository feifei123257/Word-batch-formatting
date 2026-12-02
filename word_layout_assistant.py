#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Word 排版助手
=============

一个不依赖 Word 的批量 .docx 排版工具（Tkinter 图形界面 + 命令行）：

  * 导入 .docx / .doc（.doc 需要本机安装 Word，自动转成临时 .docx）；
  * 按“角色”识别标题、一级～四级标题、正文、图表题注、表格；
  * 对没有套用 Word 样式的文档，用编号规则、字号/加粗/空行等线索自动识别；
  * 没有标题时自动补一个文档标题；
  * 自动生成 1 / 1.1 / 1.1.1 / 1.1.1.1 多级编号；
  * 套用真正的 Word 标题样式，便于生成目录；
  * 可保存 / 导入 / 导出字号方案，批量输出，支持备份、页码、去装饰线等。

直接运行（图形界面）：
    python word_layout_assistant.py

命令行批量：
    python word_layout_assistant.py "稿件目录" --scheme 毕业规格 --outdir "输出" --recursive

依赖：Python 3.9+、python-docx；图形界面使用标准库 tkinter。
"""

from __future__ import annotations

import argparse
import copy
import json
import locale
import os
import queue
import re
import shutil
import subprocess
import sys
import threading
import time
import traceback
import zipfile
from collections import OrderedDict
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable, Iterable, Optional

import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, simpledialog, ttk

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.hyperlink import Hyperlink
from docx.text.paragraph import Paragraph
from docx.text.run import Run

# 不在 vendor/ 下生成 __pycache__/*.pyc；pyc 会把本机绝对路径写进文件
sys.dont_write_bytecode = True

# ---------------------------------------------------------------------------
# 0. 常量与基础工具
# ---------------------------------------------------------------------------

APP_TITLE = "Word 排版助手"
APP_DIR = Path(__file__).resolve().parent
USER_SCHEME_FILE = APP_DIR / "user_schemes.json"
TEMP_DIR = APP_DIR / ".tmp"
VERSION = "1.0.0"

# 可选：把随包附带的 tkinterdnd2 放到导入路径最前面，实现拖拽；
# 没有 vendor 目录时仍可正常启动，只是不支持拖入。
_VENDOR_DIR = APP_DIR / "vendor"
if _VENDOR_DIR.is_dir() and str(_VENDOR_DIR) not in sys.path:
    sys.path.insert(0, str(_VENDOR_DIR))

SUPPORTED_INPUT = {".docx", ".doc"}
CORE_ROLE_KEYS = ("title", "h1", "h2", "h3", "h4", "body", "caption", "table")
ROLE_LABELS = {
    "title": "标题",
    "h1": "一级标题",
    "h2": "二级标题",
    "h3": "三级标题",
    "h4": "四级标题",
    "body": "正文",
    "caption": "图/表注",
    "table": "表格",
}
COUNT_ORDER = (
    ("title", "标题"),
    ("h1", "一级"),
    ("h2", "二级"),
    ("h3", "三级"),
    ("h4", "四级"),
    ("body", "正文"),
    ("caption", "图注"),
    ("table", "表格"),
)

CN_SIZES = {
    "初号": 42.0, "小初": 36.0,
    "一号": 26.0, "小一": 24.0,
    "二号": 22.0, "小二": 18.0,
    "三号": 16.0, "小三": 15.0,
    "四号": 14.0, "小四": 12.0,
    "五号": 10.5, "小五": 9.0,
    "六号": 7.5, "小六": 6.5,
    "七号": 5.5, "八号": 5.0,
}
SIZE_ALIASES = {"正文": "小四", "标题": "三号", "大标题": "二号", "题注": "五号"}

BG = "#f4f5f7"
CARD = "#ffffff"
TEXT = "#1f2329"
MUTED = "#7a828e"
BORDER = "#dfe3e8"
ACCENT = "#1677ff"
ACCENT_DARK = "#0e63e6"
GREEN = "#0f9d58"
RED = "#d93025"
ORANGE = "#c77700"

# rPr 子元素顺序，Word 对此很敏感
_RPR_ORDER = [
    "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps",
    "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint",
    "w:noProof", "w:snapToGrid", "w:vanish", "w:webHidden", "w:color", "w:spacing",
    "w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u",
    "w:effect", "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs",
    "w:em", "w:lang", "w:eastAsianLayout", "w:specVanish", "w:oMath",
]


class StopRequested(Exception):
    """用户点了停止。"""


class SkipFile(Exception):
    """按规则跳过文件。"""


def parse_size(value) -> float:
    """把 10.5 / 10.5pt / 小四 / 三号 统一为磅值。"""
    if value is None:
        raise ValueError("字号不能为空")
    if isinstance(value, (int, float)):
        pts = float(value)
        if pts <= 0:
            raise ValueError("字号必须大于 0")
        return pts
    text = str(value).strip()
    if not text:
        raise ValueError("字号不能为空")
    if text.lower().endswith("pt"):
        text = text[:-2].strip()
    if text.replace(".", "", 1).isdigit():
        pts = float(text)
        if pts <= 0:
            raise ValueError("字号必须大于 0")
        return pts
    key = SIZE_ALIASES.get(text, text)
    if key in CN_SIZES:
        return CN_SIZES[key]
    raise ValueError(f"无法识别的字号：{value!r}（可填 10.5 / 10.5pt / 小四 / 三号）")


def fmt_num(value: float) -> str:
    value = float(value)
    return f"{value:.1f}".rstrip("0").rstrip(".") if value != int(value) else str(int(value))


def fmt_pt(value: float) -> str:
    return f"{fmt_num(value)}pt"


def parse_line(value: str) -> tuple[str, float]:
    """解析行距文本，返回 (single/multiple/exact, 值)。"""
    text = str(value).strip().lower().replace(" ", "")
    if not text or text in {"single", "单倍", "单倍行距", "1"}:
        return "single", 1.0
    if text in {"1.5倍", "1.5倍行距"}:
        return "multiple", 1.5
    if text in {"2倍", "2倍行距", "double", "双倍"}:
        return "multiple", 2.0
    if text.endswith("pt"):
        number = float(text[:-2])
        if number <= 0:
            raise ValueError("行距必须大于 0")
        return "exact", number
    if text.endswith("倍"):
        number = float(text[:-1])
        if number <= 0:
            raise ValueError("行距必须大于 0")
        return "multiple", number
    number = float(text)
    if number <= 0:
        raise ValueError("行距必须大于 0")
    if number <= 3:
        return "multiple", number
    return "exact", number


def line_display(spec: "RoleSpec") -> str:
    if spec.line_mode == "single":
        return "single"
    if spec.line_mode == "multiple":
        return f"{fmt_num(spec.line_value)}倍"
    return fmt_pt(spec.line_value)


def spacing_display(spec: "RoleSpec") -> str:
    return f"{fmt_num(spec.before)} / {fmt_num(spec.after)}"


def parse_spacing(value: str) -> tuple[float, float]:
    text = str(value).replace("，", "/").replace(",", "/").replace("、", "/")
    parts = [p.strip() for p in text.split("/") if p.strip()]
    if len(parts) != 2:
        raise ValueError("段前/段后格式应为：3/3")
    before, after = float(parts[0]), float(parts[1])
    if before < 0 or after < 0:
        raise ValueError("段前/段后不能为负数")
    return before, after


def ensure_dir(path: Path) -> None:
    path.mkdir(parents=True, exist_ok=True)


def sanitize_suffix(text: str) -> str:
    text = (text or "").strip()
    if not text:
        return ""
    if text.startswith("."):
        text = text[1:]
    return re.sub(r'[\\/:*?"<>|]+', "_", text)


# ---------------------------------------------------------------------------
# 1. 方案数据模型
# ---------------------------------------------------------------------------

@dataclass
class RoleSpec:
    key: str
    label: str
    font_cn: str = "宋体"
    font_latin: str = "Times New Roman"
    size: float = 10.5
    bold: str = "不加粗"              # 加粗 / 不加粗 / 保持原样
    line_mode: str = "single"          # single / multiple / exact
    line_value: float = 1.0
    indent: float = 0.0                # 首行缩进字符数
    before: float = 0.0                # 段前（磅）
    after: float = 0.0                 # 段后（磅）
    pattern: str = ""                  # 自定义角色的识别正则

    def clone(self) -> "RoleSpec":
        return copy.deepcopy(self)

    def to_dict(self) -> dict:
        return {
            "key": self.key, "label": self.label,
            "font_cn": self.font_cn, "font_latin": self.font_latin,
            "size": self.size, "bold": self.bold,
            "line_mode": self.line_mode, "line_value": self.line_value,
            "indent": self.indent, "before": self.before, "after": self.after,
            "pattern": self.pattern,
        }

    @classmethod
    def from_dict(cls, data: dict, fallback: "RoleSpec" | None = None) -> "RoleSpec":
        base = fallback.clone() if fallback else cls(
            key=str(data.get("key") or "body"),
            label=str(data.get("label") or "正文"),
        )
        base.key = str(data.get("key") or base.key)
        base.label = str(data.get("label") or base.label)
        for attr in ("font_cn", "font_latin", "bold", "line_mode", "pattern"):
            if data.get(attr) is not None:
                setattr(base, attr, str(data[attr]))
        for attr in ("size", "line_value", "indent", "before", "after"):
            if data.get(attr) is not None:
                try:
                    setattr(base, attr, float(data[attr]))
                except (TypeError, ValueError):
                    pass
        base.bold = base.bold if base.bold in ("加粗", "不加粗", "保持原样") else "不加粗"
        base.line_mode = base.line_mode if base.line_mode in ("single", "multiple", "exact") else "single"
        return base


def default_role_specs() -> "OrderedDict[str, RoleSpec]":
    rows = [
        RoleSpec("title", "标题", "黑体", "Arial", 22, "加粗", "single", 1.0, 0, 0, 12),
        RoleSpec("h1", "一级标题", "楷体", "Arial", 14, "加粗", "exact", 28.9, 0, 6, 6),
        RoleSpec("h2", "二级标题", "黑体", "Arial", 12, "加粗", "exact", 20.8, 2, 3, 3),
        RoleSpec("h3", "三级标题", "黑体", "Arial", 10.5, "加粗", "exact", 20.8, 2, 3, 3),
        RoleSpec("h4", "四级标题", "黑体", "Arial", 10.5, "加粗", "exact", 15.8, 2, 2.5, 2.5),
        RoleSpec("body", "正文", "宋体", "Times New Roman", 10.5, "不加粗", "exact", 20.0, 2, 0, 0),
        RoleSpec("caption", "图/表注", "楷体", "Times New Roman", 10.5, "不加粗", "single", 1.0, 0, 2, 6),
        RoleSpec("table", "表格", "宋体", "Times New Roman", 10.5, "保持原样", "single", 1.0, 0, 0, 0),
    ]
    return OrderedDict((r.key, r) for r in rows)


@dataclass
class Scheme:
    name: str
    roles: "OrderedDict[str, RoleSpec]"
    description: str = ""
    builtin: bool = False

    def clone(self) -> "Scheme":
        return copy.deepcopy(self)

    def role_for(self, key: str) -> RoleSpec:
        return self.roles.get(key) or self.roles.get("body") or default_role_specs()["body"]

    def rows(self) -> list[RoleSpec]:
        return list(self.roles.values())

    def to_dict(self) -> dict:
        return {
            "name": self.name,
            "description": self.description,
            "roles": [r.to_dict() for r in self.roles.values()],
        }

    @classmethod
    def from_dict(cls, data: dict) -> "Scheme":
        if not isinstance(data, dict):
            raise ValueError("方案必须是 JSON 对象")
        name = str(data.get("name") or "").strip()
        if not name:
            raise ValueError("方案缺少 name")
        raw_roles = data.get("roles") or []
        if isinstance(raw_roles, dict):
            raw_roles = list(raw_roles.values())
        if not isinstance(raw_roles, list):
            raise ValueError("roles 必须是数组")
        defaults = default_role_specs()
        roles: "OrderedDict[str, RoleSpec]" = OrderedDict()
        for item in raw_roles:
            if not isinstance(item, dict):
                continue
            key = str(item.get("key") or "")
            if not key:
                continue
            roles[key] = RoleSpec.from_dict(item, defaults.get(key))
        for key, spec in defaults.items():
            if key not in roles:
                roles[key] = spec.clone()
        ordered = OrderedDict()
        for key in CORE_ROLE_KEYS:
            if key in roles:
                ordered[key] = roles[key]
        for key, spec in roles.items():
            if key not in ordered:
                ordered[key] = spec
        return cls(name=name, roles=ordered,
                   description=str(data.get("description") or ""), builtin=False)


def make_scheme(name: str, description: str, values: dict[str, tuple]) -> Scheme:
    roles = default_role_specs()
    for key, vals in values.items():
        spec = roles[key]
        spec.font_cn, spec.font_latin, spec.size, spec.bold, spec.line_mode, \
            spec.line_value, spec.indent, spec.before, spec.after = vals
    return Scheme(name=name, roles=roles, description=description, builtin=True)


def build_default_schemes() -> "OrderedDict[str, Scheme]":
    schemes: "OrderedDict[str, Scheme]" = OrderedDict()
    schemes["毕业规格"] = make_scheme(
        "毕业规格", "黑体标题 + 宋体正文，20pt 固定行距，适合毕业设计、课程报告",
        {
            "title": ("黑体", "Arial", 22, "加粗", "single", 1.0, 0, 0, 12),
            "h1": ("楷体", "Arial", 14, "加粗", "exact", 28.9, 0, 6, 6),
            "h2": ("黑体", "Arial", 12, "加粗", "exact", 20.8, 2, 3, 3),
            "h3": ("黑体", "Arial", 10.5, "加粗", "exact", 20.8, 2, 3, 3),
            "h4": ("黑体", "Arial", 10.5, "加粗", "exact", 15.8, 2, 2.5, 2.5),
            "body": ("宋体", "Times New Roman", 10.5, "不加粗", "exact", 20.0, 2, 0, 0),
            "caption": ("楷体", "Times New Roman", 10.5, "不加粗", "single", 1.0, 0, 2, 6),
            "table": ("宋体", "Times New Roman", 10.5, "保持原样", "single", 1.0, 0, 0, 0),
        },
    )
    schemes["公文标准"] = make_scheme(
        "公文标准", "三号仿宋正文、28pt 固定行距，党政机关公文常用",
        {
            "title": ("方正小标宋简体", "Times New Roman", 22, "不加粗", "exact", 32, 0, 0, 18),
            "h1": ("黑体", "Times New Roman", 16, "不加粗", "exact", 28, 2, 0, 0),
            "h2": ("楷体", "Times New Roman", 16, "不加粗", "exact", 28, 2, 0, 0),
            "h3": ("仿宋", "Times New Roman", 16, "加粗", "exact", 28, 2, 0, 0),
            "h4": ("仿宋", "Times New Roman", 16, "加粗", "exact", 28, 2, 0, 0),
            "body": ("仿宋", "Times New Roman", 16, "不加粗", "exact", 28, 2, 0, 0),
            "caption": ("楷体", "Times New Roman", 12, "不加粗", "single", 1.0, 0, 0, 0),
            "table": ("仿宋", "Times New Roman", 12, "保持原样", "single", 1.0, 0, 0, 0),
        },
    )
    schemes["工作报告"] = make_scheme(
        "工作报告", "微软雅黑标题与正文，1.5 倍行距，适合汇报、方案、总结",
        {
            "title": ("微软雅黑", "Arial", 22, "加粗", "single", 1.0, 0, 0, 18),
            "h1": ("微软雅黑", "Arial", 16, "加粗", "multiple", 1.5, 0, 12, 6),
            "h2": ("微软雅黑", "Arial", 14, "加粗", "multiple", 1.5, 0, 8, 4),
            "h3": ("微软雅黑", "Arial", 12, "加粗", "multiple", 1.5, 0, 6, 3),
            "h4": ("微软雅黑", "Arial", 10.5, "加粗", "multiple", 1.5, 0, 4, 2),
            "body": ("微软雅黑", "Arial", 10.5, "不加粗", "multiple", 1.5, 0, 0, 4),
            "caption": ("微软雅黑", "Arial", 9, "不加粗", "single", 1.0, 0, 2, 4),
            "table": ("微软雅黑", "Arial", 10, "保持原样", "single", 1.0, 0, 0, 0),
        },
    )
    schemes["论文通用"] = make_scheme(
        "论文通用", "宋体小四正文、1.5 倍行距、黑体标题，适合期刊论文",
        {
            "title": ("黑体", "Times New Roman", 18, "加粗", "single", 1.0, 0, 0, 18),
            "h1": ("黑体", "Times New Roman", 15, "加粗", "multiple", 1.5, 0, 12, 6),
            "h2": ("黑体", "Times New Roman", 12, "加粗", "multiple", 1.5, 0, 8, 4),
            "h3": ("黑体", "Times New Roman", 12, "加粗", "multiple", 1.5, 0, 6, 3),
            "h4": ("黑体", "Times New Roman", 12, "加粗", "multiple", 1.5, 0, 4, 2),
            "body": ("宋体", "Times New Roman", 12, "不加粗", "multiple", 1.5, 2, 0, 0),
            "caption": ("宋体", "Times New Roman", 10.5, "不加粗", "single", 1.0, 0, 2, 4),
            "table": ("宋体", "Times New Roman", 10.5, "保持原样", "single", 1.0, 0, 0, 0),
        },
    )
    return schemes


BUILTIN_SCHEMES = build_default_schemes()


def load_schemes() -> tuple["OrderedDict[str, Scheme]", str]:
    schemes = OrderedDict((name, s.clone()) for name, s in BUILTIN_SCHEMES.items())
    warning = ""
    if not USER_SCHEME_FILE.exists():
        return schemes, warning
    try:
        data = json.loads(USER_SCHEME_FILE.read_text(encoding="utf-8"))
        entries = data.get("schemes") if isinstance(data, dict) else data
        if not isinstance(entries, list):
            raise ValueError("user_schemes.json 缺少 schemes 数组")
        for entry in entries:
            scheme = Scheme.from_dict(entry)
            if scheme.name in BUILTIN_SCHEMES:
                scheme.builtin = True
            schemes[scheme.name] = scheme
    except Exception as exc:  # 坏文件不应阻止程序启动
        warning = f"读取用户方案失败：{exc}"
    return schemes, warning


def save_schemes(schemes: "OrderedDict[str, Scheme]") -> None:
    ensure_dir(APP_DIR)
    payload = {
        "version": 1,
        "saved_at": datetime.now().isoformat(timespec="seconds"),
        "schemes": [s.to_dict() for s in schemes.values()],
    }
    tmp = USER_SCHEME_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, USER_SCHEME_FILE)


# ---------------------------------------------------------------------------
# 2. docx 底层格式工具
# ---------------------------------------------------------------------------

def _insert_in_order(parent, child) -> None:
    tag = child.tag.split("}")[-1]
    try:
        index = _RPR_ORDER.index(f"w:{tag}")
    except ValueError:
        parent.append(child)
        return
    for existing in parent:
        existing_tag = existing.tag.split("}")[-1]
        try:
            existing_index = _RPR_ORDER.index(f"w:{existing_tag}")
        except ValueError:
            continue
        if existing_index > index:
            existing.addprevious(child)
            return
    parent.append(child)


def _get_or_add(parent, tag: str):
    node = parent.find(qn(tag))
    if node is None:
        node = parent.makeelement(qn(tag), {})
        _insert_in_order(parent, node)
    return node


def set_run_fonts(run: Run, latin: str | None, east_asia: str | None) -> None:
    rpr = run._element.get_or_add_rPr()
    rfonts = _get_or_add(rpr, "w:rFonts")
    if latin and latin != "保持原样":
        rfonts.set(qn("w:ascii"), latin)
        rfonts.set(qn("w:hAnsi"), latin)
        rfonts.set(qn("w:cs"), latin)
    if east_asia and east_asia != "保持原样":
        rfonts.set(qn("w:eastAsia"), east_asia)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:csTheme"):
        if rfonts.get(qn(attr)) is not None:
            del rfonts.attrib[qn(attr)]


def set_run_size(run: Run, points: float) -> None:
    run.font.size = Pt(points)
    rpr = run._element.get_or_add_rPr()
    szcs = _get_or_add(rpr, "w:szCs")
    szcs.set(qn("w:val"), str(int(round(points * 2))))


def set_run_bold(run: Run, mode: str) -> None:
    if mode == "保持原样":
        return
    bold = mode == "加粗"
    rpr = run._element.get_or_add_rPr()
    for tag in ("w:b", "w:bCs"):
        node = rpr.find(qn(tag))
        if bold:
            if node is None:
                node = _get_or_add(rpr, tag)
            node.set(qn("w:val"), "1")
        elif node is not None:
            rpr.remove(node)


def set_style_font(style, cn_font: str, latin_font: str, size: float | None = None) -> None:
    if style is None:
        return
    element = style.element
    rpr = _get_or_add(element, "w:rPr")
    rfonts = _get_or_add(rpr, "w:rFonts")
    if cn_font and cn_font != "保持原样":
        rfonts.set(qn("w:eastAsia"), cn_font)
    if latin_font and latin_font != "保持原样":
        rfonts.set(qn("w:ascii"), latin_font)
        rfonts.set(qn("w:hAnsi"), latin_font)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:csTheme"):
        if rfonts.get(qn(attr)) is not None:
            del rfonts.attrib[qn(attr)]
    if size:
        half = str(int(round(size * 2)))
        for tag in ("w:sz", "w:szCs"):
            _get_or_add(rpr, tag).set(qn("w:val"), half)


def iter_inline_runs(paragraph: Paragraph):
    try:
        for item in paragraph.iter_inner_content():
            if isinstance(item, Hyperlink):
                yield from item.runs
            else:
                yield item
    except Exception:
        yield from paragraph.runs


def clear_paragraph_runs(paragraph: Paragraph) -> None:
    for child in list(paragraph._p):
        if child.tag in (qn("w:r"), qn("w:hyperlink"), qn("w:fldSimple")):
            paragraph._p.remove(child)


def add_field(paragraph: Paragraph, instruction: str, placeholder: str = "1", size: float = 9) -> None:
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instruction)
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(round(size * 2))))
    szcs = OxmlElement("w:szCs")
    szcs.set(qn("w:val"), str(int(round(size * 2))))
    rpr.append(sz)
    rpr.append(szcs)
    run.append(rpr)
    text = OxmlElement("w:t")
    text.text = placeholder
    run.append(text)
    fld.append(run)
    paragraph._p.append(fld)


def add_page_numbers(doc, size: float = 9) -> None:
    """在页脚写“第 X 页 / 共 Y 页”，每节只处理一次。"""
    for index, section in enumerate(doc.sections):
        try:
            footer = section.footer
            if index > 0 and footer.is_linked_to_previous:
                continue
            # 已经有 PAGE 域就不再重复添加
            has_page_field = any(
                "PAGE" in ((field.get(qn("w:instr")) or "").upper())
                for field in footer._element.iter(qn("w:fldSimple"))
            )
            if has_page_field:
                continue
            paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
            has_drawing = next(paragraph._p.iter(qn("w:drawing")), None) is not None
            if paragraph.text.strip() or has_drawing:
                paragraph = footer.add_paragraph()
            else:
                clear_paragraph_runs(paragraph)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.first_line_indent = Pt(0)
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            run = paragraph.add_run("第 ")
            run.font.size = Pt(size)
            add_field(paragraph, " PAGE ", "1", size)
            run = paragraph.add_run(" 页 / 共 ")
            run.font.size = Pt(size)
            add_field(paragraph, " NUMPAGES ", "1", size)
            run = paragraph.add_run(" 页")
            run.font.size = Pt(size)
        except Exception:
            # 某些破损文档的页脚部件可能不可解析，不影响正文保存
            continue


def set_paragraph_indent_chars(paragraph: Paragraph, chars: float, font_size: float) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    try:
        ind = ppr.get_or_add_ind()
    except Exception:
        ind = ppr.find(qn("w:ind"))
        if ind is None:
            ind = OxmlElement("w:ind")
            ppr.append(ind)
    if chars and chars > 0:
        ind.set(qn("w:firstLineChars"), str(int(round(chars * 100))))
        ind.set(qn("w:firstLine"), str(int(round(font_size * 20 * chars))))
    else:
        if ind.get(qn("w:firstLineChars")) is not None:
            del ind.attrib[qn("w:firstLineChars")]
        ind.set(qn("w:firstLine"), "0")


def set_outline_level(paragraph: Paragraph, level: int) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    node = ppr.find(qn("w:outlineLvl"))
    if node is None:
        node = OxmlElement("w:outlineLvl")
        ppr.append(node)
    node.set(qn("w:val"), str(level))


def remove_paragraph_border(paragraph: Paragraph) -> None:
    ppr = paragraph._p.pPr
    if ppr is None:
        return
    pbdr = ppr.find(qn("w:pBdr"))
    if pbdr is not None:
        ppr.remove(pbdr)


def remove_style_border(style) -> None:
    if style is None:
        return
    ppr = style.element.find(qn("w:pPr"))
    if ppr is not None:
        pbdr = ppr.find(qn("w:pBdr"))
        if pbdr is not None:
            ppr.remove(pbdr)


def remove_style_numbering(style) -> None:
    if style is None:
        return
    ppr = style.element.find(qn("w:pPr"))
    if ppr is not None:
        numpr = ppr.find(qn("w:numPr"))
        if numpr is not None:
            ppr.remove(numpr)


def remove_direct_numbering(paragraph: Paragraph) -> None:
    ppr = paragraph._p.pPr
    if ppr is not None:
        numpr = ppr.find(qn("w:numPr"))
        if numpr is not None:
            ppr.remove(numpr)


def strip_chars(paragraph: Paragraph, count: int) -> None:
    """从段落开头按字符数删除文本，保留剩余 run 的格式。"""
    remaining = count
    if remaining <= 0:
        return
    for run in paragraph.runs:
        if remaining <= 0:
            break
        text = run.text or ""
        if not text:
            continue
        take = min(len(text), remaining)
        run.text = text[take:]
        remaining -= take
    # 编号后常跟空格，清掉开头多余空白
    for run in paragraph.runs:
        if not run.text:
            continue
        run.text = run.text.lstrip(" \t\u3000")
        break


def insert_text_prefix(paragraph: Paragraph, text: str) -> Run:
    run = paragraph.add_run(text)
    ppr = paragraph._p.pPr
    index = 1 if ppr is not None else 0
    paragraph._p.insert(index, run._r)
    return run


# ---------------------------------------------------------------------------
# 3. 识别
# ---------------------------------------------------------------------------

CN_NUM = "一二三四五六七八九十百千万零〇两"

MANUAL_PATTERNS: list[tuple[int, re.Pattern]] = [
    (3, re.compile(rf"^\d+(?:\.\d+){{3,}}(?![\d.])\s*(?=\S)")),
    (2, re.compile(rf"^\d+\.\d+\.\d+(?![\d.])\s*(?=\S)")),
    (1, re.compile(rf"^\d+\.\d+(?![\d.])\s*(?=\S)")),
    (0, re.compile(rf"^(?:第\s*[{CN_NUM}\d]+\s*[章篇部卷]|[{CN_NUM}]+\s*[、.．]|\d+\s*[、.．](?!\d)|\d+\s*[、])\s*(?=\S)")),
    (1, re.compile(rf"^(?:第\s*[{CN_NUM}\d]+\s*节|[（(]\s*[{CN_NUM}]+\s*[）)])\s*(?=\S)")),
    (2, re.compile(r"^[（(]\s*\d+\s*[）)]\s*(?=\S)")),
    (3, re.compile(r"^[①-⑳]\s*(?=\S)")),
]

CAPTION_RE = re.compile(
    r"^(?:续?[图表]\s*[0-9一二三四五六七八九十]+(?:[.\-—–－][0-9]+)*"
    r"(?:\s*[:：.、])?|注\s*[:：])\s*\S"
)
HEADING_STYLE_RE = re.compile(r"^(?:heading|标题)\s*([1-9])$", re.I)
STYLE_CANDIDATES = {
    "title": ("Title", "标题"),
    "h1": ("Heading 1", "标题 1"),
    "h2": ("Heading 2", "标题 2"),
    "h3": ("Heading 3", "标题 3"),
    "h4": ("Heading 4", "标题 4"),
    "body": ("Normal", "正文"),
    "caption": ("Caption", "题注"),
}


def paragraph_style_name(paragraph: Paragraph) -> str:
    try:
        return (paragraph.style.name or "").strip()
    except Exception:
        return ""


def get_outline_level(paragraph: Paragraph) -> int:
    ppr = paragraph._p.pPr
    if ppr is not None:
        node = ppr.find(qn("w:outlineLvl"))
        if node is not None:
            try:
                return int(node.get(qn("w:val")))
            except (TypeError, ValueError):
                pass
    style = paragraph.style
    for _ in range(10):
        if style is None:
            return -1
        sppr = style.element.find(qn("w:pPr"))
        if sppr is not None:
            node = sppr.find(qn("w:outlineLvl"))
            if node is not None:
                try:
                    return int(node.get(qn("w:val")))
                except (TypeError, ValueError):
                    pass
        style = style.base_style
    return -1


def explicit_role(paragraph: Paragraph) -> tuple[str, int, str] | None:
    """从 Word 样式 / 大纲级别判断角色。返回 (role, level, source)。"""
    name = paragraph_style_name(paragraph)
    compact = re.sub(r"[\s_\-]+", "", name).lower()
    if compact in ("title", "标题"):
        return "title", 0, "style"
    if compact.startswith("subtitle") or compact.startswith("副标题"):
        return "body", 0, "style"
    match = HEADING_STYLE_RE.match(name)
    if match:
        level = max(0, min(3, int(match.group(1)) - 1))
        return f"h{level + 1}", level, "style"
    if compact in ("caption", "题注", "图注", "表注"):
        return "caption", 0, "style"
    outline = get_outline_level(paragraph)
    if 0 <= outline <= 3:
        return f"h{outline + 1}", outline, "outline"
    return None


def is_caption_text(text: str) -> bool:
    return bool(CAPTION_RE.match(text.strip()))


def manual_prefix_match(text: str):
    text = text.strip()
    if not text or is_caption_text(text):
        return None
    for level, pattern in MANUAL_PATTERNS:
        match = pattern.match(text)
        if match:
            return match, level
    return None


def paragraph_is_bold(paragraph: Paragraph) -> bool:
    runs = [r for r in iter_inline_runs(paragraph) if (r.text or "").strip()]
    if not runs:
        return False
    return all(bool(r.bold) for r in runs)


def max_run_size(paragraph: Paragraph) -> float | None:
    sizes = [r.font.size.pt for r in iter_inline_runs(paragraph)
             if r.font.size is not None and (r.text or "").strip()]
    return max(sizes) if sizes else None


def body_font_size(paragraphs: Iterable[Paragraph]) -> float:
    sizes: list[float] = []
    for p in paragraphs:
        for run in iter_inline_runs(p):
            if run.font.size is not None and (run.text or "").strip():
                sizes.append(round(run.font.size.pt, 1))
    if not sizes:
        return 10.5
    # 取出现次数最多的字号；并列时取较小的那个，避免把大标题当成正文
    counts: dict[float, int] = {}
    for size in sizes:
        counts[size] = counts.get(size, 0) + 1
    best = max(counts.values())
    return min(size for size, count in counts.items() if count == best)


@dataclass
class Block:
    p: Paragraph
    text: str
    role: str = "body"
    level: int = 0
    source: str = "body"
    in_table: bool = False
    prefix_len: int = 0
    empty: bool = False
    index: int = 0


@dataclass
class Analysis:
    blocks: list[Block]
    counts: dict[str, int]
    body_size: float
    title_added: bool
    scheme_name: str
    dominant_font: str = ""


@dataclass
class ProcessOptions:
    mode: str = "source"             # source / backup / folder
    out_dir: str = ""
    suffix: str = "_排版"
    page_numbers: bool = False
    remove_heading_border: bool = False
    preserve_color: bool = False
    include_subfolders: bool = False
    clear_underline: bool = True
    auto_number: bool = True
    use_word_styles: bool = True
    add_title: bool = True
    skip_processed: bool = False
    explicit_output: str = ""


def iter_body_paragraphs(doc):
    seen: set[int] = set()
    for elem in doc.element.body.iter(qn("w:p")):
        if id(elem) in seen:
            continue
        seen.add(id(elem))
        yield Paragraph(elem, doc)


def collect_blocks(doc, stop_cb: Callable[[], bool] | None = None) -> tuple[list[Block], float]:
    blocks: list[Block] = []
    paragraphs: list[Paragraph] = []
    for idx, p in enumerate(iter_body_paragraphs(doc)):
        if stop_cb and idx % 40 == 0 and stop_cb():
            raise StopRequested
        text = (p.text or "").strip()
        in_table = any(anc.tag == qn("w:tc") for anc in p._p.iterancestors())
        blocks.append(Block(p=p, text=text, in_table=in_table, empty=not text, index=idx))
        if not in_table:
            paragraphs.append(p)
    return blocks, body_font_size(paragraphs)


def _full_text(paragraph: Paragraph) -> str:
    return "".join(run.text or "" for run in paragraph.runs)


def _prefix_length(paragraph: Paragraph) -> int:
    full = _full_text(paragraph)
    leading = len(full) - len(full.lstrip(" \t\u3000"))
    match = manual_prefix_match(full.lstrip(" \t\u3000"))
    return leading + match[0].end() if match else 0


def _new_title_paragraph(doc, text: str) -> Paragraph:
    p = doc.add_paragraph()
    p.add_run(text)
    body = doc.element.body
    body.remove(p._p)
    body.insert(0, p._p)
    return p


def clean_title_from_filename(path: Path) -> str:
    stem = path.stem
    stem = re.sub(r"[_\-\s]*(?:排版|已排版|未排版|副本|copy)$", "", stem, flags=re.I).strip()
    stem = re.sub(r"^(?:\d+[._\-\s]+)+", "", stem).strip()
    stem = re.sub(r"[_\-]+", " ", stem)
    stem = re.sub(r"\s+", " ", stem).strip()
    return stem or path.stem or "文档标题"


def run_east_asia_font(run: Run) -> str:
    try:
        rpr = run._element.rPr
        if rpr is not None and rpr.rFonts is not None:
            font = rpr.rFonts.get(qn("w:eastAsia")) or rpr.rFonts.get(qn("w:ascii"))
            if font:
                return font
        if run.font.name:
            return run.font.name
    except Exception:
        pass
    return ""


def dominant_body_font(blocks: list[Block], body_size: float) -> str:
    counts: dict[str, int] = {}
    for block in blocks:
        if block.in_table:
            continue
        for run in iter_inline_runs(block.p):
            if not (run.text or "").strip():
                continue
            size = run.font.size.pt if run.font.size is not None else None
            if size is not None and abs(size - body_size) > 1.0:
                continue
            font = run_east_asia_font(run)
            if font:
                counts[font] = counts.get(font, 0) + 1
    if not counts:
        return ""
    return max(counts, key=counts.get)


def analyze_document(doc, src_path: Path, scheme: Scheme,
                     add_title: bool = True,
                     stop_cb: Callable[[], bool] | None = None) -> Analysis:
    blocks, body_size = collect_blocks(doc, stop_cb)

    # 1) 表格、Word 样式
    for block in blocks:
        if block.in_table:
            block.role, block.level, block.source = "table", 0, "table"
            continue
        found = explicit_role(block.p)
        if found:
            block.role, block.level, block.source = found
            block.prefix_len = _prefix_length(block.p)

    # 2) 无样式文档：题注、自定义规则、手工编号
    custom_rules: list[tuple[re.Pattern, str]] = []
    for key, spec in scheme.roles.items():
        if key in CORE_ROLE_KEYS or not spec.pattern.strip():
            continue
        try:
            custom_rules.append((re.compile(spec.pattern), key))
        except re.error:
            continue

    for block in blocks:
        if block.empty or block.in_table or block.role != "body":
            continue
        if is_caption_text(block.text):
            block.role, block.source = "caption", "caption-rule"
            continue
        for pattern, key in custom_rules:
            if pattern.search(block.text):
                block.role, block.source = key, "custom-rule"
                break
        if block.role != "body":
            continue
        match = manual_prefix_match(block.text)
        if match:
            block.role, block.level = f"h{match[1] + 1}", match[1]
            block.source = "numbering"
            block.prefix_len = _prefix_length(block.p)

    # 3) 标题：优先 Word Title 样式，其次首个“居中/大字号/加粗”的短段
    first_content = next((b for b in blocks if not b.empty and not b.in_table), None)
    title_block: Block | None = None
    if first_content is not None:
        if first_content.role == "title":
            title_block = first_content
        elif first_content.role == "body" and len(first_content.text) <= 60:
            size = max_run_size(first_content.p)
            centered = first_content.p.alignment == WD_ALIGN_PARAGRAPH.CENTER
            if (centered or (size and size >= body_size * 1.25)
                    or (paragraph_is_bold(first_content.p) and len(first_content.text) <= 45)):
                first_content.role, first_content.source = "title", "title-hint"
                title_block = first_content

    # 4) 没有标题就补一个
    title_added = False
    if add_title and title_block is None:
        core_title = (doc.core_properties.title or "").strip()
        title_text = core_title or clean_title_from_filename(src_path)
        p = _new_title_paragraph(doc, title_text)
        block = Block(p=p, text=title_text, role="title", source="generated", index=-1)
        blocks.insert(0, block)
        title_block = block
        title_added = True

    # 5) 无编号的短标题 / 字号加粗线索
    for i, block in enumerate(blocks):
        if block.empty or block.in_table or block.role != "body":
            continue
        if block is title_block:
            continue
        size = max_run_size(block.p)
        bold = paragraph_is_bold(block.p)
        if size and size >= body_size * 1.18 and len(block.text) <= 60 and not block.text.endswith(("。", "；")):
            ratio = size / body_size
            level = 0 if ratio >= 1.6 else (1 if ratio >= 1.35 else 2)
            block.role, block.level, block.source = f"h{level + 1}", level, "size-hint"
            continue
        if bold and len(block.text) <= 45 and not block.text.endswith(("。", "；", "，", "：")):
            block.role, block.level, block.source = "h3", 2, "bold-hint"
            continue
        # 没有编号、没有样式时，只对“短且后面接长段”的独立行做保守识别
        if (len(block.text) <= 28
                and not re.search(r"[，。；！？,;!?]", block.text)
                and "·" not in block.text
                and not re.search(r"\d{4}\s*年", block.text)
                and block.p.alignment != WD_ALIGN_PARAGRAPH.CENTER):
            prev_block = blocks[i - 1] if i > 0 else None
            prev_nonempty = next((b for b in reversed(blocks[:i]) if not b.empty), None)
            next_nonempty = next((b for b in blocks[i + 1:] if not b.empty), None)
            boundary = (prev_block is None or prev_block.empty
                        or (prev_nonempty is not None
                            and prev_nonempty.role.startswith(("h", "title"))))
            if boundary and next_nonempty and len(next_nonempty.text) >= 45:
                block.role, block.level, block.source = "h1", 0, "short-line"

    counts = {key: 0 for key in ROLE_LABELS}
    table_elements: set[int] = set()
    for block in blocks:
        if block.empty:
            continue
        if block.in_table:
            for ancestor in block.p._p.iterancestors():
                if ancestor.tag == qn("w:tbl"):
                    table_elements.add(id(ancestor))
                    break
            continue
        counts[block.role] = counts.get(block.role, 0) + 1
    counts["table"] = len(table_elements)

    return Analysis(blocks=blocks, counts=counts, body_size=body_size,
                    title_added=title_added, scheme_name=scheme.name,
                    dominant_font=dominant_body_font(blocks, body_size))


def format_counts(counts: dict[str, int]) -> str:
    parts = [f"{label} {counts.get(key, 0)}" for key, label in COUNT_ORDER]
    return " | ".join(parts)


# ---------------------------------------------------------------------------
# 4. 套用方案
# ---------------------------------------------------------------------------

def get_style(doc, key: str):
    for name in STYLE_CANDIDATES.get(key, ()):
        try:
            return doc.styles[name]
        except KeyError:
            continue
        except Exception:
            continue
    return None


def has_direct_numbering(paragraph: Paragraph) -> bool:
    ppr = paragraph._p.pPr
    return ppr is not None and ppr.find(qn("w:numPr")) is not None


def apply_run_format(run: Run, spec: RoleSpec, options: ProcessOptions) -> None:
    set_run_size(run, spec.size)
    set_run_fonts(run, spec.font_latin, spec.font_cn)
    set_run_bold(run, spec.bold)
    if not options.preserve_color:
        run.font.color.rgb = RGBColor(0, 0, 0)
    if options.clear_underline:
        run.font.underline = False


def apply_paragraph_format(paragraph: Paragraph, spec: RoleSpec, role: str,
                           options: ProcessOptions) -> None:
    pf = paragraph.paragraph_format
    # 行距
    if spec.line_mode == "exact":
        pf.line_spacing = Pt(spec.line_value)
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    elif spec.line_mode == "multiple":
        pf.line_spacing = spec.line_value
    else:
        pf.line_spacing = 1.0
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    # 段距
    pf.space_before = Pt(spec.before)
    pf.space_after = Pt(spec.after)
    # 缩进
    if role in ("body",) and not has_direct_numbering(paragraph):
        set_paragraph_indent_chars(paragraph, spec.indent, spec.size)
    elif role in ("h1", "h2", "h3", "h4", "caption"):
        set_paragraph_indent_chars(paragraph, spec.indent, spec.size)
    else:
        set_paragraph_indent_chars(paragraph, 0, spec.size)
    # 对齐
    if role == "title":
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif role == "caption":
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif role.startswith("h"):
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif role == "body":
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    # 标题不孤行
    if role in ("title", "h1", "h2", "h3", "h4"):
        pf.keep_with_next = True
    pf.widow_control = True


def apply_scheme(doc, analysis: Analysis, scheme: Scheme, options: ProcessOptions,
                 stop_cb: Callable[[], bool] | None = None) -> None:
    style_cache = {key: get_style(doc, key) for key in STYLE_CANDIDATES}

    if options.auto_number:
        for key in ("h1", "h2", "h3", "h4"):
            remove_style_numbering(style_cache.get(key))

    if options.remove_heading_border:
        for key in ("title", "h1", "h2", "h3", "h4"):
            remove_style_border(style_cache.get(key))

    counters = [0, 0, 0, 0]

    for idx, block in enumerate(analysis.blocks):
        if stop_cb and idx % 30 == 0 and stop_cb():
            raise StopRequested
        paragraph = block.p
        role = block.role
        spec = scheme.role_for(role)
        in_table = block.in_table or role == "table"

        # 表格单元格不套 Word 正文样式，避免打乱表格内原有样式
        if not in_table and options.use_word_styles and role in style_cache:
            if not (role == "body" and has_direct_numbering(paragraph)):
                try:
                    paragraph.style = style_cache[role]
                except Exception:
                    pass

        if role.startswith("h") and not options.use_word_styles:
            try:
                set_outline_level(paragraph, block.level)
            except Exception:
                pass

        if options.remove_heading_border and role in ("title", "h1", "h2", "h3", "h4"):
            remove_paragraph_border(paragraph)

        # 先删除原手工编号和原有的列表编号，避免和脚本编号叠加
        if options.auto_number and role.startswith("h"):
            if block.prefix_len:
                strip_chars(paragraph, block.prefix_len)
                block.prefix_len = 0
            remove_direct_numbering(paragraph)

        # 原有 run 的字体、字号、加粗、颜色
        for run in iter_inline_runs(paragraph):
            if (run.text or "").strip():
                apply_run_format(run, spec, options)

        apply_paragraph_format(paragraph, spec, role, options)

        # 多级编号
        if options.auto_number and role.startswith("h"):
            level = max(0, min(3, block.level))
            if level > 0 and counters[0] == 0:
                counters[0] = 1
            for j in range(0, level):
                if counters[j] == 0:
                    counters[j] = 1
            counters[level] += 1
            for j in range(level + 1, 4):
                counters[j] = 0
            prefix = ".".join(str(counters[j]) for j in range(level + 1)) + " "
            run = insert_text_prefix(paragraph, prefix)
            apply_run_format(run, spec, options)
            # add_run 可能在段落末尾，移动时 pPr 之外的 bookmark 可能在前，稳妥地再确认一次
            if paragraph._p[0].tag != qn("w:pPr"):
                paragraph._p.remove(run._r)
                paragraph._p.insert(1 if paragraph._p.pPr is not None else 0, run._r)

    if options.page_numbers:
        add_page_numbers(doc, size=min(scheme.role_for("caption").size, 12))


# ---------------------------------------------------------------------------
# 5. 单文件处理
# ---------------------------------------------------------------------------

def convert_doc_to_docx(src: Path) -> Path:
    """用本机 Word 把 .doc 转成临时 .docx（仅 Windows，且 Word 未运行时）。"""
    if os.name != "nt":
        raise RuntimeError("当前系统无法自动转换 .doc，请先另存为 .docx")
    try:
        result = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE"],
            capture_output=True, text=True, encoding="mbcs", errors="replace",
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        if "winword.exe" in (result.stdout or "").lower():
            raise RuntimeError("检测到 Word 正在运行。请先关闭 Word，或手动把 .doc 另存为 .docx 后再导入。")
    except FileNotFoundError:
        pass

    ensure_dir(TEMP_DIR)
    safe_stem = re.sub(r'[\\/:*?"<>|]+', "_", src.stem)[:60]
    dst = TEMP_DIR / f"{safe_stem}_{os.getpid()}_{int(time.time())}.docx"
    script = r"""
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $doc = $word.Documents.Open($env:SRC_PATH, $false, $true)
    $doc.SaveAs($env:DST_PATH, 12)
    $doc.Close(0)
}
finally {
    try { $word.Quit() } catch { }
}
exit 0
"""
    env = dict(os.environ)
    env["SRC_PATH"] = str(src.resolve())
    env["DST_PATH"] = str(dst.resolve())
    try:
        proc = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
             "-Command", script],
            capture_output=True, text=True,
            encoding=locale.getpreferredencoding(False), errors="replace",
            env=env, timeout=120,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except subprocess.TimeoutExpired as exc:
        if dst.exists():
            try:
                dst.unlink()
            except OSError:
                pass
        raise RuntimeError("Word 转换超时，请手动另存为 .docx") from exc
    valid = dst.exists() and zipfile.is_zipfile(dst)
    if not valid:
        if dst.exists():
            try:
                dst.unlink()
            except OSError:
                pass
        detail = (proc.stderr or proc.stdout or "").strip().splitlines()
        raise RuntimeError("Word 转换失败：" + (detail[-1] if detail else "未知错误"))
    return dst


def build_output_path(src: Path, root: Path | None, options: ProcessOptions) -> Path:
    if options.explicit_output:
        return Path(options.explicit_output).expanduser()
    suffix = sanitize_suffix(options.suffix)
    ext = ".docx"
    if options.mode == "backup":
        if src.suffix.lower() == ".docx":
            return src
        return src.with_name(src.stem + (suffix or "_排版") + ".docx")
    if options.mode == "folder":
        out_dir = Path(options.out_dir).expanduser()
        rel_parent = Path()
        if root:
            try:
                rel_parent = src.relative_to(root).parent
            except ValueError:
                rel_parent = Path()
        return out_dir / rel_parent / f"{src.stem}{suffix}{ext}"
    return src.with_name(f"{src.stem}{suffix}{ext}")


def process_file(src: Path, root: Path | None, scheme: Scheme, options: ProcessOptions,
                 log_fn: Callable[[str, str], None] | None = None,
                 stop_cb: Callable[[], bool] | None = None) -> tuple[Path, Analysis]:
    log = log_fn or (lambda msg, tag="info": None)
    src = Path(src)
    if not src.exists():
        raise FileNotFoundError(f"文件不存在：{src}")
    if src.suffix.lower() not in SUPPORTED_INPUT:
        raise ValueError(f"不支持的文件类型：{src.suffix}")

    suffix = sanitize_suffix(options.suffix)
    if options.skip_processed and (src.stem.endswith(suffix) or "_排版" in src.stem):
        raise SkipFile(f"已跳过（看起来已经排过版）：{src.name}")

    work_path = src
    temp_docx: Path | None = None
    try:
        if src.suffix.lower() == ".doc":
            log(f"正在用 Word 转换：{src.name}", "muted")
            temp_docx = convert_doc_to_docx(src)
            work_path = temp_docx
        if stop_cb and stop_cb():
            raise StopRequested

        doc = Document(str(work_path))
        analysis = analyze_document(doc, src, scheme, add_title=options.add_title, stop_cb=stop_cb)
        if stop_cb and stop_cb():
            raise StopRequested
        apply_scheme(doc, analysis, scheme, options, stop_cb=stop_cb)
        if stop_cb and stop_cb():
            raise StopRequested

        if options.mode == "source" and not suffix and not options.explicit_output:
            raise ValueError("“源文件旁生成新文件”模式下，文件名后缀不能为空")
        out = build_output_path(src, root, options)
        if out.resolve() == src.resolve() and src.suffix.lower() == ".docx":
            backup = src.with_name(src.stem + ".bak.docx")
            shutil.copy2(src, backup)
            log(f"已备份原文件：{backup.name}", "muted")
        ensure_dir(out.parent)
        tmp_out = out.with_name(out.stem + ".~tmp.docx")
        if tmp_out.exists():
            tmp_out.unlink()
        doc.save(str(tmp_out))
        # 替换原文件前先确认生成物能被正常打开，避免把坏文件写回去
        try:
            Document(str(tmp_out))
        except Exception as exc:
            try:
                tmp_out.unlink()
            except OSError:
                pass
            raise RuntimeError(f"生成的文档无法重新打开：{exc}") from exc
        try:
            os.replace(tmp_out, out)
        except Exception:
            try:
                tmp_out.unlink()
            except OSError:
                pass
            raise
        log(f"已保存：{out}", "success")
        return out, analysis
    finally:
        if temp_docx and temp_docx.exists():
            try:
                temp_docx.unlink()
            except OSError:
                pass


# ---------------------------------------------------------------------------
# 6. 命令行
# ---------------------------------------------------------------------------

def gather_cli_files(inputs: list[str], recursive: bool) -> list[tuple[Path, Path | None]]:
    results: list[tuple[Path, Path | None]] = []
    seen: set[str] = set()
    for raw in inputs:
        p = Path(raw).expanduser()
        if not p.exists():
            print(f"跳过（不存在）：{p}", file=sys.stderr)
            continue
        if p.is_dir():
            pattern = "**/*" if recursive else "*"
            for file in sorted(p.glob(pattern)):
                if not file.is_file() or file.suffix.lower() not in SUPPORTED_INPUT:
                    continue
                if file.name.startswith("~$"):
                    continue
                key = str(file.resolve()).lower()
                if key not in seen:
                    seen.add(key)
                    results.append((file, p))
        elif p.suffix.lower() in SUPPORTED_INPUT:
            key = str(p.resolve()).lower()
            if key not in seen:
                seen.add(key)
                results.append((p, None))
        else:
            print(f"跳过（只支持 .docx/.doc）：{p}", file=sys.stderr)
    return results


def run_cli(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(prog="word_layout_assistant.py",
                                     description="Word 排版助手（命令行模式）")
    parser.add_argument("inputs", nargs="+", help=".docx/.doc 文件或文件夹")
    parser.add_argument("--scheme", default="毕业规格", help="方案名（默认：毕业规格）")
    parser.add_argument("--outdir", help="输出文件夹（与 --overwrite 二选一）")
    parser.add_argument("--overwrite", action="store_true", help="覆盖原文件，先备份 .bak.docx")
    parser.add_argument("--output", help="只处理一个文件时指定输出文件")
    parser.add_argument("--suffix", default="_排版", help="输出文件名后缀（默认：_排版）")
    parser.add_argument("--recursive", action="store_true", help="递归处理文件夹里的子文件夹")
    parser.add_argument("--page-numbers", action="store_true", help="页脚加页码")
    parser.add_argument("--remove-border", action="store_true", help="去掉标题装饰线")
    parser.add_argument("--preserve-color", action="store_true", help="保留原文字颜色")
    parser.add_argument("--no-number", action="store_true", help="不自动编号")
    parser.add_argument("--no-title", action="store_true", help="无标题时不自动补标题")
    parser.add_argument("--no-styles", action="store_true", help="不套用 Word 标题样式")
    parser.add_argument("--skip-processed", action="store_true", help="跳过文件名已含 _排版 的文件")
    args = parser.parse_args(argv)

    schemes, warning = load_schemes()
    if warning:
        print(warning, file=sys.stderr)
    if args.scheme not in schemes:
        print(f"找不到方案：{args.scheme}；可用方案：{'、'.join(schemes)}", file=sys.stderr)
        return 2
    files = gather_cli_files(args.inputs, args.recursive)
    if not files:
        print("没有可处理的 .docx/.doc 文件", file=sys.stderr)
        return 1
    if args.output and len(files) != 1:
        print("--output 只能配合一个输入文件使用", file=sys.stderr)
        return 2
    mode = "folder" if args.outdir else ("backup" if args.overwrite else "source")
    options = ProcessOptions(
        mode=mode, out_dir=args.outdir or "", suffix=args.suffix,
        page_numbers=args.page_numbers,
        remove_heading_border=args.remove_border,
        preserve_color=args.preserve_color,
        include_subfolders=args.recursive,
        auto_number=not args.no_number,
        use_word_styles=not args.no_styles,
        add_title=not args.no_title,
        skip_processed=args.skip_processed,
        explicit_output=args.output or "",
    )
    scheme = schemes[args.scheme]
    success = failed = 0
    for index, (file, root) in enumerate(files, 1):
        print(f"\n[{index}/{len(files)}] {file}")
        try:
            out, analysis = process_file(
                file, root, scheme, options,
                log_fn=lambda msg, tag="info": print("  " + msg),
            )
            print(f"  识别：{format_counts(analysis.counts)}"
                  + ("（已补标题）" if analysis.title_added else ""))
            success += 1
        except SkipFile as exc:
            print(f"  {exc}")
        except Exception as exc:
            failed += 1
            print(f"  失败：{exc}", file=sys.stderr)
    print(f"\n完成：成功 {success}，失败 {failed}")
    return 0 if failed == 0 else 1


# ---------------------------------------------------------------------------
# 7. 图形界面
# ---------------------------------------------------------------------------

@dataclass
class FileItem:
    path: Path
    root: Path | None = None


class WordLayoutApp:
    def __init__(self, root: tk.Tk, dnd_module=None):
        self.root = root
        self.dnd = dnd_module
        self.schemes, warning = load_schemes()
        self.current_name = "毕业规格"
        self.dirty = False
        self._loading_scheme = False
        self.files: list[FileItem] = []
        self.queue: "queue.Queue[tuple]" = queue.Queue()
        self.running = False
        self.previewing = False
        self.stop_event = threading.Event()
        self.success = 0
        self.failed = 0
        self.last_output_dir: Path | None = None
        self._cell_editor = None
        self._editor_guard = False
        self._font_families: list[str] = []

        self.root.title(APP_TITLE)
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        self.compact = sh < 820
        win_w = min(1200, max(1040, sw - 60))
        win_h = min(920, max(700, sh - 64))
        x = max(0, (sw - win_w) // 2)
        y = 0
        self.root.geometry(f"{win_w}x{win_h}+{x}+{y}")
        self.root.minsize(1000, 680)
        self.root.configure(bg=BG)
        self._set_icon()
        self._setup_style()
        self._build_menu()
        self._build_ui()
        self._bind_events()
        self._refresh_table()
        self._refresh_file_list()
        self._set_status("就绪")
        if warning:
            self.log(warning, "error")
        self.root.after(80, self._poll_queue)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ---------- 外观 ----------
    def _set_icon(self) -> None:
        try:
            icon = tk.PhotoImage(width=32, height=32)
            icon.put("#1677ff", to=(0, 0, 32, 32))
            icon.put("#ffffff", to=(5, 7, 27, 11))
            icon.put("#ffffff", to=(5, 15, 27, 18))
            icon.put("#ffffff", to=(5, 22, 21, 25))
            self.root.iconphoto(True, icon)
            self._icon = icon
        except Exception:
            pass

    def _setup_style(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        base = ("Microsoft YaHei UI", 9)
        self.root.option_add("*Font", base)
        style.configure(".", font=base, background=BG, foreground=TEXT)
        style.configure("TFrame", background=BG)
        style.configure("Card.TFrame", background=CARD)
        style.configure("TLabel", background=BG, foreground=TEXT)
        style.configure("Card.TLabel", background=CARD, foreground=TEXT)
        style.configure("Muted.TLabel", background=CARD, foreground=MUTED)
        style.configure("Header.TLabel", background=BG, foreground=TEXT,
                        font=("Microsoft YaHei UI", 16, "bold"))
        style.configure("Sub.TLabel", background=BG, foreground="#6b7280",
                        font=("Microsoft YaHei UI", 9))
        style.configure("Section.TLabel", background=BG, foreground=TEXT,
                        font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("TButton", padding=(10, 6), font=base)
        style.configure("Accent.TButton", background=ACCENT, foreground="#ffffff",
                        borderwidth=0, focusthickness=0, padding=(20, 9),
                        font=("Microsoft YaHei UI", 10, "bold"))
        style.map("Accent.TButton",
                  background=[("active", ACCENT_DARK), ("disabled", "#9dbcf5")],
                  foreground=[("disabled", "#eef4ff")])
        style.configure("TEntry", fieldbackground="#ffffff", padding=4)
        style.configure("TCombobox", padding=4)
        style.configure("Card.TRadiobutton", background=CARD, foreground=TEXT)
        style.map("Card.TRadiobutton", background=[("active", CARD)])
        style.configure("Card.TCheckbutton", background=CARD, foreground=TEXT)
        style.map("Card.TCheckbutton", background=[("active", CARD)])
        style.configure("Small.TCheckbutton", background=CARD, foreground=TEXT,
                        font=("Microsoft YaHei UI", 8))
        style.map("Small.TCheckbutton", background=[("active", CARD)])
        style.configure("Treeview", background="#ffffff", fieldbackground="#ffffff",
                        foreground=TEXT, rowheight=27, borderwidth=0,
                        font=("Microsoft YaHei UI", 9))
        style.configure("Treeview.Heading", background="#f1f3f5", foreground="#3d4450",
                        relief="flat", font=("Microsoft YaHei UI", 9, "bold"), padding=(4, 7))
        style.map("Treeview.Heading", background=[("active", "#e9edf2")])
        style.map("Treeview", background=[("selected", "#e8f1ff")],
                  foreground=[("selected", "#111827")])
        style.configure("Horizontal.TProgressbar", troughcolor="#e8ecf1",
                        background="#1677ff", bordercolor="#dfe3e8",
                        lightcolor="#1677ff", darkcolor="#1677ff", thickness=10)
        style.configure("TScrollbar", background="#e9edf2", troughcolor="#f7f8fa",
                        bordercolor="#f7f8fa", arrowcolor="#7a828e")
        style.configure("TSeparator", background=BORDER)

    def _build_menu(self) -> None:
        menubar = tk.Menu(self.root)
        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="使用说明", command=self.show_help)
        help_menu.add_command(label="打开方案文件夹", command=self.open_scheme_folder)
        help_menu.add_separator()
        help_menu.add_command(label="关于", command=self.show_about)
        menubar.add_cascade(label="帮助", menu=help_menu)
        self.root.config(menu=menubar)

    def section(self, parent, title: str) -> tuple[tk.Frame, tk.Frame, tk.Frame]:
        outer = tk.Frame(parent, bg=BG)
        head = tk.Frame(outer, bg=BG)
        head.pack(fill="x")
        tk.Label(head, text=title, bg=BG, fg=TEXT,
                 font=("Microsoft YaHei UI", 10, "bold")).pack(side="left")
        card = tk.Frame(outer, bg=CARD, highlightbackground=BORDER,
                        highlightthickness=1, bd=0)
        card.pack(fill="both", expand=True, pady=(4, 0))
        inner = tk.Frame(card, bg=CARD)
        inner.pack(fill="both", expand=True, padx=10, pady=9)
        return outer, inner, head

    def _build_ui(self) -> None:
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(1, weight=1)
        header = tk.Frame(self.root, bg=BG)
        header.grid(row=0, column=0, sticky="ew", padx=16, pady=(10, 8))
        tk.Label(header, text=APP_TITLE, bg=BG, fg=TEXT,
                 font=("Microsoft YaHei UI", 16, "bold")).pack(anchor="w")
        tk.Label(header, text="选文件 → 调字号 → 预览 → 批量排版  ·  文件和文件夹都可以直接拖进窗口",
                 bg=BG, fg="#6b7280", font=("Microsoft YaHei UI", 9)).pack(anchor="w", pady=(3, 0))

        body = tk.Frame(self.root, bg=BG)
        body.grid(row=1, column=0, sticky="nsew", padx=16)
        body.grid_columnconfigure(0, weight=0, minsize=360)
        body.grid_columnconfigure(1, weight=1)
        body.grid_rowconfigure(0, weight=1)

        left = tk.Frame(body, bg=BG)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        left.grid_columnconfigure(0, weight=1)
        left.grid_rowconfigure(0, weight=1)
        left.grid_rowconfigure(1, weight=0)
        self._build_file_section(left)
        self._build_output_section(left)

        right = tk.Frame(body, bg=BG)
        right.grid(row=0, column=1, sticky="nsew")
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(0, weight=0)
        right.grid_rowconfigure(1, weight=1)
        self._build_scheme_section(right)
        self._build_log_section(right)

        footer = tk.Frame(self.root, bg=BG)
        footer.grid(row=2, column=0, sticky="ew", padx=16, pady=(8, 8))
        self.progress = ttk.Progressbar(footer, mode="determinate", maximum=100)
        self.progress.pack(fill="x", pady=(0, 8))
        bottom = tk.Frame(footer, bg=BG)
        bottom.pack(fill="x")
        self.status_var = tk.StringVar(value="完成：成功 0，失败 0")
        tk.Label(bottom, textvariable=self.status_var, bg=BG, fg="#5f6672",
                 font=("Microsoft YaHei UI", 9)).pack(side="left")
        self.start_btn = ttk.Button(bottom, text="开始排版", style="Accent.TButton",
                                    command=self.start_processing)
        self.start_btn.pack(side="right", padx=(8, 0))
        self.preview_btn = ttk.Button(bottom, text="预览识别", command=self.preview_selected)
        self.preview_btn.pack(side="right", padx=(8, 0))
        self.stop_btn = ttk.Button(bottom, text="停止", command=self.stop_processing,
                                   state="disabled")
        self.stop_btn.pack(side="right", padx=(8, 0))
        ttk.Button(bottom, text="打开输出目录", command=self.open_output).pack(side="right")

    def _build_file_section(self, parent) -> None:
        outer, inner, head = self.section(parent, "文件列表")
        outer.grid(row=0, column=0, sticky="nsew")
        self.file_count_label = tk.Label(head, text="0 个文件", bg=BG, fg=MUTED,
                                         font=("Microsoft YaHei UI", 9))
        self.file_count_label.pack(side="right")
        tk.Label(head, text="可拖入 .docx / .doc 或文件夹", bg=BG, fg=MUTED,
                 font=("Microsoft YaHei UI", 8)).pack(side="right", padx=(0, 10))

        list_wrap = tk.Frame(inner, bg=CARD)
        list_wrap.pack(fill="both", expand=True)
        self.file_list = tk.Listbox(
            list_wrap, selectmode="extended", activestyle="none",
            font=("Microsoft YaHei UI", 9), bg="#ffffff", fg=TEXT,
            selectbackground="#dbeafe", selectforeground="#111827",
            highlightthickness=0, relief="flat", bd=0,
            height=5 if self.compact else 8, exportselection=False,
        )
        self.file_list.pack(side="left", fill="both", expand=True)
        scroll = ttk.Scrollbar(list_wrap, orient="vertical", command=self.file_list.yview)
        scroll.pack(side="right", fill="y")
        self.file_list.configure(yscrollcommand=scroll.set)

        buttons = tk.Frame(inner, bg=CARD)
        buttons.pack(fill="x", pady=(9, 0))
        for col in range(2):
            buttons.grid_columnconfigure(col, weight=1)
        ttk.Button(buttons, text="添加文件", command=self.add_files).grid(
            row=0, column=0, sticky="ew", padx=(0, 4), pady=(0, 6))
        ttk.Button(buttons, text="添加文件夹", command=self.add_folder).grid(
            row=0, column=1, sticky="ew", padx=(4, 0), pady=(0, 6))
        ttk.Button(buttons, text="移除选中", command=self.remove_selected).grid(
            row=1, column=0, sticky="ew", padx=(0, 4))
        ttk.Button(buttons, text="清空", command=self.clear_files).grid(
            row=1, column=1, sticky="ew", padx=(4, 0))

    def _build_output_section(self, parent) -> None:
        outer, inner, _ = self.section(parent, "输出与版式")
        outer.grid(row=1, column=0, sticky="ew", pady=(14, 0))

        self.mode_var = tk.StringVar(value="source")
        ttk.Radiobutton(inner, text="源文件旁生成新文件", variable=self.mode_var,
                        value="source", command=self._on_mode_change).pack(anchor="w")
        ttk.Radiobutton(inner, text="覆盖原文件（先备份 .bak.docx）", variable=self.mode_var,
                        value="backup", command=self._on_mode_change).pack(anchor="w", pady=(2, 0))
        ttk.Radiobutton(inner, text="输出到指定文件夹", variable=self.mode_var,
                        value="folder", command=self._on_mode_change).pack(anchor="w", pady=(2, 0))

        folder_row = tk.Frame(inner, bg=CARD)
        folder_row.pack(fill="x", pady=(6, 0))
        self.outdir_var = tk.StringVar(value="")
        self.folder_entry = ttk.Entry(folder_row, textvariable=self.outdir_var)
        self.folder_entry.pack(side="left", fill="x", expand=True)
        self.browse_btn = ttk.Button(folder_row, text="浏览", width=6, command=self.browse_outdir)
        self.browse_btn.pack(side="left", padx=(6, 0))

        suffix_row = tk.Frame(inner, bg=CARD)
        suffix_row.pack(fill="x", pady=(6, 0))
        tk.Label(suffix_row, text="文件名后缀", bg=CARD, fg=TEXT,
                 font=("Microsoft YaHei UI", 9)).pack(side="left")
        self.suffix_var = tk.StringVar(value="_排版")
        ttk.Entry(suffix_row, textvariable=self.suffix_var, width=12).pack(
            side="left", padx=(8, 0), fill="x", expand=True)

        opts = tk.Frame(inner, bg=CARD)
        opts.pack(fill="x", pady=(8, 0))
        opts.grid_columnconfigure(0, weight=1)
        opts.grid_columnconfigure(1, weight=1)
        self.page_var = tk.BooleanVar(value=False)
        self.border_var = tk.BooleanVar(value=False)
        self.color_var = tk.BooleanVar(value=False)
        self.subfolder_var = tk.BooleanVar(value=False)
        self.underline_var = tk.BooleanVar(value=True)
        self.number_var = tk.BooleanVar(value=True)
        self.styles_var = tk.BooleanVar(value=True)
        self.addtitle_var = tk.BooleanVar(value=True)
        self.skip_var = tk.BooleanVar(value=False)
        items = [
            ("页脚加页码", self.page_var),
            ("去掉标题装饰线", self.border_var),
            ("保留原文字颜色", self.color_var),
            ("含子文件夹", self.subfolder_var),
            ("清除文字下划线", self.underline_var),
            ("标题改为自动编号", self.number_var),
            ("标题套用 Word 样式", self.styles_var),
        ]
        for i, (text, var) in enumerate(items):
            row, col = divmod(i, 2)
            ttk.Checkbutton(opts, text=text, variable=var,
                            style="Small.TCheckbutton").grid(
                row=row, column=col, sticky="w", pady=1)
        self._on_mode_change()

    def _build_scheme_section(self, parent) -> None:
        outer, inner, _ = self.section(parent, "字号方案")
        outer.grid(row=0, column=0, sticky="ew")

        top = tk.Frame(inner, bg=CARD)
        top.pack(fill="x")
        tk.Label(top, text="预设方案", bg=CARD, fg=TEXT,
                 font=("Microsoft YaHei UI", 9)).pack(side="left")
        self.scheme_var = tk.StringVar(value=self.current_name)
        self.scheme_combo = ttk.Combobox(top, textvariable=self.scheme_var,
                                         state="readonly", width=20,
                                         values=list(self.schemes.keys()))
        self.scheme_combo.pack(side="left", padx=(8, 12))
        self.scheme_combo.bind("<<ComboboxSelected>>", self._on_scheme_change)
        # 只读下拉框在 Windows 上会被鼠标滚轮误切换，这里拦住滚轮事件
        self.scheme_combo.bind("<MouseWheel>", lambda _event: "break")
        ttk.Button(top, text="新建方案", command=self.new_scheme).pack(side="left", padx=(0, 8))
        ttk.Button(top, text="删除方案", command=self.delete_scheme).pack(side="left", padx=(0, 8))
        ttk.Button(top, text="识别文档样式", command=self.identify_document_style).pack(side="left")

        row2 = tk.Frame(inner, bg=CARD)
        row2.pack(fill="x", pady=(8, 0))
        # pack(side="right") 会反序排列，这里按反序放入，视觉上是 导入 / 导出 / 保存 / 恢复
        for text, command in [
            ("恢复默认", self.restore_default),
            ("保存修改", self.save_current),
            ("导出方案", self.export_scheme),
            ("导入方案", self.import_scheme),
        ]:
            button = ttk.Button(row2, text=text, command=command)
            button.pack(side="right", padx=(8, 0))
            if text == "保存修改":
                self.save_btn = button
                button.configure(state="disabled")

        table_wrap = tk.Frame(inner, bg=CARD)
        table_wrap.pack(fill="x", pady=(10, 0))
        columns = ("role", "font", "size", "bold", "line", "indent", "spacing")
        headings = ("角色", "字体", "字号", "加粗", "行距", "首行缩进", "段前/段后")
        widths = (82, 142, 76, 86, 92, 84, 108)
        self.scheme_tree = ttk.Treeview(table_wrap, columns=columns, show="headings",
                                        height=6 if self.compact else 8, selectmode="browse")
        for col, title, width in zip(columns, headings, widths):
            self.scheme_tree.heading(col, text=title)
            anchor = "w" if col in ("role", "font") else "center"
            self.scheme_tree.column(col, width=width, minwidth=60, anchor=anchor,
                                    stretch=(col in ("font", "spacing")))
        self.scheme_tree.pack(side="left", fill="x", expand=True)
        scroll = ttk.Scrollbar(table_wrap, orient="vertical", command=self.scheme_tree.yview)
        scroll.pack(side="right", fill="y")
        self.scheme_tree.configure(yscrollcommand=scroll.set)
        self.scheme_tree.tag_configure("odd", background="#ffffff")
        self.scheme_tree.tag_configure("even", background="#fbfcfd")
        self.scheme_tree.bind("<Double-1>", self._on_tree_double_click)

        footer = tk.Frame(inner, bg=CARD)
        footer.pack(fill="x", pady=(8, 0))
        tk.Label(footer, text="双击单元格修改；自定义行可删除", bg=CARD, fg=MUTED,
                 font=("Microsoft YaHei UI", 8)).pack(side="left")
        ttk.Button(footer, text="修改选中行", command=self.edit_selected_role).pack(
            side="right", padx=(8, 0))
        ttk.Button(footer, text="删除行", command=self.delete_role).pack(
            side="right", padx=(8, 0))
        ttk.Button(footer, text="添加行", command=self.add_role).pack(side="right")

    def _build_log_section(self, parent) -> None:
        outer, inner, head = self.section(parent, "运行日志")
        outer.grid(row=1, column=0, sticky="nsew", pady=(14, 0))
        ttk.Button(head, text="清空日志", command=self.clear_log).pack(side="right")
        wrap = tk.Frame(inner, bg=CARD)
        wrap.pack(fill="both", expand=True)
        self.log_text = tk.Text(
            wrap, height=5 if self.compact else 7, wrap="word", font=("Microsoft YaHei UI", 9),
            bg="#fbfcfd", fg=TEXT, relief="flat", bd=0,
            padx=10, pady=8, state="disabled", cursor="arrow",
            selectbackground="#cfe3ff",
        )
        self.log_text.pack(side="left", fill="both", expand=True)
        scroll = ttk.Scrollbar(wrap, orient="vertical", command=self.log_text.yview)
        scroll.pack(side="right", fill="y")
        self.log_text.configure(yscrollcommand=scroll.set)
        self.log_text.tag_configure("info", foreground=TEXT)
        self.log_text.tag_configure("muted", foreground="#7a828e")
        self.log_text.tag_configure("head", foreground="#1f2329",
                                    font=("Microsoft YaHei UI", 9, "bold"))
        self.log_text.tag_configure("success", foreground=GREEN)
        self.log_text.tag_configure("error", foreground=RED)
        self.log_text.tag_configure("warn", foreground=ORANGE)
        self.log_text.tag_configure("accent", foreground=ACCENT)

    def _bind_events(self) -> None:
        self.file_list.bind("<<ListboxSelect>>", self._on_file_select)
        if self.dnd:
            for widget in (self.root, self.file_list):
                try:
                    widget.drop_target_register(self.dnd)
                    widget.dnd_bind("<<Drop>>", self._on_drop)
                except Exception:
                    pass

    # ---------- 方案表格 ----------
    def current_scheme(self) -> Scheme:
        return self.schemes.get(self.current_name) or next(iter(self.schemes.values()))

    def _refresh_table(self, select_key: str | None = None) -> None:
        if not hasattr(self, "scheme_tree"):
            return
        self.scheme_tree.delete(*self.scheme_tree.get_children())
        scheme = self.current_scheme()
        for index, spec in enumerate(scheme.rows()):
            tag = "even" if index % 2 else "odd"
            self.scheme_tree.insert(
                "", "end", iid=spec.key,
                values=(spec.label, spec.font_cn, fmt_pt(spec.size), spec.bold,
                        line_display(spec), f"{fmt_num(spec.indent)} 字符", spacing_display(spec)),
                tags=(tag,),
            )
        if select_key and self.scheme_tree.exists(select_key):
            self.scheme_tree.selection_set(select_key)
            self.scheme_tree.focus(select_key)
        self.scheme_combo.configure(values=list(self.schemes.keys()))
        self.scheme_combo.set(self.current_name)
        self._update_title()

    def _update_title(self) -> None:
        self.root.title(APP_TITLE + (" *" if self.dirty else ""))

    def _mark_dirty(self) -> None:
        self.dirty = True
        self._update_title()
        if hasattr(self, "save_btn"):
            self.save_btn.configure(state="normal")
        self._set_status("方案已修改，记得点“保存修改”")

    def _on_scheme_change(self, _event=None) -> None:
        if self._loading_scheme:
            return
        name = self.scheme_var.get()
        if name == self.current_name:
            return
        if self.dirty:
            answer = messagebox.askyesnocancel("未保存的修改", "当前方案有未保存的修改，是否先保存？")
            if answer is None:
                self._loading_scheme = True
                self.scheme_var.set(self.current_name)
                self._loading_scheme = False
                return
            if answer:
                self.save_current(silent=True)
        if name not in self.schemes:
            return
        self.current_name = name
        self.dirty = False
        self._refresh_table()
        self._set_status(f"当前方案：{name}")
        self.log(f"已切换方案：{name}", "muted")

    def _on_tree_double_click(self, event) -> None:
        row_id = self.scheme_tree.identify_row(event.y)
        col_id = self.scheme_tree.identify_column(event.x)
        if not row_id or not col_id:
            return
        try:
            col_index = int(col_id.lstrip("#")) - 1
        except ValueError:
            return
        columns = ("role", "font", "size", "bold", "line", "indent", "spacing")
        if not 0 <= col_index < len(columns):
            return
        key = columns[col_index]
        if key == "role":
            self.edit_selected_role()
            return
        spec = self.current_scheme().roles.get(row_id)
        if spec is None:
            return
        if key == "bold":
            order = ["加粗", "不加粗", "保持原样"]
            spec.bold = order[(order.index(spec.bold) + 1) % len(order)] \
                if spec.bold in order else "加粗"
            self._mark_dirty()
            self._refresh_table(select_key=row_id)
            return
        bbox = self.scheme_tree.bbox(row_id, col_id)
        if not bbox:
            return
        x, y, width, height = bbox
        self._open_cell_editor(spec, key, x, y, width, height)

    def _open_cell_editor(self, spec: RoleSpec, key: str, x: int, y: int,
                          width: int, height: int) -> None:
        self._close_cell_editor()
        values = {
            "font": spec.font_cn,
            "size": fmt_num(spec.size),
            "line": line_display(spec),
            "indent": fmt_num(spec.indent),
            "spacing": spacing_display(spec),
        }
        if key == "font":
            if not self._font_families:
                try:
                    self._font_families = sorted(set(tkfont.families()), key=str.lower)
                except Exception:
                    self._font_families = ["宋体", "黑体", "楷体", "仿宋", "微软雅黑", "Times New Roman"]
            editor = ttk.Combobox(self.scheme_tree, values=self._font_families,
                                  state="normal", height=16)
        elif key == "line":
            editor = ttk.Combobox(self.scheme_tree,
                                  values=["single", "1.2倍", "1.5倍", "2倍", "16pt", "20pt", "28pt"],
                                  state="normal")
        else:
            editor = ttk.Entry(self.scheme_tree)
        editor.place(x=x, y=y, width=max(width, 80), height=height)
        editor.insert(0, values[key])
        editor.focus_set()
        editor.select_range(0, "end")
        self._cell_editor = editor
        self._editor_guard = False

        def commit(_event=None):
            if self._editor_guard:
                return
            value = editor.get()
            self._editor_guard = True
            try:
                self._apply_cell_value(spec, key, value)
            finally:
                self._close_cell_editor()

        def cancel(_event=None):
            self._editor_guard = True
            self._close_cell_editor()

        editor.bind("<Return>", commit)
        editor.bind("<KP_Enter>", commit)
        editor.bind("<Escape>", cancel)
        editor.bind("<FocusOut>", commit)
        if isinstance(editor, ttk.Combobox):
            editor.bind("<<ComboboxSelected>>", commit)

    def _close_cell_editor(self) -> None:
        if self._cell_editor is not None:
            try:
                self._cell_editor.destroy()
            except Exception:
                pass
            self._cell_editor = None

    def _apply_cell_value(self, spec: RoleSpec, key: str, value: str) -> None:
        try:
            if key == "font":
                value = value.strip()
                if value:
                    spec.font_cn = value
            elif key == "size":
                spec.size = parse_size(value)
            elif key == "line":
                spec.line_mode, spec.line_value = parse_line(value)
            elif key == "indent":
                text = str(value).strip().replace("字符", "").replace("字", "")
                spec.indent = max(0.0, float(text))
            elif key == "spacing":
                spec.before, spec.after = parse_spacing(value)
        except Exception as exc:
            messagebox.showerror("修改失败", str(exc), parent=self.root)
            return
        self._mark_dirty()
        self._refresh_table(select_key=spec.key)

    def edit_selected_role(self) -> None:
        selection = self.scheme_tree.selection()
        if not selection:
            messagebox.showinfo("修改选中行", "请先在表格中选择一行。", parent=self.root)
            return
        self._open_role_editor(selection[0])

    def _open_role_editor(self, key: str) -> None:
        spec = self.current_scheme().roles.get(key)
        if spec is None:
            return
        win = tk.Toplevel(self.root)
        win.title(f"修改角色：{spec.label}")
        win.configure(bg=CARD)
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()
        frame = tk.Frame(win, bg=CARD, padx=16, pady=14)
        frame.pack(fill="both", expand=True)

        def label(row, text):
            tk.Label(frame, text=text, bg=CARD, fg=TEXT,
                     font=("Microsoft YaHei UI", 9)).grid(row=row, column=0,
                                                          sticky="w", pady=5, padx=(0, 10))

        entries: dict[str, ttk.Entry] = {}
        fields = [
            ("font_cn", "中文字体", spec.font_cn),
            ("font_latin", "西文字体", spec.font_latin),
            ("size", "字号", fmt_num(spec.size)),
            ("bold", "加粗", spec.bold),
            ("line", "行距", line_display(spec)),
            ("indent", "首行缩进（字符）", fmt_num(spec.indent)),
            ("before", "段前（磅）", fmt_num(spec.before)),
            ("after", "段后（磅）", fmt_num(spec.after)),
        ]
        for i, (field, text, value) in enumerate(fields):
            label(i, text)
            if field == "bold":
                entry = ttk.Combobox(frame, values=["加粗", "不加粗", "保持原样"], state="readonly")
                entry.set(value)
            else:
                entry = ttk.Entry(frame)
                entry.insert(0, value)
            entry.grid(row=i, column=1, sticky="ew", pady=5)
            entries[field] = entry  # type: ignore[assignment]
        label(len(fields), "识别正则")
        pattern_entry = ttk.Entry(frame)
        pattern_entry.insert(0, spec.pattern)
        pattern_entry.grid(row=len(fields), column=1, sticky="ew", pady=5)
        tk.Label(frame, text="仅自定义角色需要；留空表示只作为样式行",
                 bg=CARD, fg=MUTED, font=("Microsoft YaHei UI", 8)).grid(
            row=len(fields) + 1, column=1, sticky="w")
        frame.grid_columnconfigure(1, weight=1)

        def save():
            try:
                font_cn = entries["font_cn"].get().strip()
                font_latin = entries["font_latin"].get().strip()
                size = parse_size(entries["size"].get())
                bold = entries["bold"].get().strip() or "不加粗"
                line_mode, line_value = parse_line(entries["line"].get())
                indent = max(0.0, float(entries["indent"].get().strip() or 0))
                before = max(0.0, float(entries["before"].get().strip() or 0))
                after = max(0.0, float(entries["after"].get().strip() or 0))
                pattern = pattern_entry.get().strip()
                if pattern:
                    re.compile(pattern)
            except re.error as exc:
                messagebox.showerror("正则无效", f"识别正则无法编译：\n{exc}", parent=win)
                return
            except Exception as exc:
                messagebox.showerror("修改失败", str(exc), parent=win)
                return
            if font_cn:
                spec.font_cn = font_cn
            if font_latin:
                spec.font_latin = font_latin
            spec.size = size
            spec.bold = bold if bold in ("加粗", "不加粗", "保持原样") else "不加粗"
            spec.line_mode, spec.line_value = line_mode, line_value
            spec.indent, spec.before, spec.after = indent, before, after
            spec.pattern = pattern
            self._mark_dirty()
            self._refresh_table(select_key=spec.key)
            win.destroy()

        btn_row = tk.Frame(frame, bg=CARD)
        btn_row.grid(row=len(fields) + 2, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(btn_row, text="取消", command=win.destroy).pack(side="right")
        ttk.Button(btn_row, text="保存", command=save).pack(side="right", padx=(0, 8))
        win.update_idletasks()
        try:
            win.geometry(f"+{self.root.winfo_rootx() + 220}+{self.root.winfo_rooty() + 150}")
        except Exception:
            pass

    def add_role(self) -> None:
        label = simpledialog.askstring("添加角色行", "角色名称（例如：摘要、关键词）：",
                                       parent=self.root)
        if not label:
            return
        label = label.strip()
        if not label:
            return
        if any(spec.label == label for spec in self.current_scheme().rows()):
            messagebox.showwarning("添加角色行", "已存在同名角色。", parent=self.root)
            return
        pattern = simpledialog.askstring(
            "识别规则", "用正则匹配这类段落（可留空，仅作样式行）：\n例如：^摘\\s*要",
            parent=self.root)
        pattern = (pattern or "").strip()
        if pattern:
            try:
                re.compile(pattern)
            except re.error as exc:
                messagebox.showerror("正则无效", str(exc), parent=self.root)
                return
        base = self.current_scheme().role_for("body").clone()
        n = 1
        while f"custom_{n}" in self.current_scheme().roles:
            n += 1
        base.key = f"custom_{n}"
        base.label = label
        base.pattern = pattern
        self.current_scheme().roles[base.key] = base
        self._mark_dirty()
        self._refresh_table(select_key=base.key)

    def delete_role(self) -> None:
        selection = self.scheme_tree.selection()
        if not selection:
            messagebox.showinfo("删除行", "请先选择一行。", parent=self.root)
            return
        key = selection[0]
        if key in CORE_ROLE_KEYS:
            messagebox.showinfo("删除行", "内置角色不能删除；可以修改它的格式。", parent=self.root)
            return
        spec = self.current_scheme().roles.get(key)
        if not spec:
            return
        if not messagebox.askyesno("删除行", f"确定删除自定义角色“{spec.label}”吗？",
                                   parent=self.root):
            return
        del self.current_scheme().roles[key]
        self._mark_dirty()
        self._refresh_table()

    # ---------- 方案管理 ----------
    def save_current(self, silent: bool = False) -> None:
        try:
            save_schemes(self.schemes)
            self.dirty = False
            self._update_title()
            if hasattr(self, "save_btn"):
                self.save_btn.configure(state="disabled")
            if not silent:
                self.log("方案已保存到 user_schemes.json", "success")
                self._set_status("方案已保存")
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc), parent=self.root)

    def new_scheme(self) -> None:
        name = simpledialog.askstring("新建方案", "给新方案起个名字：", parent=self.root)
        if not name:
            return
        name = name.strip()
        if not name:
            return
        if name in self.schemes:
            messagebox.showwarning("新建方案", "已存在同名方案。", parent=self.root)
            return
        scheme = self.current_scheme().clone()
        scheme.name = name
        scheme.builtin = False
        self.schemes[name] = scheme
        self.current_name = name
        self.dirty = False
        self._refresh_table()
        self.save_current(silent=True)
        self.log(f"已新建方案：{name}", "success")
        self._set_status(f"当前方案：{name}")

    def delete_scheme(self) -> None:
        name = self.current_name
        if name in BUILTIN_SCHEMES:
            messagebox.showinfo("删除方案", "内置方案不能删除；可以修改后另存为新方案。",
                                parent=self.root)
            return
        if not messagebox.askyesno("删除方案", f"确定删除方案“{name}”吗？", parent=self.root):
            return
        del self.schemes[name]
        self.current_name = next(iter(self.schemes))
        self.dirty = False
        self._refresh_table()
        self.save_current(silent=True)
        self.log(f"已删除方案：{name}", "muted")

    def restore_default(self) -> None:
        name = self.current_name
        if not messagebox.askyesno("恢复默认", f"将“{name}”恢复为默认格式？", parent=self.root):
            return
        if name in BUILTIN_SCHEMES:
            self.schemes[name] = BUILTIN_SCHEMES[name].clone()
        else:
            self.schemes[name] = BUILTIN_SCHEMES["毕业规格"].clone()
            self.schemes[name].name = name
            self.schemes[name].builtin = False
        self.dirty = False
        self._refresh_table()
        self.save_current(silent=True)
        self.log(f"已恢复默认：{name}", "muted")

    def import_scheme(self) -> None:
        path = filedialog.askopenfilename(
            title="导入字号方案", parent=self.root,
            filetypes=[("字号方案", "*.json"), ("所有文件", "*.*")])
        if not path:
            return
        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            entries = data.get("schemes") if isinstance(data, dict) else data
            if isinstance(data, dict) and "scheme" in data:
                entries = [data["scheme"]]
            if isinstance(data, dict) and "roles" in data:
                entries = [data]
            if not isinstance(entries, list):
                raise ValueError("JSON 里没有找到方案")
            added = []
            for entry in entries:
                scheme = Scheme.from_dict(entry)
                if scheme.name in BUILTIN_SCHEMES or scheme.name in self.schemes:
                    base = scheme.name
                    n = 2
                    while f"{base} ({n})" in self.schemes:
                        n += 1
                    scheme.name = f"{base} ({n})"
                self.schemes[scheme.name] = scheme
                added.append(scheme.name)
            if not added:
                raise ValueError("没有可导入的方案")
            self.current_name = added[0]
            self.dirty = False
            self._refresh_table()
            self.save_current(silent=True)
            self.log(f"已导入方案：{'、'.join(added)}", "success")
        except Exception as exc:
            messagebox.showerror("导入失败", str(exc), parent=self.root)

    def export_scheme(self) -> None:
        path = filedialog.asksaveasfilename(
            title="导出字号方案", parent=self.root,
            defaultextension=".json", initialfile=f"{self.current_name}.json",
            filetypes=[("字号方案", "*.json")])
        if not path:
            return
        try:
            payload = {"version": 1, "scheme": self.current_scheme().to_dict()}
            Path(path).write_text(json.dumps(payload, ensure_ascii=False, indent=2),
                                  encoding="utf-8")
            self.log(f"方案已导出：{path}", "success")
        except Exception as exc:
            messagebox.showerror("导出失败", str(exc), parent=self.root)

    def identify_document_style(self) -> None:
        item = self._selected_item() or (self.files[0] if self.files else None)
        if item is None:
            messagebox.showinfo("识别文档样式", "请先添加一个文件。", parent=self.root)
            return
        try:
            analysis = self._analyze_preview(item.path)
            counts = analysis.counts
            body_ratio = analysis.body_size
            font = analysis.dominant_font or "未知"
            recommended = "毕业规格"
            if "仿宋" in font or body_ratio >= 15:
                recommended = "公文标准"
            elif "微软雅黑" in font:
                recommended = "工作报告"
            elif body_ratio >= 12 or counts.get("h1", 0):
                recommended = "论文通用"
            text = (
                f"文件：{item.path.name}\n\n"
                f"识别结果：{format_counts(counts)}\n"
                f"正文基准：{font}  {fmt_pt(body_ratio)}\n"
                f"建议方案：{recommended}\n\n"
                f"是否切换到“{recommended}”？"
            )
            if messagebox.askyesno("识别文档样式", text, parent=self.root):
                if recommended in self.schemes:
                    self.current_name = recommended
                    self.dirty = False
                    self._refresh_table()
                    self._set_status(f"当前方案：{recommended}")
        except Exception as exc:
            messagebox.showerror("识别失败", str(exc), parent=self.root)

    def _analyze_preview(self, path: Path) -> Analysis:
        work = path
        temp = None
        try:
            if path.suffix.lower() == ".doc":
                temp = convert_doc_to_docx(path)
                work = temp
            doc = Document(str(work))
            return analyze_document(doc, path, self.current_scheme(),
                                    add_title=self.addtitle_var.get())
        finally:
            if temp and temp.exists():
                try:
                    temp.unlink()
                except OSError:
                    pass

    # ---------- 文件 ----------
    def add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="添加 Word 文档", parent=self.root,
            filetypes=[("Word 文档", "*.docx *.doc"), ("所有文件", "*.*")])
        if paths:
            self.add_paths(paths)

    def add_folder(self) -> None:
        folder = filedialog.askdirectory(title="添加文件夹", parent=self.root)
        if folder:
            self.add_paths([folder])

    def add_paths(self, paths: Iterable[str]) -> None:
        added = 0
        unsupported: list[str] = []
        existing = {str(item.path.resolve()).lower() for item in self.files}
        for raw in paths:
            path = Path(raw).expanduser()
            if path.is_dir():
                pattern = "**/*" if self.subfolder_var.get() else "*"
                candidates = sorted(path.glob(pattern))
                for file in candidates:
                    if not file.is_file() or file.suffix.lower() not in SUPPORTED_INPUT:
                        continue
                    if file.name.startswith("~$"):
                        continue
                    key = str(file.resolve()).lower()
                    if key in existing:
                        continue
                    existing.add(key)
                    self.files.append(FileItem(file, path))
                    added += 1
            elif path.is_file():
                if path.suffix.lower() not in SUPPORTED_INPUT:
                    unsupported.append(path.name)
                    continue
                key = str(path.resolve()).lower()
                if key in existing:
                    continue
                existing.add(key)
                self.files.append(FileItem(path, None))
                added += 1
            else:
                unsupported.append(str(path))
        self._refresh_file_list()
        if added:
            self.log(f"已添加 {added} 个文件。", "muted")
            self._set_status(f"已添加 {added} 个文件")
        if unsupported:
            messagebox.showwarning("部分文件未添加",
                                   "只支持 .docx 和 .doc：\n" + "\n".join(unsupported[:8]),
                                   parent=self.root)

    def _on_drop(self, event) -> None:
        try:
            paths = self.root.tk.splitlist(event.data)
        except Exception:
            paths = [event.data]
        self.add_paths(paths)

    def _refresh_file_list(self) -> None:
        if not hasattr(self, "file_list"):
            return
        self.file_list.delete(0, "end")
        for item in self.files:
            self.file_list.insert("end", item.path.name)
        self.file_count_label.configure(text=f"{len(self.files)} 个文件")
        if self.files:
            self.file_count_label.configure(fg=TEXT)
        else:
            self.file_count_label.configure(fg=MUTED)

    def _on_file_select(self, _event=None) -> None:
        item = self._selected_item()
        if item:
            self._set_status(str(item.path))

    def _selected_item(self) -> FileItem | None:
        selection = self.file_list.curselection()
        if not selection:
            return None
        index = selection[0]
        return self.files[index] if 0 <= index < len(self.files) else None

    def remove_selected(self) -> None:
        selection = list(self.file_list.curselection())
        for index in reversed(selection):
            if 0 <= index < len(self.files):
                del self.files[index]
        self._refresh_file_list()
        if selection:
            self._set_status(f"已移除 {len(selection)} 个文件")

    def clear_files(self) -> None:
        self.files.clear()
        self._refresh_file_list()
        self._set_status("文件列表已清空")

    def browse_outdir(self) -> None:
        folder = filedialog.askdirectory(title="选择输出文件夹", parent=self.root)
        if folder:
            self.outdir_var.set(folder)
            self.mode_var.set("folder")
            self._on_mode_change()

    def _on_mode_change(self) -> None:
        folder_mode = self.mode_var.get() == "folder"
        state = "normal" if folder_mode else "disabled"
        try:
            self.folder_entry.configure(state=state)
            self.browse_btn.configure(state=state)
        except Exception:
            pass

    # ---------- 日志 / 状态 ----------
    def log(self, message: str, tag: str = "info") -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", message.rstrip() + "\n", tag)
        # 控制日志长度，避免长任务内存膨胀
        try:
            if int(self.log_text.index("end-1c").split(".")[0]) > 4000:
                self.log_text.delete("1.0", "800.0")
        except Exception:
            pass
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def clear_log(self) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _set_status(self, text: str) -> None:
        self.status_var.set(text)

    def _set_running(self, running: bool, preview: bool = False) -> None:
        self.running = running
        self.previewing = preview and running
        self.start_btn.configure(state="disabled" if running else "normal")
        self.preview_btn.configure(state="disabled" if running else "normal")
        self.stop_btn.configure(state="normal" if running and not preview else "disabled")

    # ---------- 预览 ----------
    def preview_selected(self) -> None:
        if self.running:
            return
        item = self._selected_item() or (self.files[0] if self.files else None)
        if item is None:
            messagebox.showinfo("预览识别", "请先添加文件，或在上方列表中选择一个文件。",
                                parent=self.root)
            return
        self.clear_log()
        self._set_running(True, preview=True)
        self.progress.configure(mode="indeterminate")
        self.progress.start(12)
        self.log(f"正在预览：{item.path.name}", "head")
        self._set_status("正在识别文档结构…")
        scheme = self.current_scheme().clone()
        add_title = self.addtitle_var.get()
        thread = threading.Thread(
            target=self._preview_worker, args=(item, scheme, add_title), daemon=True)
        thread.start()

    def _preview_worker(self, item: FileItem, scheme: Scheme, add_title: bool) -> None:
        try:
            work = item.path
            temp = None
            if item.path.suffix.lower() == ".doc":
                temp = convert_doc_to_docx(item.path)
                work = temp
            doc = Document(str(work))
            analysis = analyze_document(doc, item.path, scheme, add_title=add_title)
            self.queue.put(("preview_done", item, analysis))
        except Exception as exc:
            self.queue.put(("preview_error", item, exc, traceback.format_exc()))
        finally:
            if 'temp' in locals() and temp and temp.exists():
                try:
                    temp.unlink()
                except OSError:
                    pass

    # ---------- 批量排版 ----------
    def _collect_options(self) -> ProcessOptions:
        mode = self.mode_var.get()
        out_dir = self.outdir_var.get().strip()
        if mode == "folder" and not out_dir:
            raise ValueError("请先选择输出文件夹。")
        suffix = sanitize_suffix(self.suffix_var.get())
        if mode == "source" and not suffix:
            raise ValueError("“源文件旁生成新文件”模式下，文件名后缀不能为空。")
        return ProcessOptions(
            mode=mode, out_dir=out_dir, suffix=suffix,
            page_numbers=self.page_var.get(),
            remove_heading_border=self.border_var.get(),
            preserve_color=self.color_var.get(),
            include_subfolders=self.subfolder_var.get(),
            clear_underline=self.underline_var.get(),
            auto_number=self.number_var.get(),
            use_word_styles=self.styles_var.get(),
            add_title=self.addtitle_var.get(),
            skip_processed=self.skip_var.get(),
        )

    def start_processing(self) -> None:
        if self.running:
            return
        if not self.files:
            messagebox.showinfo("开始排版", "请先添加 .docx 或 .doc 文件。", parent=self.root)
            return
        try:
            options = self._collect_options()
        except ValueError as exc:
            messagebox.showwarning("输出设置", str(exc), parent=self.root)
            return
        if self.dirty:
            self.save_current(silent=True)
        self.clear_log()
        self.success = self.failed = 0
        self.stop_event.clear()
        self.progress.stop()
        self.progress.configure(mode="determinate", maximum=max(1, len(self.files)),
                                value=0)
        self._set_running(True, preview=False)
        self._set_status(f"准备处理 {len(self.files)} 个文件…")
        scheme = self.current_scheme().clone()
        files = list(self.files)
        self.log(f"开始排版：{len(files)} 个文件，方案：{scheme.name}", "head")
        self.log("识别规则：Word 样式 / 大纲级别 / 手工编号 / 题注 / 字号加粗线索", "muted")
        thread = threading.Thread(
            target=self._process_worker, args=(files, scheme, options), daemon=True)
        thread.start()

    def _process_worker(self, files: list[FileItem], scheme: Scheme,
                        options: ProcessOptions) -> None:
        total = len(files)
        for index, item in enumerate(files):
            if self.stop_event.is_set():
                break
            self.queue.put(("log", f"[{index + 1}/{total}] {item.path.name}", "head"))
            try:
                out, analysis = process_file(
                    item.path, item.root, scheme, options,
                    log_fn=lambda msg, tag="info": self.queue.put(("log", msg, tag)),
                    stop_cb=self.stop_event.is_set,
                )
                self.queue.put(("file_done", index, True, analysis, out))
            except StopRequested:
                break
            except SkipFile as exc:
                self.queue.put(("log", str(exc), "muted"))
                self.queue.put(("file_done", index, None, None, None))
            except Exception as exc:
                detail = traceback.format_exc().strip().splitlines()
                self.queue.put(("log", f"失败：{exc}", "error"))
                if detail:
                    self.queue.put(("log", "    " + detail[-1], "muted"))
                self.queue.put(("file_done", index, False, None, None))
            self.queue.put(("progress", index + 1))
        self.queue.put(("worker_done", total, self.stop_event.is_set()))

    def stop_processing(self) -> None:
        if not self.running:
            return
        self.stop_event.set()
        self.stop_btn.configure(state="disabled")
        self._set_status("正在停止…（当前文件处理完会立即退出）")
        self.log("已请求停止，请稍候…", "warn")

    # ---------- 队列 ----------
    def _poll_queue(self) -> None:
        try:
            while True:
                msg = self.queue.get_nowait()
                kind = msg[0]
                if kind == "log":
                    self.log(msg[1], msg[2] if len(msg) > 2 else "info")
                elif kind == "progress":
                    try:
                        self.progress.configure(value=msg[1])
                    except Exception:
                        pass
                elif kind == "file_done":
                    _, index, ok, analysis, out = msg
                    if ok is True:
                        self.success += 1
                        self._mark_file(index, True)
                        self.log(f"完成：{format_counts(analysis.counts)}"
                                 + ("（已补标题）" if analysis.title_added else ""), "success")
                        self.log(f"输出：{out}", "muted")
                        self.last_output_dir = Path(out).parent
                    elif ok is False:
                        self.failed += 1
                        self._mark_file(index, False)
                    self._set_status(f"完成：成功 {self.success}，失败 {self.failed}")
                elif kind == "preview_done":
                    _, item, analysis = msg
                    self._finish_preview(item, analysis)
                elif kind == "preview_error":
                    _, item, exc, tb = msg
                    self._finish_preview_error(item, exc, tb)
                elif kind == "worker_done":
                    _, total, stopped = msg
                    self._finish_worker(total, stopped)
        except queue.Empty:
            pass
        except Exception:
            traceback.print_exc()
        self.root.after(80, self._poll_queue)

    def _mark_file(self, index: int, ok: bool) -> None:
        try:
            self.file_list.itemconfig(index, foreground=GREEN if ok else RED)
        except Exception:
            pass

    def _finish_preview(self, item: FileItem, analysis: Analysis) -> None:
        self.progress.stop()
        self.progress.configure(mode="determinate", value=0)
        self._set_running(False)
        self.log(f"识别结果：{format_counts(analysis.counts)}", "accent")
        font = analysis.dominant_font or "未知"
        self.log(f"正文基准：{font}  {fmt_pt(analysis.body_size)}", "muted")
        if analysis.title_added:
            self.log("文档没有标题，排版时会自动补一个标题。", "warn")
        shown = 0
        for block in analysis.blocks:
            if block.empty:
                continue
            if shown >= 80:
                self.log("……其余段落省略，开始排版即可看到完整结果。", "muted")
                break
            label = ROLE_LABELS.get(block.role, block.role)
            if block.role.startswith("h"):
                label = f"{label}"
            text = block.text.replace("\n", " ")
            if len(text) > 48:
                text = text[:48] + "…"
            self.log(f"  {label:<6} {text}", "muted")
            shown += 1
        self._set_status(f"预览完成：{format_counts(analysis.counts)}")
        self.log("提示：预览不会修改文件。点“开始排版”应用方案。", "muted")

    def _finish_preview_error(self, item: FileItem, exc: Exception, tb: str) -> None:
        self.progress.stop()
        self.progress.configure(mode="determinate", value=0)
        self._set_running(False)
        self.log(f"预览失败：{exc}", "error")
        self._set_status("预览失败")

    def _finish_worker(self, total: int, stopped: bool) -> None:
        self.progress.stop()
        self.progress.configure(mode="determinate",
                                value=0 if stopped else total)
        self._set_running(False)
        self._set_status(f"完成：成功 {self.success}，失败 {self.failed}")
        if stopped:
            self.log(f"已停止。完成：成功 {self.success}，失败 {self.failed}", "warn")
        else:
            self.log(f"全部完成：成功 {self.success}，失败 {self.failed}", "head")
        # 完成后把当前方案保存好，避免误以为方案丢了
        if self.dirty:
            self.save_current(silent=True)

    # ---------- 其他 ----------
    def open_output(self) -> None:
        target: Path | None = self.last_output_dir
        if target is None and self.mode_var.get() == "folder" and self.outdir_var.get().strip():
            target = Path(self.outdir_var.get().strip())
        if target is None and self.files:
            target = self.files[0].path.parent
        if target is None:
            target = APP_DIR
        try:
            target.mkdir(parents=True, exist_ok=True)
            os.startfile(str(target))  # type: ignore[attr-defined]
        except Exception as exc:
            messagebox.showerror("打开输出目录", str(exc), parent=self.root)

    def open_scheme_folder(self) -> None:
        try:
            os.startfile(str(APP_DIR))  # type: ignore[attr-defined]
        except Exception:
            pass

    def show_help(self) -> None:
        messagebox.showinfo(
            "使用说明",
            "1. 添加 .docx / .doc 文件，或把文件、文件夹直接拖进窗口。\n"
            "2. 在“字号方案”中选择预设；双击表格单元格可改字体、字号、行距等。\n"
            "3. 点“预览识别”查看标题、正文、图表注的识别结果；预览不改文件。\n"
            "4. 勾选“标题改为自动编号”会生成 1 / 1.1 / 1.1.1 编号，并删除原来的手工编号。\n"
            "5. 勾选“标题套用 Word 样式”后，Word 的导航窗格和自动目录可以直接使用。\n"
            "6. 设置输出方式，点“开始排版”批量处理。\n\n"
            "默认：没有标题会自动补一个标题；不跳过文件名带 _排版 的文件。\n"
            "提示：.doc 需要本机安装 Word 且 Word 未运行，脚本会自动转成 .docx。\n"
            "自动编号写入标题文本，兼容 Word/WPS；重新排版会重新生成编号。",
            parent=self.root,
        )

    def show_about(self) -> None:
        messagebox.showinfo(
            "关于",
            f"{APP_TITLE}  v{VERSION}\n\n"
            "批量 Word 文档结构识别与排版工具\n"
            "纯 python-docx 排版，不依赖 Word 打开文档\n\n"
            "方案文件：user_schemes.json（与本脚本同目录）",
            parent=self.root,
        )

    def on_close(self) -> None:
        if self.running:
            if not messagebox.askyesno("正在处理", "正在处理文档，确定退出吗？\n"
                                                    "未完成的文件不会保存。", parent=self.root):
                return
            self.stop_event.set()
        if self.dirty:
            answer = messagebox.askyesnocancel("保存方案", "当前字号方案有修改，退出前保存吗？",
                                               parent=self.root)
            if answer is None:
                return
            if answer:
                self.save_current(silent=True)
        self.root.destroy()


# ---------------------------------------------------------------------------
# 8. 入口
# ---------------------------------------------------------------------------

def launch_gui() -> int:
    dnd = None
    try:
        from tkinterdnd2 import DND_FILES, TkinterDnD  # type: ignore
        root = TkinterDnD.Tk()
        dnd = DND_FILES
    except Exception:
        root = tk.Tk()
    app = WordLayoutApp(root, dnd)
    # 绑定引用，避免被垃圾回收
    root._app = app  # type: ignore[attr-defined]
    root.mainloop()
    return 0


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv:
        # 有参数就走命令行，避免无显示器环境下强开 GUI
        return run_cli(argv)
    return launch_gui()


if __name__ == "__main__":
    sys.exit(main())
