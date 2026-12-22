#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
resume_docx.py —— 一键生成 8 套中文求职简历模板 .docx（A4 单页，通用全专业）。

用法：
    python resume_docx.py --list
    python resume_docx.py --template all --out-dir ./output
    python resume_docx.py --template swiss --out "姓名-岗位-学校.docx"
    python resume_docx.py --template swiss --out ./out/x.docx --data my.json

模板名（TEMPLATE_LABEL）：
    swiss      瑞士网格（黑白 · 左侧中英标签栏 · 发丝线）技术/设计/外企/学术
    rail       时间轴（左侧日期 · 墨蓝竖轨 · 琥珀节点）经历多、通用
    editorial  杂志衬线（米白底 · 暖棕 · 报头居中）传媒/出版/文职/体制内
    sidebar    双栏侧栏（深蓝侧栏白字）互联网/职能岗
    banner     大色块姓名条（青绿横幅）运营/市场/销售
    classic    经典深蓝 稳妥默认
    gov        体制内标准（红黑宋体 · 基本信息表）考公/事业编/国企
    （minimal 极简黑白，未并入默认列表，可按需调用）

数据 JSON 结构（字段见 SAMPLE；不传 --data 则用内置虚构示例，仅作版式预览）：
    name, contact[], meta[], objective, sections[]（title/entries[org,time,bullets]/bullets）,
    gov_fields[][], footer_note
注意：内置 SAMPLE 为虚构占位，真实投递必须传 --data 并移除 footer_note 声明。
"""
import argparse
import json
import os
import sys

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ------------------------------------------------------------------ 示例数据
SAMPLE = {
    "name": "张明",
    "contact": ["138-0000-0000", "zhangming@example.com"],
    "meta": ["共青团员", "甘肃·庆阳", "陇东学院 2026 级本科在读（2030 届）"],
    "objective": "土木工程类实习岗 / 工程技术岗（施工、造价方向），城市不限，可接受项目现场。",
    "sections": [
        {
            "title": "教育背景",
            "entries": [{
                "org": "陇东学院　土木工程　本科",
                "time": "2026.09 – 2030.07（在读，大一）",
                "bullets": [
                    "主修课程：土木工程制图、工程测量、土木工程材料、理论力学、高等数学。",
                    "学业情况：目前无挂科记录；英语四级备考中。",
                ],
            }],
        },
        {
            "title": "校园经历（示例，待替换为真实经历）",
            "entries": [
                {
                    "org": "院学生会 学习部　干事",
                    "time": "2026.10 – 至今",
                    "bullets": [
                        "协助组织院内“新生学业分享会”2 场，对接 4 位分享人，覆盖新生 200 余人。",
                        "负责活动签到与场地布置，回收并整理反馈问卷 80 余份，汇总问题清单提交部长。",
                    ],
                },
                {
                    "org": "土木工程 2026 级 2 班　学习委员",
                    "time": "2026.09 – 至今",
                    "bullets": [
                        "负责班级作业收发与课堂考勤，每周汇总 1 次提交任课教师。",
                        "考前组织高等数学、画法几何复习小组，参与 12 人。",
                    ],
                },
            ],
        },
        {
            "title": "技能与证书",
            "bullets": [
                "AutoCAD：掌握基础二维制图、图层管理与尺寸标注（持续学习中）。",
                "Office：Word / Excel / PPT 日常文档与表格处理。",
                "英语：CET-4 备考中（计划 2027 年 6 月首考，目标 500+）。",
            ],
        },
        {
            "title": "荣誉奖项",
            "bullets": ["暂无（待补充：大一学年奖学金、学科竞赛、荣誉称号等）。"],
        },
    ],
    "gov_fields": [
        ["姓名", "张明", "政治面貌", "共青团员"],
        ["学历", "本科", "专业", "土木工程"],
        ["毕业时间", "2030.07", "联系电话", "138-0000-0000"],
        ["邮箱", "zhangming@example.com", "现居地", "甘肃·庆阳"],
    ],
    "footer_note": "示例文件：姓名、电话、邮箱及校园经历均为虚构占位，仅用于展示版式与写法，正式投递前必须全部替换为真实信息。｜fresh-grad-career-kit",
}

TEMPLATE_LABEL = {
    "swiss": "瑞士网格",
    "rail": "时间轴",
    "editorial": "杂志衬线",
    "sidebar": "双栏侧栏",
    "banner": "大色块姓名条",
    "classic": "经典深蓝",
    "gov": "体制内标准",
    "minimal": "极简黑白",
}

# ------------------------------------------------------------------ 基础工具
def rgb(hexs):
    return RGBColor.from_string(hexs)


def fmt(p, sb=0, sa=0, line=1.2, align=None, left=None, first=None):
    pf = p.paragraph_format
    pf.space_before = Pt(sb)
    pf.space_after = Pt(sa)
    pf.line_spacing = line
    if align is not None:
        p.alignment = align
    if left is not None:
        pf.left_indent = Cm(left)
    if first is not None:
        pf.first_line_indent = Cm(first)
    return p


def run(p, text, size=10, bold=False, color="222222", cn="微软雅黑", spacing=None):
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = rgb(color) if isinstance(color, str) else color
    r.font.name = cn
    rpr = r._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    rf.set(qn("w:eastAsia"), cn)
    rf.set(qn("w:ascii"), cn)
    rf.set(qn("w:hAnsi"), cn)
    if spacing is not None:  # 字间距，单位 pt
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(int(spacing * 20)))
        rpr.append(sp)
    return r


def dpara(doc, sb=0, sa=0, line=1.2, align=None, left=None, first=None):
    return fmt(doc.add_paragraph(), sb, sa, line, align, left, first)


def cpara(cell, sb=0, sa=0, line=1.2, align=None, left=None, first=None):
    ps = cell.paragraphs
    if len(ps) == 1 and not ps[0].runs and ps[0].text == "":
        p = ps[0]
    else:
        p = cell.add_paragraph()
    return fmt(p, sb, sa, line, align, left, first)


def bottom_border(p, color="9AB0C6", sz="6"):
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single"); b.set(qn("w:sz"), sz)
    b.set(qn("w:space"), "1"); b.set(qn("w:color"), color)
    pbdr.append(b); pPr.append(pbdr)


def left_bar(p, color="0F766E", sz="18"):
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:left")
    b.set(qn("w:val"), "single"); b.set(qn("w:sz"), sz)
    b.set(qn("w:space"), "6"); b.set(qn("w:color"), color)
    pbdr.append(b); pPr.append(pbdr)


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def cell_margins(cell, top=0.15, start=0.2, bottom=0.15, end=0.2):
    tcPr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for tag, v in (("w:top", top), ("w:start", start), ("w:bottom", bottom), ("w:end", end)):
        e = OxmlElement(tag)
        e.set(qn("w:w"), str(int(v * 567)))
        e.set(qn("w:type"), "dxa")
        mar.append(e)
    tcPr.append(mar)


def table_borders(tbl, color="BFBFBF", sz="4", inside=True, none=False):
    tblPr = tbl._tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    tb = OxmlElement("w:tblBorders")
    edges = ["top", "left", "bottom", "right"] + (["insideH", "insideV"] if inside else [])
    for ed in edges:
        e = OxmlElement("w:" + ed)
        if none:
            e.set(qn("w:val"), "nil")
        else:
            e.set(qn("w:val"), "single"); e.set(qn("w:sz"), sz)
            e.set(qn("w:space"), "0"); e.set(qn("w:color"), color)
        tb.append(e)
    tblPr.append(tb)


def set_widths(tbl, widths_cm):
    tbl.autofit = False
    tblPr = tbl._tbl.tblPr
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)
    for i, w in enumerate(widths_cm):
        tbl.columns[i].width = Cm(w)
    for row in tbl.rows:
        for i, w in enumerate(widths_cm):
            row.cells[i].width = Cm(w)


def valign(cell, val="top"):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:vAlign")):
        tcPr.remove(old)
    e = OxmlElement("w:vAlign")
    e.set(qn("w:val"), val)
    tcPr.append(e)


def cell_border(cell, side="bottom", color="D9D9D9", sz="6"):
    """为单元格某一侧加边框；按 schema 顺序插入 tcBorders。"""
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        ref = None
        for tag in ("w:shd", "w:noWrap", "w:tcMar", "w:textDirection", "w:vAlign", "w:hideMark"):
            el = tcPr.find(qn(tag))
            if el is not None:
                ref = el
                break
        if ref is not None:
            ref.addprevious(borders)
        else:
            tcPr.append(borders)
    e = OxmlElement("w:" + side)
    e.set(qn("w:val"), "single")
    e.set(qn("w:sz"), sz)
    e.set(qn("w:space"), "0")
    e.set(qn("w:color"), color)
    borders.append(e)


def page(doc, left=1.9, right=1.9, top=1.5, bottom=1.4):
    s = doc.sections[0]
    s.page_width = Cm(21.0); s.page_height = Cm(29.7)
    s.left_margin = Cm(left); s.right_margin = Cm(right)
    s.top_margin = Cm(top); s.bottom_margin = Cm(bottom)
    n = doc.styles["Normal"]
    n.font.name = "微软雅黑"
    n.font.size = Pt(10)
    n.element.get_or_add_rPr()
    return s


def footer_note(doc, text, sb=8):
    if not text:
        return
    p = dpara(doc, sb=sb, sa=0, line=1.15, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, text, 7.5, False, "999999")


def bullet(doc_or_cell, text, width=None, cn="微软雅黑", size=9.5, color="222222",
           mark="▪", mark_color="1F4E79", sb=0, sa=1, indent=0.42, line=1.2, is_cell=False):
    mk = cpara if is_cell else dpara
    p = mk(doc_or_cell, sb=sb, sa=sa, line=line, left=indent, first=-indent * 0.82)
    if mark:
        run(p, mark + " ", size - 0.5, False, mark_color, cn)
    run(p, text, size, False, color, cn)
    return p


def entry(doc_or_cell, org, time, width, cn="微软雅黑", accent=None, org_color="222222",
          time_color="666666", size=10, sb=4, sa=1, line=1.18, is_cell=False):
    mk = cpara if is_cell else dpara
    p = mk(doc_or_cell, sb=sb, sa=sa, line=line)
    if time:
        p.paragraph_format.tab_stops.add_tab_stop(Cm(width), WD_TAB_ALIGNMENT.RIGHT)
    run(p, org, size, True, org_color, cn)
    if time:
        run(p, "\t" + time, size - 0.5, False, time_color, cn)
    return p


def section_plain(doc, title, accent="1F4E79", cn="微软雅黑", size=11, sb=9, sa=4, line_rgb="A9C0D8"):
    p = dpara(doc, sb=sb, sa=sa, line=1.0)
    run(p, title, size, True, accent, cn)
    bottom_border(p, line_rgb, "6")
    return p


def render_sections(doc, data, width, accent="1F4E79", cn="微软雅黑",
                    sec_rgb="A9C0D8", body="222222", bullet_color="1F4E79",
                    skip=(), size=9.5, title_size=11):
    """通用单栏区块渲染：entries + bullets 混排。"""
    for sec in data["sections"]:
        if any(k in sec["title"] for k in skip):
            continue
        section_plain(doc, sec["title"], accent, cn, title_size, line_rgb=sec_rgb)
        for e in sec.get("entries", []):
            entry(doc, e["org"], e.get("time", ""), width, cn,
                  org_color=body, time_color="666666")
            for b in e.get("bullets", []):
                bullet(doc, b, cn=cn, size=size, color=body, mark_color=bullet_color)
        for b in sec.get("bullets", []):
            bullet(doc, b, cn=cn, size=size, color=body, mark_color=bullet_color)


# ------------------------------------------------------------------ 模板 1：经典深蓝
def build_classic(d, data):
    doc = Document()
    page(doc, 1.9, 1.9, 1.5, 1.4)
    W = 17.2
    cn = "微软雅黑"
    accent = "1F4E79"

    p = dpara(doc, sb=0, sa=2, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, data["name"], 22, True, "1F1F1F", cn, spacing=2)

    p = dpara(doc, sb=0, sa=1, line=1.2, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "　｜　".join(data["contact"]), 9.5, False, "555555", cn)
    p = dpara(doc, sb=0, sa=1, line=1.2, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "　｜　".join(data["meta"]), 9.5, False, "555555", cn)
    bottom_border(p, accent, "10")

    section_plain(doc, "求职意向", accent, cn, 11, sb=8, sa=4, line_rgb="A9C0D8")
    p = dpara(doc, sb=0, sa=0, line=1.25)
    run(p, data["objective"], 9.5, False, "222222", cn)

    render_sections(doc, data, W, accent=accent, cn=cn, sec_rgb="A9C0D8",
                    bullet_color=accent)
    footer_note(doc, data.get("footer_note", ""))
    return doc


# ------------------------------------------------------------------ 模板 2：双栏侧边栏
def build_sidebar(d, data):
    doc = Document()
    page(doc, 0.9, 0.9, 0.9, 0.9)
    cn = "微软雅黑"
    accent = "1F3A5F"
    LEFT, RIGHT = 5.6, 13.6
    LW = LEFT - 0.9  # 侧栏内容宽

    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    table_borders(tbl, none=True)
    set_widths(tbl, [LEFT, RIGHT])
    L = tbl.cell(0, 0)
    R = tbl.cell(0, 1)
    shade(L, "1F3A5F")
    cell_margins(L, 0.5, 0.45, 0.5, 0.35)
    cell_margins(R, 0.15, 0.55, 0.2, 0.1)

    # ---------- 左栏（深蓝底白字）
    p = cpara(L, sb=2, sa=4, line=1.0)
    run(p, data["name"], 20, True, "FFFFFF", cn, spacing=2)
    p = cpara(L, sb=0, sa=6, line=1.2)
    run(p, "RESUME", 8, False, "9DB6D6", cn, spacing=2)
    p = cpara(L, sb=0, sa=8, line=1.0)
    bottom_border(p, "4F6E96", "6")

    def side_label(cell, text):
        q = cpara(cell, sb=8, sa=2, line=1.0)
        run(q, text, 8.5, True, "9DB6D6", cn, spacing=1)

    side_label(L, "求职意向")
    q = cpara(L, sb=0, sa=2, line=1.35)
    run(q, data["objective"], 9, False, "FFFFFF", cn)

    side_label(L, "联系方式")
    for c in data["contact"]:
        q = cpara(L, sb=0, sa=2, line=1.3)
        run(q, c, 9, False, "FFFFFF", cn)
    for m in data["meta"]:
        q = cpara(L, sb=0, sa=2, line=1.3)
        run(q, m, 8.5, False, "D6E2F0", cn)

    for sec in data["sections"]:
        if not any(k in sec["title"] for k in ("技能", "荣誉", "证书")):
            continue
        side_label(L, sec["title"])
        for b in sec.get("bullets", []):
            q = cpara(L, sb=0, sa=2, line=1.3, left=0.28, first=-0.28)
            run(q, "• ", 9, False, "9DB6D6", cn)
            run(q, b, 8.5, False, "FFFFFF", cn)
        for e in sec.get("entries", []):
            q = cpara(L, sb=1, sa=1, line=1.3)
            run(q, e["org"], 8.5, True, "FFFFFF", cn)
            for b in e.get("bullets", []):
                q = cpara(L, sb=0, sa=2, line=1.3, left=0.28, first=-0.28)
                run(q, "• ", 9, False, "9DB6D6", cn)
                run(q, b, 8.5, False, "FFFFFF", cn)

    # ---------- 右栏（白底）
    for sec in data["sections"]:
        if any(k in sec["title"] for k in ("技能", "荣誉", "证书")):
            continue
        q = cpara(R, sb=10 if sec is not data["sections"][0] else 2, sa=4, line=1.0)
        run(q, sec["title"], 11, True, accent, cn)
        bottom_border(q, "D9E2EC", "6")
        for e in sec.get("entries", []):
            entry(R, e["org"], e.get("time", ""), RIGHT - 0.65, cn,
                  org_color="1F1F1F", time_color="6B7C93", size=10, is_cell=True)
            for b in e.get("bullets", []):
                bullet(R, b, cn=cn, size=9.5, color="333333", mark_color=accent,
                       is_cell=True)
        for b in sec.get("bullets", []):
            bullet(R, b, cn=cn, size=9.5, color="333333", mark_color=accent, is_cell=True)

    footer_note(doc, data.get("footer_note", ""), sb=6)
    return doc


# ------------------------------------------------------------------ 模板 3：青绿横幅
def build_banner(d, data):
    doc = Document()
    page(doc, 1.6, 1.6, 1.1, 1.3)
    cn = "微软雅黑"
    accent = "0F766E"
    W = 17.8

    tbl = doc.add_table(rows=1, cols=1)
    table_borders(tbl, none=True)
    set_widths(tbl, [W])
    H = tbl.cell(0, 0)
    shade(H, accent)
    cell_margins(H, 0.42, 0.5, 0.42, 0.5)

    p = cpara(H, sb=0, sa=2, line=1.0)
    run(p, data["name"], 30, True, "FFFFFF", cn, spacing=4)
    p = cpara(H, sb=0, sa=1, line=1.25)
    run(p, "　｜　".join(data["contact"]), 9.5, False, "E6F4F1", cn)
    p = cpara(H, sb=0, sa=1, line=1.25)
    run(p, "　｜　".join(data["meta"]), 9.5, False, "E6F4F1", cn)
    p = cpara(H, sb=4, sa=0, line=1.3)
    run(p, "求职意向　", 8.5, True, "BFE3DD", cn)
    run(p, data["objective"], 9.5, False, "FFFFFF", cn)

    def sec(title, sb=10):
        p = dpara(doc, sb=sb, sa=4, line=1.0, left=0.28)
        run(p, title, 11, True, accent, cn)
        left_bar(p, accent, "18")
        bottom_border(p, "CBE3DF", "4")

    for s in data["sections"]:
        sec(s["title"])
        for e in s.get("entries", []):
            p = dpara(doc, sb=4, sa=1, line=1.18, left=0.28)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(W), WD_TAB_ALIGNMENT.RIGHT)
            run(p, e["org"], 10, True, "1F1F1F", cn)
            if e.get("time"):
                run(p, "\t" + e["time"], 9.5, False, "6B7C8A", cn)
            for b in e.get("bullets", []):
                bullet(doc, b, cn=cn, size=9.5, color="333333", mark="▸",
                       mark_color=accent, indent=0.68, sb=0, sa=1)
        for b in s.get("bullets", []):
            bullet(doc, b, cn=cn, size=9.5, color="333333", mark="▸",
                   mark_color=accent, indent=0.68)

    footer_note(doc, data.get("footer_note", ""))
    return doc


# ------------------------------------------------------------------ 模板 4：体制内标准
def build_gov(d, data):
    doc = Document()
    page(doc, 2.0, 2.0, 1.5, 1.4)
    W = 17.0
    red = "9E2A2B"
    head_cn = "黑体"
    body_cn = "宋体"

    p = dpara(doc, sb=0, sa=2, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, data["name"], 20, True, "1A1A1A", head_cn, spacing=6)
    p = dpara(doc, sb=0, sa=5, line=1.15, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "个 人 简 历", 9, False, "8A8A8A", body_cn, spacing=3)

    # 基本信息表
    fields = data.get("gov_fields")
    rows = list(fields) if fields else []
    ncol = 4
    tbl = doc.add_table(rows=0, cols=ncol)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    table_borders(tbl, color="A6A6A6", sz="4")
    widths = [2.2, 6.3, 2.2, 6.3]

    def frow(label1, val1, label2, val2):
        r = tbl.add_row()
        cells = r.cells
        for c, txt, is_label in ((cells[0], label1, True), (cells[1], val1, False),
                                 (cells[2], label2, True), (cells[3], val2, False)):
            shade(c, "F2F2F2") if is_label else None
            cell_margins(c, 0.12, 0.18, 0.12, 0.18)
            q = cpara(c, sb=0, sa=0, line=1.2,
                      align=WD_ALIGN_PARAGRAPH.CENTER if is_label else None)
            run(q, txt, 9.5, is_label, "333333" if is_label else "1A1A1A",
                head_cn if is_label else body_cn)

    for f in rows:
        frow(f[0], f[1], f[2], f[3])
    # 求职意向整行
    r = tbl.add_row()
    cells = r.cells
    shade(cells[0], "F2F2F2"); cell_margins(cells[0], 0.12, 0.18, 0.12, 0.18)
    q = cpara(cells[0], sb=0, sa=0, line=1.2, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(q, "求职意向", 9.5, True, "333333", head_cn)
    merged = cells[1].merge(cells[3])
    cell_margins(merged, 0.12, 0.18, 0.12, 0.18)
    q = cpara(merged, sb=0, sa=0, line=1.2)
    run(q, data["objective"], 9.5, False, "1A1A1A", body_cn)
    set_widths(tbl, widths)

    def sec(title, sb=11):
        p = dpara(doc, sb=sb, sa=4, line=1.0)
        run(p, title, 12, True, red, head_cn)
        bottom_border(p, red, "8")

    sec("教育背景与校园经历")
    skip_done = False
    for s in data["sections"]:
        t = s["title"]
        if "教育" in t and not skip_done:
            # 第一节标题已输出（教育背景），直接渲染内容
            skip_done = True
            for e in s.get("entries", []):
                p = dpara(doc, sb=4, sa=1, line=1.2)
                p.paragraph_format.tab_stops.add_tab_stop(Cm(W), WD_TAB_ALIGNMENT.RIGHT)
                run(p, e["org"], 10.5, True, "1A1A1A", body_cn)
                if e.get("time"):
                    run(p, "\t" + e["time"], 9.5, False, "555555", body_cn)
                for b in e.get("bullets", []):
                    bullet(doc, b, cn=body_cn, size=10, color="1A1A1A",
                           mark="◆", mark_color=red, indent=0.5, line=1.3)
            for b in s.get("bullets", []):
                bullet(doc, b, cn=body_cn, size=10, color="1A1A1A", mark="◆",
                       mark_color=red, indent=0.5, line=1.3)
            continue
        sec(t)
        for e in s.get("entries", []):
            p = dpara(doc, sb=4, sa=1, line=1.2)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(W), WD_TAB_ALIGNMENT.RIGHT)
            run(p, e["org"], 10.5, True, "1A1A1A", body_cn)
            if e.get("time"):
                run(p, "\t" + e["time"], 9.5, False, "555555", body_cn)
            for b in e.get("bullets", []):
                bullet(doc, b, cn=body_cn, size=10, color="1A1A1A", mark="◆",
                       mark_color=red, indent=0.5, line=1.3)
        for b in s.get("bullets", []):
            bullet(doc, b, cn=body_cn, size=10, color="1A1A1A", mark="◆",
                   mark_color=red, indent=0.5, line=1.3)

    footer_note(doc, data.get("footer_note", ""))
    return doc


# ------------------------------------------------------------------ 模板 5：极简黑白
def build_minimal(d, data):
    doc = Document()
    page(doc, 2.2, 2.2, 1.6, 1.4)
    W = 16.6
    cn = "微软雅黑"
    ink = "111111"

    # 头部：左姓名，右联系方式
    h = doc.add_table(rows=1, cols=2)
    table_borders(h, none=True)
    set_widths(h, [9.0, 7.6])
    c0, c1 = h.cell(0, 0), h.cell(0, 1)
    cell_margins(c0, 0, 0, 0, 0)
    cell_margins(c1, 0, 0, 0, 0)

    p = cpara(c0, sb=0, sa=0, line=1.0)
    run(p, data["name"], 24, True, ink, cn, spacing=3)

    q = cpara(c1, sb=2, sa=0, line=1.35, align=WD_ALIGN_PARAGRAPH.RIGHT)
    run(q, data["contact"][0], 9, False, "444444", cn)
    for c in data["contact"][1:]:
        q = cpara(c1, sb=0, sa=0, line=1.35, align=WD_ALIGN_PARAGRAPH.RIGHT)
        run(q, c, 9, False, "444444", cn)
    q = cpara(c1, sb=0, sa=2, line=1.35, align=WD_ALIGN_PARAGRAPH.RIGHT)
    run(q, "　·　".join(data["meta"]), 8.5, False, "888888", cn)

    p = dpara(doc, sb=4, sa=2, line=1.0)
    bottom_border(p, ink, "8")

    # 顶栏一行：求职意向
    p = dpara(doc, sb=4, sa=4, line=1.25)
    run(p, "求职意向　", 9, True, "888888", cn, spacing=1)
    run(p, data["objective"], 9.5, False, "222222", cn)

    def sec(title, sb=10):
        p = dpara(doc, sb=sb, sa=4, line=1.0)
        run(p, title, 10.5, True, ink, cn, spacing=2.5)
        bottom_border(p, "C9C9C9", "4")

    labels = {"教育背景": "EDUCATION", "校园经历（示例，待替换为真实经历）": "ACTIVITIES",
              "技能与证书": "SKILLS", "荣誉奖项": "HONORS"}
    for s in data["sections"]:
        sec(s["title"])
        for e in s.get("entries", []):
            p = dpara(doc, sb=4, sa=1, line=1.2)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(W), WD_TAB_ALIGNMENT.RIGHT)
            run(p, e["org"], 10, True, ink, cn)
            if e.get("time"):
                run(p, "\t" + e["time"], 9, False, "7A7A7A", cn)
            for b in e.get("bullets", []):
                bullet(doc, b, cn=cn, size=9.5, color="333333", mark="·",
                       mark_color="999999", indent=0.42, line=1.35)
        for b in s.get("bullets", []):
            bullet(doc, b, cn=cn, size=9.5, color="333333", mark="·",
                   mark_color="999999", indent=0.42, line=1.35)

    footer_note(doc, data.get("footer_note", ""))
    return doc



# ------------------------------------------------------------------ 模板 6：瑞士网格（黑白 · 左侧标签栏 · 发丝线）
def build_swiss(d, data):
    doc = Document()
    page(doc, 1.9, 1.9, 1.5, 1.3)
    cn = "微软雅黑"
    ink = "111111"
    W = 17.2
    EN = {"教育背景": "EDUCATION", "校园经历": "ACTIVITIES",
          "技能与证书": "SKILLS", "荣誉奖项": "HONORS"}

    p = dpara(doc, sb=0, sa=0, line=1.0)
    run(p, data["name"], 30, False, ink, "微软雅黑 Light", spacing=4)
    p = dpara(doc, sb=5, sa=1, line=1.3)
    run(p, data["objective"], 9.5, False, "333333", cn)
    p = dpara(doc, sb=0, sa=0, line=1.3)
    run(p, "　/　".join(data["contact"] + data["meta"]), 8.5, False, "6E6E6E", cn)
    p = dpara(doc, sb=4, sa=6, line=1.0)
    bottom_border(p, ink, "8")

    tbl = doc.add_table(rows=0, cols=2)
    table_borders(tbl, none=True)
    set_widths(tbl, [3.2, 14.0])

    for s in data["sections"]:
        row = tbl.add_row()
        L, R = row.cells
        valign(L); valign(R)
        cell_margins(L, 0.16, 0.0, 0.2, 0.2)
        cell_margins(R, 0.16, 0.12, 0.2, 0.0)

        # 左：中文标签 + 英文小标
        q = cpara(L, sb=2, sa=0, line=1.2)
        run(q, s["title"].split("（")[0], 10, True, ink, cn, spacing=1)
        for k, v in EN.items():
            if k in s["title"]:
                q2 = cpara(L, sb=0, sa=0, line=1.2)
                run(q2, v, 6.5, False, "9A9A9A", cn, spacing=1.5)
                break

        # 右：内容
        first = True
        for e in s.get("entries", []):
            q = cpara(R, sb=1 if first else 5, sa=1, line=1.2)
            first = False
            q.paragraph_format.tab_stops.add_tab_stop(Cm(13.8), WD_TAB_ALIGNMENT.RIGHT)
            run(q, e["org"], 10, True, ink, cn)
            if e.get("time"):
                run(q, "\t" + e["time"], 9, False, "7A7A7A", cn)
            for b in e.get("bullets", []):
                bullet(R, b, cn=cn, size=9.5, color="333333", mark="–",
                       mark_color="555555", indent=0.42, is_cell=True, sb=0, sa=1)
        for b in s.get("bullets", []):
            bullet(R, b, cn=cn, size=9.5, color="333333", mark="–",
                   mark_color="555555", indent=0.42, is_cell=True,
                   sb=1 if first else 0, sa=1)
            first = False

        # 底部分隔细线（左右都画，连成通栏发丝线）
        for c in (L, R):
            cell_border(c, "bottom", "DCDCDC", "4")

    footer_note(doc, data.get("footer_note", ""))
    return doc


# ------------------------------------------------------------------ 模板 7：时间轴（左侧日期 · 墨蓝竖轨 · 琥珀节点）
def build_rail(d, data):
    doc = Document()
    page(doc, 1.5, 1.5, 1.25, 1.15)
    cn = "微软雅黑"
    rail = "1E2A44"
    amber = "B07A2A"
    LW, RW = 3.3, 14.7

    h = doc.add_table(rows=1, cols=2)
    table_borders(h, none=True)
    set_widths(h, [9.3, 8.7])
    c0, c1 = h.cell(0, 0), h.cell(0, 1)
    cell_margins(c0, 0, 0, 0, 0)
    cell_margins(c1, 0, 0, 0, 0)

    q = cpara(c0, sb=0, sa=0, line=1.0)
    run(q, data["name"], 24, True, rail, cn, spacing=2)
    q = cpara(c0, sb=3, sa=0, line=1.3)
    run(q, "求职意向｜", 8.5, True, amber, cn)
    run(q, data["objective"], 8.5, False, "444444", cn)

    q = cpara(c1, sb=1, sa=0, line=1.35, align=WD_ALIGN_PARAGRAPH.RIGHT)
    run(q, data["contact"][0], 9, False, "333333", cn)
    q = cpara(c1, sb=0, sa=0, line=1.35, align=WD_ALIGN_PARAGRAPH.RIGHT)
    run(q, data["contact"][1], 9, False, "333333", cn)

    p = dpara(doc, sb=4, sa=0, line=1.25)
    run(p, "　·　".join(data["meta"]), 8, False, "777777", cn)
    p = dpara(doc, sb=4, sa=3, line=1.0)
    bottom_border(p, rail, "8")

    tbl = doc.add_table(rows=0, cols=2)
    table_borders(tbl, none=True)
    set_widths(tbl, [LW, RW])

    def new_row(left_text=None, left_size=8.5, left_color=None, left_bold=True,
                dot=False, sb=0):
        row = tbl.add_row()
        a, b = row.cells
        valign(a); valign(b)
        cell_margins(a, 0.14 + 0.0, 0.0, 0.14, 0.26)
        cell_margins(b, 0.14, 0.30, 0.14, 0.02)
        cell_border(a, "right", rail, "14")
        q = cpara(a, sb=0, sa=0, line=1.3, align=WD_ALIGN_PARAGRAPH.RIGHT)
        if left_text:
            run(q, left_text, left_size, left_bold, left_color or amber, cn)
        if dot:
            run(q, " ●", 7, False, amber, cn)
        return b

    idx = 0
    for s in data["sections"]:
        idx += 1
        # 区块标题行：左侧编号 01/02/…
        b = new_row(f"{idx:02d}", 13, "C6CCD8", True)
        q = cpara(b, sb=2, sa=2, line=1.1)
        run(q, s["title"], 11.5, True, rail, cn, spacing=1)

        for e in s.get("entries", []):
            b = new_row(e.get("time", ""), 8.5, "8A6A2E", True, dot=True)
            q = cpara(b, sb=2, sa=1, line=1.2)
            run(q, e["org"], 10, True, rail, cn)
            for bl in e.get("bullets", []):
                bullet(b, bl, cn=cn, size=9.5, color="333333", mark="•",
                       mark_color=amber, indent=0.42, is_cell=True, sb=0, sa=1)

        for bl in s.get("bullets", []):
            b = new_row("", 8.5)
            bullet(b, bl, cn=cn, size=9.5, color="333333", mark="•",
                   mark_color=amber, indent=0.42, is_cell=True, sb=2, sa=1)

    footer_note(doc, data.get("footer_note", ""))
    return doc


# ------------------------------------------------------------------ 模板 8：杂志衬线（米白纸感 · 暖棕 · 报头式居中）
def build_editorial(d, data):
    doc = Document()
    page(doc, 2.1, 2.1, 1.5, 1.3)
    W = 16.8
    serif = "宋体"
    sans = "微软雅黑"
    ink = "2B2118"
    brown = "7A4A2B"
    tan = "C9B79C"

    # 米白纸感底色（Word 页面背景）
    bg = OxmlElement("w:background")
    bg.set(qn("w:color"), "FBF7F0")
    doc.element.insert(0, bg)

    p = dpara(doc, sb=0, sa=1, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "个 人 简 历", 8, False, brown, sans, spacing=3)
    p = dpara(doc, sb=0, sa=1, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, data["name"], 28, True, ink, serif, spacing=8)
    p = dpara(doc, sb=0, sa=4, line=1.15, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "R E S U M E", 7.5, False, "9A8770", sans, spacing=1)

    p = dpara(doc, sb=0, sa=0, line=1.0)
    bottom_border(p, tan, "4")
    p = dpara(doc, sb=3, sa=3, line=1.25, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "　·　".join(data["contact"]), 9, False, "4A3A2C", sans)
    p = dpara(doc, sb=0, sa=0, line=1.0)
    bottom_border(p, tan, "4")
    p = dpara(doc, sb=3, sa=6, line=1.25, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "　·　".join(data["meta"]), 8.5, False, "8B7A66", sans)

    p = dpara(doc, sb=2, sa=8, line=1.35, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "求职意向　", 8.5, True, brown, sans, spacing=1)
    run(p, data["objective"], 9.5, False, ink, sans)

    for s in data["sections"]:
        p = dpara(doc, sb=10, sa=2, line=1.0)
        run(p, s["title"], 12.5, True, brown, serif, spacing=1.5)
        bottom_border(p, tan, "6")
        for e in s.get("entries", []):
            p = dpara(doc, sb=4, sa=1, line=1.2)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(W), WD_TAB_ALIGNMENT.RIGHT)
            run(p, e["org"], 10, True, ink, sans)
            if e.get("time"):
                run(p, "\t" + e["time"], 9, False, "8A7A66", sans)
            for b in e.get("bullets", []):
                bullet(doc, b, cn=sans, size=9.5, color="3A2E24", mark="—",
                       mark_color=brown, indent=0.5, line=1.3)
        for b in s.get("bullets", []):
            bullet(doc, b, cn=sans, size=9.5, color="3A2E24", mark="—",
                   mark_color=brown, indent=0.5, line=1.3)

    footer_note(doc, data.get("footer_note", ""))
    return doc



# ------------------------------------------------------------------ 模板 6：瑞士网格（黑白 · 左侧标签栏 · 发丝线）
def build_swiss(d, data):
    doc = Document()
    page(doc, 1.9, 1.9, 1.5, 1.3)
    cn = "微软雅黑"
    ink = "111111"
    W = 17.2
    EN = {"教育背景": "EDUCATION", "校园经历": "ACTIVITIES",
          "技能与证书": "SKILLS", "荣誉奖项": "HONORS"}

    p = dpara(doc, sb=0, sa=0, line=1.0)
    run(p, data["name"], 30, False, ink, "微软雅黑 Light", spacing=4)
    p = dpara(doc, sb=5, sa=1, line=1.3)
    run(p, data["objective"], 9.5, False, "333333", cn)
    p = dpara(doc, sb=0, sa=0, line=1.3)
    run(p, "　/　".join(data["contact"] + data["meta"]), 8.5, False, "6E6E6E", cn)
    p = dpara(doc, sb=4, sa=6, line=1.0)
    bottom_border(p, ink, "8")

    tbl = doc.add_table(rows=0, cols=2)
    table_borders(tbl, none=True)
    set_widths(tbl, [3.2, 14.0])

    for s in data["sections"]:
        row = tbl.add_row()
        L, R = row.cells
        valign(L); valign(R)
        cell_margins(L, 0.16, 0.0, 0.2, 0.2)
        cell_margins(R, 0.16, 0.12, 0.2, 0.0)

        # 左：中文标签 + 英文小标
        q = cpara(L, sb=2, sa=0, line=1.2)
        run(q, s["title"].split("（")[0], 10, True, ink, cn, spacing=1)
        for k, v in EN.items():
            if k in s["title"]:
                q2 = cpara(L, sb=0, sa=0, line=1.2)
                run(q2, v, 6.5, False, "9A9A9A", cn, spacing=1.5)
                break

        # 右：内容
        first = True
        for e in s.get("entries", []):
            q = cpara(R, sb=1 if first else 5, sa=1, line=1.2)
            first = False
            q.paragraph_format.tab_stops.add_tab_stop(Cm(13.8), WD_TAB_ALIGNMENT.RIGHT)
            run(q, e["org"], 10, True, ink, cn)
            if e.get("time"):
                run(q, "\t" + e["time"], 9, False, "7A7A7A", cn)
            for b in e.get("bullets", []):
                bullet(R, b, cn=cn, size=9.5, color="333333", mark="–",
                       mark_color="555555", indent=0.42, is_cell=True, sb=0, sa=1)
        for b in s.get("bullets", []):
            bullet(R, b, cn=cn, size=9.5, color="333333", mark="–",
                   mark_color="555555", indent=0.42, is_cell=True,
                   sb=1 if first else 0, sa=1)
            first = False

        # 底部分隔细线（左右都画，连成通栏发丝线）
        for c in (L, R):
            cell_border(c, "bottom", "DCDCDC", "4")

    footer_note(doc, data.get("footer_note", ""))
    return doc


# ------------------------------------------------------------------ 模板 7：时间轴（左侧日期 · 墨蓝竖轨 · 琥珀节点）
def build_rail(d, data):
    doc = Document()
    page(doc, 1.5, 1.5, 1.25, 1.15)
    cn = "微软雅黑"
    rail = "1E2A44"
    amber = "B07A2A"
    LW, RW = 3.3, 14.7

    h = doc.add_table(rows=1, cols=2)
    table_borders(h, none=True)
    set_widths(h, [9.3, 8.7])
    c0, c1 = h.cell(0, 0), h.cell(0, 1)
    cell_margins(c0, 0, 0, 0, 0)
    cell_margins(c1, 0, 0, 0, 0)

    q = cpara(c0, sb=0, sa=0, line=1.0)
    run(q, data["name"], 24, True, rail, cn, spacing=2)
    q = cpara(c0, sb=3, sa=0, line=1.3)
    run(q, "求职意向｜", 8.5, True, amber, cn)
    run(q, data["objective"], 8.5, False, "444444", cn)

    q = cpara(c1, sb=1, sa=0, line=1.35, align=WD_ALIGN_PARAGRAPH.RIGHT)
    run(q, data["contact"][0], 9, False, "333333", cn)
    q = cpara(c1, sb=0, sa=0, line=1.35, align=WD_ALIGN_PARAGRAPH.RIGHT)
    run(q, data["contact"][1], 9, False, "333333", cn)

    p = dpara(doc, sb=4, sa=0, line=1.25)
    run(p, "　·　".join(data["meta"]), 8, False, "777777", cn)
    p = dpara(doc, sb=4, sa=3, line=1.0)
    bottom_border(p, rail, "8")

    tbl = doc.add_table(rows=0, cols=2)
    table_borders(tbl, none=True)
    set_widths(tbl, [LW, RW])

    def new_row(left_text=None, left_size=8.5, left_color=None, left_bold=True,
                dot=False, sb=0):
        row = tbl.add_row()
        a, b = row.cells
        valign(a); valign(b)
        cell_margins(a, 0.14 + 0.0, 0.0, 0.14, 0.26)
        cell_margins(b, 0.14, 0.30, 0.14, 0.02)
        cell_border(a, "right", rail, "14")
        q = cpara(a, sb=0, sa=0, line=1.3, align=WD_ALIGN_PARAGRAPH.RIGHT)
        if left_text:
            run(q, left_text, left_size, left_bold, left_color or amber, cn)
        if dot:
            run(q, " ●", 7, False, amber, cn)
        return b

    idx = 0
    for s in data["sections"]:
        idx += 1
        # 区块标题行：左侧编号 01/02/…
        b = new_row(f"{idx:02d}", 13, "C6CCD8", True)
        q = cpara(b, sb=2, sa=2, line=1.1)
        run(q, s["title"], 11.5, True, rail, cn, spacing=1)

        for e in s.get("entries", []):
            b = new_row(e.get("time", ""), 8.5, "8A6A2E", True, dot=True)
            q = cpara(b, sb=2, sa=1, line=1.2)
            run(q, e["org"], 10, True, rail, cn)
            for bl in e.get("bullets", []):
                bullet(b, bl, cn=cn, size=9.5, color="333333", mark="•",
                       mark_color=amber, indent=0.42, is_cell=True, sb=0, sa=1)

        for bl in s.get("bullets", []):
            b = new_row("", 8.5)
            bullet(b, bl, cn=cn, size=9.5, color="333333", mark="•",
                   mark_color=amber, indent=0.42, is_cell=True, sb=2, sa=1)

    footer_note(doc, data.get("footer_note", ""))
    return doc


# ------------------------------------------------------------------ 模板 8：杂志衬线（米白纸感 · 暖棕 · 报头式居中）
def build_editorial(d, data):
    doc = Document()
    page(doc, 2.1, 2.1, 1.5, 1.3)
    W = 16.8
    serif = "宋体"
    sans = "微软雅黑"
    ink = "2B2118"
    brown = "7A4A2B"
    tan = "C9B79C"

    # 米白纸感底色（Word 页面背景）
    bg = OxmlElement("w:background")
    bg.set(qn("w:color"), "FBF7F0")
    doc.element.insert(0, bg)

    p = dpara(doc, sb=0, sa=1, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "个 人 简 历", 8, False, brown, sans, spacing=3)
    p = dpara(doc, sb=0, sa=1, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, data["name"], 28, True, ink, serif, spacing=8)
    p = dpara(doc, sb=0, sa=4, line=1.15, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "R E S U M E", 7.5, False, "9A8770", sans, spacing=1)

    p = dpara(doc, sb=0, sa=0, line=1.0)
    bottom_border(p, tan, "4")
    p = dpara(doc, sb=3, sa=3, line=1.25, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "　·　".join(data["contact"]), 9, False, "4A3A2C", sans)
    p = dpara(doc, sb=0, sa=0, line=1.0)
    bottom_border(p, tan, "4")
    p = dpara(doc, sb=3, sa=6, line=1.25, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "　·　".join(data["meta"]), 8.5, False, "8B7A66", sans)

    p = dpara(doc, sb=2, sa=8, line=1.35, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "求职意向　", 8.5, True, brown, sans, spacing=1)
    run(p, data["objective"], 9.5, False, ink, sans)

    for s in data["sections"]:
        p = dpara(doc, sb=10, sa=2, line=1.0)
        run(p, s["title"], 12.5, True, brown, serif, spacing=1.5)
        bottom_border(p, tan, "6")
        for e in s.get("entries", []):
            p = dpara(doc, sb=4, sa=1, line=1.2)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(W), WD_TAB_ALIGNMENT.RIGHT)
            run(p, e["org"], 10, True, ink, sans)
            if e.get("time"):
                run(p, "\t" + e["time"], 9, False, "8A7A66", sans)
            for b in e.get("bullets", []):
                bullet(doc, b, cn=sans, size=9.5, color="3A2E24", mark="—",
                       mark_color=brown, indent=0.5, line=1.3)
        for b in s.get("bullets", []):
            bullet(doc, b, cn=sans, size=9.5, color="3A2E24", mark="—",
                   mark_color=brown, indent=0.5, line=1.3)

    footer_note(doc, data.get("footer_note", ""))
    return doc


BUILDERS = {
    "swiss": build_swiss,
    "rail": build_rail,
    "editorial": build_editorial,
    "sidebar": build_sidebar,
    "banner": build_banner,
    "classic": build_classic,
    "gov": build_gov,
}


def main():
    ap = argparse.ArgumentParser(description="8 套中文简历模板生成器（通用全专业）")
    ap.add_argument("--template", default="all",
                    help="swiss|rail|editorial|sidebar|banner|classic|gov|minimal|all")
    ap.add_argument("--out", help="单模板输出文件路径")
    ap.add_argument("--out-dir", default=".", help="多模板输出目录")
    ap.add_argument("--data", help="简历数据 JSON 路径（不传用内置示例）")
    ap.add_argument("--list", action="store_true", help="列出模板")
    args = ap.parse_args()

    if args.list:
        for k, v in TEMPLATE_LABEL.items():
            print(k, v)
        return 0

    data = SAMPLE
    if args.data:
        with open(args.data, encoding="utf-8") as f:
            data = json.load(f)

    names = list(BUILDERS) if args.template == "all" else [args.template]
    if args.out and len(names) != 1:
        ap.error("--out 只能和单个 --template 一起用；多模板请用 --out-dir")

    os.makedirs(args.out_dir, exist_ok=True)
    for name in names:
        if name not in BUILDERS:
            ap.error(f"未知模板: {name}")
        doc = BUILDERS[name](None, data)
        if args.out and len(names) == 1:
            path = args.out
        else:
            fn = f"{data['name']}-简历-{TEMPLATE_LABEL[name]}.docx"
            path = os.path.join(args.out_dir, fn)
        doc.save(path)
        print(f"OK [{name}] -> {path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
