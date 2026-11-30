# -*- coding: utf-8 -*-
"""生成两份附件：A 提示词与原始输出存档；B 一页改进结论。"""
import json
import sys
from pathlib import Path

import docx
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, str(Path(__file__).parent))
from docx_lib import DARK, MUTED, borderless, cell_pad, cell_para, set_run, shade_cell

WORK = Path(r"C:\Users\14697\Documents\deepseek-harness\default-workspace\work")
OUT = Path(r"C:\Users\14697\Documents\deepseek-harness\default-workspace")
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def new_doc():
    d = docx.Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21.0), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.2)
    s.top_margin = Cm(2.0)
    s.bottom_margin = Cm(2.0)
    st = d.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(10.5)
    rpr = st.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rf)
    rf.set(qn("w:eastAsia"), "宋体")
    st.paragraph_format.space_before = Pt(0)
    st.paragraph_format.space_after = Pt(4)
    st.paragraph_format.line_spacing = 1.25
    return d


def para(doc, text="", size=10.5, bold=False, color=DARK, align=None, before=0, after=4,
         line=1.25, cn="宋体", en="Times New Roman", indent=0):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if align is not None:
        p.alignment = align
    if indent:
        pf.left_indent = Pt(indent)
    if text:
        set_run(p.add_run(text), size=size, bold=bold, color=color, cn=cn, en=en)
    return p


def heading(doc, text, size=13, before=14, after=6, rule=True):
    p = para(doc, before=before, after=after, line=1.1)
    set_run(p.add_run(text), size=size, bold=True, color=DARK)
    if rule:
        pPr = p._p.get_or_add_pPr()
        bdr = pPr.makeelement(qn("w:pBdr"), {})
        bottom = bdr.makeelement(qn("w:bottom"), {qn("w:val"): "single",
                                                    qn("w:sz"): "6",
                                                    qn("w:space"): "4",
                                                    qn("w:color"): "D5DFEA"})
        bdr.append(bottom)
        pPr.append(bdr)
    return p


def mono_block(doc, text, size=8, after=0):
    for i, line in enumerate(text.splitlines()):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(after if i == len(text.splitlines()) - 1 else 0)
        pf.line_spacing = 1.0
        pf.left_indent = Pt(10)
        set_run(p.add_run(line if line.strip() else " "), size=size, color=DARK,
                cn="宋体", en="Consolas")


DATA = {
    "material": (WORK / "material_meeting.md").read_text(encoding="utf-8").strip(),
    "A": (WORK / "prompt_A.txt").read_text(encoding="utf-8").strip(),
    "B": (WORK / "prompt_B.txt").read_text(encoding="utf-8").strip(),
    "C": (WORK / "prompt_C.txt").read_text(encoding="utf-8").strip(),
    "C2": (WORK / "prompt_C2.txt").read_text(encoding="utf-8").strip(),
}
OUTPUTS = {k: (WORK / f"out_{k}.md").read_text(encoding="utf-8").strip()
           for k in ("A", "B", "C", "C_r2", "C2", "C2_r2")}

# ============================================================== 附件 A
doc = new_doc()

p = para(doc, "第 08 讲　大模型与智能体 · 三种提示词策略对比", size=9.5, color=MUTED,
         align=WD_ALIGN_PARAGRAPH.CENTER, after=2)
para(doc, "附件 A　三版提示词与原始输出（逐字存档）", size=17, bold=True,
     align=WD_ALIGN_PARAGRAPH.CENTER, after=6)
para(doc, "本附件是《实验报告》的原始材料。提示词与输出均为逐字复制，只去掉了首尾空行；"
          "六个输出文件对应正文表 4-2 的六次运行。", size=9, color=MUTED, after=10)

heading(doc, "一、运行记录")
rows = [
    ("1", "out_A.md", "A　零样本", "976", "5 条齐全，每条约 150 字的说明段"),
    ("2", "out_B.md", "B　角色＋格式＋约束", "169", "5 行、三字段、日期升序"),
    ("3", "out_C.md", "C　思维链＋JSON（首跑）", "1121", "json 合法，丢 2 处数字"),
    ("4", "out_C_r2.md", "C　复跑", "677", "json 合法，丢 3 处数字"),
    ("5", "out_C2.md", "C′　加数字约束（首跑）", "1024", "数字 5/5 保留"),
    ("6", "out_C2_r2.md", "C′　复跑", "942", "数字 5/5 保留"),
]
t = doc.add_table(rows=len(rows) + 1, cols=5)
t.autofit = False
borderless(t)
widths = [Cm(1.2), Cm(3.2), Cm(5.6), Cm(1.6), Cm(4.8)]
for _j, _w in enumerate(widths):
    t.columns[_j].width = _w
for j, h in enumerate(("序号", "文件", "版本", "字符", "结果摘要")):
    c = t.cell(0, j)
    shade_cell(c, "162C46")
    cell_pad(c, 80, 80, 40, 40)
    cell_para(c, h, size=9, bold=True, color=WHITE, align=WD_ALIGN_PARAGRAPH.CENTER,
              first=True, line=1.0)
    c.width = widths[j]
for i, row in enumerate(rows, 1):
    for j, v in enumerate(row):
        c = t.cell(i, j)
        cell_pad(c, 80, 80, 40, 40)
        cell_para(c, v, size=9, align=WD_ALIGN_PARAGRAPH.CENTER if j in (0, 3) else None,
                  first=True, line=1.0)
        c.width = widths[j]

heading(doc, "二、统一素材（六次运行唯一的常量）")
mono_block(doc, DATA["material"], size=9)

heading(doc, "三、四版提示词")
for tag, label in (("A", "提示词 A　零样本（1148 字符）"),
                   ("B", "提示词 B　角色＋格式＋约束（1409 字符）"),
                   ("C", "提示词 C　思维链＋JSON（1521 字符）"),
                   ("C2", "提示词 C′　C ＋ 一条数字保留约束（1553 字符）")):
    para(doc, label, size=10, bold=True, before=8, after=2)
    mono_block(doc, DATA[tag], size=8)

heading(doc, "四、六份原始输出")
for tag, label in (("A", "输出 A　零样本"), ("B", "输出 B　角色＋格式＋约束"),
                   ("C", "输出 C　思维链＋JSON（首跑）"), ("C_r2", "输出 C　复跑"),
                   ("C2", "输出 C′　加数字约束（首跑）"), ("C2_r2", "输出 C′　复跑")):
    para(doc, f"{label}　／　out_{tag}.md　／　{len(OUTPUTS[tag])} 字符",
         size=10, bold=True, before=8, after=2)
    mono_block(doc, OUTPUTS[tag], size=8)

heading(doc, "五、机械校验日志")
mono_block(doc, (WORK / "check_report.txt").read_text(encoding="utf-8").strip(), size=7.5)

para(doc, "校验脚本：work/check_outputs.py　｜　素材计数：work/count_material.py",
     size=9, color=MUTED, before=12)
doc.save(str(OUT / "附件A-三版提示词与原始输出.docx"))
print("附件 A 完成")

# ============================================================== 附件 B
doc = new_doc()
para(doc, "第 08 讲　三种提示词策略对比", size=9, color=MUTED,
     align=WD_ALIGN_PARAGRAPH.CENTER, after=0)
para(doc, "一页改进结论", size=18, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, after=2)
para(doc, "同一素材、同一模型、同一评分标准，三个版本各跑一遍，另各复跑一次。",
     size=9, color=MUTED, align=WD_ALIGN_PARAGRAPH.CENTER, after=6)


def hb(text):
    return heading(doc, text, size=12, before=9, after=3)


hb("一句话结论")
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(6)
p.paragraph_format.line_spacing = 1.2
set_run(p.add_run("三版的差距不在「懂不懂」，而在「交出来能不能直接用」："), size=10.5, color=DARK)
set_run(p.add_run("同样的内容，A 版要人工重排，B 版能贴进表格，C 版能直接入库。"), size=10.5, bold=True, color=DARK)
set_run(p.add_run("分数从 12 分提到 20 分，提升全部来自格式、可复用与数字保留三项约束。"), size=10.5, color=DARK)

hb("分数（每维 1–5，满分 20）")
rows = [
    ("A 零样本", "1", "4", "5", "2", "12"),
    ("B 角色＋格式＋约束", "5", "5", "5", "4", "19"),
    ("C 思维链＋JSON", "5", "4 / 3", "5", "5", "19 / 18"),
    ("C′ 加数字约束", "5", "5", "5", "5", "20"),
]
t = doc.add_table(rows=len(rows) + 1, cols=6)
t.autofit = False
borderless(t)
widths = [Cm(5.8), Cm(2.1), Cm(2.1), Cm(2.1), Cm(2.1), Cm(2.1)]
for _j, _w in enumerate(widths):
    t.columns[_j].width = _w
for j, h in enumerate(("版本", "格式合规", "信息忠实", "重点覆盖", "可复用", "合计")):
    c = t.cell(0, j)
    shade_cell(c, "162C46")
    cell_pad(c, 80, 80, 40, 40)
    cell_para(c, h, size=8.5, bold=True, color=WHITE,
              align=WD_ALIGN_PARAGRAPH.CENTER if j else None, first=True, line=1.0)
    c.width = widths[j]
for i, row in enumerate(rows, 1):
    for j, v in enumerate(row):
        c = t.cell(i, j)
        cell_pad(c, 80, 80, 40, 40)
        cell_para(c, v, size=9, bold=(i == len(rows)),
                  align=None if j == 0 else WD_ALIGN_PARAGRAPH.CENTER, first=True, line=1.0)
        c.width = widths[j]
para(doc, "C 列为「首跑／复跑」：同一提示词两次运行，信息忠实从 4 掉到 3，说明单次分数不可当结论。",
     size=8.5, color=MUTED, before=3, after=4)

hb("三条可操作的规则")
rules = [
    ("先写验收标准，再写提示词。", "四维各 1–5 分，写不出判据就说明还没想清要什么；标准先定，才不会被第一版结果带跑。"),
    ("格式写到「能被程序读」。", "条数、字段、分隔符、日期格式，一句话写全；「专业一点」这类形容词不算规格。"),
    ("数字与专名单独加锁。", "凡原文出现的人名、日期、金额、数量，task 里必须保留；少一个就算不合格，不是「意思到了」。"),
]
for i, (head, body) in enumerate(rules, 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.2
    p.paragraph_format.left_indent = Pt(16)
    p.paragraph_format.first_line_indent = Pt(-16)
    set_run(p.add_run(f"{i}. "), size=10.5, bold=True, color=DARK)
    set_run(p.add_run(head), size=10.5, bold=True, color=DARK)
    set_run(p.add_run(body), size=10, color=DARK)

hb("可直接复用的模板（C′）")
template = """你是会议纪要结构化助手。按下面四步处理，最后只输出一个 JSON 对象。
1. 逐条扫描记录，把含动作的句子分成「决定」「待办」「未决」；
2. 在「待办」中按对交付节点的影响排序，取前 5 条；
3. 每条填写 owner、task（≤25 字）、due（YYYY-MM-DD，无则 null）、
   evidence（原文依据，≤30 字）；
4. 自查：owner 与 due 必须能在原文找到；task 必须保留原文中
   与该动作相关的全部数字，不得省略或改写。
约束：只输出 JSON，不加代码块标记，不写解释。
{"todos":[{"owner":"","task":"","due":"","evidence":""}],
 "undecided":[{"item":"","reason":""}]}"""
mono_block(doc, template, size=8)

hb("适用边界")
para(doc, "只测了一段约 800 字的单轮纪要，结论不外推到长文、多轮或需要联表的任务；换模型要重跑一次。"
          "下一步：同模板换模型、加两条示例，检验示例能否替代部分约束。",
     size=9.5, after=0)
doc.save(str(OUT / "附件B-一页改进结论.docx"))
print("附件 B 完成")

