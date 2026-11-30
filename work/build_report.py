# -*- coding: utf-8 -*-
"""把实验数据填进学校模板，保留原有版式。"""
import json
import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph

sys.path.insert(0, str(Path(__file__).parent))
from docx_lib import (DARK, MUTED, body_para, borderless, cell_para, cell_pad,
                      cell_valign, clear_cell, copy_row, fmt_para, set_cell_width,
                      set_run, shade_cell)

WHITE = RGBColor(0xFF, 0xFF, 0xFF)

WORK = Path(r"C:\Users\14697\Documents\deepseek-harness\default-workspace\work")
SRC = Path(r"C:\Users\14697\Downloads\第08讲-三种提示词策略对比-实验报告.docx")
DST = Path(r"C:\Users\14697\Documents\deepseek-harness\default-workspace\第08讲-三种提示词策略对比-实验报告（已完成）.docx")

doc = docx.Document(str(SRC))

# 压缩副标题与封面表之间的空段落：模板留白过大，会把「二、环境」的表挤到第 2 页
body_children = list(doc.element.body.iterchildren())
for el in body_children:
    if el.tag == qn("w:p") and not "".join(el.itertext()).strip():
        pPr = el.get_or_add_pPr()
        rPr = pPr.find(qn("w:rPr"))
        if rPr is None:
            rPr = pPr.makeelement(qn("w:rPr"), {})
            pPr.append(rPr)
        for tag in ("w:sz", "w:szCs"):
            el2 = rPr.find(qn(tag))
            if el2 is None:
                el2 = rPr.makeelement(qn(tag), {})
                rPr.append(el2)
            el2.set(qn("w:val"), "8")
        fmt_para(Paragraph(el, doc), before=0, after=0, line=1.0)
        break


def read(name):
    return (WORK / f"out_{name}.md").read_text(encoding="utf-8").strip()


A_TXT, B_TXT, C_TXT, C2_TXT = read("A"), read("B"), read("C"), read("C2")
C_JSON = json.loads(C_TXT)
C2_JSON = json.loads(C2_TXT)


# ---------------------------------------------------------------- 段落定位工具
def para_starting(prefix):
    for p in doc.paragraphs:
        if p.text.strip().startswith(prefix):
            return p
    raise KeyError(prefix)


def rewrite(p, text, size=10.5, color=DARK, bold=False, align=None, cn="宋体",
            en="Times New Roman"):
    for r in list(p.runs):
        r._element.getparent().remove(r._element)
    fmt_para(p, before=0, after=0, line=1.25, align=align)
    if text:
        set_run(p.add_run(text), size=size, bold=bold, color=color, cn=cn, en=en)
    return p


def squeeze_empty(p):
    """把只用于分隔的空段落压到 2 磅高。"""
    fmt_para(p, before=0, after=0, line=1.0)
    pPr = p._p.get_or_add_pPr()
    rPr = pPr.find(qn("w:rPr"))
    if rPr is None:
        rPr = pPr.makeelement(qn("w:rPr"), {})
        pPr.append(rPr)
    sz = rPr.makeelement(qn("w:sz"), {qn("w:val"): "4"})
    rPr.append(sz)


# ---------------------------------------------------------------- 封面信息表
t0 = doc.tables[0]
cell_para(t0.cell(2, 3), "2026 年 11 月 30 日", size=10.5, align=WD_ALIGN_PARAGRAPH.LEFT, first=True)
cell_para(t0.cell(3, 1), "DeepSeek 对话模型 deepseek-flash ＋ Python 3.12 校验脚本",
          size=10.5, first=True)

# ---------------------------------------------------------------- 一、实验目的
rewrite(para_starting("（对照实验指南"),
        "对照实验指南的两条目标，拆成三条可验证的子目标；第三条对应课件第 55 页「能归因到具体要素」。")

t1 = doc.tables[1]
objectives = [
    ("目标 1 ", "角色／格式／约束／示例／思维链／结构化输出各约束什么行为，缺哪类会在哪类上返工。"),
    ("目标 2 ", "同素材、同模型、同标准下给出三版的可复现分数，并指出分差落在哪一维。"),
    ("目标 3 ", "用单变量迭代验证某类要素是否真带来改进，并把改进写进可复用模板。"),
]
for i, (tag, text) in enumerate(objectives):
    c = t1.cell(i, 0)
    p = clear_cell(c)
    fmt_para(p, before=1, after=1, line=1.2)
    set_run(p.add_run(tag), size=10.5, bold=True, color=DARK)
    set_run(p.add_run(text), size=10.5, color=DARK)

# ---------------------------------------------------------------- 二、环境与工具
t2 = doc.tables[2]
cell_para(t2.cell(0, 1),
          "AMD Ryzen 9 9955HX（16 核 32 线程）／15.2 GB 内存／NVIDIA GeForce RTX 5060 Laptop GPU。"
          "模型推理全部在云端完成，本地只负责统计字数与生成文档。",
          size=9.5, first=True, line=1.15)
cell_para(t2.cell(1, 1),
          "DeepSeek 对话模型 deepseek-flash，平台默认参数（未手动调温度）；每次运行各自使用独立会话，"
          "除提示词外没有任何上下文。Python 3.12.14，python-docx 1.2.0 用于校验与排版。",
          size=9.5, first=True, line=1.15)
cell_para(t2.cell(2, 1),
          "work/material_meeting.md：968 字符（Word 计 778 字），含 5 条明确待办、1 条隐含待办、1 条模糊事项、"
          "1 条未决项；配套 prompt_A/B/C/C2.txt 与 6 份原始输出。",
          size=9.5, first=True, line=1.15)

# ---------------------------------------------------------------- 三、步骤
rewrite(para_starting("（按实验指南的步骤"),
        "按实验指南的 6 个步骤执行，另补「机械校验」与「单变量迭代」两步。全部操作在 work/ 目录完成，脚本随附件提交。")

t3 = doc.tables[3]
steps = [
    ("选定任务，固定素材",
     "会议纪要 968 字符（Word 计 778 字）；任务＝压成 5 条待办",
     "存为 material_meeting.md，作为六次运行中唯一不变的输入。"),
    ("先写验收标准",
     "4 维×1–5 分：格式合规／信息忠实／重点覆盖／可复用",
     "判据先于提示词写下（表 4-2），避免「看到结果再定标准」。"),
    ("运行 A（零样本）",
     "prompt_A.txt，1148 字符，只有一句任务",
     "out_A.md：5 条内容齐全，但每条后跟一段说明，最长 158 字，无日期字段，含 Markdown 粗体。"),
    ("运行 B（角色＋格式＋约束）",
     "prompt_B.txt，1409 字符，四要素齐全，3 条红线",
     "out_B.md：恰好 5 行，5/5 三字段合规，日期升序，事项 16–22 字。"),
    ("运行 C（思维链＋JSON）",
     "prompt_C.txt，1521 字符，4 步自查＋schema",
     "out_C.md：json.loads 通过，5 条，evidence 5/5 可回溯到原文。"),
    ("机械校验",
     "check_outputs.py：条数、字数、JSON、日期、数字",
     "check_report.txt：A 的 1200／140 均可推导（400＋800＝1200，1200－1060＝140）；C 丢了「12 处」「约 3 分钟」。"),
    ("按同一标准打分",
     "逐维找证据，不看文风",
     "A＝12，B＝19，C＝19（复跑 18），C′＝20（复跑 20），见表 4-2。"),
    ("只改一个变量迭代",
     "C′ ＝ C ＋「task 必须保留原文相关数字」，diff 仅 1 行、＋32 字符",
     "out_C2.md：数字保留 5/5，四维满分；复跑结果一致，说明修复的是约束而非运气。"),
]
for i, (op, param, res) in enumerate(steps):
    row = t3.rows[i + 1]
    cell_para(row.cells[1], op, size=9, first=True)
    cell_para(row.cells[2], param, size=9, first=True)
    cell_para(row.cells[3], res, size=9, first=True)

# 步骤表后的两条说明
p_note = doc.add_paragraph()
t3._tbl.addnext(p_note._p)
fmt_para(p_note, before=6, after=0, line=1.2)
set_run(p_note.add_run("对比公平："), size=9, bold=True, color=MUTED)
set_run(p_note.add_run(
    "六次运行同一模型、同一默认参数、同一素材；唯一变化的量是提示词本身。每次运行都是独立会话，"
    "子任务之间不共享上下文，避免前一版的结论泄漏到后一版。"), size=9, color=MUTED)

p_note2 = doc.add_paragraph()
p_note._p.addnext(p_note2._p)
fmt_para(p_note2, before=2, after=0, line=1.2)
set_run(p_note2.add_run("随机性："), size=9, bold=True, color=MUTED)
set_run(p_note2.add_run(
    "C 与 C′ 各复跑一次（out_C_r2.md、out_C2_r2.md），用两次运行的差异判断哪些结论是稳定的。"), size=9, color=MUTED)

# ---------------------------------------------------------------- 四、实验结果
rewrite(para_starting("（粘贴 2–4 张关键截图"),
        "三版输出与迭代版全文如下，未做任何修改；A 保留了模型自带的 Markdown 粗体标记。完整文件见 work/ 与附件 A。")

cell = doc.tables[4].cell(0, 0)
cell_valign(cell, "top")
# 该行原本 cantSplit，但填充后内容长达数页，必须允许跨页拆分
trPr = doc.tables[4].rows[0]._tr.get_or_add_trPr()
for el in trPr.findall(qn("w:cantSplit")):
    trPr.remove(el)
tcPr = cell._tc.get_or_add_tcPr()
tcMar = tcPr.find(qn("w:tcMar"))
if tcMar is not None:
    for side in ("left", "right"):
        el = tcMar.find(qn(f"w:{side}"))
        if el is not None:
            el.set(qn("w:w"), "180")

first = True


def label(text):
    global first
    p = clear_cell(cell) if first else cell.add_paragraph()
    first = False
    fmt_para(p, before=8, after=2, line=1.1, align=WD_ALIGN_PARAGRAPH.LEFT)
    set_run(p.add_run(text), size=9, bold=True, color=DARK)


def mono_block(text, size=8.5):
    global first
    for line in text.splitlines():
        p = clear_cell(cell) if first else cell.add_paragraph()
        first = False
        fmt_para(p, before=0, after=0, line=1.0, indent_left=6)
        set_run(p.add_run(line if line.strip() else " "), size=size,
                color=DARK, cn="宋体", en="Consolas")


def note(text, size=8.5):
    global first
    p = clear_cell(cell) if first else cell.add_paragraph()
    first = False
    fmt_para(p, before=4, after=2, line=1.15)
    set_run(p.add_run(text), size=size, color=MUTED)


label("输出 A｜零样本（976 字符，11 行）")
mono_block(A_TXT, size=8.5)
note("现象：内容判断到位（把场地、片头、字幕这些「议了没派」的事并进了条目，还指出预算缺口），"
     "但每条后面拖着一段解释，最长的一条 158 字；没有日期字段，也没有统一的列结构。")

label("输出 B｜角色＋格式＋约束（169 字符，5 行）")
mono_block(B_TXT, size=9)
note("现象：5 行、5 个三字段、日期升序，事项 16–22 字，全部落在「≤25 字」以内；没有一句多余的话。")

label("输出 C｜思维链＋JSON（1121 字符，5 条待办＋4 条未决）")
mono_block(C_TXT, size=8)
note("现象：JSON 可被 json.loads 直接解析，evidence 5/5 能在原文中逐字找到（不计空格）；但 5 条 task 里有 2 处数字"
     "被省掉——「12 处」写成「补录点位」，「约 3 分钟」整段消失。")

label("输出 C′｜C ＋ 一条数字保留约束（迭代版，1024 字符）")
mono_block(C2_TXT, size=8)
note("现象：5 条 task 里的数字 5/5 保留（8 分钟、3 分钟、12 处、2 段、23 位），其余字段结构与 C 完全一致；"
     "复跑一次同样 5/5。")

# ---- 表 4-2 评分
label("表 4-2　三版提示词的评分（每维 1–5 分，满分 20）")
score_rows = [
    ("格式合规", "条数与字段是否可直接使用", "1", "5", "5 / 5", "5 / 5"),
    ("信息忠实", "数字、人名、日期能否回溯原文", "4", "5", "4 / 3", "5 / 5"),
    ("重点覆盖", "5 条关键待办是否都在", "5", "5", "5 / 5", "5 / 5"),
    ("可复用", "换一段纪要用还能不能用", "2", "4", "5 / 5", "5 / 5"),
    ("合计", "—", "12", "19", "19 / 18", "20 / 20"),
]
head = ("维度", "判据", "A 极简", "B 规格", "C 思维链＋JSON", "C′ 迭代")
widths = [1000, 2920, 1000, 1000, 1860, 1512]
st = cell.add_table(rows=1 + len(score_rows), cols=6)
st.autofit = False
borderless(st)
for j, w in enumerate(widths):
    st.columns[j].width = Pt(w / 20)
for j, h in enumerate(head):
    c = st.cell(0, j)
    shade_cell(c, "162C46")
    cell_pad(c, left=90, right=90, top=40, bottom=40)
    cell_para(c, h, size=8.5, bold=True, color=WHITE,
              align=WD_ALIGN_PARAGRAPH.CENTER, first=True, line=1.0)
    set_cell_width(c, w)
for i, row in enumerate(score_rows, start=1):
    for j, val in enumerate(row):
        c = st.cell(i, j)
        cell_pad(c, left=90, right=90, top=40, bottom=40)
        cell_para(c, val, size=8.5, bold=(i == len(score_rows) or j == 0),
                  align=WD_ALIGN_PARAGRAPH.LEFT if j == 1 else WD_ALIGN_PARAGRAPH.CENTER,
                  first=True, line=1.0)
        set_cell_width(c, widths[j])

note("C 列与 C′ 列为「首跑／复跑」，C 复跑 18 分、C′ 复跑 20 分。对应实验指南的三项：完整性←重点覆盖，"
     "准确性←信息忠实，格式←格式合规；可复用是课件第 54 页的第四维。")

p_src = doc.add_paragraph()
set_run(p_src.add_run("作品或数据文件路径："), size=10, color=DARK)
set_run(p_src.add_run("work/ 目录（素材、3 版提示词、6 份原始输出、校验日志）；附件A-三版提示词与原始输出.docx。"),
        size=10, color=DARK)
fmt_para(p_src, before=4, after=0, line=1.25)
doc.tables[4]._tbl.addnext(p_src._p)

# 删掉模板里那条下划线路径提示
old_path = para_starting("作品或数据文件路径：__")
old_path._p.getparent().remove(old_path._p)

# ---------------------------------------------------------------- 五、问题与解决
rewrite(para_starting("（至少记录 1 个真实问题"),
        "记录 3 个真实问题：第 1 个来自 A 版，第 2、3 个由复跑发现——只看一次运行，这两个问题都看不见。")

t5 = doc.tables[5]
problems = [
    ("A 的输出不能直接用：每条带一段解释，最长 158 字，没有日期字段，粘进待办系统要手工拆。",
     "一句话提示只交代了「做什么」，没交代「输出成什么样」；模型按默认的解释型风格作答，格式责任落在使用方。",
     "B 版把「5 行、负责人｜事项｜日期、≤25 字、只输出这 5 行」写进格式与约束。验证：5/5 行合规，"
     "事项 16–22 字，日期齐全，无一句多余。"),
    ("C 把「12 处」和「约 3 分钟」两处数字省掉了；复跑时这两处照旧，还多丢了「23 位」。",
     "task 限 25 字时，模型优先保动作、舍弃修饰数字；约束里没有一句要求保留数字，两次运行丢的位置还不一样。",
     "C′ 只加一句「task 必须保留原文中与该动作相关的全部数字」，其余逐字不动（diff 1 行、＋32 字符）。"
     "验证：5/5 条数字保留，复跑同样 5/5，其余维度分数不变。"),
    ("同一提示词跑两次，条目相同但措辞、未决项数量不同（C 4 条、复跑 3 条），单次分数不能当结论。",
     "默认采样温度下输出本身有抖动；把一次运行当成「提示词的效果」，等于把随机性当成了因果。",
     "关键的两版各复跑一次，只对两次都出现的差异下结论；表 4-2 用「首跑／复跑」并列，"
     "结论一条写成区间（C 19/18）而不是单点。"),
]
for i, (prob, cause, fix) in enumerate(problems):
    row = t5.rows[i + 1]
    cell_para(row.cells[0], prob, size=9, first=True)
    cell_para(row.cells[1], cause, size=9, first=True)
    cell_para(row.cells[2], fix, size=9, first=True)

# ---------------------------------------------------------------- 六、结论与拓展
rewrite(para_starting("（结论回答实验目标"),
        "按三条目标逐条回答，再给归因与一条拓展。")

t6 = doc.tables[6]
conclusions = [
    ("结论一（目标 1）：", "本次能验证的是三条——格式定「能不能直接用」，结构化输出定「能不能被程序读」，"
     "数字约束定「事实守不守得住」。角色与示例这两类要素四版提示词里都没有单独隔离，只能算课件结论，不算本次证据。"),
    ("结论二（目标 2）：", "A 12 分、B 19 分、C 19/18 分、C′ 20/20 分。分差几乎全部落在「格式合规」与「可复用」两维；"
     "「重点覆盖」三版都是满分，「信息忠实」只差 1–2 分。这类归纳任务上模型不缺理解力，缺的是可直接交付的形状。"),
    ("结论三（目标 3）：", "只加一句「保留数字」，C′ 的信息忠实从 4（复跑 3）升到 5（复跑 5），其余三维不动。"
     "说明丢数字是约束缺失，不是能力上限；单变量迭代把「感觉变好」换成了「哪一维变好、好多少」。"),
    ("归因与边界：", "本实验只干净地隔离了格式、schema、数字约束三个变量——角色在 B、C 里同时出现，示例四版都没有，"
     "两者的效应无法归因；素材也只有一段 800 字纪要，结论不外推到长文与多轮任务。"),
    ("拓展：", "把 C′ 固化成模板：字段固定、只换素材与年份基准。下一步做两组对照——同模板换一个模型，"
     "或「加两条示例」与「不加示例」——既补上示例这个空档，也检验示例能不能替代一部分约束。"),
]
for i, (tag, text) in enumerate(conclusions):
    c = t6.cell(i, 0)
    p = clear_cell(c)
    fmt_para(p, before=1, after=1, line=1.18)
    set_run(p.add_run(tag), size=10, bold=True, color=DARK)
    set_run(p.add_run(text), size=10, color=DARK)

# ---------------------------------------------------------------- 七、提交物自查
for old, new in (("□  3 版提示词", "☑  3 版提示词（A／B／C，另附迭代版 C′）"),
                 ("□  3 份输出与评分表", "☑  3 份输出与评分表（表 4-2，含复跑）"),
                 ("□  一页改进结论", "☑  一页改进结论（附件B-一页改进结论.docx）")):
    p = para_starting(old)
    rewrite(p, new, size=10.5, color=DARK)
    fmt_para(p, before=0, after=0, line=1.15)

p = para_starting("其他附件：")
rewrite(p, "其他附件：附件A-三版提示词与原始输出.docx；附件B-一页改进结论.docx；"
           "work/ 目录下的 6 份原始输出、3 版提示词与校验脚本。", size=10)
fmt_para(p, before=3, after=0, line=1.2)

# ---------------------------------------------------------------- 分页微调
# 五的表整体较高，若在页底起标题会与表分离；改为整节起新页。
para_starting("五、问题与解决").paragraph_format.page_break_before = True
# 六原本强制新页，去掉后紧接五的表，避免第 6 页只剩一张表。
para_starting("六、结论与拓展").paragraph_format.page_break_before = False
# 七与八合到末页：自查清单与评分表同页，便于打印装订。
para_starting("七、提交物自查").paragraph_format.page_break_before = True

# ---------------------------------------------------------------- 保存与自检
doc.save(str(DST))
print("saved:", DST)
print("段落数:", len(doc.paragraphs), "表格数:", len(doc.tables))

