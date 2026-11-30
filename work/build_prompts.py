# -*- coding: utf-8 -*-
"""生成 A/B/C 三版提示词与迭代版 C'，三版共用同一段会议记录素材。"""
from pathlib import Path

base = Path(r"C:\Users\14697\Documents\deepseek-harness\default-workspace\work")
material = (base / "material_meeting.md").read_text(encoding="utf-8").strip()

A = """把下面这段会议记录总结成 5 条待办。

【会议记录】
{m}
""".format(m=material)

B = """你是一名有 5 年经验的项目经理助理，擅长把会议记录转成可执行的待办清单。

任务：阅读下面的会议记录，提炼出 5 条最需要跟进落实的待办事项。

格式要求：
1. 恰好 5 条，按截止日期从早到晚排序；
2. 每条一行，格式为「负责人｜事项｜截止日期」，用全角竖线分隔；
3. 事项不超过 25 个字，必须以动词开头；
4. 截止日期写成 YYYY-MM-DD。

约束：
1. 只使用会议记录中出现的信息，不得新增人名、日期、数字；
2. 不要输出开场白、总结或解释，只输出这 5 行；
3. 负责人或截止日期在记录中没有明确时写「未指定」，不要自己推断。

【会议记录】
{m}
""".format(m=material)

C = """你是会议纪要结构化助手。请按下面的步骤处理会议记录，然后只输出一个 JSON 对象。

步骤：
1. 逐条扫描记录，把含动作的句子分成「决定」「待办」「未决」三类；
2. 在「待办」中按对首映交付节点的影响排序，取前 5 条；
3. 为每条填写 owner（负责人）、task（动作，不超过 25 字）、due（YYYY-MM-DD，没有写 null）、evidence（支撑该条的原文，不超过 30 字）；
4. 自查：owner 与 due 必须能在原文中找到对应文字，找不到就改成 null。

输出要求：
只输出 JSON，不要 Markdown 代码块标记，不要任何解释。结构如下：
{{"todos":[{{"owner":"","task":"","due":"","evidence":""}}],"undecided":[{{"item":"","reason":""}}]}}

【会议记录】
{m}
""".format(m=material)

for name, text in (("A", A), ("B", B), ("C", C)):
    (base / f"prompt_{name}.txt").write_text(text, encoding="utf-8")
    print(name, "chars:", len(text))
