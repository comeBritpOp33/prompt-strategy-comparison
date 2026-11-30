# -*- coding: utf-8 -*-
"""基于 C 生成迭代版 C'：只增加一条关于数字保留的约束，其余字节保持不变。"""
from pathlib import Path

base = Path(r"C:\Users\14697\Documents\deepseek-harness\default-workspace\work")
c = (base / "prompt_C.txt").read_text(encoding="utf-8")

old = "3. 为每条填写 owner（负责人）、task（动作，不超过 25 字）、due（YYYY-MM-DD，没有写 null）、evidence（支撑该条的原文，不超过 30 字）；"
new = ("3. 为每条填写 owner（负责人）、task（动作，不超过 25 字）、due（YYYY-MM-DD，没有写 null）、"
       "evidence（支撑该条的原文，不超过 30 字）；task 必须保留原文中与该动作相关的全部数字，不得省略或改写；")
assert c.count(old) == 1, "锚点未唯一命中"
c2 = c.replace(old, new)
(base / "prompt_C2.txt").write_text(c2, encoding="utf-8")

# 逐行对比，确认只有一行不同
import difflib
diff = [l for l in difflib.unified_diff(c.splitlines(), c2.splitlines(), lineterm="", n=0)]
print("\n".join(diff))
print("原长:", len(c), "新长:", len(c2), "差:", len(c2) - len(c))
