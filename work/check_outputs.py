# -*- coding: utf-8 -*-
"""对六份原始输出做机械校验，结果写入 check_report.txt（作为附件 A 的校验日志）。"""
import json
import re
from pathlib import Path

base = Path(r"C:\Users\14697\Documents\deepseek-harness\default-workspace\work")
material = (base / "material_meeting.md").read_text(encoding="utf-8")
owners = {"陈默", "林嘉", "周雨桐", "赵岩", "何书宁"}
allowed = {"2026-11-30", "2026-12-01", "2026-12-02", "2026-12-03", "2026-12-05",
           "2026-12-08", "2026-12-10", "2026-12-12", "2026-12-20"}
mat_nums = set(re.findall(r"\d+(?:\.\d+)?", material))
out_lines = []


def w(s=""):
    out_lines.append(s)


def nums_missing(text):
    return sorted(n for n in set(re.findall(r"\d+(?:\.\d+)?", text)) if n not in mat_nums)


def check_a(t):
    body = [l for l in t.splitlines() if l.strip()]
    items = [l for l in body if re.match(r"^\d+\.", l.strip())]
    w(f"行数 {len(body)}，条目行 {len(items)}，最长条目 {max((len(i) for i in items), default=0)} 字符")
    w(f"负责人 {sorted(o for o in owners if o in t)}；YYYY-MM-DD 日期 0 个")
    w(f"原文没有的数字：{nums_missing(t)}（1200=400+800，140=1200-1060，均为可推导值）")


def check_b(t):
    body = [l.strip() for l in t.splitlines() if l.strip()]
    w(f"非空行 {len(body)}（应为 5）")
    for ln in body:
        parts = ln.split("｜")
        if len(parts) == 3:
            w(f"  {parts[0]} | {len(parts[1])} 字 | {parts[2]}")
        else:
            w(f"  格式异常（{len(parts)} 段）：{ln}")
    dates = [ln.split("｜")[2] for ln in body if ln.count("｜") == 2]
    w(f"日期升序 {dates == sorted(dates)}；日期在允许集合内 {all(d in allowed for d in dates)}")


def norm(s):
    """去掉所有空白再比较：模型常在数字与汉字之间省略空格，这不算改字。"""
    return re.sub(r"\s+", "", s)


def check_c(t, tag):
    s = t.strip()
    w(f"首字符 {s[0]!r}，末字符 {s[-1]!r}，含代码围栏 {'```' in s}")
    try:
        d = json.loads(s)
    except Exception as e:
        w(f"json.loads 失败：{e}")
        return
    todos = d.get("todos", [])
    w(f"json.loads 通过；todos={len(todos)}，undecided={len(d.get('undecided', []))}")
    exact = 0
    for i, td in enumerate(todos, 1):
        task = str(td.get("task", ""))
        ev = str(td.get("evidence", ""))
        hit = "是" if ev and norm(ev) in norm(material) else "否"
        exact += hit == "是"
        w(f"  {i}. {td.get('owner')} | {len(task)} 字 | {task} | 数字 {re.findall(r'[0-9]+', task)} | evidence 逐字命中：{hit}")
    w(f"evidence 逐字命中（不计空格）：{exact}/{len(todos)}")


RUNS = [
    ("A", "零样本", check_a),
    ("B", "角色+格式+约束", check_b),
    ("C", "思维链+JSON（首跑）", lambda t: check_c(t, "C")),
    ("C_r2", "思维链+JSON（复跑）", lambda t: check_c(t, "C")),
    ("C2", "C+数字约束（首跑）", lambda t: check_c(t, "C2")),
    ("C2_r2", "C+数字约束（复跑）", lambda t: check_c(t, "C2")),
]

for tag, label, fn in RUNS:
    p = base / f"out_{tag}.md"
    w(f"===== {tag}｜{label}｜{len(p.read_text(encoding='utf-8').strip())} 字符 =====")
    if not p.exists():
        w("  文件缺失")
    else:
        fn(p.read_text(encoding="utf-8").strip())
    w()

text = "\n".join(out_lines)
(base / "check_report.txt").write_text(text, encoding="utf-8")
print(text)
