# 第 08 讲　三种提示词策略对比 · 代码与原始数据

这是《第08讲-三种提示词策略对比-实验报告》的配套材料。报告正文里说的「work/ 目录」就是本目录下的 `work/`。

> 说明：实验指南「三、提交物」只要求 3 版提示词、3 份输出与评分表、一页改进结论，**没有要求提交代码**。本目录是过程证据，附带提交，不作为评分项。

## 目录

```
work/
├── material_meeting.md   统一素材：968 字符（Word 计 778 字）的会议纪要
├── prompt_A/B/C.txt      三版提示词
├── prompt_C2.txt         迭代版 C′（在 C 上只加一条数字保留约束）
├── out_A.md              输出 A（零样本）
├── out_B.md              输出 B（角色＋格式＋约束）
├── out_C.md / out_C_r2.md   输出 C 首跑 / 复跑
├── out_C2.md / out_C2_r2.md 输出 C′ 首跑 / 复跑
├── check_report.txt      机械校验日志
├── check_outputs.py      校验：条数、字数、JSON、日期、数字、evidence 命中
├── count_material.py     素材字数统计（汉字／英文词／数字串）
├── build_prompts.py      生成 A/B/C 三版提示词，保证共用同一段素材
├── build_prompt_c2.py    生成 C′，并打印 diff 证明只改了一行
├── build_report.py       把实验结果填进学校模板
├── build_appendices.py   生成附件 A、附件 B
└── docx_lib.py           排版工具函数
```

## 环境

- Python 3.12.14
- python-docx 1.2.0（`pip install python-docx`）
- 只用标准库 + python-docx，没有其他依赖

## 复现步骤

1. `python count_material.py` —— 确认素材字数（968 字符 / Word 计 778 字）
2. `python build_prompts.py` —— 生成 `prompt_A/B/C.txt`
3. 把每个 `prompt_*.txt` 的**全文**作为一条用户消息发给对话模型（每次新开会话），把回答原样另存为 `out_*.md`
4. `python check_outputs.py` —— 生成 `check_report.txt`
5. `python build_report.py` —— 填报告（需先把脚本顶部的 `SRC` 改成模板实际路径）
6. `python build_appendices.py` —— 生成两份附件

第 3 步必须人工完成：脚本不发请求，也不保存 API Key。六份 `out_*.md` 是真实运行的原始输出，没有润色；A 里的 Markdown 粗体也原样保留。

## 关于路径

脚本里写的是 Windows 绝对路径（`C:\Users\...`），换机器运行时需要改这三个位置：

- `build_report.py` 的 `SRC`（学校模板）与 `DST`（输出）
- `build_appendices.py` 的 `WORK` 与 `OUT`
- 其余脚本的 `WORK` / `base`

## 结果

| 版本 | 格式合规 | 信息忠实 | 重点覆盖 | 可复用 | 合计（20） |
|---|---|---|---|---|---|
| A 零样本 | 1 | 4 | 5 | 2 | 12 |
| B 角色＋格式＋约束 | 5 | 5 | 5 | 4 | 19 |
| C 思维链＋JSON | 5 | 4 / 3 | 5 | 5 | 19 / 18 |
| C′ 加数字约束 | 5 | 5 | 5 | 5 | 20 / 20 |

C 列与 C′ 列为「首跑／复跑」。同一提示词两次运行，C 的信息忠实从 4 掉到 3，所以结论写成区间。
