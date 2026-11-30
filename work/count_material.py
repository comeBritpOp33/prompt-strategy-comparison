# -*- coding: utf-8 -*-
"""统计会议记录素材的字数（中文按字符计，英文按词计，数字按串计）。"""
import re

p = r"C:\Users\14697\Documents\deepseek-harness\default-workspace\work\material_meeting.md"
t = open(p, encoding="utf-8").read()

# 去掉空白后统计
s = re.sub(r"\s+", "", t)
cjk = len(re.findall(r"[\u4e00-\u9fff]", t))
latin_words = len(re.findall(r"[A-Za-z]+", t))
digits = len(re.findall(r"\d+(?:\.\d+)?", t))
punct = len(re.findall(r"[\u3000-\u303f\uff00-\uffef,.;:!?()\[\]\"'\-—…]", t))
print("总字符（含标点，去空白）:", len(s))
print("汉字:", cjk, " 英文词:", latin_words, " 数字串:", digits, " 标点:", punct)
print("Word 式字数（汉字+英文词+数字串）:", cjk + latin_words + digits)
