# -*- coding: utf-8 -*-
"""从教材 markdown 抽取听写词表 -> vocab.json（词表数据在本地生成，不随仓库分发）

使用者需自行通过官方正规渠道获取正版教材，整理为 markdown 放到 TEXTBOOK_DIR；
本脚本只提供抽取逻辑，不附带任何教材原文或词表。

输入（本地，不入库）：
  语文：书末「词语表」OCR 文本，按课文号分块
  英语：书末词汇表附录，按 Unit 分节
单元归属：语文词语表只标课文号不标单元，另由人工核对表 LESSON_UNIT 指定。
"""
import json, re, os
from collections import OrderedDict

# 路径均相对本脚本：教材 markdown 放 TEXTBOOK_DIR，输出词表写到脚本目录。
_HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.join(_HERE, "textbook-md")   # 本地教材 md 目录（被 .gitignore 屏蔽）
OUT = os.path.join(_HERE, "vocab.json")     # 本地生成，不入库
RAW = os.path.join(_HERE, "vocab_raw.txt")   # 本地生成，不入库

SEP = re.compile(r"[\s\u3000\u00a0]+")

# 人工核对：课文号 -> 单元。下方为**示例映射**，仅演示结构；
# 使用者必须按自己所用教材的单元划分逐课重新核对，不可直接沿用示例。
LESSON_UNIT = {
    "语文上册": {1:1, 2:1, 3:1,
                 4:2, 5:2, 6:2, 7:2,
                 8:3, 9:3, 10:3,
                 11:4, 12:4, 13:4, 14:4,
                 15:5, 16:5,
                 17:6, 18:6, 19:6,
                 20:7, 21:7,
                 24:8, 25:8},
    "语文下册": {2:1, 3:1,
                 5:2, 6:2, 7:2,
                 9:3, 10:3, 11:3,
                 13:4, 14:4, 15:4,
                 16:5, 17:5,
                 19:6,
                 23:7, 24:7,
                 26:8, 27:8},
}

def read_lines(p):
    with open(p, encoding="utf-8") as f:
        return f.read().splitlines()

def parse_cn_words(lines):
    """词语表：起点=最后一个「（共N个字）」之后；终点=「后 记」或「（共N个词）」"""
    start = 0
    for i, ln in enumerate(lines):
        if re.match(r"^\s*（共\d+个字）\s*$", ln):
            start = i + 1
    blocks = OrderedDict()
    cur = None
    for ln in lines[start:]:
        s = ln.strip()
        if not s:
            continue
        if "后 记" in s or s.startswith("后 记"):
            break
        if re.match(r"^\s*（共\d+个词）\s*$", ln):
            break
        if s.startswith("###"):
            continue                      # 跨页标题跳过，不结束
        if s.startswith("词 语 表") or re.match(r"^词\s*语\s*表$", s):
            continue
        m = re.match(r"^(\d{1,2})([\s\u3000]+.*)?$", s)
        if m:
            cur = int(m.group(1))
            blocks.setdefault(cur, [])
            rest = (m.group(2) or "").strip()
            if rest:
                blocks[cur].extend([w for w in SEP.split(rest) if w])
            continue
        if s.startswith("语文园地"):
            rest = s.replace("语文园地", "", 1).strip()
            cur = "园地" + str(cur)
            blocks.setdefault(cur, [])
            blocks[cur].extend([w for w in SEP.split(rest) if w])
            continue
        if cur is not None:
            blocks[cur].extend([w for w in SEP.split(s) if w])

    clean = OrderedDict()
    for k, ws in blocks.items():
        keep = []
        for w in ws:
            w = w.strip("，,。.、；;：:（）()“”\"'")
            if not re.fullmatch(r"[\u4e00-\u9fa5]{1,7}", w):
                continue
            if w not in keep:
                keep.append(w)
        if keep:
            clean[k] = keep
    return clean

# ---------------- 英语 ----------------
BAD = ["外语教学与研究出版社", "Words and expressions", "Word list", "Proper nouns",
       "注：", "FOREIGN LANGUAGE", "北京 BEIJING", "Appendices", "Plays"]
STOP = ["Word list", "Proper nouns", "Words and expressions in plays", "Plays"]

ENTRY = re.compile(r"([A-Za-z][A-Za-z\-'’.]*(?: [A-Za-z\-'’.]+)*)[ \t]*([\u4e00-\u9fa5][^A-Za-z]*)?")

def add_entries(units, unit_no, text):
    for m in ENTRY.finditer(text):
        en = re.sub(r"\s+", " ", m.group(1)).strip(" ,.")
        zh = (m.group(2) or "").strip(" ，,。")
        if len(en) < 2 or len(en) > 40:
            continue
        if not re.search(r"[A-Za-z]{2}", en):
            continue
        if en.lower() in {"unit", "words", "expressions", "list", "word"}:
            continue
        item = {"en": en, "zh": zh}
        if item not in units[unit_no]:
            units[unit_no].append(item)

def parse_en(path):
    lines = read_lines(path)
    start = None
    for i, ln in enumerate(lines):
        if "附录·词汇表" in ln:
            start = i
            break
    if start is None:
        for i, ln in enumerate(lines):
            if "Words and expressions" in ln:
                start = i
                break
    if start is None:
        return OrderedDict()
    units = OrderedDict()
    cur = None
    for ln in lines[start:]:
        s = ln.strip()
        if not s:
            continue
        if any(k in s for k in STOP):
            break
        if any(b in s for b in BAD):
            continue
        m = re.match(r"^Unit\s*(\d+)\b[ \t]*(.*)$", s, re.I)
        if m:
            cur = int(m.group(1))
            units.setdefault(cur, [])
            rest = (m.group(2) or "").strip()
            if rest:
                add_entries(units, cur, rest)
            continue
        if cur is None:
            continue
        if not re.match(r"^[A-Za-z]", s):
            continue
        add_entries(units, cur, s)
    return units

def main():
    books = OrderedDict()
    raw_dump = []

    # 下方册别名与文件名仅为示例；请改成你本地 TEXTBOOK_DIR 中实际的教材 markdown 文件。
    for name, fn in [("语文上册", "语文上册.md"),
                     ("语文下册", "语文下册.md")]:
        lines = read_lines(os.path.join(BASE, fn))
        blocks = parse_cn_words(lines)
        mapping = LESSON_UNIT.get(name, {})
        units = {}
        unknown = []
        for k, ws in blocks.items():
            if isinstance(k, int):
                u = mapping.get(k)
                if u is None:
                    unknown.append((k, ws))
                    continue
                units.setdefault(str(u), []).extend(ws)
            else:
                units.setdefault("园地", []).extend(ws)
        books[name] = {"subject": "语文", "type": "cn",
                       "units": {k: v for k, v in sorted(units.items(), key=lambda x: (x[0] == "园地", x[0]))}}
        raw_dump.append(f"\n===== {name} 词语表原始分块 =====")
        for k, ws in blocks.items():
            raw_dump.append(f"[课{k}] {len(ws)}词: " + "　".join(ws))
        if unknown:
            raw_dump.append(f"!! 未映射单元: {[(k, len(w)) for k, w in unknown]}")

    for name, fn in [("英语上册", "英语上册.md"),
                     ("英语下册", "英语下册.md")]:
        units = parse_en(os.path.join(BASE, fn))
        books[name] = {"subject": "英语", "type": "en",
                       "units": {str(k): v for k, v in sorted(units.items())}}

    with open(OUT, "w", encoding="utf-8") as f:
        json.dump({"version": 1, "books": books}, f, ensure_ascii=False, indent=1)
    with open(RAW, "w", encoding="utf-8") as f:
        f.write("\n".join(raw_dump))

    for name, b in books.items():
        print(f"\n=== {name} ===")
        for k, v in b["units"].items():
            if b["type"] == "cn":
                print(f"  单元{k}: {len(v)} 词  {v[:10]}")
            else:
                print(f"  Unit {k}: {len(v)} 词  {[x['en'] for x in v[:10]]}")

if __name__ == "__main__":
    main()
