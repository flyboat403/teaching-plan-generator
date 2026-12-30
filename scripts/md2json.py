# -*- coding: utf-8 -*-
"""教学设计 MD -> generate_docx.py JSON 转换器（版式规则内置）
规范化：半角引号 -> 「」/『』、去 Markdown 加粗、板书保留前导空格、副板书 bullet 用 ·
"""
import re, json, sys

MD = sys.argv[1]
OUT = sys.argv[2]


def _cn(ch):
    """是否中文语境（汉字 / 中文标点 / 全角符号 / 破折号省略号）"""
    if not ch:
        return False
    o = ord(ch)
    return (0x4e00 <= o <= 0x9fff or 0x3000 <= o <= 0x303f
            or 0xff00 <= o <= 0xffef or ch in '\u2014\u2026')


def norm(s):
    """引号规范化 + 去 Markdown 加粗（不 strip）
    - "  -> 「」  （成对交替，MD 全文用作中文引号）
    - '  -> 『』  （仅中文语境；M'(X) 这类数学符号原样保留）
    """
    s = s.replace('**', '')
    out, od, os_ = [], True, True
    for i, ch in enumerate(s):
        if ch == '"':
            out.append('\u300c' if od else '\u300d'); od = not od
        elif ch == "'":
            prev = s[i - 1] if i > 0 else ''
            nxt = s[i + 1] if i + 1 < len(s) else ''
            if _cn(prev) or _cn(nxt):
                out.append('\u300e' if os_ else '\u300f'); os_ = not os_
            else:
                out.append(ch)
        else:
            out.append(ch)
    return ''.join(out)


def q(s):
    return norm(s).strip()


def is_sep(ln):
    t = ln.replace('|', '').strip()
    return bool(t) and set(t) <= set('-: ')


def split_row(ln):
    return [q(c) for c in ln.strip().strip('|').split('|')]


src = open(MD, encoding='utf-8').read()
lines = src.split('\n')
title = lines[0].lstrip('#').strip()

# ---------- 信息表（第一个 ## 之前）----------
head_part = src.split('\n## ')[0]
basic_info = []
for ln in head_part.split('\n'):
    ln = ln.strip()
    if ln.startswith('|') and not is_sep(ln):
        cells = split_row(ln)
        if len(cells) == 2 and cells[0] and cells[0] != '项目':
            basic_info.append(cells)

# ---------- 按 ## 切章节 ----------
secs, cur = {}, None
for ln in lines:
    if ln.startswith('## '):
        cur = ln[3:].strip(); secs[cur] = []
    elif cur is not None:
        secs[cur].append(ln)


def parse_plain(chap):
    out, in_code = [], False
    for raw in secs.get(chap, []):
        s = raw.strip()
        if s.startswith('```'):
            in_code = not in_code; continue
        if not s:
            continue
        if in_code:
            # 板书树形图：保留前导空格
            out.append(norm(raw.rstrip()))
            continue
        m = re.match(r'^\*\*(.+?)\*\*[：:]?(.*)$', s)
        if m:
            label, rest = m.group(1).strip(), m.group(2).strip()
            out.append({"text": q(label), "bold": True})
            if rest:
                out.append(q(rest))
            continue
        if s.startswith('- '):
            # 教学资源类 bullet：去掉标记
            out.append(q(s[2:]))
            continue
        out.append(q(s))
    return out


def parse_board():
    """十一、板书设计：主板书 code 块 + 副板书 bullet（前缀 ·）"""
    out, in_code, zone = [], False, None
    for raw in secs.get('十一、板书设计', []):
        s = raw.strip()
        if s.startswith('```'):
            in_code = not in_code; continue
        if not s:
            continue
        m = re.match(r'^\*\*(.+?)\*\*[：:]?(.*)$', s)
        if m and not in_code:
            zone = m.group(1).strip()
            out.append({"text": q(zone), "bold": True})
            rest = m.group(2).strip()
            if rest:
                out.append(q(rest))
            continue
        if in_code:
            out.append(norm(raw.rstrip()))
            continue
        if s.startswith('- '):
            out.append(('\u00b7 ' if zone and '副板书' in zone else '') + q(s[2:]))
            continue
        out.append(q(s))
    return out


def parse_flow():
    body = secs.get('九、教学流程', [])
    tables, spec, i, n = [], None, 0, len(secs.get('九、教学流程', []))
    while i < n:
        s = body[i].strip()
        if not s:
            i += 1; continue

        def grab_quote(j):
            while j < n:
                t = body[j].strip()
                if t.startswith('>'):
                    return t.lstrip('>').strip(), j
                if t.startswith('|') or t.startswith('**'):
                    return '', j
                j += 1
            return '', j

        m = re.match(r'^\*\*第([一二])学时（(\d+—\d+)分钟）：(.+)\*\*$', s)
        if m:
            spec = {"header": ["时间/环节", "教师活动", "学生活动", "设计意图"],
                    "widths": [2.0, 6.4, 3.4, 3.2], "rows": []}
            spec["rows"].append({"band": q('【第%s学时 %s分钟】%s' % (m.group(1), m.group(2), m.group(3)))})
            if m.group(1) == '二':
                spec["page_break_before"] = True
            tables.append(spec)
            i += 1; continue
        m = re.match(r'^\*\*(第[一二三]模块：.+?（\d+—\d+分钟）)\*\*$', s)
        if m:
            desc, _ = grab_quote(i + 1)
            txt = m.group(1)
            if desc:
                txt += '—— ' + desc.rstrip('。')
            spec["rows"].append({"band": q(txt)})
            i += 1; continue
        m = re.match(r'^\*\*(第[一二一二]次缓冲（\d+—\d+分钟）)\*\*$', s) or \
            re.match(r'^\*\*(第[一二]次缓冲（\d+—\d+分钟）)\*\*$', s)
        if m:
            desc, j = grab_quote(i + 1)
            spec["rows"].append({"merged": q(m.group(1) + '：' + desc)})
            i = j + 1; continue
        m = re.match(r'^\*\*终局复盘（(\d+—\d+分钟)）\*\*$', s)
        if m:
            items, j = [], i + 1
            while j < n:
                t = body[j].strip()
                if t.startswith('- '):
                    items.append(re.sub(r'^(\d+(?:\.\d+)?\s*min)：', r'\1 ', t[2:].strip()))
                elif t.startswith('**') or (t and not t.startswith('-')):
                    break
                j += 1
            spec["rows"].append({"merged": q('终局复盘（%s）：%s。' % (m.group(1), '；'.join(items)))})
            i = j; continue
        if s.startswith('|'):
            if not is_sep(s):
                cells = split_row(s)
                if cells[0] != '时间/环节':
                    spec["rows"].append(cells)
            i += 1; continue
        i += 1
    return tables


def parse_eval():
    spec = {"header": ["评价维度", "评价指标", "评价标准（分值）", "评价主体", "评价方式"],
            "widths": [2.2, 3.4, 5.4, 2.2, 1.8], "rows": []}
    for raw in secs.get('十、评价设计', []):
        s = raw.strip()
        if not s.startswith('|') or is_sep(s):
            continue
        cells = split_row(s)
        if cells[0] == '评价维度':
            continue
        if cells[0] == '合计':
            spec["rows"].append({"cells": ["合计", "", "100分", "", ""],
                                 "merges": [[0, 1], [3, 4]], "total": True})
        else:
            spec["rows"].append(cells)
    return spec


SECTIONS = ['一、学情分析', '二、教学目标', '三、教学方法', '四、学习方法',
            '五、教学重点及解决措施', '六、教学难点及突破措施', '七、教学资源',
            '八、教学思路', '九、教学流程', '十、评价设计', '十一、板书设计', '十二、教学反思']

sections = []
for name in SECTIONS:
    if name == '九、教学流程':
        sections.append({"heading": name, "type": "tables", "content": parse_flow()})
    elif name == '十、评价设计':
        sections.append({"heading": name, "type": "tables", "content": [parse_eval()]})
    elif name == '十一、板书设计':
        sections.append({"heading": name, "type": "text", "content": parse_board()})
    else:
        sections.append({"heading": name, "type": "text", "content": parse_plain(name)})

data = {"title": q(title), "basic_info": basic_info, "sections": sections}
with open(OUT, 'w', encoding='utf-8') as f:
    json.dump(data, f, ensure_ascii=False, indent=1)

# ---------- 自检 ----------
print("=== 自检 ===")
print("title:", data["title"])
print("basic_info: %d 行" % len(basic_info))
allt = json.dumps(data, ensure_ascii=False)
print("引号配对: 「=%d 」=%d   『=%d 』=%d" % (allt.count('\u300c'), allt.count('\u300d'),
                                        allt.count('\u300e'), allt.count('\u300f')))
print("残留 **: %d   残留半角\": %d" % (allt.count('**'), allt.count('\\"')))
for s in sections:
    if s["type"] == "tables":
        for t in s["content"]:
            kinds = ["band" if isinstance(r, dict) and "band" in r
                     else "merged" if isinstance(r, dict) and "merged" in r
                     else "total" if isinstance(r, dict) else "data" for r in t["rows"]]
            print("%s -> %d rows" % (s["heading"], len(t["rows"])))
    else:
        print("%s -> %d items" % (s["heading"], len(s["content"])))
