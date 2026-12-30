# -*- coding: utf-8 -*-
"""
verify_docx.py — 教案 DOCX 版式验收（对照 references/docx-style-spec.md）

用法:
    python verify_docx.py <教案.docx> [更多.docx ...]

退出码: 0 = 全部通过；1 = 存在 FAIL

设计说明:
    判据来自 docx-style-spec.md 的「交付前检查清单」，把人工核对项全部程序化。
    表格识别按表头文本自动分类，不依赖固定顺序或数量：
      - 表头首列为「项目」→ 信息表
      - 表头含「评价维度」→ 评价表
      - 表头含「时间/环节」→ 流程表（可有多个，每学时一个）
"""
import sys
import zipfile
from docx import Document
from docx.oxml.ns import qn


def shd(cell):
    tcPr = cell._tc.find(qn("w:tcPr"))
    if tcPr is None:
        return None
    s = tcPr.find(qn("w:shd"))
    return s.get(qn("w:fill")) if s is not None else None


def valign(cell):
    tcPr = cell._tc.find(qn("w:tcPr"))
    if tcPr is None:
        return None
    v = tcPr.find(qn("w:vAlign"))
    return v.get(qn("w:val")) if v is not None else None


def widths(table):
    return [round(c.width.cm, 2) if c.width else None for c in table.columns]


def merged_rows(table):
    """返回 [(行号, 行)]，行内有横向合并"""
    out = []
    for ri, row in enumerate(table.rows):
        if len({id(c._tc) for c in row.cells}) < len(row.cells):
            out.append((ri, row))
    return out


def cell_sizes(table, ri, ci):
    out = []
    for p in table.rows[ri].cells[ci].paragraphs:
        for r in p.runs:
            if r.font.size:
                out.append(round(r.font.size.pt, 1))
    return out


def verify(path):
    d = Document(path)
    ok, bad = [], []

    def chk(cond, name, got=""):
        (ok if cond else bad).append(name)
        print(("  OK   " if cond else "  FAIL ") + name + ((" | " + str(got)) if got != "" else ""))
        return cond

    print("=" * 74)
    print(path.split("/")[-1])
    print("=" * 74)

    # ---------- 页面 ----------
    s = d.sections[0]
    chk(abs(s.page_width.cm - 21.0) < 0.05 and abs(s.page_height.cm - 29.7) < 0.05,
        "纸张 A4 21×29.7cm", "%.2f×%.2f" % (s.page_width.cm, s.page_height.cm))
    chk((round(s.top_margin.cm, 2), round(s.bottom_margin.cm, 2),
         round(s.left_margin.cm, 2), round(s.right_margin.cm, 2)) == (2.54, 2.54, 3.0, 3.0),
        "边距 上2.54/下2.54/左3.00/右3.00", "%.2f/%.2f/%.2f/%.2f" % (
            s.top_margin.cm, s.bottom_margin.cm, s.left_margin.cm, s.right_margin.cm))
    chk(len([p for p in s.header.paragraphs if p.text.strip()]) == 0, "无页眉")

    z = zipfile.ZipFile(path)
    foots = [n for n in z.namelist() if "footer" in n]
    fx = "".join(z.read(n).decode("utf-8", "ignore") for n in foots)
    chk("PAGE" in fx and "NUMPAGES" in fx, "页脚含 PAGE / NUMPAGES 页码域", foots)
    chk("宋体" in fx, "页脚字体宋体")

    # ---------- 样式 ----------
    h1 = d.styles["Heading 1"]
    rpr = h1.element.rPr
    rfonts = rpr.find(qn("w:rFonts")) if rpr is not None else None
    fname = None
    if rfonts is not None:
        fname = rfonts.get(qn("w:eastAsia")) or rfonts.get(qn("w:ascii")) or rfonts.get(qn("w:hAnsi"))
    fname = fname or h1.font.name
    chk(fname == "黑体" and h1.font.size and abs(h1.font.size.pt - 16) < 0.01,
        "Heading 1 黑体 16pt", "%s %s" % (fname, h1.font.size.pt if h1.font.size else None))
    c = h1.element.rPr.find(qn("w:color")) if h1.element.rPr is not None else None
    chk(c is not None and c.get(qn("w:val")) == "000000" and c.get(qn("w:themeColor")) is None,
        "Heading 1 纯黑且无 themeColor（防主题蓝）", c.get(qn("w:val")) if c is not None else None)

    # ---------- 章节 ----------
    heads = [p.text.strip() for p in d.paragraphs if p.style.name == "Heading 1"]
    expect = ["一、", "二、", "三、", "四、", "五、", "六、", "七、", "八、", "九、", "十、", "十一、", "十二、"]
    chk(len(heads) == 12, "12 个章节", len(heads))
    chk(all(heads[i].startswith(expect[i]) for i in range(min(len(heads), 12))),
        "章节编号 一～十二 连续", heads[:3] + ["..."] + heads[-1:])

    # ---------- 表格分类 ----------
    # 信息表无表头行（9 行全是数据），按「2 列 + 列宽 [4.0, 11.0]」识别
    info_t, flow_ts, eval_t = None, [], None
    for t in d.tables:
        head_all = " ".join(cc.text for cc in t.rows[0].cells)
        w = widths(t)
        if "评价维度" in head_all:
            eval_t = t
        elif len(t.columns) == 2 and w == [4.0, 11.0]:
            info_t = t
        elif "时间" in head_all or "环节" in head_all:
            flow_ts.append(t)
    chk(info_t is not None, "存在信息表")
    chk(len(flow_ts) >= 1, "存在流程表", "%d 个" % len(flow_ts))
    chk(eval_t is not None, "存在评价表")

    # ---------- 信息表 ----------
    if info_t is not None:
        chk(len(info_t.rows) == 9, "信息表 9 行", len(info_t.rows))
        chk(widths(info_t) == [4.0, 11.0], "信息表列宽 [4.0, 11.0]", widths(info_t))
        chk(shd(info_t.rows[0].cells[0]) == "F2F2F2", "信息表标签列底纹 F2F2F2",
            shd(info_t.rows[0].cells[0]))
        chk(valign(info_t.rows[0].cells[0]) == "center", "信息表标签列垂直居中")
        rs = info_t.rows[0].cells[0].paragraphs[0].runs
        chk(bool(rs) and rs[0].font.name == "黑体" and abs(rs[0].font.size.pt - 10.5) < 0.01,
            "信息表标签列 黑体 10.5pt",
            "%s %s" % (rs[0].font.name if rs else None, rs[0].font.size.pt if rs else None))
        allsz = []
        for ri, r in enumerate(info_t.rows):
            for ci in range(len(r.cells)):
                allsz += cell_sizes(info_t, ri, ci)
        chk(all(abs(x - 10.5) < 0.01 for x in allsz), "信息表整表 10.5pt", sorted(set(allsz)))

    # ---------- 流程表 ----------
    for i, t in enumerate(flow_ts, 1):
        tag = "流程表%d" % i
        chk(widths(t) == [2.0, 6.4, 3.4, 3.2], tag + " 列宽 [2.0,6.4,3.4,3.2]", widths(t))
        chk(abs(sum(widths(t)) - 15.0) < 0.02, tag + " 列宽合计 15.0cm", sum(widths(t)))
        lay = t._tbl.tblPr.find(qn("w:tblLayout"))
        chk(lay is not None and lay.get(qn("w:type")) == "fixed", tag + " 固定列宽布局")
        chk(shd(t.rows[0].cells[0]) == "D9D9D9", tag + " 表头底纹 D9D9D9")
        trPr = t.rows[0]._tr.find(qn("w:trPr"))
        chk(trPr is not None and trPr.find(qn("w:tblHeader")) is not None, tag + " 表头跨页重复")
        bands = merged_rows(t)
        seg = [r for _, r in bands
               if "模块：" in r.cells[0].text or r.cells[0].text.strip().startswith("【")]
        chk(len(seg) == 4, tag + " 分段带 4 个（学时1 + 模块3）", len(seg))
        chk(all(shd(r.cells[0]) == "EDEDED" for r in seg),
            tag + " 分段带底纹 EDEDED")
        # 缓冲（2）与终局复盘（1）可写成 merged 行，也可写成数据行，故总数 4~7 均合法
        chk(4 <= len(bands) <= 7,
            tag + " 合并行数合法（4=仅分段带 / 6=+2缓冲 / 7=+2缓冲+终局）", len(bands))
        tail = [r for _, r in bands if r not in seg]
        chk(all(shd(r.cells[0]) != "EDEDED" for r in tail),
            tag + " 缓冲/终局行无底纹（按数据行样式）", len(tail))
        hdr = cell_sizes(t, 0, 0)
        chk(bool(hdr) and all(abs(x - 12) < 0.01 for x in hdr), tag + " 表头 12pt", hdr)
        chk(all(v == "center" for v in [valign(t.rows[0].cells[j]) for j in range(len(t.columns))]),
            tag + " 表头行垂直居中")

    # ---------- 评价表 ----------
    if eval_t is not None:
        chk(widths(eval_t) == [2.2, 3.4, 5.4, 2.2, 1.8], "评价表列宽", widths(eval_t))
        chk(abs(sum(widths(eval_t)) - 15.0) < 0.02, "评价表列宽合计 15.0cm", sum(widths(eval_t)))
        chk(len(eval_t.rows) == 7, "评价表 7 行（表头+5项+合计）", len(eval_t.rows))
        last = eval_t.rows[-1]
        chk(last.cells[0].text.strip() == "合计", "合计行文案", last.cells[0].text.strip())
        chk(shd(last.cells[0]) == "E7E7E7", "合计行底纹 E7E7E7", shd(last.cells[0]))
        chk(len({id(cc._tc) for cc in last.cells}) < len(last.cells), "合计行有横向合并")

    # ---------- 正文与表格字号 ----------
    body_sizes = set()
    for p in d.paragraphs:
        if p.style.name in ("Heading 1", "Title") or not p.text.strip():
            continue
        for r in p.runs:
            if r.font.size:
                body_sizes.add(round(r.font.size.pt, 1))
    chk(all(abs(x - 12) < 0.01 or abs(x - 10.5) < 0.01 or abs(x - 18) < 0.01 for x in body_sizes),
        "正文仅 12pt / 板书 10.5pt / 大标题 18pt", sorted(body_sizes))

    tbl_sizes = set()
    for t in flow_ts:
        for ri in (2, 3):
            if ri < len(t.rows):
                tbl_sizes |= set(cell_sizes(t, ri, 1))
    chk(all(abs(x - 12) < 0.01 for x in tbl_sizes), "流程表数据行 12pt（小四）", sorted(tbl_sizes))

    # ---------- 合并格残留空段落 ----------
    left = 0
    for t in d.tables:
        for ri, row in merged_rows(t):
            seen = set()
            for cc in row.cells:
                if id(cc._tc) in seen:
                    continue
                seen.add(id(cc._tc))
                if len(cc.paragraphs) > 1:
                    left += 1
                    print("        残留空段落: r%d %r npar=%d" % (ri, cc.text[:18], len(cc.paragraphs)))
    chk(left == 0, "合并单元格无多余空段落（合并会吞段落，须逐格复查）", left)

    print("\n通过 %d 项，失败 %d 项" % (len(ok), len(bad)))
    if bad:
        print("失败项：")
        for b in bad:
            print("  -", b)
    return len(bad)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(2)
    total = 0
    for p in sys.argv[1:]:
        total += verify(p)
        print()
    sys.exit(1 if total else 0)
