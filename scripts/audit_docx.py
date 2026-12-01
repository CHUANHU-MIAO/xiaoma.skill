#!/usr/bin/env python3
"""交付前审计：把可研报告最容易出错的地方一次性扫出来。

检查项：
  1. 过期/禁用表述（默认含 十四五、第十四个五年，可追加）
  2. 占位符（×××、XXX、TODO、待填、待补充）
  3. 表格空单元格
  4. 表格首行缩进（表格内文字不应首行缩进）
  5. 标题编号断档（1.1 → 1.3）
  6. 目录域存在性、打开时更新域
  7. 书签配对（删除段落易留孤儿书签）
  8. 表格是否缺表题
  9. 表号重号/断号
 10. 括号全角半角混用
 11. 指定指标的值一致性（--check "总投资=950.33"，防旧值残留）

用法：
  python3 audit_docx.py 报告.docx
  python3 audit_docx.py 报告.docx --forbid 十四五 --check "总投资=950.33" --check "总建筑面积=2137.45"
  python3 audit_docx.py 报告.docx --strict        # 警告也判失败

退出码：0 通过（或仅警告）；1 有错误；2 参数/文件问题。
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.oxml.ns import qn
except ImportError:
    sys.exit("需要 python-docx：pip install python-docx")

DEFAULT_FORBID = [
    "十四五",
    "第十四个五年",
    "全面建成小康社会",
    "随着经济社会的不断发展",
    "越来越多",
]

PLACEHOLDERS = ["×××", "××", "XXX", "xxx", "TODO", "待填", "待补充", "待定项"]

NUM_RE = re.compile(r"\d[\d,]*(?:\.\d+)?")


class Report:
    def __init__(self):
        self.errors = []
        self.warnings = []

    def err(self, check, msg):
        self.errors.append((check, msg))

    def warn(self, check, msg):
        self.warnings.append((check, msg))


def attr(el, name):
    return next((v for k, v in el.attrib.items() if k.endswith("}" + name)), "")


def body_items(doc):
    """按顺序返回 ('p', Paragraph) / ('t', Table)。"""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield "p", Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield "t", Table(child, doc)


def full_paragraphs(doc):
    """正文段落 + 表格单元格段落 + 页眉页脚，统一成 (位置描述, 文本)。"""
    for i, (kind, block) in enumerate(body_items(doc), 1):
        if kind == "p":
            yield f"正文段{i}", block.text
        else:
            for ri, row in enumerate(block.rows, 1):
                seen = set()
                for cell in row.cells:
                    if id(cell._tc) in seen:
                        continue
                    seen.add(id(cell._tc))
                    for p in cell.paragraphs:
                        yield f"表格{block._index if hasattr(block, '_index') else ''}-第{ri}行", p.text
    for si, s in enumerate(doc.sections, 1):
        for p in s.header.paragraphs:
            yield f"页眉{si}", p.text
        for p in s.footer.paragraphs:
            yield f"页脚{si}", p.text


def check_forbid(doc, terms, rep):
    hits = 0
    for loc, text in full_paragraphs(doc):
        if not text:
            continue
        for t in terms:
            if t and t in text:
                hits += 1
                if hits <= 30:
                    idx = text.find(t)
                    rep.err("禁用表述", f"{loc}：出现「{t}」→ …{text[max(0, idx - 15):idx + 25]}…")
    if hits > 30:
        rep.err("禁用表述", f"共 {hits} 处，仅列出前 30 处")


def check_placeholder(doc, rep):
    hits = 0
    ordered = sorted(PLACEHOLDERS, key=len, reverse=True)
    for loc, text in full_paragraphs(doc):
        if not text:
            continue
        rest = text
        for t in ordered:
            if t in rest:
                rest = rest.replace(t, "")
                hits += 1
                if hits <= 20:
                    rep.err("占位符", f"{loc}：还有「{t}」→ {text.strip()[:50]}")
    if hits > 20:
        rep.err("占位符", f"共 {hits} 处，仅列出前 20 处")


def check_tables(doc, rep):
    for ti, t in enumerate(doc.tables, 1):
        empty = 0
        for ri, row in enumerate(t.rows, 1):
            for ci, cell in enumerate(row.cells, 1):
                if not cell.text.strip():
                    empty += 1
        if empty:
            rep.warn("空单元格", f"表{ti}：{empty} 个空单元格（{len(t.rows)}行×{len(t.columns)}列）")

        indented = []
        for ri, row in enumerate(t.rows, 1):
            for cell in row.cells:
                for p in cell.paragraphs:
                    fli = p.paragraph_format.first_line_indent
                    if fli is not None and abs(fli.pt) > 0.5:
                        indented.append(ri)
                        break
        if indented:
            rep.warn("表格缩进", f"表{ti}：第 {sorted(set(indented))[:8]} 行单元格文字有首行缩进")

        if len(t.columns) > 1:
            widths = {len(r.cells) for r in t.rows}
            if len(widths) > 1:
                rep.warn("列数不一致", f"表{ti}：同行各行列数不同 {sorted(widths)}")


def check_headings(doc, rep):
    nums = []
    for _, block in body_items(doc):
        if block.__class__.__name__ == "Table":
            continue
        style = block.style.name if block.style is not None else ""
        if not (style.startswith("Heading") or style.startswith("标题")):
            continue
        m = re.match(r"^(\d+(?:\.\d+)*)[\s、.]", block.text.strip())
        if m:
            nums.append(tuple(int(x) for x in m.group(1).split(".")))

    prev = {}
    for num in nums:
        parent, last = num[:-1], num[-1]
        if parent in prev and last != prev[parent] + 1:
            rep.warn("标题编号", f"编号断档或重复：{'.'.join(map(str, num))}（上一同父级为 {prev[parent]}）")
        prev[parent] = last
        for k in [k for k in prev if len(k) > len(parent)]:
            del prev[k]
    return nums


def check_toc(doc, rep):
    has = False
    for el in doc.element.body.iter():
        if el.tag == qn("w:instrText") and "TOC" in (el.text or ""):
            has = True
            break
        if el.tag == qn("w:fldSimple") and "TOC" in attr(el, "instr"):
            has = True
            break
    if not has:
        rep.warn("目录", "未找到 TOC 域（手工目录也可以，但要确认页码与正文一致）")

    upd = False
    for el in doc.settings.element.iter():
        if el.tag == qn("w:updateFields"):
            upd = attr(el, "val").lower() in ("true", "1", "on")
    if has and not upd:
        rep.warn("目录", "有 TOC 域但未设置 updateFields，交付时要提示用户 F9 刷新页码")


def check_bookmarks(doc, rep):
    starts, ends = [], []
    for el in doc.element.body.iter():
        if el.tag == qn("w:bookmarkStart"):
            starts.append(attr(el, "id"))
        elif el.tag == qn("w:bookmarkEnd"):
            ends.append(attr(el, "id"))
    orphan = set(starts) ^ set(ends)
    if orphan:
        rep.err("书签", f"书签不配对，孤儿 id {sorted(orphan)[:10]}（共 {len(orphan)} 个）")


def check_table_caption(doc, rep):
    items = list(body_items(doc))
    prev_texts = []
    for kind, block in items:
        if kind == "t":
            caption = next((t for t in reversed(prev_texts) if t.strip()), "")
            if not re.match(r"^(续)?表\s*[\d一二三四五六七八九十]", caption.strip()):
                rep.warn("表题", f"表（{len(block.rows)}行）上方未找到「表 X-X」形式表题，上一段为：{caption.strip()[:30]}")
            prev_texts = []
        else:
            prev_texts.append(block.text)


def check_table_numbers(doc, rep):
    nums = []
    for _, block in body_items(doc):
        if block.__class__.__name__ == "Table":
            continue
        t = block.text.strip()
        m = re.match(r"^表\s*(\d+)-(\d+)", t)
        if m:
            nums.append((int(m.group(1)), int(m.group(2))))
    seen = {}
    for ch, no in nums:
        key = (ch, no)
        seen[key] = seen.get(key, 0) + 1
    dup = [k for k, v in seen.items() if v > 1]
    if dup:
        rep.warn("表号", f"重号：表 {dup[:5]}")

    by_ch = {}
    for ch, no in nums:
        by_ch.setdefault(ch, []).append(no)
    for ch, seq in by_ch.items():
        expect = 1
        for no in seq:
            if no != expect:
                rep.warn("表号", f"第{ch}章表号不连续：期望 表{ch}-{expect}，实际 表{ch}-{no}")
                expect = no
            expect += 1


def check_brackets(doc, rep):
    hits = 0
    for loc, text in full_paragraphs(doc):
        if "（" in text and "(" in text:
            hits += 1
            if hits <= 10:
                rep.warn("括号", f"{loc}：全角「（」与半角「(」混用 → {text.strip()[:40]}")
    if hits > 10:
        rep.warn("括号", f"共 {hits} 段全半角括号混用，仅列前 10 段")


def check_values(doc, checks, rep):
    """--check 关键词=数值：抓关键词后第一个数字，与期望值比较。"""
    for raw in checks:
        if "=" not in raw:
            rep.err("参数", f"--check 格式应为 关键词=数值，收到：{raw}")
            continue
        key, val = raw.rsplit("=", 1)
        key = key.strip()
        try:
            expect = float(val.strip().replace(",", ""))
        except ValueError:
            rep.err("参数", f"--check 数值无法解析：{raw}")
            continue

        found = []
        pat = re.compile(re.escape(key))
        for loc, text in full_paragraphs(doc):
            for m in pat.finditer(text or ""):
                tail = text[m.end():m.end() + 30]
                nm = NUM_RE.search(tail)
                if not nm:
                    continue
                got = float(nm.group(0).replace(",", ""))
                unit = tail[nm.end():nm.end() + 3].strip()
                found.append((loc, got, unit))

        if not found:
            rep.warn("数值一致性", f"「{key}」全文未找到，无法核对 {expect}")
            continue

        bad = [(loc, got, unit) for loc, got, unit in found if abs(got - expect) > 0.005]
        if bad:
            for loc, got, unit in bad[:8]:
                rep.err("数值一致性", f"「{key}」出现 {got}{unit}，期望 {expect}（{loc}）")
            if len(bad) > 8:
                rep.err("数值一致性", f"「{key}」共 {len(bad)} 处与期望值不符，仅列前 8 处")
        else:
            print(f"  ✓ {key} = {expect}（{len(found)} 处一致）")


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path)
    ap.add_argument("--forbid", action="append", default=[], help="追加禁用表述，可重复")
    ap.add_argument("--no-default-forbid", action="store_true", help="不使用内置禁用表述")
    ap.add_argument("--check", action="append", default=[], help='数值一致性检查，如 "总投资=950.33"，可重复')
    ap.add_argument("--strict", action="store_true", help="警告也视为失败")
    ap.add_argument("--skip", action="append", default=[],
                    help="跳过某项检查：forbid/placeholder/table/heading/toc/bookmark/caption/tablenum/bracket/value")
    args = ap.parse_args()

    if not args.file.is_file():
        sys.exit(f"文件不存在：{args.file}")
    if args.file.suffix.lower() != ".docx":
        sys.exit("只支持 .docx")

    doc = Document(args.file)
    rep = Report()
    skip = set(args.skip)

    print(f"\n审计：{args.file.name}\n" + "-" * 60)

    if "forbid" not in skip:
        terms = ([] if args.no_default_forbid else DEFAULT_FORBID) + args.forbid
        check_forbid(doc, terms, rep)
    if "placeholder" not in skip:
        check_placeholder(doc, rep)
    if "table" not in skip:
        check_tables(doc, rep)
    if "heading" not in skip:
        check_headings(doc, rep)
    if "toc" not in skip:
        check_toc(doc, rep)
    if "bookmark" not in skip:
        check_bookmarks(doc, rep)
    if "caption" not in skip:
        check_table_caption(doc, rep)
    if "tablenum" not in skip:
        check_table_numbers(doc, rep)
    if "bracket" not in skip:
        check_brackets(doc, rep)
    if "value" not in skip and args.check:
        check_values(doc, args.check, rep)

    if rep.errors:
        print(f"\n✗ 错误 {len(rep.errors)} 项：")
        for check, msg in rep.errors:
            print(f"  [{check}] {msg}")
    if rep.warnings:
        print(f"\n! 警告 {len(rep.warnings)} 项：")
        for check, msg in rep.warnings:
            print(f"  [{check}] {msg}")
    if not rep.errors and not rep.warnings:
        print("\n✓ 全部检查通过")

    print("-" * 60)
    print(f"结论：{'不通过' if rep.errors or (args.strict and rep.warnings) else '通过'}"
          f"（错误 {len(rep.errors)}，警告 {len(rep.warnings)}）")
    return 1 if (rep.errors or (args.strict and rep.warnings)) else 0


if __name__ == "__main__":
    raise SystemExit(main())
