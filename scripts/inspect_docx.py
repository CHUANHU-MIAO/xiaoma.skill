#!/usr/bin/env python3
"""结构体检：打开一个 .docx，输出可继承的版式信息与结构清单。

用途：
  1) 拿到用户给的模板后，先跑这个，确认样式、章节层级、表格、分节、目录域；
  2) 交付前跑一次成稿，确认章节数和表格数没丢。

用法：
  python3 inspect_docx.py 报告.docx
  python3 inspect_docx.py 报告.docx --json out.json
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter, OrderedDict
from pathlib import Path

try:
    from docx import Document
    from docx.oxml.ns import qn
except ImportError:
    sys.exit("需要 python-docx：pip install python-docx")

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def attr(el, name):
    return next((v for k, v in el.attrib.items() if k.endswith("}" + name)), "")


def iter_block_items(doc):
    """按文档顺序产出段落与表格。"""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def has_toc(doc) -> bool:
    for el in doc.element.body.iter():
        if el.tag == qn("w:instrText") and "TOC" in (el.text or ""):
            return True
        if el.tag == qn("w:fldSimple") and "TOC" in attr(el, "instr"):
            return True
    return False


def toc_field_text(doc) -> str:
    parts = []
    for el in doc.element.body.iter():
        if el.tag == qn("w:instrText") and "TOC" in (el.text or ""):
            parts.append((el.text or "").strip())
    return " | ".join(parts)


def update_fields(doc) -> bool:
    for el in doc.settings.element.iter():
        if el.tag == qn("w:updateFields"):
            return attr(el, "val").lower() in ("true", "1", "on")
    return False


def bookmarks(doc):
    starts, ends = [], []
    for el in doc.element.body.iter():
        if el.tag == qn("w:bookmarkStart"):
            starts.append(attr(el, "id"))
        elif el.tag == qn("w:bookmarkEnd"):
            ends.append(attr(el, "id"))
    return starts, ends


def text_stats(doc):
    cjk = re.compile(r"[\u4e00-\u9fff]")
    total_chars, cjk_chars, para_count, table_count = 0, 0, 0, 0
    for block in iter_block_items(doc):
        if block.__class__.__name__ == "Table":
            table_count += 1
            for row in block.rows:
                for cell in row.cells:
                    t = cell.text
                    total_chars += len(t)
                    cjk_chars += len(cjk.findall(t))
                    para_count += len(cell.paragraphs)
        else:
            t = block.text
            total_chars += len(t)
            cjk_chars += len(cjk.findall(t))
            para_count += 1
    return {
        "段落数": para_count,
        "字符数": total_chars,
        "中文字数": cjk_chars,
        "表格数": table_count,
        # 中文报告一页约 1000~1200 字（含表格），仅作量级判断
        "估算页数_按1100字每页": round(total_chars / 1100, 1),
    }


def section_info(doc):
    out = []
    for i, s in enumerate(doc.sections, 1):
        orient = "横向" if s.page_width and s.page_height and s.page_width > s.page_height else "纵向"
        out.append({
            "序": i,
            "方向": orient,
            "页宽cm": round(s.page_width.cm, 2) if s.page_width else None,
            "页高cm": round(s.page_height.cm, 2) if s.page_height else None,
            "左边距cm": round(s.left_margin.cm, 2) if s.left_margin else None,
            "右边距cm": round(s.right_margin.cm, 2) if s.right_margin else None,
            "页脚继承": s.footer.is_linked_to_previous,
        })
    return out


def heading_tree(doc):
    rows = []
    for block in iter_block_items(doc):
        if block.__class__.__name__ == "Table":
            continue
        name = block.style.name if block.style is not None else ""
        if name.startswith("Heading") or name.startswith("标题"):
            lvl = "".join(ch for ch in name if ch.isdigit()) or "?"
            rows.append({"级别": int(lvl) if lvl.isdigit() else 0, "标题": block.text.strip()})
    return rows


def table_shape(doc):
    out = []
    for i, t in enumerate(doc.tables, 1):
        widths = {len(r.cells) for r in t.rows}
        out.append({
            "序": i,
            "行": len(t.rows),
            "列": max(widths) if widths else 0,
            "列数不一致": len(widths) > 1,
            "首行重复": any(el.tag == qn("w:tblHeader") for el in t.rows[0]._tr.iter()) if t.rows else False,
            "样式": t.style.name if t.style is not None else "",
        })
    return out


def style_usage(doc):
    counter = Counter()
    for block in iter_block_items(doc):
        if block.__class__.__name__ == "Table":
            continue
        counter[block.style.name if block.style is not None else "(无样式)"] += 1
    return dict(counter.most_common())


def core_props(doc):
    cp = doc.core_properties
    return OrderedDict([
        ("标题", cp.title), ("主题", cp.subject), ("作者", cp.author),
        ("最后修改者", cp.last_modified_by), ("创建", str(cp.created)), ("修改", str(cp.modified)),
    ])


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path, help="待体检的 .docx")
    ap.add_argument("--json", type=Path, help="把结果另存为 JSON")
    ap.add_argument("--max-headings", type=int, default=200, help="最多打印多少条标题")
    args = ap.parse_args()

    if not args.file.is_file():
        sys.exit(f"文件不存在：{args.file}")
    if args.file.suffix.lower() != ".docx":
        sys.exit("只支持 .docx；.doc 请先用 Word/LibreOffice 转换")

    doc = Document(args.file)
    starts, ends = bookmarks(doc)
    stats = text_stats(doc)

    result = OrderedDict()
    result["文件"] = str(args.file.resolve())
    result["大小KB"] = round(args.file.stat().st_size / 1024, 1)
    result["文档属性"] = core_props(doc)
    result["统计"] = stats
    result["分节"] = section_info(doc)
    result["目录域"] = has_toc(doc)
    result["目录域指令"] = toc_field_text(doc)
    result["打开时更新域"] = update_fields(doc)
    result["页眉页脚"] = {
        "页眉数": sum(1 for s in doc.sections if s.header.paragraphs),
        "页脚段落数": sum(len(s.footer.paragraphs) for s in doc.sections),
    }
    result["书签"] = {"数量": len(starts), "配对": set(starts) == set(ends), "孤儿": sorted(set(starts) ^ set(ends))[:10]}
    result["内嵌图片数"] = len(doc.inline_shapes)
    result["样式使用"] = style_usage(doc)
    result["标题"] = heading_tree(doc)
    result["表格"] = table_shape(doc)

    if args.json:
        args.json.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    # ---- 人类可读输出 ----
    print(f"\n=== {args.file.name} ===")
    print(f"大小 {result['大小KB']} KB | 分节 {len(result['分节'])} | 表格 {stats['表格数']} | "
          f"段落 {stats['段落数']} | 中文 {stats['中文字数']} 字 | 约 {stats['估算页数_按1100字每页']} 页")
    print(f"目录域：{'有' if result['目录域'] else '无'}  打开时更新域：{'是' if result['打开时更新域'] else '否'}")
    print(f"书签 {result['书签']['数量']} 个，配对 {'正常' if result['书签']['配对'] else '异常 ' + str(result['书签']['孤儿'])}")

    print("\n-- 分节 --")
    for s in result["分节"]:
        print(f"  节{s['序']}: {s['方向']} {s['页宽cm']}×{s['页高cm']}cm 左{s['左边距cm']} 右{s['右边距cm']} "
              f"页脚继承={s['页脚继承']}")

    print("\n-- 段落样式用量（前10）--")
    for name, n in list(result["样式使用"].items())[:10]:
        print(f"  {name}: {n}")

    heads = result["标题"]
    print(f"\n-- 标题结构（共 {len(heads)} 条，仅显示前 {args.max_headings}）--")
    for h in heads[:args.max_headings]:
        print("  " * max(h["级别"] - 1, 0) + f"{'H' + str(h['级别']) if h['级别'] else '·'} {h['标题']}")

    print("\n-- 表格 --")
    for t in result["表格"]:
        flag = " 列数不一致!" if t["列数不一致"] else ""
        print(f"  表{t['序']}: {t['行']}行×{t['列']}列 首行重复={t['首行重复']} 样式={t['样式']}{flag}")

    print("\n-- 文档属性 --")
    for k, v in result["文档属性"].items():
        print(f"  {k}: {v}")

    if args.json:
        print(f"\nJSON 已保存：{args.json}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
