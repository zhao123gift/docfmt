# -*- coding: utf-8 -*-
"""
docfmt —— 论文/报告格式检查与一键修正

用法：
    python docfmt.py check  论文.docx                 # 只检查，列出问题
    python docfmt.py fix    论文.docx --preset 毕业论文  # 按预设修正并另存
    python docfmt.py presets                          # 查看内置预设

设计取舍：
  * 不做「把内容套进任意学校模板」——那是不可靠的自动排版，改坏了没法解释。
  * 做「按可参数化的规范检查 + 修正」：页边距、正文字体字号、行距、首行缩进、
    标题层级、页码。这些能逐条说清「哪里不对、应该是什么」。
  * 所有检查项都有明确判据，报告里给出「当前值 / 期望值 / 位置」。
"""
import argparse
import json
import re
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Pt, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml.ns import qn
except ImportError:
    sys.exit("缺少 python-docx：pip install python-docx")

HERE = Path(__file__).resolve().parent

# Windows 控制台默认 GBK，中文输出会乱码
for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding="utf-8")
    except Exception:
        pass

ALIGN_NAME = {
    WD_ALIGN_PARAGRAPH.LEFT: "左对齐",
    WD_ALIGN_PARAGRAPH.CENTER: "居中",
    WD_ALIGN_PARAGRAPH.RIGHT: "右对齐",
    WD_ALIGN_PARAGRAPH.JUSTIFY: "两端对齐",
    None: "继承样式",
}
ALIGN_VALUE = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

# 标题识别：先看样式名，再看文本特征
H1_PAT = re.compile(r"^(第[一二三四五六七八九十百]+[章节]|[一二三四五六七八九十]+、)\s*\S")
H2_PAT = re.compile(r"^(\d+\.\d+(?!\.)\s*\S|[（(][一二三四五六七八九十]+[)）]\s*\S)")
H3_PAT = re.compile(r"^(\d+\.\d+\.\d+\s*\S|\d+[)）]\s*\S|\d+\.\s*[\u4e00-\u9fa5])")
# 封面：字段行与封面标题，不能按正文规范要求
COVER_FIELD_PAT = re.compile(r"^(学\s*院|姓\s*名|学\s*号|专\s*业|班\s*级|专业班级|学\s*期|任课教师|指导教师|课程名称|题\s*目)\s*[:：]")
COVER_TITLE_PAT = re.compile(r"(封面|作业封面|论文题目)")


def load_presets():
    p = HERE / "presets.json"
    if not p.exists():
        p = Path.cwd() / "presets.json"
    return json.loads(p.read_text(encoding="utf-8-sig"))


def east_asia_font(run):
    rPr = run._element.find(qn("w:rPr"))
    if rPr is None:
        return None
    rf = rPr.find(qn("w:rFonts"))
    return None if rf is None else rf.get(qn("w:eastAsia"))


def line_spacing_value(par):
    pf = par.paragraph_format
    rule = pf.line_spacing_rule
    ls = pf.line_spacing
    if ls is None:
        return None, rule
    if hasattr(ls, "pt"):
        return ls.pt, rule
    return ls, rule


def classify(par, preset):
    """把段落分成 h1 / h2 / h3 / body / skip。"""
    text = par.text.strip()
    if not text:
        return "skip", text
    try:
        style = (par.style.name if par.style is not None else "") or ""
    except (AttributeError, KeyError):
        style = ""
    style = style.lower()
    # 封面：字段行与封面标题不套正文规范（否则会把「学院：xx」要求成 12pt 两端对齐）
    if COVER_FIELD_PAT.match(par.text.strip()) or COVER_TITLE_PAT.search(text):
        return "cover", text
    # 副标题（—— 开头）也归封面区：各校规范不同，要求成正文规范只会误报
    if text.startswith("——") or text.startswith("—") or text.startswith("--"):
        return "cover", text
    # 样式名最可信
    for lvl in ("h1", "h2", "h3"):
        if lvl in style.replace("heading", "h").replace(" ", ""):
            return lvl, text
    if "title" in style:
        return "h1", text
    # 文本特征
    if H1_PAT.match(text) and len(text) < 40:
        return "h1", text
    if H3_PAT.match(text) and len(text) < 40:
        return "h3", text
    if H2_PAT.match(text) and len(text) < 40:
        return "h2", text
    # 文章大标题：字号明显大于正文且居中（《xx》观后感这种，没有 一、/第X章 特征）
    runs = [r for r in par.runs if r.text.strip()]
    if runs:
        sz = runs[0].font.size.pt if runs[0].font.size else None
        if sz and sz >= 14 and par.alignment == WD_ALIGN_PARAGRAPH.CENTER and len(text) < 40:
            return "title", text
    return "body", text


def check(doc, preset):
    issues = []

    def add(level, where, prop, cur, want):
        issues.append({"level": level, "where": where, "prop": prop, "current": cur, "want": want})

    # 1) 页面设置
    sec = doc.sections[0]
    pg = preset["page"]
    for key, attr, label in (
        ("top", "top_margin", "上边距"),
        ("bottom", "bottom_margin", "下边距"),
        ("left", "left_margin", "左边距"),
        ("right", "right_margin", "右边距"),
    ):
        cur = getattr(sec, attr).cm
        if abs(cur - pg[key]) > 0.02:
            add("warn", "页面设置", label, f"{cur:.2f} cm", f"{pg[key]:.2f} cm")

    # 2) 段落
    counts = {"h1": 0, "h2": 0, "h3": 0, "body": 0, "cover": 0, "title": 0}
    for idx, par in enumerate(doc.paragraphs, 1):
        kind, text = classify(par, preset)
        if kind == 'skip':
            continue
        counts[kind] = counts.get(kind, 0) + 1
        if kind in ('cover', 'title'):
            continue
        spec = preset[kind]
        where = f"第{idx}段「{text[:18]}」"
        runs = [r for r in par.runs if r.text.strip()]
        if not runs:
            continue
        r0 = runs[0]

        size = r0.font.size.pt if r0.font.size else None
        if size is None or abs(size - spec["size"]) > 0.01:
            add("warn", where, "字号", f"{size}pt" if size else "未设置", f"{spec['size']}pt")

        ea = east_asia_font(r0)
        if spec.get("eastAsia") and ea != spec["eastAsia"]:
            add("warn", where, "中文字体", ea or "未设置", spec["eastAsia"])

        if spec.get("bold") is not None:
            bold = bool(r0.font.bold)
            if bold != spec["bold"]:
                add("warn", where, "加粗", "是" if bold else "否", "是" if spec["bold"] else "否")

        want_align = ALIGN_VALUE.get(spec.get("align"))
        if want_align is not None and par.alignment != want_align:
            add("warn", where, "对齐", ALIGN_NAME.get(par.alignment, "?"), ALIGN_NAME[want_align])

        # 行距（正文严格要求，标题放宽）
        if kind == "body" and spec.get("lineSpacing"):
            cur_ls, rule = line_spacing_value(par)
            fixed_rules = (WD_LINE_SPACING.EXACTLY, WD_LINE_SPACING.AT_LEAST)
            mode = spec.get("lineSpacingMode", "multiple")
            want_desc = f"固定 {spec['lineSpacing']}pt" if mode == "exact" else f"{spec['lineSpacing']} 倍"
            if cur_ls is None:
                add("info", where, "行距", "未设置（继承）", want_desc)
            elif mode == "exact":
                if rule not in fixed_rules or abs(float(cur_ls) - spec["lineSpacing"]) > 0.5:
                    cur_desc = f"固定 {float(cur_ls):.1f}pt" if rule in fixed_rules else f"{float(cur_ls):.2f} 倍"
                    add("warn", where, "行距", cur_desc, want_desc)
            elif rule in fixed_rules:
                add("warn", where, "行距", f"固定 {float(cur_ls):.1f}pt", want_desc)
            elif abs(float(cur_ls) - spec["lineSpacing"]) > 0.01:
                add("warn", where, "行距", f"{float(cur_ls):.2f} 倍", want_desc)

        # 首行缩进：中文正文章节忽略
        if kind == "body" and spec.get("firstLineIndentChars"):
            ind = par.paragraph_format.first_line_indent
            want_pt = spec["size"] * spec["firstLineIndentChars"]
            if ind is None:
                add("info", where, "首行缩进", "未设置", f"{spec['firstLineIndentChars']} 字符")
            else:
                cur_pt = ind.pt if hasattr(ind, "pt") else ind
                if abs(cur_pt - want_pt) > 1.0:
                    add("warn", where, "首行缩进", f"{cur_pt:.1f}pt", f"{want_pt:.1f}pt（{spec['firstLineIndentChars']}字符）")

    # 3) 页码
    footer = sec.footer
    has_field = any("PAGE" in (r.text or "") for p in footer.paragraphs for r in p.runs)
    xml_field = b"PAGE" in footer._element.xml.encode() if hasattr(footer._element.xml, "encode") else False
    if not (has_field or "PAGE" in footer._element.xml):
        add("warn", "页脚", "页码域", "未发现", "应插入页码")

    return issues, counts


def apply_fix(doc, preset):
    sec = doc.sections[0]
    pg = preset["page"]
    sec.top_margin = Cm(pg["top"])
    sec.bottom_margin = Cm(pg["bottom"])
    sec.left_margin = Cm(pg["left"])
    sec.right_margin = Cm(pg["right"])
    if pg.get("header"):
        sec.header_distance = Cm(pg["header"])
    if pg.get("footer"):
        sec.footer_distance = Cm(pg["footer"])

    fixed = 0
    for par in doc.paragraphs:
        kind, text = classify(par, preset)
        if kind in ('skip', 'cover', 'title'):
            continue
        spec = preset[kind]
        runs = [r for r in par.runs if r.text.strip()]
        if not runs:
            continue
        for r in runs:
            r.font.size = Pt(spec["size"])
            r.font.name = spec.get("ascii", "Times New Roman")
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), spec.get("eastAsia", "宋体"))
            if spec.get("bold") is not None:
                r.font.bold = spec["bold"]
        if spec.get("align"):
            par.alignment = ALIGN_VALUE[spec["align"]]
        pf = par.paragraph_format
        if kind == "body" and spec.get("lineSpacing"):
            if spec.get("lineSpacingMode", "multiple") == "exact":
                pf.line_spacing = Pt(spec["lineSpacing"])
                pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            else:
                pf.line_spacing = spec["lineSpacing"]
        if kind == "body" and spec.get("firstLineIndentChars"):
            pf.first_line_indent = Pt(spec["size"] * spec["firstLineIndentChars"])
        if spec.get("spaceBefore") is not None:
            pf.space_before = Pt(spec["spaceBefore"])
        if spec.get("spaceAfter") is not None:
            pf.space_after = Pt(spec["spaceAfter"])
        fixed += 1
    return fixed


def add_page_number(doc, preset):
    """在页脚插入居中的页码域（如果还没有）。"""
    spec = preset.get("pageNumber")
    if not spec:
        return False
    sec = doc.sections[0]
    footer = sec.footer
    if "PAGE" in footer._element.xml:
        return False
    par = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    par.alignment = ALIGN_VALUE.get(spec.get("align", "center"))
    run = par.add_run()
    run.font.size = Pt(spec.get("size", 10.5))
    fld = run._element.makeelement(qn("w:fldSimple"), {qn("w:instr"): "PAGE"})
    r = run._element.makeelement(qn("w:r"), {})
    t = run._element.makeelement(qn("w:t"), {})
    t.text = "1"
    r.append(t)
    fld.append(r)
    par._p.append(fld)
    return True


def fix_page_number(doc, preset):
    return add_page_number(doc, preset)


def fix_tables(doc, preset):
    """表格单元格内的文字按正文规范统一（字号 / 中文 / 西文字体）。"""
    spec = preset["body"]
    changed = 0
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for par in cell.paragraphs:
                    if not par.text.strip():
                        continue
                    # 空 run 也要设：Word 里空 run 一样带格式标记，不设会显示成原字号
                    for r in par.runs:
                        r.font.size = Pt(spec["size"])
                        r.font.name = spec.get("ascii", "Times New Roman")
                        r._element.get_or_add_rPr().get_or_add_rFonts().set(
                            qn("w:eastAsia"), spec.get("eastAsia", "宋体")
                        )
                    changed += 1
    return changed


def check_tables(doc, preset):
    """只汇总报告，不逐条刷屏——表格里几十个单元格逐条列出来没人看。"""
    spec = preset["body"]
    total = 0
    bad_size = 0
    bad_font = 0
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for par in cell.paragraphs:
                    if not par.text.strip():
                        continue
                    total += 1
                    runs = [r for r in par.runs if r.text.strip()]
                    if not runs:
                        continue
                    r0 = runs[0]
                    sz = r0.font.size.pt if r0.font.size else None
                    if sz is None or abs(sz - spec["size"]) > 0.01:
                        bad_size += 1
                    ea = east_asia_font(r0)
                    if spec.get("eastAsia") and ea != spec["eastAsia"]:
                        bad_font += 1
    issues = []
    if total and bad_size:
        issues.append({"level": "warn", "where": f"表格（共 {total} 个文本段落）", "prop": "字号",
                       "current": f"{bad_size} 处不符合", "want": f"全部 {spec['size']}pt"})
    if total and bad_font:
        issues.append({"level": "warn", "where": f"表格（共 {total} 个文本段落）", "prop": "中文字体",
                       "current": f"{bad_font} 处不符合", "want": f"全部 {spec.get('eastAsia')}"})
    return issues, total


def fix_images(doc, preset):
    """图片只做两件事：超出版心的缩到版心内、所在段落居中。不放大、不改环绕方式。"""
    sec = doc.sections[0]
    content_w = sec.page_width - sec.left_margin - sec.right_margin
    changed = 0
    for shape in doc.inline_shapes:
        if not shape.width:
            continue
        if shape.width > content_w:
            ratio = content_w / shape.width
            new_w = int(content_w * 0.95)          # 留 5% 余量，避免贴着页边
            shape.width = new_w
            if shape.height:
                shape.height = int(shape.height * ratio * 0.95)
            changed += 1
    # 含图的段落居中
    for par in doc.paragraphs:
        if par._p.findall(".//" + qn("w:drawing")) or par._p.findall(".//" + qn("w:pict")):
            if par.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                par.alignment = WD_ALIGN_PARAGRAPH.CENTER
                changed += 1
    return changed


def check_images(doc, preset):
    sec = doc.sections[0]
    content_w = sec.page_width - sec.left_margin - sec.right_margin
    issues = []
    over = 0
    not_centered = 0
    total = len(doc.inline_shapes)
    for shape in doc.inline_shapes:
        if shape.width and shape.width > content_w:
            over += 1
    for par in doc.paragraphs:
        if par._p.findall(".//" + qn("w:drawing")) and par.alignment != WD_ALIGN_PARAGRAPH.CENTER:
            not_centered += 1
    if over:
        issues.append({"level": "warn", "where": f"图片（共 {total} 张）", "prop": "宽度",
                       "current": f"{over} 张超出版心", "want": f"不超过 {content_w.cm:.2f} cm"})
    if not_centered:
        issues.append({"level": "info", "where": f"图片（共 {total} 张）", "prop": "对齐",
                       "current": f"{not_centered} 张未居中", "want": "所在段落居中"})
    return issues, total


def main():
    ap = argparse.ArgumentParser(prog="docfmt", description="论文格式检查与一键修正")
    sub = ap.add_subparsers(dest="cmd")

    c = sub.add_parser("check", help="只检查，不改文件")
    c.add_argument("file")
    c.add_argument("--preset", default="毕业论文")
    c.add_argument("--json", action="store_true", help="输出 JSON")
    c.add_argument("--tables", action="store_true", help="同时检查表格内文字")
    c.add_argument("--images", action="store_true", help="同时检查图片宽度与居中")

    f = sub.add_parser("fix", help="按预设修正并另存")
    f.add_argument("file")
    f.add_argument("--preset", default="毕业论文")
    f.add_argument("-o", "--out", help="输出路径，默认 <原名>-已修正.docx")
    f.add_argument("--page-number", action="store_true", help="顺带补页脚页码")
    f.add_argument("--tables", action="store_true", help="同时统一表格内文字格式")
    f.add_argument("--images", action="store_true", help="同时把超宽图片缩进版心并居中")

    sub.add_parser("presets", help="列出内置预设")

    args = ap.parse_args()
    presets = load_presets()

    if args.cmd == "presets":
        for name, p in presets.items():
            print(f"\n【{name}】")
            print(f"  正文 {p['body']['size']}pt {p['body']['eastAsia']}，行距 {p['body']['lineSpacing']}，首行缩进 {p['body']['firstLineIndentChars']} 字符")
            print(f"  页边距 上{p['page']['top']} 下{p['page']['bottom']} 左{p['page']['left']} 右{p['page']['right']} cm")
        return

    if not args.cmd:
        ap.print_help()
        return

    src = Path(args.file)
    if not src.exists():
        sys.exit(f"文件不存在：{src}")
    preset = presets.get(args.preset)
    if not preset:
        sys.exit(f"没有预设「{args.preset}」，可选：{', '.join(presets)}")

    doc = Document(str(src))

    if args.cmd == "check":
        issues, counts = check(doc, preset)
        if getattr(args, "tables", False):
            ti, tcount = check_tables(doc, preset)
            issues += ti
            counts["table_paras"] = tcount
        if getattr(args, "images", False):
            ii, icount = check_images(doc, preset)
            issues += ii
            counts["images"] = icount
        if args.json:
            print(json.dumps({"preset": args.preset, "counts": counts, "issues": issues}, ensure_ascii=False, indent=2))
            return
        print(f"\n预设：{args.preset}")
        print(f"段落统计：一级标题 {counts['h1']} · 二级 {counts['h2']} · 三级 {counts['h3']} · 正文 {counts['body']} · 封面 {counts.get('cover', 0)}（跳过）")
        if not issues:
            print("\n✅ 没有发现格式问题")
            return
        order = {"warn": 0, "info": 1}
        issues.sort(key=lambda x: order.get(x["level"], 2))
        warn = sum(1 for i in issues if i["level"] == "warn")
        print(f"发现 {len(issues)} 处问题（{warn} 处需改）：\n")
        for i in issues:
            mark = "✗" if i["level"] == "warn" else "·"
            print(f"  {mark} {i['where']} · {i['prop']}：当前 {i['current']} → 应为 {i['want']}")
        print()
        return

    if args.cmd == "fix":
        out = Path(args.out) if args.out else src.with_name(src.stem + "-已修正.docx")
        n = apply_fix(doc, preset)
        tn = fix_tables(doc, preset) if getattr(args, "tables", False) else 0
        imn = fix_images(doc, preset) if getattr(args, "images", False) else 0
        pn = add_page_number(doc, preset) if args.page_number else False
        doc.save(str(out))
        extra = ""
        if tn: extra += f"，{tn} 个表格段落"
        if imn: extra += f"，{imn} 处图片"
        print(f"\n已修正 {n} 个段落" + extra + ("，并补了页脚页码" if pn else ""))
        print(f"输出：{out}")
        # 修完立刻复查，证明结果
        doc2 = Document(str(out))
        issues, _ = check(doc2, preset)
        warn = sum(1 for i in issues if i["level"] == "warn")
        print(f"复查：剩余 {warn} 处需改" + ("（✅ 全部通过）" if warn == 0 else ""))
        for i in [x for x in issues if x["level"] == "warn"][:8]:
            print(f"  ✗ {i['where']} · {i['prop']}：{i['current']} → {i['want']}")
        print()


if __name__ == "__main__":
    main()