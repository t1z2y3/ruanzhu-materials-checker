"""三份软著文档的样式守卫。

软著材料的样式问题不会被系统自动拦下，但会被审查员看出是模板化拼凑，
也会导致「每页不少于50行」等硬指标实际不达标。本脚本把过往材料里
反复出现的样式缺陷固化成可执行检查。

检查项按文档类型分派：
- 功能特点：表格申请表样式、边框、字段齐全、标题字号
- 用户手册：封面、章节骨架、页眉页码域、截图或预留位、字号
- 源代码：软件名开头、文件标题、代码字号、每页行数密度、Markdown 残留

用法：
    python check_style.py <docx> --kind features|manual|source [--json out.json]

退出码：0 无阻断问题；1 存在阻断问题。
"""

from __future__ import annotations

import json
import re
import sys
import zipfile
from pathlib import Path

from docx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).resolve().parent))
import render_pages

# 「每页不少于50行」是官方硬指标；实际排版留出折行余量，按 >=50 判断，
# 但低于 55 行/页时给出提示，避免刚好压线。
LINES_PER_PAGE_MIN = 50
LINES_PER_PAGE_COMFORT = 55

MANUAL_REQUIRED_SECTIONS = ("软件概述", "软件特点", "软件优势", "软件功能介绍")


def iter_all_tables(container):
    """递归展开文档或单元格内的所有表格。"""
    for table in container.tables:
        yield table
        for row in table.rows:
            for cell in row.cells:
                if cell.tables:
                    yield from iter_all_tables(cell)


def table_has_borders(table) -> bool:
    """判断表格是否声明了可见边框。

    只认 tblBorders 中 val 既不是 none 也不是 nil 的项；
    完全缺失 tblBorders 元素时，表格将按无边框渲染。
    """
    tbl_pr = table._tbl.tblPr
    if tbl_pr is None:
        return False
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        return False
    visible = 0
    for edge in borders.iterchildren():
        val = edge.get(qn("w:val"))
        if val and val not in ("none", "nil"):
            visible += 1
    return visible > 0


def collect_paragraph_fonts(document) -> dict:
    """统计正文段落的中文字号分布（磅）。"""
    sizes = {}
    for paragraph in document.paragraphs:
        for run in paragraph.runs:
            if not run.text.strip():
                continue
            size = run.font.size.pt if run.font.size else None
            sizes[size] = sizes.get(size, 0) + 1
    return sizes


def has_field_code(docx_path: Path, field_name: str) -> bool:
    """检查页眉页脚中是否存在指定域代码（如 PAGE / NUMPAGES）。"""
    with zipfile.ZipFile(docx_path) as archive:
        for name in archive.namelist():
            if not (name.startswith("word/header") or name.startswith("word/footer")):
                continue
            if not name.endswith(".xml"):
                continue
            payload = archive.read(name).decode("utf-8", "ignore")
            if f" {field_name} " in payload or f">{field_name}<" in payload:
                return True
    return False


def header_text(docx_path: Path) -> str:
    import docx

    document = docx.Document(str(docx_path))
    texts = []
    for section in document.sections:
        for paragraph in section.header.paragraphs:
            if paragraph.text.strip():
                texts.append(paragraph.text.strip())
    return " | ".join(texts)


def code_line_density(docx_path: Path) -> dict:
    """测算源代码文档每页实际承载的代码行数。

    官方规则「程序每页不少于50行」的分母是**真实渲染页数**，
    而按行距推算的容量会因长行折行、空行、文件标题而虚高：
    实测某文档按行距推算为 52 行/页，渲染后实际只有 41.8 行/页。
    因此优先用渲染页数计算，渲染不可用时才退回容量估算并标注口径。
    """
    import docx

    document = docx.Document(str(docx_path))
    section = document.sections[0]
    usable_pt = (section.page_height - section.top_margin - section.bottom_margin) / 12700

    code_lines = 0
    spacings = {}
    for paragraph in document.paragraphs:
        text = paragraph.text
        if not text.strip():
            continue
        if text.startswith("文件："):
            continue
        code_lines += 1
        spacing = paragraph.paragraph_format.line_spacing
        key = round(spacing.pt, 1) if hasattr(spacing, "pt") else spacing
        spacings[key] = spacings.get(key, 0) + 1

    dominant = max(spacings.items(), key=lambda kv: kv[1])[0] if spacings else None
    capacity = None
    if isinstance(dominant, float) and dominant > 0:
        capacity = usable_pt / dominant

    rendered = render_pages.measure(docx_path, allow_estimate=False)
    actual = None
    if rendered["pages"]:
        actual = round(code_lines / rendered["pages"], 1)

    return {
        "code_lines": code_lines,
        "rendered_pages": rendered["pages"],
        "usable_pt": round(usable_pt, 1),
        "dominant_line_spacing_pt": dominant,
        "lines_per_page_capacity": round(capacity, 1) if capacity else None,
        "lines_per_page_actual": actual,
    }


def check_features(docx_path: Path, document) -> tuple[list, list]:
    problems, warnings = [], []
    tables = list(iter_all_tables(document))
    if not tables:
        problems.append("功能特点未采用表格申请表样式（文档中没有表格）")
        return problems, warnings

    no_border = [t for t in tables if not table_has_borders(t)]
    if no_border:
        problems.append(f"{len(no_border)}/{len(tables)} 张表格缺少可见边框（tblBorders 缺失或为 none）")

    joined = "\n".join(cell.text for t in tables for row in t.rows for cell in row.cells)
    for field in ("软件名称", "版本号", "手册页数", "代码页数", "源程序量", "软件的主要功能", "软件的技术特点"):
        if field not in joined:
            problems.append(f"缺少固定字段：{field}")

    # 标题必须是“计算机软件著作权登记申请表”
    header_ok = any("计算机软件著作权登记申请表" in p.text for p in document.paragraphs)
    if not header_ok:
        header_ok = "计算机软件著作权登记申请表" in joined
    if not header_ok:
        problems.append("文档标题缺少「计算机软件著作权登记申请表」")
    return problems, warnings


def check_manual(docx_path: Path, document) -> tuple[list, list]:
    problems, warnings = [], []
    texts = [p.text.strip() for p in document.paragraphs if p.text.strip()]
    full = "\n".join(texts)

    for section in MANUAL_REQUIRED_SECTIONS:
        if not re.search(r"^[一二三四五六七八九十]+、\s*" + section, full, re.MULTILINE):
            problems.append(f"缺少一级章节：{section}")

    # 封面：软件名 + 版本号 + 竖排「用户手册」
    if "版本号" not in full[:400]:
        warnings.append("封面区域未见版本号")
    cover_chars = [t for t in texts[:12] if len(t) == 1]
    if len(cover_chars) < 4:
        warnings.append("封面未见竖排「用户手册」四个单字段落")

    if not has_field_code(docx_path, "PAGE"):
        problems.append("页脚缺少 PAGE 域（页码必须是域代码，不能写死文字）")
    if not has_field_code(docx_path, "NUMPAGES"):
        warnings.append("页脚缺少 NUMPAGES 域（「共 X 页」需要域代码）")
    if not header_text(docx_path):
        problems.append("缺少页眉（应标注「软件全称 版本号」）")

    # 逐模块核对截图/预留位。
    # 全局只看「文档里有没有图」会漏掉「某个模块下没图」的问题——
    # 过往材料里出现过 8 个模块只有 2 张图，其余模块既无图也无预留位。
    # 图片段落本身没有文字，必须按段落 XML 顺序判定图片归属哪个模块。
    drawing_tag = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
    pict_tag = "{urn:schemas-microsoft-com:vml}imagedata"

    module_blocks = []
    current = None
    image_in_heading = []
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        has_picture = bool(
            paragraph._p.findall(f".//{drawing_tag}") or paragraph._p.findall(f".//{pict_tag}")
        )
        if re.match(r"^[45]\.\d+\s+\S", text):
            current = {"name": text, "has_visual": False}
            module_blocks.append(current)
            # 图片内联在标题段落里虽然能算「有图」，但排版上会把标题撑变形，
            # 属于需要修正的样式问题，单独记录。
            if has_picture:
                current["has_visual"] = True
                image_in_heading.append(text)
            continue
        if re.match(r"^[一二三四五六七八九十]+、", text):
            current = None
            continue
        if current is None:
            continue
        if has_picture or text.startswith("【截图") or re.match(r"^图\s*\d", text):
            current["has_visual"] = True

    if image_in_heading:
        warnings.append(
            f"{len(image_in_heading)} 张图片内联在模块标题段落中，会把标题撑变形，建议图片独立成段："
            + "、".join(image_in_heading[:3])
        )

    if module_blocks:
        missing = [m["name"] for m in module_blocks if not m["has_visual"]]
        if missing:
            problems.append(
                f"{len(missing)}/{len(module_blocks)} 个功能模块下既无截图也无截图预留位："
                + "、".join(missing[:3])
            )
    else:
        has_image = bool([r for r in document.part.rels.values() if "image" in r.reltype])
        has_reserve = "【截图" in full
        if not has_image and not has_reserve:
            problems.append("既无截图也无截图预留位（每个功能模块下必须有其一）")

    # 一级章节字号应为 18 磅
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if re.match(r"^[一二三四五六七八九十]+、", text) and paragraph.runs:
            size = paragraph.runs[0].font.size
            if size and abs(size.pt - 18.0) > 0.6:
                warnings.append(f"一级章节「{text}」字号 {size.pt} 磅，模板为 18 磅")
    return problems, warnings


def check_source(docx_path: Path, document) -> tuple[list, list]:
    problems, warnings = [], []
    texts = [p.text.strip() for p in document.paragraphs]
    non_empty = [t for t in texts if t]

    if not non_empty:
        return ["源代码文档为空"], warnings

    file_markers = [t for t in non_empty if t.startswith("文件：")]
    if not file_markers:
        problems.append("缺少「文件：相对路径」格式的文件标题")

    # 首行必须是软件名（允许其后紧跟文件标题）
    if non_empty[0].startswith("文件："):
        problems.append("文档首行不是软件全称")

    density = code_line_density(docx_path)
    actual = density["lines_per_page_actual"]
    capacity = density["lines_per_page_capacity"]

    if actual is not None:
        if actual < LINES_PER_PAGE_MIN:
            problems.append(
                f"实测每页 {actual} 行（共 {density['code_lines']} 行 / "
                f"{density['rendered_pages']} 页），低于官方「程序每页不少于50行」要求"
            )
        elif actual < LINES_PER_PAGE_COMFORT:
            warnings.append(f"实测每页 {actual} 行，已达标但余量偏小")
    elif capacity is not None:
        if capacity < LINES_PER_PAGE_MIN:
            problems.append(
                f"按行距推算每页最多 {capacity:.0f} 行，低于官方「每页不少于50行」要求"
                f"（行距 {density['dominant_line_spacing_pt']} 磅过松）；渲染不可用，未能实测复核"
            )
        else:
            warnings.append(
                f"渲染不可用，仅按行距推算每页约 {capacity:.0f} 行，未实测复核"
            )

    # 代码字号：模板为宋体 8 磅，允许 ±0.5
    sizes = {}
    for paragraph in document.paragraphs:
        if not paragraph.text.strip() or paragraph.text.strip().startswith("文件："):
            continue
        for run in paragraph.runs:
            if run.text.strip() and run.font.size:
                sizes[run.font.size.pt] = sizes.get(run.font.size.pt, 0) + 1
    if sizes:
        dominant = max(sizes.items(), key=lambda kv: kv[1])[0]
        if abs(dominant - 8.0) > 0.5:
            warnings.append(f"代码主体字号 {dominant} 磅，模板为 8 磅")
        if dominant < 8.0:
            warnings.append(f"代码字号 {dominant} 磅过小，打印后可能难以辨认")

    # Markdown 残留检测：必须区分「代码合法语法」与「真正的 Markdown 残留」。
    # 教训：初版用 `^\s*#{1,6}\s` 做全文档匹配，把 8 套材料全部误报——
    # C# 的 /** 注释、Python 的 # 注释、x**2 幂运算、x**3 位运算全都是合法代码。
    # 因此在源代码文档中只认绝不可能是代码的语法（代码围栏、图片语法、链接语法）。
    md_patterns = [
        (r"^\s*```", "Markdown 代码围栏"),
        (r"^\s*!\[[^\]]*\]\([^)]*\)\s*$", "Markdown 图片语法"),
        (r"^\s*\[[^\]\n]+\]\((?:https?://|\.\.?/)[^)]+\)\s*$", "Markdown 链接语法"),
    ]
    residue = []
    for text in non_empty:
        for pattern, label in md_patterns:
            if re.match(pattern, text):
                residue.append(f"{label}：{text[:60]}")
                break
    if residue:
        problems.append(f"发现 {len(residue)} 处 Markdown 残留：" + residue[0])
    return problems, warnings


CHECKERS = {
    "features": check_features,
    "manual": check_manual,
    "source": check_source,
}


def check(docx_path: Path, kind: str) -> dict:
    import docx

    document = docx.Document(str(docx_path))
    problems, warnings = CHECKERS[kind](docx_path, document)
    return {
        "文件": str(docx_path),
        "类型": kind,
        "阻断问题": problems,
        "提示": warnings,
        "通过": not problems,
    }


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        print("用法: python check_style.py <docx> --kind features|manual|source [--json out.json]", file=sys.stderr)
        return 2
    target = Path(argv[1])
    kind = "source"
    if "--kind" in argv:
        kind = argv[argv.index("--kind") + 1]
    if kind not in CHECKERS:
        print(f"未知类型: {kind}，可选 features / manual / source", file=sys.stderr)
        return 2

    result = check(target, kind)
    print(f"文件：{target.name}（{kind}）")
    if result["阻断问题"]:
        print("\n[阻断问题]")
        for item in result["阻断问题"]:
            print("  -", item)
    if result["提示"]:
        print("\n[提示]")
        for item in result["提示"]:
            print("  -", item)
    if not result["阻断问题"] and not result["提示"]:
        print("未发现问题。")

    if "--json" in argv:
        out = argv[argv.index("--json") + 1]
        Path(out).write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\nJSON 已写入 {out}")

    return 0 if result["通过"] else 1


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))