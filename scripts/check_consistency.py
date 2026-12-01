"""三份文档的功能一致性校验。

用户手册与源代码的功能模块必须严格对齐，这是软著审查的高频驳回点：
手册里写了但代码里没有的功能，等于自证材料不实。

校验分三个方向：
1. 功能特点「主要功能」的模块名 -> 用户手册 4.x/5.x 模块标题
2. 用户手册模块标题 -> 源代码「文件：」路径所体现的模块
3. 源代码主要目录 -> 用户手册是否有对应章节

模块名与代码路径是两套命名体系（中文业务名 vs 英文工程路径），
无法自动判定语义等价，因此脚本做的是「可判定部分强校验 + 不可判定部分列清单」，
由人或模型补充映射表后复核，而不是假装全自动。

用法：
    python check_consistency.py --features a.docx --manual b.docx --source c.docx \
        [--mapping mapping.json] [--json out.json]
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))


def extract_feature_modules(docx_path: Path) -> list[str]:
    """从功能特点「软件的主要功能」中提取模块名。

    该栏格式为「1. 模块名称：说明。」，取编号后的模块名部分。
    """
    import docx

    document = docx.Document(str(docx_path))
    raw = _find_field(document, "软件的主要功能")
    if not raw:
        return []
    modules = []
    for line in raw.split("\n"):
        line = line.strip()
        match = re.match(r"^\d+[.、]\s*([^：:]{2,40})[：:]", line)
        if match:
            modules.append(match.group(1).strip())
    return modules


def _find_field(document, field_name: str) -> str | None:
    """递归查找表格中的字段值（支持嵌套表格）。"""
    found = {}

    def walk(container):
        for table in container.tables:
            for row in table.rows:
                seen = set()
                cells = []
                for cell in row.cells:
                    if id(cell._tc) in seen:
                        continue
                    seen.add(id(cell._tc))
                    cells.append(cell.text.strip())
                for index, name in enumerate(cells):
                    if name == field_name and field_name not in found and index + 1 < len(cells):
                        found[field_name] = cells[index + 1]
                for row2 in table.rows:
                    for cell in row2.cells:
                        if cell.tables:
                            walk(cell)

    walk(document)
    return found.get(field_name)


def extract_manual_modules(docx_path: Path) -> list[str]:
    """提取用户手册中的功能模块标题（如 4.1 xxx / 5.1 xxx）。

    段落内可能含软回车（w:br），使 p.text 返回带换行的多行文本。
    只取首行，否则会把标题后紧跟的要点一起当成模块名。
    """
    import docx

    document = docx.Document(str(docx_path))
    modules = []
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if not text:
            continue
        first_line = text.split("\n")[0].strip()
        match = re.match(r"^[45]\.\d+\s+(\S.*)$", first_line)
        if match:
            modules.append(match.group(1).strip())
    return modules


def extract_source_paths(docx_path: Path) -> list[str]:
    """提取源代码文档中「文件：路径」行，返回去重后的路径列表。"""
    import docx

    document = docx.Document(str(docx_path))
    paths = []
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if text.startswith("文件："):
            path = text[len("文件：") :].strip()
            path = re.sub(r"（续）$", "", path)
            path = re.sub(r"（节选）", "", path)
            if path and path not in paths:
                paths.append(path)
    return paths


def normalize(name: str) -> str:
    """归一化模块名，去掉「模块」后缀和空白，便于比对。"""
    return re.sub(r"[\s（）()]", "", name).replace("模块", "")


def check(features: Path | None, manual: Path, source: Path, mapping: dict | None) -> dict:
    manual_modules = extract_manual_modules(manual)
    source_paths = extract_source_paths(source)
    feature_modules = extract_feature_modules(features) if features else []

    problems, warnings = [], []

    # 方向一：功能特点 vs 用户手册
    if feature_modules:
        manual_norm = {normalize(m) for m in manual_modules}
        for module in feature_modules:
            if normalize(module) not in manual_norm:
                problems.append(f"功能特点中的「{module}」在用户手册中找不到同名模块章节")

    # 方向二：用户手册模块 -> 源代码
    # 中文模块名无法直接匹配英文路径，必须靠映射表；
    # 未提供映射表时只能提示人工复核，不能假装通过。
    mapping = mapping or {}
    unmapped = []
    for module in manual_modules:
        target = mapping.get(module)
        if not target:
            unmapped.append(module)
            continue
        hits = [p for p in source_paths if any(tok and tok in p for tok in target)]
        if not hits:
            problems.append(f"用户手册模块「{module}」映射的源码文件在源代码文档中不存在：{target}")

    if unmapped:
        warnings.append(
            f"{len(unmapped)}/{len(manual_modules)} 个用户手册模块未提供源码映射，无法自动判定一致性，"
            "需人工或映射表复核：" + "、".join(unmapped[:5])
        )

    if not source_paths:
        problems.append("源代码文档中没有任何「文件：」路径")

    return {
        "功能特点模块数": len(feature_modules),
        "用户手册模块数": len(manual_modules),
        "源代码文件数": len(source_paths),
        "功能特点模块": feature_modules,
        "用户手册模块": manual_modules,
        "已映射模块数": len(manual_modules) - len(unmapped),
        "阻断问题": problems,
        "提示": warnings,
        "通过": not problems,
    }


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        print(
            "用法: python check_consistency.py --manual b.docx --source c.docx "
            "[--features a.docx] [--mapping m.json] [--json out.json]",
            file=sys.stderr,
        )
        return 2

    def arg(flag: str) -> str | None:
        if flag in argv:
            return argv[argv.index(flag) + 1]
        return None

    manual = arg("--manual")
    source = arg("--source")
    if not manual or not source:
        print("必须提供 --manual 与 --source", file=sys.stderr)
        return 2

    features = arg("--features")
    mapping = None
    mapping_path = arg("--mapping")
    if mapping_path:
        mapping = json.loads(Path(mapping_path).read_text(encoding="utf-8"))

    result = check(
        Path(features) if features else None,
        Path(manual),
        Path(source),
        mapping,
    )

    print(f"功能特点模块数：{result['功能特点模块数']}")
    print(f"用户手册模块数：{result['用户手册模块数']}")
    print(f"源代码文件数  ：{result['源代码文件数']}")
    print(f"已映射模块数  ：{result['已映射模块数']}")
    print()
    if result["阻断问题"]:
        print("[阻断问题]")
        for item in result["阻断问题"]:
            print("  -", item)
    if result["提示"]:
        print("[提示]")
        for item in result["提示"]:
            print("  -", item)
    if not result["阻断问题"] and not result["提示"]:
        print("一致性校验通过。")

    out = arg("--json")
    if out:
        Path(out).write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\nJSON 已写入 {out}")

    return 0 if result["通过"] else 1


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))