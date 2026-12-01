"""功能特点字段字数与合规校验。

依据 2026-03-15 起施行的新版《计算机软件著作权登记申请表》口径：
主要功能 500–1300 字，其余分栏各有上限。字数超限不会报错，但会被要求补正，
因此必须在生成阶段就卡住。

用法：
    python check_fields.py <功能特点.docx> [--json 输出路径]

退出码：0 全部合规；1 存在不合规项。
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

# 字段名 -> (最小字数, 最大字数, 说明)
FIELD_LIMITS = {
    "开发的硬件环境": (1, 50, "硬件环境不超过 50 字"),
    "运行的硬件环境": (1, 50, "硬件环境不超过 50 字"),
    "开发该软件的操作系统": (1, 50, "系统环境不超过 50 字"),
    "软件开发环境/开发工具": (1, 50, "开发工具不超过 50 字"),
    "软件开发环境或开发工具": (1, 50, "开发工具不超过 50 字"),
    "该软件的运行平台/操作系统": (1, 50, "运行平台不超过 50 字"),
    "软件运行平台或操作系统": (1, 50, "运行平台不超过 50 字"),
    "软件运行支撑环境/支持软件": (1, 50, "支撑软件不超过 50 字"),
    "软件运行支撑环境或支持软件": (1, 50, "支撑软件不超过 50 字"),
    "编程语言": (1, 120, "编程语言不超过 120 字符"),
    "面向领域/行业": (1, 50, "面向领域不超过 50 字"),
    "面向领域或行业": (1, 50, "面向领域不超过 50 字"),
    "开发目的": (1, 50, "开发目的不超过 50 字"),
    "软件的主要功能": (500, 1300, "新规要求 500–1300 字，少于 500 字直接不合规"),
    "软件的技术特点": (1, 100, "标签之外的技术特点文本不超过 100 字符"),
    "软件分类": (1, 50, "软件分类不超过 50 字"),
}

# 源程序量按“纯数字”校验，不走字数区间，因此单独列出
NUMERIC_FIELDS = {
    "源程序量": "必须为纯数字（不得带“行”等单位），指整套软件总行数而非交存页数行数",
    "手册页数": "必须为数字",
    "代码页数": "必须为数字",
}

# 源程序量必须是纯数字（可带千分位分隔），不能写“3351 行”
SRC_AMOUNT_RE = re.compile(r"^[\d,]+$")


def count_chars(text: str) -> int:
    """按去掉空白后的字符数统计，与申请表输入框计数口径一致。"""
    return len(re.sub(r"\s", "", text))


def iter_table_rows(table):
    """展开表格行，跳过合并单元格造成的重复文本。"""
    for row in table.rows:
        seen = set()
        cells = []
        for cell in row.cells:
            if id(cell._tc) in seen:
                continue
            seen.add(id(cell._tc))
            cells.append(cell.text)
        yield cells


def collect_fields(document) -> dict:
    """递归收集功能特点文档中的字段值（含嵌套表格）。"""
    found = {}

    def walk(container):
        for table in container.tables:
            for cells in iter_table_rows(table):
                stripped = [c.strip() for c in cells]
                for index, name in enumerate(stripped):
                    if name in FIELD_LIMITS and name not in found:
                        if index + 1 < len(stripped):
                            found[name] = stripped[index + 1]
                    elif name in NUMERIC_FIELDS and name not in found:
                        if index + 1 < len(stripped):
                            found[name] = stripped[index + 1]
                for row in table.rows:
                    for cell in row.cells:
                        if cell.tables:
                            walk(cell)

    walk(document)
    return found


def check(docx_path: Path) -> dict:
    import docx

    document = docx.Document(str(docx_path))
    fields = collect_fields(document)

    problems = []
    report_rows = []

    for name, value in fields.items():
        if name in NUMERIC_FIELDS:
            continue  # 数值字段单独按纯数字校验，不参与字数区间
        low, high, note = FIELD_LIMITS[name]
        length = count_chars(value)
        ok = low <= length <= high
        report_rows.append(
            {"字段": name, "字数": length, "下限": low, "上限": high, "是否合规": ok, "规则": note}
        )
        if not ok:
            problems.append(f"{name}：{length} 字，要求 {low}–{high} 字（{note}）")

    if "源程序量" in fields:
        raw = fields["源程序量"].strip()
        ok = bool(SRC_AMOUNT_RE.match(raw))
        report_rows.append(
            {"字段": "源程序量", "字数": len(raw), "下限": "数字", "上限": "数字", "是否合规": ok, "规则": NUMERIC_FIELDS["源程序量"]}
        )
        if not ok:
            problems.append(f"源程序量：{raw!r} 不是纯数字，不得带“行”等字样")

    for name in ("手册页数", "代码页数"):
        if name in fields:
            raw = fields[name].strip()
            ok = bool(SRC_AMOUNT_RE.match(raw)) and raw != ""
            report_rows.append(
                {"字段": name, "字数": len(raw), "下限": "数字", "上限": "数字", "是否合规": ok, "规则": NUMERIC_FIELDS[name]}
            )
            if not ok:
                problems.append(f"{name}：{raw!r} 不是有效数字，且不得为空白")

    required = ["软件的主要功能", "软件的技术特点", "开发目的", "源程序量"]
    for name in required:
        if name not in fields:
            problems.append(f"缺少必填字段：{name}")

    return {
        "文件": str(docx_path),
        "字段数": len(fields),
        "明细": report_rows,
        "问题": problems,
        "合规": not problems,
    }


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        print("用法: python check_fields.py <功能特点.docx> [--json out.json]", file=sys.stderr)
        return 2
    target = Path(argv[1])
    result = check(target)

    for row in result["明细"]:
        flag = "OK  " if row["是否合规"] else "FAIL"
        print(f"[{flag}] {row['字段']:<28} {row['字数']:>5} 字  ({row['规则']})")
    print()
    if result["问题"]:
        print("不合规项：")
        for item in result["问题"]:
            print("  -", item)
    else:
        print("全部字段合规。")

    if "--json" in argv:
        out = argv[argv.index("--json") + 1]
        Path(out).write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\nJSON 已写入 {out}")

    return 0 if result["合规"] else 1


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))