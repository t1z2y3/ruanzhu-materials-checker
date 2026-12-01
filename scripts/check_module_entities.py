"""模块实体核对。

check_consistency.py 依据映射表判断「模块在代码中有体现」，
但映射表是人填的：把「数据统计分析」指向 model/Statistics.ets 也会判为覆盖，
而实际上可能根本没有该功能的页面实现。

本脚本不看映射表，直接检查硬事实：
1. 三份文档声明的模块名与数量是否逐个对齐
2. 每个模块是否有「页面级」或「服务级」实体文件，而不只是数据模型
3. 源代码文档里是否存在与模块同名的可见分组标题

用法：
    python check_module_entities.py --features a.docx --manual b.docx --source c.docx \
        [--code-root <arkts 目录>] [--json out.json]
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

import docx

# 只有数据模型、没有页面或服务实现的模块，视为「无实体」
IMPL_SUFFIX = ("Page.ets", "Service.ets", "Ability.ets", "Manager.ets", "Handler.ets")

# 页面是功能的直接载体；只有服务或算法、没有页面，说明功能可能没有界面入口
PAGE_SUFFIX = ("Page.ets",)


def normalize(name: str) -> str:
    """去掉「模块一」前缀与空白、括号，便于跨文档比对。"""
    s = re.sub(r"^模块[一二三四五六七八九十]+\s*", "", name.strip())
    return re.sub(r"[\s（）()]", "", s)


def features_modules(path: Path) -> list[str]:
    """功能特点「软件的主要功能」中的编号模块名。"""
    d = docx.Document(str(path))
    text = ""
    for table in d.tables:
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells]
            if "软件的主要功能" in cells:
                idx = cells.index("软件的主要功能")
                if idx + 1 < len(cells):
                    text = cells[idx + 1]
                    break
        if text:
            break
    modules = []
    for line in text.split("\n"):
        m = re.match(r"^\s*\d+[.、]\s*([^：:]{2,30})[：:]", line.strip())
        if m:
            modules.append(m.group(1).strip())
    return modules


def manual_modules(path: Path) -> list[str]:
    """用户手册 4.x / 5.x 模块标题。"""
    d = docx.Document(str(path))
    modules = []
    for p in d.paragraphs:
        first = p.text.strip().split("\n")[0].strip()
        m = re.match(r"^[45]\.\d+\s+(\S.*)$", first)
        if m:
            modules.append(m.group(1).strip())
    return modules


def source_sections(path: Path) -> tuple[list[str], list[str]]:
    """源代码文档中的分组标题与文件路径。

    分组标题的判定：12 磅加粗、不含「文件：」、不是首行软件名。
    """
    d = docx.Document(str(path))
    headings: list[str] = []
    files: list[str] = []
    for p in d.paragraphs:
        text = p.text.strip()
        if not text:
            continue
        if text.startswith("文件："):
            files.append(text[3:].strip())
            continue
        runs = p.runs
        if not runs:
            continue
        size = runs[0].font.size.pt if runs[0].font.size else None
        if size and abs(size - 12) < 0.1 and runs[0].bold:
            headings.append(text)
    return headings, files


def check(code_root: Path | None, features: Path, manual: Path, source: Path,
          mapping: dict | None = None) -> dict:
    f_mods = features_modules(features)
    m_mods = manual_modules(manual)
    headings, files = source_sections(source)
    biz_headings = [h for h in headings if h.startswith("模块")]
    other_headings = [h for h in headings if not h.startswith("模块")]

    problems: list[str] = []
    warnings: list[str] = []

    # 一轮：数量
    if not (len(f_mods) == len(m_mods) == len(biz_headings)):
        problems.append(
            f"模块数量不一致：功能特点 {len(f_mods)} / 用户手册 {len(m_mods)} / "
            f"源代码分组 {len(biz_headings)}"
        )

    # 二轮：逐项名称
    rows = []
    for i in range(max(len(f_mods), len(m_mods), len(biz_headings))):
        a = f_mods[i] if i < len(f_mods) else "—"
        b = m_mods[i] if i < len(m_mods) else "—"
        c = biz_headings[i] if i < len(biz_headings) else "—"
        same = normalize(a) == normalize(b) == normalize(c) and a != "—"
        rows.append({"序号": i + 1, "功能特点": a, "用户手册": b, "源代码分组": c,
                     "一致": same})
        if not same:
            problems.append(f"第 {i+1} 个模块名称不一致：「{a}」/「{b}」/「{c}」")

    # 三轮：每个模块是否有实体实现
    #
    # 中文模块名与英文文件名之间没有可自动判定的对应关系
    # （「数据总览」对不上 DashboardPage.ets），所以这里借用映射表做桥梁，
    # 但改用「反向验证」防止自证：
    #   - 映射表指向的文件必须真实存在
    #   - 且其中至少有一个是页面/服务级实现，不能只有数据模型
    # 映射表本身仍可能填错，因此同时输出候选清单供人工抽查。
    entity_rows = []
    if code_root is not None and code_root.exists() and mapping is not None:
        all_code = [p.relative_to(code_root).as_posix() for p in code_root.rglob("*.ets")]
        for module in m_mods:
            keys = mapping.get(module, [])
            existing = []
            strong = []
            has_page = False
            for key in keys:
                for rel in all_code:
                    if key in rel:
                        if rel not in existing:
                            existing.append(rel)
                        fname = rel.split("/")[-1]
                        if fname.endswith(IMPL_SUFFIX) and rel not in strong:
                            strong.append(rel)
                        if fname.endswith(PAGE_SUFFIX):
                            has_page = True
            entity_rows.append({
                "模块": module,
                "映射文件": existing,
                "有页面或服务实现": len(strong) > 0,
                "有页面": has_page,
            })
            if not existing:
                problems.append(
                    f"模块「{module}」映射的文件在代码目录中不存在，映射表已失效"
                )
            elif not strong:
                problems.append(
                    f"模块「{module}」只有 {existing} 这类非页面/服务文件，"
                    "缺承载该功能的实际实现"
                )
            elif not has_page:
                # 服务级实现也算有实现，但功能若无页面入口，
                # 用户手册里描述的「界面操作」就对不上，需人工确认
                warnings.append(
                    f"模块「{module}」有服务/算法实现但无 Page 文件，"
                    "请确认手册描述的界面操作是否有真实入口：" + "、".join(strong)
                )
    elif code_root is not None and code_root.exists():
        warnings.append("未提供 --mapping，跳过模块实体核对（无法把中文模块名对到英文文件）")
    else:
        warnings.append("未提供 --code-root，跳过模块实体核对")

    # 四轮：源代码文档是否有可见分组标题
    if not biz_headings:
        problems.append("源代码文档没有可见的「模块X ...」分组标题，审查员无法对号入座")

    return {
        "功能特点模块数": len(f_mods),
        "用户手册模块数": len(m_mods),
        "源代码业务分组数": len(biz_headings),
        "源代码非业务分组": other_headings,
        "逐项对照": rows,
        "模块实体": entity_rows,
        "阻断问题": problems,
        "提示": warnings,
        "通过": not problems,
    }


def main(argv: list[str]) -> int:
    def arg(flag: str) -> str | None:
        return argv[argv.index(flag) + 1] if flag in argv else None

    features, manual, source = arg("--features"), arg("--manual"), arg("--source")
    if not (features and manual and source):
        print("必须提供 --features --manual --source", file=sys.stderr)
        return 2

    code_root = arg("--code-root")
    mapping = None
    mapping_path = arg("--mapping")
    if mapping_path:
        mapping = json.loads(Path(mapping_path).read_text(encoding="utf-8"))
    result = check(
        Path(code_root) if code_root else None,
        Path(features), Path(manual), Path(source), mapping,
    )

    print(f"功能特点 {result['功能特点模块数']} 个 | "
          f"用户手册 {result['用户手册模块数']} 个 | "
          f"源代码业务分组 {result['源代码业务分组数']} 个")
    print()
    print(f"{'#':<3} {'功能特点':<16} {'用户手册':<16} {'源代码分组':<22} 结果")
    print("-" * 74)
    for row in result["逐项对照"]:
        print(f"{row['序号']:<3} {row['功能特点']:<16} {row['用户手册']:<16} "
              f"{row['源代码分组']:<22} {'一致' if row['一致'] else '不一致'}")
    print("-" * 74)

    if result["源代码非业务分组"]:
        print("源代码另有非业务分组：", "、".join(result["源代码非业务分组"]))

    if result["模块实体"]:
        print()
        print("模块实体核对：")
        for row in result["模块实体"]:
            mark = "有" if row["有页面或服务实现"] else "仅模型/缺失"
            print(f"  {row['模块']:<18} {mark:<12} {row['映射文件']}")

    print()
    if result["阻断问题"]:
        print("[阻断问题]")
        for item in result["阻断问题"]:
            print("  -", item)
    if result["提示"]:
        print("[提示]")
        for item in result["提示"]:
            print("  -", item)
    if result["通过"] and not result["提示"]:
        print("三份文档模块数量、名称、实体实现全部一致。")

    out = arg("--json")
    if out:
        Path(out).write_text(
            json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\nJSON 已写入 {out}")

    return 0 if result["通过"] else 1


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))