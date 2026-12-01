"""对历史材料根目录下全部材料跑一遍校验，作为脚本回归测试。

用途：脚本本身改动后，用已知有缺陷的历史材料验证检出能力没有退化。
预期：8 套材料全部应被检出问题（主要功能字数不足、行数密度不达标等）。

用法：
    python regression_history.py <历史材料根目录>
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import check_consistency
import check_fields
import check_style


def find_docs(root: Path) -> list[dict]:
    """按目录归组三份文档。"""
    groups = []
    for folder in sorted(p for p in root.iterdir() if p.is_dir()):
        if folder.name in ("Skill", "_analysis"):
            continue
        docs = {}
        for path in folder.glob("*.docx"):
            name = path.name
            if name.startswith("~$"):
                continue
            if "功能特点" in name:
                docs["features"] = path
            elif "用户手册" in name:
                docs["manual"] = path
            elif "源代码" in name:
                docs["source"] = path
        if docs:
            groups.append({"folder": folder.name, "docs": docs})

    # 7 号目录是二级结构
    nested = root / "7"
    if nested.exists():
        for folder in sorted(p for p in nested.iterdir() if p.is_dir()):
            docs = {}
            for path in folder.glob("*.docx"):
                name = path.name
                if name.startswith("~$"):
                    continue
                if "功能特点" in name:
                    docs["features"] = path
                elif "用户手册" in name:
                    docs["manual"] = path
                elif "源代码" in name:
                    docs["source"] = path
            if docs:
                groups.append({"folder": f"7/{folder.name}", "docs": docs})
    return groups


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(
        description="对历史材料根目录下全部材料跑一遍校验，作为脚本回归测试。"
    )
    parser.add_argument("root", type=Path, help="历史材料根目录")
    args = parser.parse_args(argv[1:])
    root = args.root
    groups = find_docs(root)
    print(f"发现 {len(groups)} 组材料\n")

    detected_any = 0
    for group in groups:
        print("=" * 78)
        print(f"### {group['folder']}")
        detected = False

        features = group["docs"].get("features")
        if features:
            result = check_fields.check(features)
            if result["问题"]:
                detected = True
                print(f"  [字数] {len(result['问题'])} 项不合规")
                for item in result["问题"][:3]:
                    print(f"         - {item}")
            else:
                print("  [字数] 全部合规")

            style = check_style.check(features, "features")
            if style["阻断问题"]:
                detected = True
                print(f"  [样式] {len(style['阻断问题'])} 项阻断")
                for item in style["阻断问题"][:3]:
                    print(f"         - {item}")

        manual = group["docs"].get("manual")
        if manual:
            style = check_style.check(manual, "manual")
            if style["阻断问题"]:
                detected = True
                print(f"  [手册] {len(style['阻断问题'])} 项阻断")
                for item in style["阻断问题"][:3]:
                    print(f"         - {item}")

        source = group["docs"].get("source")
        if source:
            style = check_style.check(source, "source")
            if style["阻断问题"]:
                detected = True
                print(f"  [源码] {len(style['阻断问题'])} 项阻断")
                for item in style["阻断问题"][:3]:
                    print(f"         - {item}")

        if features and manual and source:
            result = check_consistency.check(features, manual, source, None)
            if result["阻断问题"]:
                detected = True
                print(f"  [一致] {len(result['阻断问题'])} 项阻断")
                for item in result["阻断问题"][:3]:
                    print(f"         - {item}")
            else:
                print(
                    f"  [一致] 模块数 功能特点 {result['功能特点模块数']} / "
                    f"手册 {result['用户手册模块数']} / 源码文件 {result['源代码文件数']}"
                )

        if detected:
            detected_any += 1
        else:
            print("  >> 未检出任何问题（若为历史材料，需人工确认是否漏检）")

    print("=" * 78)
    print(f"\n检出问题的材料组：{detected_any}/{len(groups)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))