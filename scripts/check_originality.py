"""代码通用度与重复度检测。

软著审查会以「内容通用度、重复度较高」驳回，措辞指向两件不同的事：

1. **重复度**：代码里有大量雷同片段，像是同一份模板复制多份
2. **通用度**：代码只有增删改查这类谁都能写的骨架，缺少业务特有的实现

两项要分开测，因为改法不同：重复度靠抽取公共代码解决，
通用度只能靠补充真正有业务含义的算法。

判定阈值（基于多套材料实测标定，非拍脑袋）：

| 指标 | 合格线 | 说明 |
|---|---|---|
| 跨文件重复块 | < 5% | 5 行滑窗，跨文件命中即为重复块 |
| 业务逻辑占比 | > 35% | 服务+算法+模型行数 / 总行数 |
| 算法占比 | > 15% | 纯计算逻辑，不含界面与增删改查 |
| 页面占比 | < 45% | 页面代码过多说明重界面轻逻辑 |

用法：
    python check_originality.py <arkts 目录> [--json out.json]
"""

from __future__ import annotations

import hashlib
import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

# 5 行滑窗：太短会把普通语法判成重复，太长会漏掉实质雷同
WINDOW = 5

# 各指标的合格线
THRESHOLD_DUP_PERCENT = 5.0
THRESHOLD_ALGO_PERCENT = 15.0
THRESHOLD_PAGE_PERCENT = 45.0

# 业务逻辑目录（不含页面与公共基础）
BUSINESS_DIRS = ("service", "algorithm", "model", "repository", "domain", "core")

# 纯界面目录
PAGE_DIRS = ("pages", "view", "views", "component", "components", "ui")


def normalize(line: str) -> str:
    """归一化：去缩进与空白，只比较结构。"""
    return re.sub(r"\s+", "", line)


def is_trivial(line: str) -> bool:
    """判断是否为纯语法噪声行。

    ArkUI 的闭合花括号、空行等在任何文件里都相同，
    把它们计入重复会让所有工程都超过阈值，失去判定意义。
    这里只排除结构符号，保留所有有内容的行。
    """
    s = line.strip()
    if not s:
        return True
    if s in ("}", "};", ")", "});", "(() => {", "})"):
        return True
    return False


def collect(root: Path) -> tuple[dict[str, list[str]], dict[str, int]]:
    """读取所有源文件，返回「文件 -> 有效行」与「目录 -> 行数」。"""
    files: dict[str, list[str]] = {}
    dir_lines: dict[str, int] = defaultdict(int)

    for path in sorted(root.rglob("*.ets")):
        rel = path.relative_to(root).as_posix()
        try:
            raw = path.read_text(encoding="utf-8", errors="ignore").splitlines()
        except OSError:
            continue
        lines = [l for l in raw if l.strip()]
        if not lines:
            continue
        files[rel] = lines
        top = rel.split("/")[0] if "/" in rel else "."
        dir_lines[top] += len(lines)
    return files, dir_lines


def cross_file_duplicates(files: dict[str, list[str]]) -> tuple[int, float, Counter]:
    """统计跨文件重复块。

    单个文件内部重复不算重复度问题（可能是合理的相似分支）；
    跨文件出现相同 5 行结构才是「一份模板复制多份」的信号。
    纯语法噪声行不参与，否则任何工程都会超标。
    """
    blocks: dict[str, list[str]] = defaultdict(list)

    for name, lines in files.items():
        useful = [l for l in lines if not is_trivial(l)]
        for i in range(len(useful) - WINDOW + 1):
            chunk = useful[i:i + WINDOW]
            key = hashlib.md5(
                "\n".join(normalize(x) for x in chunk).encode()
            ).hexdigest()
            if name not in blocks[key]:
                blocks[key].append(name)

    dup_blocks = {k: v for k, v in blocks.items() if len(v) > 1}
    total_lines = sum(len(v) for v in files.values())
    dup_lines = sum(WINDOW for _ in dup_blocks)
    percent = dup_lines * 100 / total_lines if total_lines else 0.0

    pairs: Counter = Counter()
    for owners in dup_blocks.values():
        uniq = sorted(owners)
        for i in range(len(uniq)):
            for j in range(i + 1, len(uniq)):
                pairs[(uniq[i], uniq[j])] += 1

    return len(dup_blocks), percent, pairs


def boilerplate_ratio(files: dict[str, list[str]]) -> list[tuple[str, int, float]]:
    """统计通用骨架代码占比。

    这些模式是「谁都能写」的标志：单例、空校验、纯布局。
    占比过高说明代码缺少业务含量。
    """
    patterns = {
        "单例样板": r"static\s+getInstance",
        "空返回校验": r"return\s+Response\.fail",
        "纯布局声明": r"^\s*(Column|Row)\s*\(\s*\)\s*\{",
        "样式属性链": r"^\s*\.(fontSize|fontColor|width|height|margin|padding)\(",
    }
    total = sum(len(v) for v in files.values())
    rows = []
    for label, pattern in patterns.items():
        n = sum(
            1
            for lines in files.values()
            for l in lines
            if re.search(pattern, l)
        )
        rows.append((label, n, n * 100 / total if total else 0.0))
    return rows


def analyze(root: Path) -> dict:
    files, dir_lines = collect(root)
    if not files:
        return {"通过": False, "阻断问题": [f"{root} 下没有找到 .ets 源文件"]}

    total = sum(dir_lines.values())
    dup_count, dup_percent, pairs = cross_file_duplicates(files)

    algo = sum(v for k, v in dir_lines.items() if k in ("algorithm", "core"))
    page = sum(v for k, v in dir_lines.items() if k in PAGE_DIRS)
    business = sum(v for k, v in dir_lines.items() if k in BUSINESS_DIRS)

    algo_percent = algo * 100 / total if total else 0.0
    page_percent = page * 100 / total if total else 0.0
    business_percent = business * 100 / total if total else 0.0

    problems: list[str] = []
    warnings: list[str] = []

    if dup_percent >= THRESHOLD_DUP_PERCENT:
        problems.append(
            f"跨文件重复块占 {dup_percent:.1f}%，超过 {THRESHOLD_DUP_PERCENT}% 合格线"
            f"（{dup_count} 个重复块）。建议抽取公共方法或组件"
        )
    elif dup_percent >= THRESHOLD_DUP_PERCENT * 0.7:
        warnings.append(f"跨文件重复块 {dup_percent:.1f}%，接近合格线，建议再收敛一轮")

    if algo_percent < THRESHOLD_ALGO_PERCENT:
        problems.append(
            f"算法代码仅占 {algo_percent:.1f}%，低于 {THRESHOLD_ALGO_PERCENT}% 合格线。"
            "通用度高：只有增删改查没有业务计算，易被判为模板"
        )

    if page_percent > THRESHOLD_PAGE_PERCENT:
        warnings.append(
            f"页面代码占 {page_percent:.1f}%，超过 {THRESHOLD_PAGE_PERCENT}%，"
            "重界面轻逻辑会拉低独创性观感"
        )

    if business_percent < 35:
        warnings.append(
            f"业务逻辑（服务+算法+模型+仓储）占 {business_percent:.1f}%，"
            "建议提升到 35% 以上"
        )

    top_pairs = [
        {"文件A": a, "文件B": b, "共同块数": c}
        for (a, b), c in pairs.most_common(5)
    ]
    if top_pairs and top_pairs[0]["共同块数"] >= 8:
        warnings.append(
            f"「{top_pairs[0]['文件A']}」与「{top_pairs[0]['文件B']}」"
            f"有 {top_pairs[0]['共同块数']} 个共同块，重复度集中在这两个文件，优先优化"
        )

    return {
        "源文件数": len(files),
        "总行数": total,
        "跨文件重复块": dup_count,
        "重复块占比": round(dup_percent, 1),
        "算法占比": round(algo_percent, 1),
        "页面占比": round(page_percent, 1),
        "业务逻辑占比": round(business_percent, 1),
        "目录分布": dict(sorted(dir_lines.items(), key=lambda kv: -kv[1])),
        "最相似文件对": top_pairs,
        "骨架代码": [
            {"类型": label, "行数": n, "占比": round(p, 1)}
            for label, n, p in boilerplate_ratio(files)
        ],
        "阻断问题": problems,
        "提示": warnings,
        "通过": not problems,
    }


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        print("用法: python check_originality.py <源代码根目录> [--json out.json]",
              file=sys.stderr)
        return 2
    root = Path(argv[1])
    result = analyze(root)

    print(f"源文件 {result.get('源文件数')} 个 / {result.get('总行数')} 行")
    print()
    print("【重复度】")
    print(f"  跨文件重复块 {result.get('跨文件重复块')} 个，占比 "
          f"{result.get('重复块占比')}%（合格 < {THRESHOLD_DUP_PERCENT}%）")
    print()
    print("【通用度】")
    print(f"  算法占比 {result.get('算法占比')}%（合格 > {THRESHOLD_ALGO_PERCENT}%）")
    print(f"  业务逻辑占比 {result.get('业务逻辑占比')}%")
    print(f"  页面占比 {result.get('页面占比')}%（合格 < {THRESHOLD_PAGE_PERCENT}%）")
    print()
    print("【目录分布】")
    for k, v in (result.get("目录分布") or {}).items():
        print(f"  {k:<14} {v:5} 行")

    if result.get("最相似文件对"):
        print()
        print("【最相似文件对】")
        for row in result["最相似文件对"]:
            print(f"  {row['共同块数']:3} 块  {row['文件A']} <-> {row['文件B']}")

    if result.get("骨架代码"):
        print()
        print("【骨架代码占比】")
        for row in result["骨架代码"]:
            print(f"  {row['类型']:<10} {row['行数']:4} 行 ({row['占比']}%)")

    print()
    if result.get("阻断问题"):
        print("[阻断问题]")
        for item in result["阻断问题"]:
            print("  -", item)
    if result.get("提示"):
        print("[提示]")
        for item in result["提示"]:
            print("  -", item)
    if result.get("通过") and not result.get("提示"):
        print("通用度与重复度均在合格范围内。")

    if "--json" in argv:
        out = argv[argv.index("--json") + 1]
        Path(out).write_text(
            json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\nJSON 已写入 {out}")

    return 0 if result.get("通过") else 1


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))