"""核验 PDF 是否与 DOCX 内容一致。

时间戳只能说明「谁后写」，不能说明「内容对不对」。
PDF 比 DOCX 新是正常的导出顺序；PDF 比 DOCX 旧才是有问题的信号。
但即便时间戳正常，仍可能导出了错误的版本，所以必须比对内容。

检查三件事：
1. 页数是否与申报值一致
2. 关键内容（软件名、章节、模块名）是否都在
3. DOCX 里的每个段落能否在 PDF 中找到——这是抓「用旧 PDF 冒充」最直接的办法

用法：
    python verify_pdf_sync.py <docx> <pdf> [--expect-pages N] [--json out.json]
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path


def docx_paragraphs(path: Path) -> list[str]:
    """取 DOCX 全部可见文本（含表格单元格）。"""
    import docx

    d = docx.Document(str(path))
    out = [p.text.strip() for p in d.paragraphs if p.text.strip()]
    for table in d.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    out.append(cell.text.strip())
    return out


def pdf_text(path: Path) -> tuple[int, str]:
    """取 PDF 页数与全文。"""
    from pypdf import PdfReader

    reader = PdfReader(str(path))
    pages = len(reader.pages)
    chunks = []
    for pg in reader.pages:
        try:
            chunks.append(pg.extract_text() or "")
        except Exception:
            chunks.append("")
    return pages, "\n".join(chunks)


def squash(text: str) -> str:
    """去掉所有空白，规避 PDF 提取时的换行差异。"""
    return re.sub(r"\s+", "", text)


def verify(docx_path: Path, pdf_path: Path, expect_pages: int | None) -> dict:
    problems: list[str] = []
    warnings: list[str] = []

    if not docx_path.exists():
        return {"通过": False, "阻断问题": [f"DOCX 不存在：{docx_path}"]}
    if not pdf_path.exists():
        return {"通过": False, "阻断问题": [f"PDF 不存在：{pdf_path}"]}

    # 时间戳只做提示，不作为判据
    docx_mtime = docx_path.stat().st_mtime
    pdf_mtime = pdf_path.stat().st_mtime
    if pdf_mtime < docx_mtime:
        problems.append(
            "PDF 修改时间早于 DOCX，说明 DOCX 改过而 PDF 没重新导出"
        )

    paras = docx_paragraphs(docx_path)
    pages, text = pdf_text(pdf_path)
    flat = squash(text)

    if expect_pages is not None and pages != expect_pages:
        problems.append(f"PDF 页数 {pages} 与申报值 {expect_pages} 不一致")

    # 逐段核对：DOCX 的段落必须能在 PDF 里找到
    missing: list[str] = []
    checked = 0
    for para in paras:
        key = squash(para)
        if len(key) < 8:
            continue
        checked += 1
        if key not in flat:
            missing.append(para)
            if len(missing) >= 10:
                break

    if missing:
        problems.append(
            f"{len(missing)} 个段落存在于 DOCX 但不在 PDF 中，PDF 可能是旧版："
            + " | ".join(m[:40] for m in missing[:3])
        )

    if len(text.strip()) < 200:
        warnings.append("PDF 提取到的文本很少，可能是扫描件或字体无法提取")

    return {
        "docx": str(docx_path),
        "pdf": str(pdf_path),
        "PDF 页数": pages,
        "申报页数": expect_pages,
        "DOCX 段落数": len(paras),
        "参与核对段落数": checked,
        "PDF 缺失段落数": len(missing),
        "PDF 文本长度": len(text),
        "阻断问题": problems,
        "提示": warnings,
        "通过": not problems,
    }


def main(argv: list[str]) -> int:
    if len(argv) < 3:
        print("用法: python verify_pdf_sync.py <docx> <pdf> [--expect-pages N] [--json out.json]",
              file=sys.stderr)
        return 2

    expect = None
    if "--expect-pages" in argv:
        expect = int(argv[argv.index("--expect-pages") + 1])

    result = verify(Path(argv[1]), Path(argv[2]), expect)

    print(f"文件：{Path(argv[1]).name}")
    print(f"  PDF 页数 {result.get('PDF 页数')}"
          + (f"（申报 {result.get('申报页数')}）" if result.get("申报页数") else ""))
    print(f"  DOCX 段落 {result.get('DOCX 段落数')} 个，"
          f"核对 {result.get('参与核对段落数')} 个，"
          f"PDF 缺失 {result.get('PDF 缺失段落数')} 个")

    if result.get("阻断问题"):
        print("\n[阻断问题]")
        for item in result["阻断问题"]:
            print("  -", item)
    if result.get("提示"):
        print("\n[提示]")
        for item in result["提示"]:
            print("  -", item)
    if result.get("通过") and not result.get("提示"):
        print("\nPDF 与 DOCX 内容一致。")

    if "--json" in argv:
        out = argv[argv.index("--json") + 1]
        Path(out).write_text(
            json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    return 0 if result.get("通过") else 1


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))