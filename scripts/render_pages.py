"""DOCX 真实页数测量。

软著「每页不少于50行」与「不足60页须提交全部」两条规则都以真实渲染页数为准，
因此页数必须实测，不能靠段落数或内容量估算。

渲染通道按可靠性排序：
1. LibreOffice 渲染成 PDF 后数页
2. Word COM（Windows，需已安装 Office）直接取 ComputeStatistics
3. 都不可用时退回行数密度估算

结果中的 source 字段标明通道，避免把估算值当成实测值写进申请表。
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

SOFFICE_CANDIDATES = (
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/usr/bin/soffice",
    "/usr/local/bin/soffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
)


def find_soffice() -> str | None:
    env = os.environ.get("SOFFICE_PATH")
    if env and Path(env).exists():
        return env
    for candidate in SOFFICE_CANDIDATES:
        if Path(candidate).exists():
            return candidate
    return shutil.which("soffice")


def count_pdf_pages(pdf_path: Path) -> int:
    """数 PDF 页数。

    PDF 页对象形如 `/Type /Page`，而页树节点是 `/Type /Pages`；
    用 [^s] 排除页树节点可避免把节点数当页数。
    """
    data = pdf_path.read_bytes()
    return len(re.findall(rb"/Type\s*/Page[^s]", data))


def render_page_count(docx_path: Path) -> int | None:
    """用 LibreOffice 把 DOCX 渲染成 PDF 并返回页数；失败返回 None。"""
    soffice = find_soffice()
    if soffice is None:
        return None
    with tempfile.TemporaryDirectory(prefix="sc-pagecount-") as tmp:
        outdir = Path(tmp)
        profile = outdir / "profile"
        cmd = [
            soffice,
            "--headless",
            "--norestore",
            f"-env:UserInstallation={profile.as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(outdir),
            str(docx_path),
        ]
        try:
            subprocess.run(
                cmd,
                check=False,
                capture_output=True,
                timeout=300,
            )
        except (OSError, subprocess.SubprocessError):
            return None
        pdfs = list(outdir.glob("*.pdf"))
        if not pdfs:
            return None
        pages = count_pdf_pages(pdfs[0])
        return pages or None


def estimate_page_count(docx_path: Path) -> int | None:
    """按可打印高度 / 行距估算页数，仅作渲染不可用时的兜底。"""
    try:
        import docx
    except ImportError:
        return None
    document = docx.Document(str(docx_path))
    section = document.sections[0]
    usable_pt = (section.page_height - section.top_margin - section.bottom_margin) / 12700
    if usable_pt <= 0:
        return None

    total_pt = 0.0
    for paragraph in document.paragraphs:
        line_spacing = paragraph.paragraph_format.line_spacing
        if hasattr(line_spacing, "pt"):
            line_pt = line_spacing.pt
        elif line_spacing:
            line_pt = line_spacing * 12.0
        else:
            line_pt = 12.0
        total_pt += line_pt
    if total_pt <= 0:
        return None
    return max(1, round(total_pt / usable_pt))


def word_com_page_count(docx_path: Path) -> int | None:
    """用 Word COM 取页数（仅 Windows 且已安装 Office 时可用）。

    LibreOffice 可能未安装或被卸载，此时 Word COM 是可靠的第二通道。
    ComputeStatistics(2) 即 wdStatisticPages。

    实现方式是通过 PowerShell 调 COM，而不是 pywin32/comtypes：
    目标机器上未必装了这两个包，但 Windows 一定自带 PowerShell。
    """
    if sys.platform != "win32":
        return None

    script = (
        "$ErrorActionPreference='Stop';"
        "$w=New-Object -ComObject Word.Application;"
        "$w.Visible=$false;$w.DisplayAlerts=0;"
        f"$d=$w.Documents.Open('{docx_path}', $false, $true, $false);"
        "Start-Sleep -Milliseconds 900;"
        "$pg=$d.ComputeStatistics(2);"
        # 先把页数写到标准输出，再做清理。
        # Word 的 Quit/Close 在文档已关闭时常抛 RPC 异常（0x800706BE），
        # 若先清理后输出，异常会让整条命令返回非零、页数丢失。
        "Write-Output $pg;"
        "try{$d.Close(0)}catch{};"
        "try{$w.Quit()}catch{}"
    )
    try:
        completed = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
            capture_output=True,
            text=True,
            timeout=180,
        )
    except (OSError, subprocess.SubprocessError):
        return None
    # 不判 returncode：Word 退出阶段的 RPC 异常会让 PowerShell 返回非零，
    # 但页数在此之前已经写入标准输出。只要解析到数字即视为成功。
    for line in reversed(completed.stdout.strip().splitlines()):
        line = line.strip()
        if line.isdigit():
            value = int(line)
            return value or None
    return None


def measure(docx_path: Path, allow_estimate: bool = True) -> dict:
    """返回 {pages, source, reliable}。

    source 取值：render（LibreOffice）/ word（Word COM）/ estimate / none。
    render 与 word 都算实测通道，estimate 仅供过渡参考。
    """
    docx_path = Path(docx_path)
    if not docx_path.exists():
        return {"pages": None, "source": "none", "reliable": False, "path": str(docx_path)}
    pages = render_page_count(docx_path)
    if pages is not None:
        return {"pages": pages, "source": "render", "reliable": True, "path": str(docx_path)}
    pages = word_com_page_count(docx_path)
    if pages is not None:
        return {"pages": pages, "source": "word", "reliable": True, "path": str(docx_path)}
    if allow_estimate:
        pages = estimate_page_count(docx_path)
        if pages is not None:
            return {"pages": pages, "source": "estimate", "reliable": False, "path": str(docx_path)}
    return {"pages": None, "source": "none", "reliable": False, "path": str(docx_path)}


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        print("用法: python render_pages.py <docx> [docx...]", file=sys.stderr)
        return 2
    exit_code = 0
    for arg in argv[1:]:
        result = measure(Path(arg))
        pages = result["pages"]
        print(f"{Path(arg).name}\t{pages}\t{result['source']}")
        if result["source"] not in ("render", "word"):
            exit_code = 1
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))