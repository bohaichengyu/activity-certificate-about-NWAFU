# -*- coding: utf-8 -*-
"""用本机 Word（COM）把 docx 导出 PDF。

不依赖第三方包：生成临时 PowerShell 脚本调用 Word COM。
没有安装 Word 时抛 CertError，调用方应降级为“仅生成 Word”。
"""
from __future__ import annotations

import os
import subprocess
import tempfile

from . import CertError

_PS = r"""param([string]$In, [string]$Out)
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
  $doc = $word.Documents.Open($In, $false, $true)
  try {
    $doc.ExportAsFixedFormat($Out, 17)
  } finally {
    $doc.Close([ref]0)
  }
} finally {
  $word.Quit()
}
"""


def export_pdf(docx_path: str, pdf_path: str | None = None) -> str:
    docx_path = os.path.abspath(docx_path)
    if not os.path.isfile(docx_path):
        raise CertError(f"找不到要转换的文件：{docx_path}")
    if pdf_path is None:
        pdf_path = os.path.splitext(docx_path)[0] + ".pdf"
    pdf_path = os.path.abspath(pdf_path)

    fd, ps1 = tempfile.mkstemp(suffix=".ps1")
    os.close(fd)
    try:
        with open(ps1, "w", encoding="utf-8-sig") as f:
            f.write(_PS)
        try:
            proc = subprocess.run(
                [
                    "powershell", "-NoProfile", "-NonInteractive",
                    "-ExecutionPolicy", "Bypass", "-File", ps1, docx_path, pdf_path,
                ],
                capture_output=True,
                timeout=60,
            )
        except FileNotFoundError as exc:
            raise CertError("系统里没有找到 PowerShell，无法导出 PDF。") from exc
        except subprocess.TimeoutExpired as exc:
            raise CertError(
                "导出 PDF 超时：本机 Word 可能没有激活、正在弹窗或已被占用。\n"
                "可以先关掉 Word 重试，或直接打开生成的文档手动另存为 PDF。"
            ) from exc
    finally:
        try:
            os.remove(ps1)
        except OSError:
            pass

    if proc.returncode != 0 or not os.path.isfile(pdf_path):
        detail = _decode(proc.stderr) or _decode(proc.stdout)
        raise CertError(
            "导出 PDF 失败：本机可能未安装 Microsoft Word。\n"
            "可以先用 Word/WPS 打开生成的文档，手动另存为 PDF。\n"
            f"（{detail.strip()[:300]}）"
        )
    return pdf_path


def _decode(raw: bytes) -> str:
    for enc in ("utf-8", "gbk", "utf-16-le"):
        try:
            return raw.decode(enc, errors="strict")
        except Exception:
            continue
    return raw.decode("utf-8", errors="replace")
