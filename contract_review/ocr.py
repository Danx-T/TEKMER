"""Local CPU OCR adapter with native Turkish support.

Backend priority:
1. Windows built-in WinRT OCR (Turkish 'tr' recognizer, fast & accurate, zero extra install)
2. Tesseract CLI with Turkish ('tur') traineddata (cross-platform if installed)
3. RapidOCR (PP-OCRv5 Latin fallback if neither native engine is available)
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

_RAPID_ENGINE: Any = None

_WINRT_OCR_SCRIPT = r"""
param([string]$ImagePath)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]
function Await($WinRtTask, $ResultType) {
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}
[Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime] | Out-Null
[Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
[Windows.Globalization.Language, Windows.Globalization, ContentType=WindowsRuntime] | Out-Null

$ocr = $null
foreach ($lang in [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages) {
    if ($lang.LanguageTag -like 'tr*') {
        $ocr = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
        break
    }
}
if ($null -eq $ocr) {
    $ocr = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
}
if ($null -eq $ocr) {
    exit 2
}

$sf = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($ImagePath)) ([Windows.Storage.StorageFile])
$stream = Await ($sf.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
try {
    $dec = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bmp = Await ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $res = Await ($ocr.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
    foreach ($line in $res.Lines) {
        [Console]::Out.WriteLine($line.Text)
    }
} finally {
    $stream.Dispose()
}
"""


def _ocr_windows_winrt(png_bytes: bytes) -> str | None:
    if sys.platform != "win32":
        return None
    ps = shutil.which("powershell")
    if not ps:
        return None

    tmp_img = None
    tmp_ps1 = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as f_img:
            f_img.write(png_bytes)
            tmp_img = Path(f_img.name)
        with tempfile.NamedTemporaryFile("w", suffix=".ps1", encoding="utf-8", delete=False) as f_ps:
            f_ps.write(_WINRT_OCR_SCRIPT)
            tmp_ps1 = Path(f_ps.name)

        proc = subprocess.run(
            [ps, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(tmp_ps1), str(tmp_img)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=30,
        )
        if proc.returncode != 0:
            return None
        lines = [line.strip() for line in proc.stdout.splitlines() if line.strip()]
        return "\n".join(lines)
    except Exception:
        return None
    finally:
        for p in (tmp_img, tmp_ps1):
            if p and p.exists():
                try:
                    os.unlink(p)
                except OSError:
                    pass


def _ocr_tesseract(png_bytes: bytes) -> str | None:
    exe = shutil.which("tesseract")
    if not exe:
        return None
    try:
        proc = subprocess.run(
            [exe, "stdin", "stdout", "-l", "tur", "--psm", "6"],
            input=png_bytes,
            capture_output=True,
            timeout=30,
        )
        if proc.returncode != 0:
            return None
        text = proc.stdout.decode("utf-8", errors="replace")
        lines = [line.strip() for line in text.splitlines() if line.strip()]
        return "\n".join(lines)
    except Exception:
        return None


def _ocr_rapidocr(png_bytes: bytes) -> str:
    global _RAPID_ENGINE
    if _RAPID_ENGINE is None:
        try:
            from rapidocr import LangRec, ModelType, OCRVersion, RapidOCR
        except ImportError as exc:
            raise RuntimeError(
                "No local OCR backend found (Windows OCR, Tesseract 'tur', or rapidocr)."
            ) from exc

        _RAPID_ENGINE = RapidOCR(
            params={
                "Global.log_level": "warning",
                "Rec.lang_type": LangRec.LATIN,
                "Rec.ocr_version": OCRVersion.PPOCRV5,
                "Rec.model_type": ModelType.MOBILE,
            }
        )
    output = _RAPID_ENGINE(png_bytes)
    txts = getattr(output, "txts", None) or ()
    lines = [str(line).strip() for line in txts if str(line).strip()]
    return "\n".join(lines)


def ocr_image_bytes(png_bytes: bytes, page_no: int = 0) -> str:
    """Run local OCR on PNG bytes using the best available Turkish-capable backend."""
    _ = page_no
    for backend in (_ocr_windows_winrt, _ocr_tesseract):
        result = backend(png_bytes)
        if result is not None:
            return result
    return _ocr_rapidocr(png_bytes)
