"""High-resolution slide PNG & 3xN Contact Sheet renderer (PowerPoint COM primary + LibreOffice fallback)."""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

POWERPNT_DEFAULT = Path(r"C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE")


def _list_powerpnt_pids() -> set[int]:
    """Return currently running POWERPNT.EXE PIDs on Windows."""
    if sys.platform != "win32":
        return set()
    try:
        out = subprocess.check_output(
            ["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE", "/FO", "CSV", "/NH"],
            text=True,
            stderr=subprocess.DEVNULL,
            timeout=5,
        )
        pids: set[int] = set()
        for line in out.splitlines():
            parts = [p.strip().strip('"') for p in line.split(",")]
            if len(parts) >= 2 and parts[0].lower() == "powerpnt.exe" and parts[1].isdigit():
                pids.add(int(parts[1]))
        return pids
    except Exception:
        return set()


def _kill_pids(pids: set[int]) -> None:
    for pid in pids:
        try:
            subprocess.run(
                ["taskkill", "/PID", str(pid), "/F"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=5,
                check=False,
            )
        except Exception:
            pass


def _com_export_worker(
    pptx_path: Path,
    out_dir: Path,
    width: int,
    height: int,
) -> list[Path]:
    """In-process PowerPoint COM export worker (intended to run in an isolated child process)."""
    import comtypes  # type: ignore[import-untyped]
    import comtypes.client  # type: ignore[import-untyped]

    comtypes.CoInitialize()
    app = None
    pres = None
    png_paths: list[Path] = []
    try:
        app = comtypes.client.CreateObject("PowerPoint.Application")
        try:
            app.DisplayAlerts = 1  # ppAlertsNone
        except Exception:
            pass

        pres = app.Presentations.Open(
            str(pptx_path.resolve()),
            ReadOnly=True,
            Untitled=False,
            WithWindow=False,
        )
        for idx in range(1, pres.Slides.Count + 1):
            png_path = (out_dir / f"slide_{idx:02d}.png").resolve()
            pres.Slides(idx).Export(str(png_path), "PNG", width, height)
            if png_path.exists():
                png_paths.append(png_path)
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        # Avoid Release() RPC_E_DISCONNECTED warnings after app.Quit() by clearing via os._exit in CLI worker
    return png_paths


def _render_via_powerpoint_com(
    pptx_path: Path,
    out_dir: Path,
    width: int,
    height: int,
) -> list[Path]:
    """Render slide PNGs via isolated Windows PowerPoint COM subprocess with strict timeout & PID cleanup."""
    before_pids = _list_powerpnt_pids()
    try:
        subprocess.run(
            [
                sys.executable,
                "-m",
                "ca.qa.preview_renderer",
                str(pptx_path.resolve()),
                str(out_dir.resolve()),
                str(width),
                str(height),
            ],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=90,
        )
    finally:
        time.sleep(0.5)
        after_pids = _list_powerpnt_pids()
        orphans = after_pids - before_pids
        if orphans:
            time.sleep(1.0)
            still_alive = _list_powerpnt_pids() & orphans
            if still_alive:
                _kill_pids(still_alive)

    return sorted(out_dir.glob("slide_*.png"))


def _find_soffice() -> str | None:
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    default = Path(r"C:\Program Files\LibreOffice\program\soffice.exe")
    return str(default) if default.exists() else None


def _render_via_libreoffice(pptx_path: Path, out_dir: Path, width: int) -> list[Path]:
    """Cross-platform fallback: soffice --headless -> PDF -> pypdfium2 PNGs."""
    import pypdfium2 as pdfium

    soffice = _find_soffice()
    if not soffice:
        raise RuntimeError("Neither PowerPoint COM nor LibreOffice (soffice) is available.")

    tmp_pdf_dir = Path(tempfile.mkdtemp(prefix="ca_lo_"))
    try:
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(tmp_pdf_dir), str(pptx_path)],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=90,
        )
        pdf_path = tmp_pdf_dir / f"{pptx_path.stem}.pdf"
        if not pdf_path.exists():
            raise FileNotFoundError(f"LibreOffice did not produce PDF at {pdf_path}")

        pdf = pdfium.PdfDocument(str(pdf_path))
        png_paths: list[Path] = []
        try:
            for idx in range(len(pdf)):
                page = pdf[idx]
                page_w = page.get_width() or 960.0
                scale = width / page_w
                bitmap = page.render(scale=scale)
                pil_img = bitmap.to_pil()
                png_path = (out_dir / f"slide_{idx + 1:02d}.png").resolve()
                pil_img.save(png_path, format="PNG")
                png_paths.append(png_path)
        finally:
            pdf.close()
        return png_paths
    finally:
        shutil.rmtree(tmp_pdf_dir, ignore_errors=True)


def build_contact_sheet(
    slide_png_paths: list[Path],
    output_path: str | Path,
    cols: int = 3,
    thumb_width: int = 640,
) -> Path | None:
    """Assemble a 3xN panoramic contact sheet labeled with slide numbers for VLM review."""
    if not slide_png_paths:
        return None

    thumbs: list[Image.Image] = []
    thumb_h = 360
    for path in slide_png_paths:
        with Image.open(path) as img:
            rgb = img.convert("RGB")
            ratio = thumb_width / max(1, rgb.width)
            thumb_h = max(180, int(round(rgb.height * ratio)))
            thumbs.append(rgb.resize((thumb_width, thumb_h), Image.Resampling.LANCZOS))

    rows = (len(thumbs) + cols - 1) // cols
    pad = 24
    label_h = 28
    sheet_w = cols * thumb_width + (cols + 1) * pad
    sheet_h = rows * (thumb_h + label_h) + (rows + 1) * pad

    sheet = Image.new("RGB", (sheet_w, sheet_h), (241, 245, 249))
    draw = ImageDraw.Draw(sheet)
    try:
        font = ImageFont.truetype("segoeui.ttf", 16)
    except OSError:
        font = ImageFont.load_default()

    for idx, thumb in enumerate(thumbs):
        r = idx // cols
        c = idx % cols
        x = pad + c * (thumb_width + pad)
        y = pad + r * (thumb_h + label_h + pad)
        draw.text((x + 4, y + 2), f"Slide {idx + 1}", fill=(11, 37, 69), font=font)
        sheet.paste(thumb, (x, y + label_h))
        draw.rectangle([x, y + label_h, x + thumb_width - 1, y + label_h + thumb_h - 1], outline=(203, 213, 225), width=2)

    out = Path(output_path).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out, format="PNG")
    return out


def render_previews(
    pptx_path: str | Path,
    output_dir: str | Path,
    width: int = 1920,
    height: int = 1080,
) -> tuple[list[str], str | None, str]:
    """Render per-slide PNGs and a panoramic contact_sheet.png; return (pngs, contact_sheet, backend)."""
    target = Path(pptx_path).resolve()
    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    # Clear old slide_*.png
    for old in out_dir.glob("slide_*.png"):
        old.unlink(missing_ok=True)

    backend = "none"
    png_paths: list[Path] = []

    if sys.platform == "win32" and (POWERPNT_DEFAULT.exists() or shutil.which("powerpnt")):
        try:
            png_paths = _render_via_powerpoint_com(target, out_dir, width, height)
            backend = "powerpoint_com"
        except Exception:
            png_paths = []

    if not png_paths and _find_soffice():
        png_paths = _render_via_libreoffice(target, out_dir, width)
        backend = "libreoffice_pypdfium2"

    contact_sheet = build_contact_sheet(png_paths, out_dir / "contact_sheet.png") if png_paths else None
    return [str(p) for p in png_paths], (str(contact_sheet) if contact_sheet else None), backend


if __name__ == "__main__":
    if len(sys.argv) >= 5:
        _com_export_worker(
            Path(sys.argv[1]),
            Path(sys.argv[2]),
            int(sys.argv[3]),
            int(sys.argv[4]),
        )
        os._exit(0)
