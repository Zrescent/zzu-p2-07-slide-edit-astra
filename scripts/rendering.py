"""Real presentation rendering and deterministic preview comparison."""
from __future__ import annotations

import json
import os
from pathlib import Path
import shutil
import subprocess

from PIL import Image, ImageChops, ImageDraw



class RenderError(RuntimeError):
    pass


def powerpoint_helper() -> Path | None:
    configured = os.environ.get("ACADEMIC_PPT_POWERPOINT_HELPER")
    if not configured:
        return None
    helper = Path(configured).resolve()
    if not helper.is_file():
        raise RenderError("The configured external PowerPoint helper does not exist.")
    try:
        helper.relative_to(Path(__file__).resolve().parents[1])
    except ValueError:
        return helper
    raise RenderError("The PowerPoint helper must remain outside the installed Skill package.")


def select_backend(requested: str) -> str | None:
    if requested == "none":
        return None
    if requested == "powerpoint":
        if os.name != "nt" or not shutil.which("powershell.exe") or powerpoint_helper() is None:
            raise RenderError("PowerPoint backend requires Windows PowerShell and an external helper for local testing.")
        return "powerpoint"
    if requested == "libreoffice":
        if not shutil.which("soffice"):
            raise RenderError("LibreOffice backend requested but soffice is not on PATH.")
        return "libreoffice"
    if requested != "auto":
        raise RenderError(f"Unknown render backend: {requested}")
    if shutil.which("soffice"):
        return "libreoffice"
    if os.name == "nt" and shutil.which("powershell.exe") and powerpoint_helper() is not None:
        return "powerpoint"
    return None


def render_pdf(pptx_path: Path, pdf_path: Path, backend: str, work_dir: Path, timeout: int = 240) -> dict:
    pptx_path = pptx_path.resolve()
    pdf_path = pdf_path.resolve()
    work_dir.mkdir(parents=True, exist_ok=True)
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    if pdf_path.exists():
        pdf_path.unlink()
    if backend == "powerpoint":
        script = powerpoint_helper()
        if script is None:
            raise RenderError("No external PowerPoint helper was configured.")
        layout_json = work_dir / "powerpoint-layout.json"
        if layout_json.exists():
            layout_json.unlink()
        command = [
            "powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
            "-File", str(script), "-InputPptx", str(pptx_path),
            "-OutputPdf", str(pdf_path), "-LayoutJson", str(layout_json),
        ]
    elif backend == "libreoffice":
        produced = pdf_path.parent / f"{pptx_path.stem}.pdf"
        if produced != pdf_path and produced.exists():
            produced.unlink()
        command = [
            shutil.which("soffice") or "soffice", "--headless", "--convert-to", "pdf",
            "--outdir", str(pdf_path.parent), str(pptx_path),
        ]
        layout_json = None
    else:
        raise RenderError(f"Unsupported renderer: {backend}")
    try:
        completed = subprocess.run(command, capture_output=True, text=True, timeout=timeout)
    except (subprocess.TimeoutExpired, OSError) as error:
        raise RenderError(f"Renderer process failed: {type(error).__name__}: {error}") from error
    if completed.returncode != 0:
        raise RenderError(
            f"Renderer exited {completed.returncode}: {completed.stdout[-2000:]} {completed.stderr[-2000:]}"
        )
    if backend == "libreoffice":
        produced = pdf_path.parent / f"{pptx_path.stem}.pdf"
        if produced != pdf_path and produced.exists():
            produced.replace(pdf_path)
    if not pdf_path.is_file() or pdf_path.stat().st_size == 0:
        raise RenderError(f"Renderer returned success but did not create {pdf_path}")
    import pymupdf
    with pymupdf.open(pdf_path) as document:
        page_count = len(document)
    if page_count < 1:
        raise RenderError("Rendered PDF has no pages.")
    return {
        "backend": backend,
        "command": command,
        "pdf": str(pdf_path),
        "page_count": page_count,
        "layout_json": str(layout_json) if layout_json and layout_json.exists() else None,
        "stdout": completed.stdout[-2000:],
        "stderr": completed.stderr[-2000:],
    }


def pdf_to_pngs(pdf_path: Path, preview_dir: Path, dpi: int = 144) -> list[dict]:
    preview_dir.mkdir(parents=True, exist_ok=True)
    for old in preview_dir.glob("slide-*.png"):
        old.unlink()
    records = []
    import pymupdf
    with pymupdf.open(pdf_path) as document:
        for index, page in enumerate(document, start=1):
            target = preview_dir / f"slide-{index:03d}.png"
            pixmap = page.get_pixmap(dpi=dpi, alpha=False)
            pixmap.save(target)
            records.append({
                "slide": index,
                "path": str(target),
                "width": pixmap.width,
                "height": pixmap.height,
                "dpi": dpi,
            })
    return records


def compare_png(before_path: Path, after_path: Path, allowed_boxes: list[tuple[int, int, int, int]] | None = None) -> dict:
    with Image.open(before_path) as before_image, Image.open(after_path) as after_image:
        before = before_image.convert("RGB")
        after = after_image.convert("RGB")
        if before.size != after.size:
            return {
                "before": before_path.name,
                "after": after_path.name,
                "size_mismatch": True,
                "changed_fraction": 1.0,
                "changed_pixels": before.size[0] * before.size[1],
                "unauthorized_changed_pixels": before.size[0] * before.size[1],
                "unauthorized_changed_fraction": 1.0,
                "total_pixels": before.size[0] * before.size[1],
            }
        difference = ImageChops.difference(before, after)
        red, green, blue = difference.split()
        mask = ImageChops.lighter(ImageChops.lighter(red, green), blue)
        histogram = mask.histogram()
        changed = sum(histogram[1:])
        total = before.size[0] * before.size[1]
        allowed_mask = Image.new("L", before.size, 0)
        draw = ImageDraw.Draw(allowed_mask)
        for box in allowed_boxes or []:
            clipped = (
                max(0, box[0]), max(0, box[1]),
                min(before.size[0] - 1, box[2]), min(before.size[1] - 1, box[3]),
            )
            if clipped[2] >= clipped[0] and clipped[3] >= clipped[1]:
                draw.rectangle(clipped, fill=255)
        unauthorized_mask = ImageChops.multiply(mask, ImageChops.invert(allowed_mask))
        unauthorized_histogram = unauthorized_mask.histogram()
        unauthorized_changed = sum(unauthorized_histogram[1:])
        return {
            "before": before_path.name,
            "after": after_path.name,
            "size_mismatch": False,
            "changed_pixels": changed,
            "total_pixels": total,
            "changed_fraction": changed / total if total else 0.0,
            "unauthorized_changed_pixels": unauthorized_changed,
            "unauthorized_changed_fraction": unauthorized_changed / total if total else 0.0,
            "unauthorized_difference_bbox": unauthorized_mask.getbbox(),
            "allowed_boxes": list(allowed_boxes or []),
            "max_channel_delta": next((i for i in range(255, -1, -1) if histogram[i]), 0),
            "difference_bbox": mask.getbbox(),
        }


def compare_preview_sets(before_dir: Path, after_dir: Path, boxes_by_slide: dict[int, list[tuple[int, int, int, int]]] | None = None) -> list[dict]:
    before_files = sorted(before_dir.glob("slide-*.png"))
    after_files = sorted(after_dir.glob("slide-*.png"))
    if len(before_files) != len(after_files):
        raise RenderError(
            f"Preview page count differs: before={len(before_files)}, after={len(after_files)}"
        )
    comparisons = []
    for index, (before, after) in enumerate(zip(before_files, after_files), start=1):
        if before.name != after.name:
            raise RenderError(f"Preview ordering differs near page {index}.")
        record = compare_png(before, after, (boxes_by_slide or {}).get(index, []))
        record["slide"] = index
        comparisons.append(record)
    return comparisons


def load_layout_metrics(metadata: dict) -> list:
    path = metadata.get("layout_json")
    if not path:
        return []
    layout_path = Path(path)
    if not layout_path.exists():
        return []
    return json.loads(layout_path.read_text(encoding="utf-8-sig"))

