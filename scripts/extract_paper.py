"""Full-paper text, page-render, caption and figure-candidate extraction."""
from __future__ import annotations

import re
import shutil
import subprocess
from pathlib import Path
from typing import Any

import pymupdf

from ps_common import SOURCE_SCHEMA, CaseRun, input_record, sha256, utc_now, write_json, write_text

CAPTION_RE = re.compile(r"\b(Figure|Fig\.?|Table)\s+([A-Za-z]?\d+[A-Za-z0-9.\-]*)", re.IGNORECASE)


def canonical_label(text: str) -> tuple[str, str] | None:
    match = CAPTION_RE.search(text)
    if not match:
        return None
    raw_kind, number = match.groups()
    kind = "Table" if raw_kind.casefold().startswith("table") else "Figure"
    return kind, f"{kind} {number.rstrip('.')}"


def _blocks(page: pymupdf.Page) -> list[dict[str, Any]]:
    records = []
    for block in page.get_text("blocks", sort=True):
        if len(block) < 7 or block[6] != 0:
            continue
        text = re.sub(r"\s+", " ", block[4]).strip()
        if text:
            records.append({"bbox": [round(float(v), 2) for v in block[:4]], "text": text})
    return records


def _image_regions(page: pymupdf.Page) -> list[dict[str, Any]]:
    regions = []
    page_area = max(page.rect.width * page.rect.height, 1.0)
    for info in page.get_image_info(hashes=False):
        rect = pymupdf.Rect(info["bbox"])
        if rect.is_empty or rect.width < 12 or rect.height < 12:
            continue
        area_ratio = rect.width * rect.height / page_area
        if area_ratio < 0.001:
            continue
        regions.append({"bbox": [float(v) for v in rect], "area_ratio": area_ratio})
    return regions


def _caption_region(caption: dict[str, Any], images: list[dict[str, Any]],
                    used: set[int], page: pymupdf.Page) -> tuple[pymupdf.Rect | None, str, int | None]:
    cap = pymupdf.Rect(caption["bbox"])
    best = None
    for index, image in enumerate(images):
        if index in used:
            continue
        rect = pymupdf.Rect(image["bbox"])
        gap = cap.y0 - rect.y1
        if gap < -8 or gap > page.rect.height * 0.65:
            continue
        horizontal = max(0.0, min(cap.x1, rect.x1) - max(cap.x0, rect.x0))
        center_penalty = 0.0 if horizontal > 0 else abs(cap.x0 - rect.x0) / max(page.rect.width, 1)
        score = max(gap, 0) / max(page.rect.height, 1) + center_penalty - min(image["area_ratio"], 1) * 0.15
        if best is None or score < best[0]:
            best = (score, rect, index)
    if best is not None:
        return best[1], "caption_nearest_raster_or_vector_placement", best[2]

    # Vector-only figures have no image placement. A conservative drawing union is a candidate,
    # never an authoritative figure: the agent must inspect the page render before use.
    drawings = []
    try:
        for drawing in page.get_drawings():
            rect = pymupdf.Rect(drawing["rect"])
            gap = cap.y0 - rect.y1
            if -4 <= gap <= page.rect.height * 0.45 and rect.width > 3 and rect.height > 3:
                drawings.append(rect)
    except Exception:
        drawings = []
    if len(drawings) >= 3:
        union = drawings[0]
        for rect in drawings[1:]:
            union |= rect
        if union.width >= 40 and union.height >= 30:
            return union, "caption_adjacent_vector_union_unverified", None
    return None, "caption_without_localized_visual", None


def _ocr_page(png_path: Path, timeout: int = 60) -> tuple[str, str]:
    executable = shutil.which("tesseract")
    if not executable:
        return "", "unavailable:tesseract-not-on-PATH"
    try:
        process = subprocess.run([executable, str(png_path), "stdout", "-l", "eng"],
                                 capture_output=True, text=True, timeout=timeout, check=False)
        if process.returncode == 0:
            return process.stdout.strip(), "applied:tesseract-eng"
        return "", "failed:" + (process.stderr.strip()[:300] or f"exit-{process.returncode}")
    except Exception as exc:
        return "", f"failed:{type(exc).__name__}:{exc}"


def extract_case(run: CaseRun, ocr: str = "auto", dpi: int = 144) -> dict[str, Any]:
    paper = run.inputs.get("paper")
    if paper is None:
        raise FileNotFoundError("未发现论文 PDF；请在 /input/case.json 的 paper/paper_pdf 字段指定实际文件")
    if paper.suffix.casefold() != ".pdf":
        raise ValueError("主论文必须是 PDF")
    if ocr not in {"auto", "off", "required"}:
        raise ValueError("ocr 仅支持 auto/off/required")

    page_dir = run.work / "page-renders"
    text_dir = run.work / "paper-text"
    asset_dir = run.work / "assets"
    for directory in (page_dir, text_dir, asset_dir):
        directory.mkdir(parents=True, exist_ok=True)

    pages: list[dict[str, Any]] = []
    figures: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    markdown = [f"# Extracted paper text\n\nSource: `{paper.name}`\n"]
    low_text_pages = []
    with pymupdf.open(paper) as document:
        metadata = {k: v for k, v in (document.metadata or {}).items() if v}
        for page_index, page in enumerate(document):
            page_number = page_index + 1
            text = page.get_text("text", sort=True).strip()
            png_path = page_dir / f"page-{page_number:03d}.png"
            pixmap = page.get_pixmap(matrix=pymupdf.Matrix(dpi / 72, dpi / 72), alpha=False)
            pixmap.save(png_path)
            ocr_status = "not-needed"
            if len(text) < 40 and ocr != "off":
                text, ocr_status = _ocr_page(png_path)
                if ocr == "required" and not text:
                    raise RuntimeError(f"第 {page_number} 页需要 OCR，但 OCR 不可用或失败: {ocr_status}")
            if len(text) < 40:
                low_text_pages.append(page_number)
                ocr_status = ocr_status if ocr_status.startswith(("applied", "failed", "unavailable")) else "insufficient-text"
            text_path = text_dir / f"page-{page_number:03d}.txt"
            write_text(text_path, text + "\n")
            markdown.append(f"\n\n<!-- PDF_PAGE {page_number} -->\n\n## PDF page {page_number}\n\n{text}\n")
            blocks = _blocks(page)
            images = _image_regions(page)
            captions = []
            used_images: set[int] = set()
            for block in blocks:
                parsed = canonical_label(block["text"])
                if not parsed:
                    continue
                kind, label = parsed
                caption_record = {"label": label, "caption": block["text"], "bbox": block["bbox"]}
                captions.append(caption_record)
                ordinal = sum(1 for item in figures if item["page"] == page_number) + 1
                if kind == "Table":
                    tables.append({
                        "asset_id": f"tbl_p{page_number:02d}_{ordinal:02d}", "page": page_number,
                        "label": label, "caption": block["text"], "bbox": block["bbox"],
                        "source_type": "paper_caption", "needs_visual_review": True,
                    })
                    continue
                rect, method, image_index = _caption_region(block, images, used_images, page)
                asset_id = f"fig_p{page_number:02d}_{ordinal:02d}"
                record = {
                    "asset_id": asset_id, "page": page_number, "label": label,
                    "caption": block["text"], "caption_bbox": block["bbox"],
                    "source_type": "paper_original_figure_candidate", "extraction_method": method,
                    "needs_visual_review": True, "image_path": None,
                }
                if rect is not None:
                    clip = (rect + (-4, -4, 4, 4)) & page.rect
                    figure_path = asset_dir / f"{asset_id}.png"
                    figure_pixmap = page.get_pixmap(matrix=pymupdf.Matrix(3, 3), clip=clip, alpha=False)
                    if figure_pixmap.width >= 30 and figure_pixmap.height >= 30:
                        figure_pixmap.save(figure_path)
                        record.update({
                            "image_path": str(figure_path.relative_to(run.work)).replace("\\", "/"),
                            "bbox": [round(float(v), 2) for v in clip],
                            "pixel_size": [figure_pixmap.width, figure_pixmap.height],
                            "sha256": sha256(figure_path),
                        })
                        if image_index is not None:
                            used_images.add(image_index)
                figures.append(record)
            # Preserve unmatched visual placements as candidates, without inventing figure labels.
            for index, image in enumerate(images):
                if index in used_images:
                    continue
                rect = pymupdf.Rect(image["bbox"])
                if rect.width < 40 or rect.height < 30:
                    continue
                asset_id = f"candidate_p{page_number:02d}_{index + 1:02d}"
                figure_path = asset_dir / f"{asset_id}.png"
                clip = (rect + (-3, -3, 3, 3)) & page.rect
                pix = page.get_pixmap(matrix=pymupdf.Matrix(3, 3), clip=clip, alpha=False)
                pix.save(figure_path)
                figures.append({
                    "asset_id": asset_id, "page": page_number, "label": None, "caption": None,
                    "bbox": [round(float(v), 2) for v in clip],
                    "source_type": "unlabeled_visual_candidate", "extraction_method": "unmatched_image_placement",
                    "needs_visual_review": True, "image_path": str(figure_path.relative_to(run.work)).replace("\\", "/"),
                    "pixel_size": [pix.width, pix.height], "sha256": sha256(figure_path),
                })
            pages.append({
                "page": page_number, "text_path": str(text_path.relative_to(run.work)).replace("\\", "/"),
                "render_path": str(png_path.relative_to(run.work)).replace("\\", "/"),
                "render_sha256": sha256(png_path), "characters": len(text),
                "ocr_status": ocr_status, "width_pt": page.rect.width, "height_pt": page.rect.height,
                "captions": captions,
            })

    source_map = {
        "schema_version": SOURCE_SCHEMA,
        "created_at": utc_now(),
        "paper": input_record(paper),
        "metadata": metadata,
        "page_count": len(pages),
        "dpi": dpi,
        "pages": pages,
        "figures": figures,
        "tables": tables,
        "review_protocol": "Inspect page-renders and asset PNGs; record accepted labels/crops in work/asset-review.json. Do not treat candidates as verified figures.",
    }
    write_json(run.work / "source-map.json", source_map)
    write_text(run.work / "paper.md", "".join(markdown))
    write_json(run.work / "extraction-report.json", {
        "page_count": len(pages), "low_text_pages": low_text_pages,
        "figure_candidates": len(figures), "table_captions": len(tables),
        "requires_ocr_review": [p["page"] for p in pages if p["ocr_status"] != "not-needed"],
        "unlocalized_figures": [f["asset_id"] for f in figures if f.get("label") and not f.get("image_path")],
        "unlabeled_candidates": [f["asset_id"] for f in figures if not f.get("label")],
    })
    run.state["sources"] = [{"source_id": "paper", "role": "main_paper", **input_record(paper)}]
    run.state["source_map"] = str((run.work / "source-map.json").resolve())
    run.state["paper_text"] = str((run.work / "paper.md").resolve())
    run.add_limitations([
        "图像是候选抽取结果；必须结合页面渲染与图注在 asset-review.json 中确认后才能进入幻灯片。",
        "PDF 页码按文件从 1 计数，不等同于论文印刷页码；印刷页码仅在能核实时另记。",
    ])
    if low_text_pages:
        run.add_limitations([f"以下 PDF 页文本不足或依赖 OCR，需人工核对: {low_text_pages}"])
    run.set_stage("extract", "completed", pages=len(pages), figure_candidates=len(figures),
                  paper_sha256=source_map["paper"]["sha256"])
    return source_map
