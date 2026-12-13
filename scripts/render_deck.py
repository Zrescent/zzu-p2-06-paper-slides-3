"""Real application rendering: PPTX -> PDF -> PNG, never a parallel fake preview."""
from __future__ import annotations

import os
import shutil
import subprocess
from pathlib import Path
from typing import Any

import pymupdf
from PIL import Image, ImageDraw

from ps_common import CaseRun, contract_output, normalize_text, read_json, sha256, utc_now, write_json


def _renderer(work: Path) -> tuple[str, list[str]] | None:
    office = shutil.which("soffice") or shutil.which("libreoffice")
    if office:
        profile = work / "libreoffice-profile"
        profile.mkdir(parents=True, exist_ok=True)
        return "libreoffice", [office, f"-env:UserInstallation={profile.resolve().as_uri()}",
                               "--headless", "--norestore", "--convert-to", "pdf:impress_pdf_Export"]
    candidates = [shutil.which("POWERPNT.EXE"), shutil.which("powerpnt")]
    candidates += [str(path) for path in (
        Path("C:/Program Files/Microsoft Office/root/Office16/POWERPNT.EXE"),
        Path("C:/Program Files (x86)/Microsoft Office/root/Office16/POWERPNT.EXE"),
    ) if path.is_file()]
    powerpoint = next((path for path in candidates if path and Path(path).is_file()), None)
    shell = shutil.which("powershell") or shutil.which("pwsh")
    if powerpoint and shell:
        script = Path(__file__).with_name("export_powerpoint.ps1")
        return "powerpoint-com", [shell, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script)]
    return None


def _contact_sheet(images: list[Path], target: Path) -> None:
    columns = 2
    thumb_w, thumb_h = 640, 360
    rows = (len(images) + columns - 1) // columns
    sheet = Image.new("RGB", (columns * thumb_w, rows * (thumb_h + 30)), "#E7EBF0")
    draw = ImageDraw.Draw(sheet)
    for index, path in enumerate(images):
        with Image.open(path) as source:
            image = source.convert("RGB")
            image.thumbnail((thumb_w - 12, thumb_h - 12))
        x = (index % columns) * thumb_w + (thumb_w - image.width) // 2
        y0 = (index // columns) * (thumb_h + 30)
        y = y0 + (thumb_h - image.height) // 2
        sheet.paste(image, (x, y))
        draw.text((x + 4, y0 + thumb_h + 5), f"Slide {index + 1}", fill="#17243A")
    target.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(target)


def render_case(run: CaseRun, dpi: int = 144) -> dict[str, Any]:
    main_pptx = run.state.get("main_pptx")
    if not main_pptx or not Path(main_pptx).is_file():
        raise FileNotFoundError("缺少已构建 PPTX；请先运行 build")
    deck = Path(main_pptx)
    expected_pdf_name = contract_output(run.case, ".pdf", deck.with_suffix(".pdf").name)
    pdf_path = run.output / expected_pdf_name
    renderer = _renderer(run.work)
    if renderer is None:
        run.add_limitations(["未找到 LibreOffice 或 PowerPoint，无法从 PPTX 生成真实 PDF/PNG；未创建替代性假预览。"])
        run.set_stage("render", "unavailable", reason="no-supported-renderer")
        return {"ok": False, "status": "unavailable", "reason": "no-supported-renderer"}
    name, command = renderer
    if pdf_path.exists():
        pdf_path.unlink()
    if name == "libreoffice":
        full_command = command + ["--outdir", str(run.output), str(deck)]
        env = os.environ.copy()
        env.update({"SAL_USE_VCLPLUGIN": "svp", "GSETTINGS_BACKEND": "memory"})
    else:
        full_command = command + ["-InputPptx", str(deck), "-OutputPdf", str(pdf_path)]
        env = os.environ.copy()
    process = subprocess.run(full_command, cwd=run.work, env=env, capture_output=True,
                             text=True, errors="replace", timeout=420, check=False)
    # LibreOffice derives the PDF basename from the PPTX; rename only when the contract differs.
    derived = run.output / deck.with_suffix(".pdf").name
    if process.returncode != 0 or not derived.is_file():
        raise RuntimeError(f"真实渲染失败 ({name}, exit={process.returncode}): "
                           f"{(process.stderr or process.stdout).strip()[:1500]}")
    if derived != pdf_path:
        derived.replace(pdf_path)
    plan = read_json(run.state["plan"])
    preview_dir = run.output / "previews"
    preview_dir.mkdir(parents=True, exist_ok=True)
    for old in preview_dir.glob("slide-*.png"):
        old.unlink()
    previews = []
    title_warnings = []
    with pymupdf.open(pdf_path) as document:
        if len(document) != plan["slide_count"]:
            raise RuntimeError(f"PDF 页数 {len(document)} 与 PPTX/计划页数 {plan['slide_count']} 不一致")
        for index, page in enumerate(document, start=1):
            output = preview_dir / f"slide-{index:03d}.png"
            pix = page.get_pixmap(matrix=pymupdf.Matrix(dpi / 72, dpi / 72), alpha=False)
            pix.save(output)
            previews.append(output)
            expected_title = plan["slides"][index - 1]["title"]
            if normalize_text(expected_title) not in normalize_text(page.get_text("text")):
                title_warnings.append(f"PDF 第 {index} 页未回读到完整标题，需检查字体替换或文本转曲")
    contact = preview_dir / "contact-sheet.png"
    _contact_sheet(previews, contact)
    report = {
        "ok": True, "renderer": name, "created_at": utc_now(),
        "pptx": deck.name, "pptx_sha256": sha256(deck),
        "pdf": pdf_path.name, "pdf_sha256": sha256(pdf_path),
        "page_count": len(previews), "dpi": dpi,
        "previews": [str(path.relative_to(run.output)).replace("\\", "/") for path in previews],
        "preview_sha256": {str(path.relative_to(run.output)).replace("\\", "/"): sha256(path) for path in previews},
        "contact_sheet": str(contact.relative_to(run.output)).replace("\\", "/"),
        "warnings": title_warnings,
        "visual_review_required": True,
    }
    write_json(run.output / "render-report.json", report)
    run.add_limitations(title_warnings)
    run.set_stage("render", "completed" if not title_warnings else "completed_with_warnings",
                  renderer=name, pages=len(previews), pdf_sha256=report["pdf_sha256"])
    return report
