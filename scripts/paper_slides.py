#!/usr/bin/env python3
"""CLI for evidence-linked academic paper presentations. See ../SKILL.md."""
from __future__ import annotations

import argparse
import json
import sys
import traceback
from pathlib import Path

from ps_common import VERSION, CaseRun, read_json, sha256, utc_now, write_json
from extract_paper import extract_case
from build_deck import build_case
from render_deck import render_case


def parser() -> argparse.ArgumentParser:
    root = argparse.ArgumentParser(description="论文全文 -> 证据可追溯的原生可编辑学术 PPTX")
    root.add_argument("command", choices=("extract", "build", "render", "run", "finalize"))
    root.add_argument("--case", type=Path, default=Path("/input/case.json"))
    root.add_argument("--task", type=Path, default=Path("/input/task.md"))
    root.add_argument("--input-root", type=Path, default=Path("/input"))
    root.add_argument("--work", type=Path, default=Path("/app/work"))
    root.add_argument("--output", type=Path, default=Path("/app/output"))
    root.add_argument("--plan", type=Path, help="代理阅读全文后编写的 plan.json；build/run 必填")
    root.add_argument("--ocr", choices=("auto", "off", "required"), default="auto")
    root.add_argument("--dpi", type=int, default=144)
    return root


def _finalize(run: CaseRun) -> str:
    report_path = run.output / "render-report.json"
    if not report_path.is_file():
        run.add_limitations(["尚无真实 PDF/PNG 渲染报告，不能完成视觉验收。"])
        run.set_stage("finalize", "blocked", reason="missing-render-report")
        return "partial"
    review_path = run.output / "visual-review.json"
    if not review_path.is_file():
        run.set_stage("finalize", "awaiting_visual_review")
        return "awaiting_visual_review"
    report = read_json(report_path)
    current_pptx = run.state.get("main_pptx")
    current_pdf = run.output / report.get("pdf", "")
    if not current_pptx or not Path(current_pptx).is_file() or sha256(current_pptx) != report.get("pptx_sha256"):
        raise ValueError("当前 PPTX 与 render-report 不一致；必须重新渲染和复核")
    if not current_pdf.is_file() or sha256(current_pdf) != report.get("pdf_sha256"):
        raise ValueError("当前 PDF 与 render-report 不一致；必须重新渲染和复核")
    for relative, expected_hash in report.get("preview_sha256", {}).items():
        preview = run.output / relative
        if not preview.is_file() or sha256(preview) != expected_hash:
            raise ValueError(f"预览缺失或已变化，必须重新渲染和复核: {relative}")
    review = read_json(review_path)
    if review.get("render_pdf_sha256") != report.get("pdf_sha256") or review.get("preview_sha256") != report.get("preview_sha256"):
        raise ValueError("visual-review.json 与当前 PDF/PNG 哈希不匹配；重新渲染后必须重新查看")
    expected = set(report.get("preview_sha256", {}))
    reviewed = set(review.get("slides_reviewed", []))
    if reviewed != expected:
        raise ValueError(f"visual-review.json 未逐页覆盖当前预览；缺少 {sorted(expected - reviewed)}，多出 {sorted(reviewed - expected)}")
    if review.get("reviewed") is not True or review.get("verdict") not in {"pass", "pass_with_limitations"}:
        run.add_limitations(["视觉复核未通过；请按 visual-review.json 的问题修改计划或版式并重新构建渲染。"])
        run.set_stage("finalize", "blocked", reason="visual-review-not-passed")
        return "partial"
    run.add_limitations(review.get("limitations", []))
    run.set_stage("finalize", "completed", verdict=review["verdict"], reviewed_at=review.get("reviewed_at"))
    return "completed" if review["verdict"] == "pass" else "completed_with_limitations"


def main(argv: list[str] | None = None) -> int:
    args = parser().parse_args(argv)
    run = None
    try:
        run = CaseRun(args.case, args.task, args.input_root, args.work, args.output)
        if args.command in {"extract", "run"} and run.task_path is None:
            raise FileNotFoundError("必须提供并读取实际 task.md；默认位置 /input/task.md")
        if args.dpi < 72 or args.dpi > 300:
            raise ValueError("dpi 必须在 72–300 之间")
        if args.command in {"extract", "run"}:
            source_map = extract_case(run, ocr=args.ocr, dpi=args.dpi)
            run.write_result("awaiting_plan", next_action="阅读 paper.md、页面渲染与图表，编写 plan.json 和 asset-review.json 后运行 build",
                             extraction={"pages": source_map["page_count"], "figure_candidates": len(source_map["figures"])})
            if args.command == "extract":
                return 0
        if args.command in {"build", "run"}:
            if args.plan is None:
                raise ValueError("build/run 必须提供 --plan；不得由脚本猜写论文主张")
            build_case(run, args.plan.resolve())
            run.write_result("awaiting_render", next_action="运行 render，从实际 PPTX 导出 PDF/PNG")
            if args.command == "build":
                return 0
        if args.command in {"render", "run"}:
            report = render_case(run, dpi=args.dpi)
            if not report.get("ok"):
                run.write_result("partial", next_action="安装 LibreOffice（soffice/libreoffice）后重跑 render")
                return 0
            run.write_result("awaiting_visual_review", next_action="逐页查看 previews，按 render-report 哈希填写 visual-review.json 后运行 finalize")
            if args.command == "render":
                return 0
        if args.command == "finalize":
            status = _finalize(run)
            run.write_result(status)
            return 0
        return 0
    except Exception as exc:
        if run is not None:
            try:
                run.set_stage(args.command, "failed", error=f"{type(exc).__name__}: {exc}")
                run.write_result("failed", error=f"{type(exc).__name__}: {exc}")
            except Exception:
                pass
        print(json.dumps({"ok": False, "error": f"{type(exc).__name__}: {exc}"}, ensure_ascii=False), file=sys.stderr)
        if args.work:
            try:
                args.work.mkdir(parents=True, exist_ok=True)
                (args.work / "error.log").write_text(traceback.format_exc(), encoding="utf-8")
            except Exception:
                pass
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
