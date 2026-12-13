"""Evidence-gated, native-PPTX construction on a real template or source deck."""
from __future__ import annotations

import json
import re
import shutil
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

from ps_common import (PLAN_SCHEMA, VERSION, CaseRun, contract_named_path, contract_output, input_record,
                       normalize_text, read_json, sha256, utc_now, write_json, write_text)

ATTRIBUTION_LABELS = {
    "current_paper": "本文贡献", "prior_work": "已有工作", "limitation": "边界与限制",
    "method": "方法", "result": "结果", "background": "研究背景", "meta": "论文信息",
}
STRONG_CLAIMS = ("证明", "首次", "最佳", "普遍适用", "完全解决", "prove", "first ever", "universally", "guarantee")
NUMBER_RE = re.compile(r"(?<![A-Za-z0-9_])-?\d+(?:\.\d+)?%?")


class PlanError(ValueError):
    pass


def _required(mapping: dict[str, Any], fields: list[str], where: str) -> None:
    missing = [field for field in fields if mapping.get(field) in (None, "", [])]
    if missing:
        raise PlanError(f"{where} 缺少字段: {', '.join(missing)}")


def _number_tokens(value: Any) -> set[str]:
    return {match.group(0) for match in NUMBER_RE.finditer(str(value))}


def _asset_review(run: CaseRun) -> dict[str, Any]:
    path = run.work / "asset-review.json"
    if not path.is_file():
        return {}
    payload = read_json(path)
    if not isinstance(payload, dict):
        raise PlanError("asset-review.json 必须是以 asset_id 为键的对象")
    return payload


def _effective_asset(asset: dict[str, Any], review: dict[str, Any]) -> dict[str, Any]:
    merged = dict(asset)
    override = review.get(asset["asset_id"], {})
    if not isinstance(override, dict):
        raise PlanError(f"资产复核必须是对象: {asset['asset_id']}")
    for key in ("label", "caption", "reviewed", "review_note", "printed_page"):
        if key in override:
            merged[key] = override[key]
    return merged


def validate_plan(run: CaseRun, plan: dict[str, Any], source_map: dict[str, Any]) -> tuple[list[str], dict[str, Any]]:
    if plan.get("schema_version") != PLAN_SCHEMA:
        raise PlanError(f"plan.schema_version 必须为 {PLAN_SCHEMA}")
    _required(plan, ["paper_title", "audience", "duration_minutes", "slide_count", "slides", "attribution_basis"], "plan")
    slides = plan["slides"]
    if not isinstance(slides, list) or len(slides) != plan["slide_count"] or not slides:
        raise PlanError("slides 数量必须等于 slide_count，且至少一页")
    if not isinstance(plan["duration_minutes"], (int, float)) or plan["duration_minutes"] <= 0:
        raise PlanError("duration_minutes 必须为正数")
    if not any(slide.get("attribution") == "limitation" for slide in slides):
        raise PlanError("至少一页必须明确绑定 limitation；若原文未报告限制，应写‘未报告’及其证据，不得补造")
    if sum(float(slide.get("seconds", 0)) for slide in slides) > float(plan["duration_minutes"]) * 60 + 1:
        raise PlanError("逐页 seconds 之和超过 duration_minutes")

    pages = {int(page["page"]): page for page in source_map["pages"]}
    review = _asset_review(run)
    assets = {item["asset_id"]: _effective_asset(item, review) for item in source_map.get("figures", [])}
    warnings: list[str] = []
    slide_ids = set()
    for index, slide in enumerate(slides, start=1):
        where = f"slides[{index}]"
        _required(slide, ["id", "title", "attribution", "claim", "claim_strength", "speaker_notes", "transition", "seconds"], where)
        if slide["id"] in slide_ids:
            raise PlanError(f"重复 slide id: {slide['id']}")
        slide_ids.add(slide["id"])
        if slide["attribution"] not in ATTRIBUTION_LABELS:
            raise PlanError(f"{where} attribution 无效: {slide['attribution']}")
        if slide["claim_strength"] not in {"established", "observation", "inference", "speculation"}:
            raise PlanError(f"{where} claim_strength 无效")
        if not isinstance(slide["seconds"], (int, float)) or slide["seconds"] <= 0:
            raise PlanError(f"{where}.seconds 必须为正数")
        evidence = slide.get("evidence", [])
        if not isinstance(evidence, list):
            raise PlanError(f"{where}.evidence 必须是列表")
        evidence_by_id = {}
        for item in evidence:
            _required(item, ["id", "source_id", "page", "locator", "quote"], where + ".evidence")
            if item["id"] in evidence_by_id:
                raise PlanError(f"{where} 重复 evidence id: {item['id']}")
            if item["source_id"] != "paper":
                raise PlanError(f"{where} 暂不支持未抽取来源: {item['source_id']}")
            page_number = item["page"]
            if type(page_number) is not int or page_number not in pages:
                raise PlanError(f"{where} 证据页码无效: {page_number}")
            page_text = (run.work / pages[page_number]["text_path"]).read_text(encoding="utf-8")
            if normalize_text(item["quote"]) not in normalize_text(page_text):
                raise PlanError(f"{where} 证据 {item['id']} 的引文不能在 PDF 第 {page_number} 页逐字回查（忽略空白与大小写）")
            evidence_by_id[item["id"]] = item
        if index > 1 and not evidence_by_id:
            raise PlanError(f"{where} 非标题页至少绑定一条论文证据")

        def check_refs(refs: Any, field: str) -> None:
            if not isinstance(refs, list) or not refs:
                raise PlanError(f"{where}.{field} 必须引用本页 evidence id")
            unknown = [ref for ref in refs if ref not in evidence_by_id]
            if unknown:
                raise PlanError(f"{where}.{field} 含未登记证据: {unknown}")

        if index > 1:
            check_refs(slide.get("claim_evidence"), "claim_evidence")
        bullets = slide.get("bullets", [])
        if not isinstance(bullets, list) or len(bullets) > 7:
            raise PlanError(f"{where}.bullets 必须是列表且不超过 7 条")
        for bullet_index, bullet in enumerate(bullets):
            if not isinstance(bullet, dict):
                raise PlanError(f"{where}.bullets[{bullet_index}] 必须是含 text/evidence 的对象")
            _required(bullet, ["text", "evidence"], f"{where}.bullets[{bullet_index}]")
            check_refs(bullet["evidence"], f"bullets[{bullet_index}].evidence")
        all_quotes = " ".join(item["quote"] for item in evidence)
        evidence_numbers = _number_tokens(all_quotes)
        for text in [slide["claim"]] + [item["text"] for item in bullets]:
            missing_numbers = sorted(_number_tokens(text) - evidence_numbers)
            if missing_numbers:
                warnings.append(f"{slide['id']} 的数字未在本页引文中逐项出现: {missing_numbers}；需人工确认单位与语境")
        if any(term in str(slide["claim"]).casefold() for term in STRONG_CLAIMS):
            warnings.append(f"{slide['id']} 含强结论措辞，须核对研究对象、条件、指标与证据强度")

        visual = slide.get("visual", {"kind": "none"})
        kind = visual.get("kind", "none")
        if kind == "original_figure":
            _required(visual, ["asset_id", "figure_label", "caption", "evidence"], where + ".visual")
            check_refs(visual["evidence"], "visual.evidence")
            asset = assets.get(visual["asset_id"])
            if not asset:
                raise PlanError(f"{where} 引用了未登记图像资产: {visual['asset_id']}")
            if asset.get("reviewed") is not True:
                raise PlanError(f"{where} 图像 {visual['asset_id']} 尚未在 asset-review.json 视觉确认")
            if not asset.get("image_path") or not (run.work / asset["image_path"]).is_file():
                raise PlanError(f"{where} 图像文件缺失: {visual['asset_id']}")
            if normalize_text(asset.get("label")) != normalize_text(visual["figure_label"]):
                raise PlanError(f"{where} 图号错配: 计划={visual['figure_label']}，资产={asset.get('label')}")
            visual_evidence = [item for item in evidence if item["id"] in visual["evidence"]]
            if any(item["page"] != asset["page"] for item in visual_evidence):
                raise PlanError(f"{where} 图像证据页码与资产页码不一致")
            if normalize_text(asset.get("label")) not in normalize_text(" ".join(item["quote"] for item in visual_evidence)):
                raise PlanError(f"{where} 图像证据未包含对应图号 {asset.get('label')}，可能发生图注错配")
            slide["_resolved_asset"] = asset
        elif kind in {"redraw_chart", "redraw_table"}:
            _required(visual, ["caption", "source_label", "evidence"], where + ".visual")
            check_refs(visual["evidence"], "visual.evidence")
            known_labels = {item.get("label"): item for item in list(assets.values()) + list(source_map.get("tables", []))}
            for match in re.finditer(r"\b(Figure|Fig\.?|Table)\s+([A-Za-z]?\d+[A-Za-z0-9.\-]*)", visual["source_label"], re.IGNORECASE):
                kind_text, number_text = match.groups()
                parsed_label = ("Table" if kind_text.casefold().startswith("table") else "Figure") + " " + number_text.rstrip(".")
                if parsed_label not in known_labels:
                    raise PlanError(f"{where} 重绘来源标签未登记: {parsed_label}")
                source_page = known_labels[parsed_label]["page"]
                if all(item["page"] != source_page for item in evidence if item["id"] in visual["evidence"]):
                    raise PlanError(f"{where} 重绘来源 {parsed_label} 与证据页码不一致")
            data_values: list[Any] = []
            if kind == "redraw_chart":
                categories = visual.get("categories")
                series = visual.get("series")
                if not isinstance(categories, list) or not categories or not isinstance(series, list) or not series:
                    raise PlanError(f"{where} 重绘图需要非空 categories 和 series")
                for serie in series:
                    _required(serie, ["name", "values"], where + ".visual.series")
                    if len(serie["values"]) != len(categories) or not all(isinstance(v, (int, float)) for v in serie["values"]):
                        raise PlanError(f"{where} 重绘图数值长度不匹配或含非数值")
                    data_values.extend(serie["values"])
                if visual.get("chart_type", "column") not in {"column", "bar", "line"}:
                    raise PlanError(f"{where} 仅支持 column/bar/line 原生重绘图")
            else:
                columns = visual.get("columns")
                rows = visual.get("rows")
                if not isinstance(columns, list) or not columns or not isinstance(rows, list) or not rows:
                    raise PlanError(f"{where} 重绘表需要 columns 和 rows")
                if len(rows) > 8 or len(columns) > 6 or any(len(row) != len(columns) for row in rows):
                    raise PlanError(f"{where} 重绘表最多 8 行 6 列，且每行长度须一致")
                data_values = [value for row in rows for value in row]
            missing = sorted(token for value in data_values for token in (_number_tokens(value) - evidence_numbers))
            if missing:
                raise PlanError(f"{where} 重绘数据未在本页引文中出现: {missing}")
        elif kind != "none":
            raise PlanError(f"{where}.visual.kind 无效: {kind}")
    return warnings, assets


def _drop_all_slides(prs: Presentation) -> None:
    slide_ids = list(prs.slides._sldIdLst)  # python-pptx has no public delete API.
    for slide_id in slide_ids:
        prs.part.drop_rel(slide_id.rId)
        prs.slides._sldIdLst.remove(slide_id)


def _layout(prs: Presentation, requested: str | None, first: bool):
    if requested:
        for layout in prs.slide_layouts:
            if layout.name.casefold() == requested.casefold():
                return layout
        raise PlanError(f"模板不存在指定版式: {requested}；可用: {[x.name for x in prs.slide_layouts]}")
    preferred = ("title slide", "标题幻灯片") if first else ("title and content", "标题和内容", "content")
    for term in preferred:
        for layout in prs.slide_layouts:
            if term in layout.name.casefold():
                return layout
    return prs.slide_layouts[0 if first else min(1, len(prs.slide_layouts) - 1)]


def _box(slide, prs, x, y, w, h, name):
    shape = slide.shapes.add_textbox(int(prs.slide_width * x), int(prs.slide_height * y),
                                     int(prs.slide_width * w), int(prs.slide_height * h))
    shape.name = name
    shape.text_frame.word_wrap = True
    shape.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    return shape


def _font(paragraph, size: float, bold: bool = False, color: str = "17243A") -> None:
    for run in paragraph.runs:
        run.font.name = "Arial"
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = RGBColor.from_string(color)


def _text(shape, text: str, size: float, bold: bool = False, color: str = "17243A",
          align=PP_ALIGN.LEFT) -> None:
    frame = shape.text_frame
    frame.clear()
    paragraph = frame.paragraphs[0]
    paragraph.text = str(text)
    paragraph.alignment = align
    paragraph.space_after = Pt(0)
    _font(paragraph, size, bold, color)


def _alt_text(shape, text: str) -> None:
    try:
        shape._element.nvPicPr.cNvPr.set("descr", text[:1000])
    except AttributeError:
        try:
            shape._element.nvSpPr.cNvPr.set("descr", text[:1000])
        except AttributeError:
            pass


def _add_claim(slide, prs, slide_id: str, claim: str) -> None:
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, int(prs.slide_width * .05),
                                   int(prs.slide_height * .18), int(prs.slide_width * .90),
                                   int(prs.slide_height * .105))
    shape.name = f"{slide_id}_claim"
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(232, 240, 250)
    shape.line.color.rgb = RGBColor(174, 194, 220)
    shape.text_frame.margin_left = Inches(.12)
    shape.text_frame.margin_right = Inches(.12)
    shape.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    _text(shape, claim, 16, True, "17365D")


def _add_picture_contain(slide, prs, image_path: Path, slide_id: str, alt: str):
    x, y = int(prs.slide_width * .52), int(prs.slide_height * .32)
    width, height = int(prs.slide_width * .43), int(prs.slide_height * .48)
    with Image.open(image_path) as image:
        ratio = min(width / image.width, height / image.height)
        draw_width, draw_height = int(image.width * ratio), int(image.height * ratio)
    picture = slide.shapes.add_picture(str(image_path), x + (width - draw_width) // 2,
                                       y + (height - draw_height) // 2,
                                       width=draw_width, height=draw_height)
    picture.name = f"{slide_id}_original_figure"
    _alt_text(picture, alt)
    return picture


def _add_chart(slide, prs, visual: dict[str, Any], slide_id: str):
    data = CategoryChartData()
    data.categories = [str(item) for item in visual["categories"]]
    for serie in visual["series"]:
        data.add_series(serie["name"], serie["values"])
    chart_type = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
                  "line": XL_CHART_TYPE.LINE_MARKERS}[visual.get("chart_type", "column")]
    shape = slide.shapes.add_chart(chart_type, int(prs.slide_width * .52), int(prs.slide_height * .32),
                                   int(prs.slide_width * .43), int(prs.slide_height * .48), data)
    shape.name = f"{slide_id}_redraw_chart"
    chart = shape.chart
    chart.has_legend = len(visual["series"]) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    chart.has_title = len(visual["series"]) == 1
    if chart.has_title:
        chart.chart_title.text_frame.text = visual["series"][0]["name"]
        _font(chart.chart_title.text_frame.paragraphs[0], 11, False, "52677F")
    if visual.get("chart_type", "column") in {"column", "bar"}:
        values = [value for serie in visual["series"] for value in serie["values"]]
        if min(values) >= 0:
            chart.value_axis.minimum_scale = 0
    for plot in chart.plots:
        plot.has_data_labels = True
        plot.data_labels.font.size = Pt(10)
    chart.value_axis.tick_labels.font.size = Pt(10)
    chart.category_axis.tick_labels.font.size = Pt(10)
    _alt_text(shape, visual["caption"] + "；数据证据见页脚和备注")


def _add_table(slide, prs, visual: dict[str, Any], slide_id: str):
    rows, columns = len(visual["rows"]) + 1, len(visual["columns"])
    shape = slide.shapes.add_table(rows, columns, int(prs.slide_width * .50), int(prs.slide_height * .33),
                                   int(prs.slide_width * .45), int(prs.slide_height * .43))
    shape.name = f"{slide_id}_redraw_table"
    table = shape.table
    for column, label in enumerate(visual["columns"]):
        table.cell(0, column).text = str(label)
    for row_index, row in enumerate(visual["rows"], start=1):
        for column, value in enumerate(row):
            table.cell(row_index, column).text = str(value)
    for row in range(rows):
        for column in range(columns):
            cell = table.cell(row, column)
            cell.margin_left = cell.margin_right = Inches(.05)
            for paragraph in cell.text_frame.paragraphs:
                _font(paragraph, 11 if row else 12, row == 0, "FFFFFF" if row == 0 else "17243A")
            if row == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(34, 78, 121)
    _alt_text(shape, visual["caption"] + "；重绘数据证据见页脚和备注")


def _notes(slide_plan: dict[str, Any]) -> str:
    evidence = "\n".join(
        f"[{item['id']}] {item['source_id']}，PDF p.{item['page']}，{item['locator']}：{item['quote']}"
        for item in slide_plan.get("evidence", [])
    ) or "标题页无额外证据；论文题名与作者见原文首页。"
    visual = slide_plan.get("visual", {"kind": "none"})
    return (f"【主张】{slide_plan['claim']}\n【归属】{ATTRIBUTION_LABELS[slide_plan['attribution']]}；"
            f"证据强度：{slide_plan['claim_strength']}\n【证据】\n{evidence}\n"
            f"【图表来源】{visual.get('source_label') or visual.get('figure_label') or '无'}\n"
            f"【讲解备注】{slide_plan['speaker_notes']}\n【转场】{slide_plan['transition']}\n"
            f"【建议时长】{slide_plan['seconds']} 秒")


def _write_evidence(output: Path, plan: dict[str, Any], deck_name: str,
                    evidence_relative: str, notes_relative: str) -> None:
    evidence_payload = {
        "schema_version": "paper-slides-evidence/v1", "deck": deck_name,
        "paper_title": plan["paper_title"], "audience": plan["audience"],
        "duration_minutes": plan["duration_minutes"], "slide_count": plan["slide_count"],
        "attribution_basis": plan["attribution_basis"],
        "slides": [{k: v for k, v in slide.items() if not k.startswith("_")} for slide in plan["slides"]],
    }
    write_json(output / evidence_relative, evidence_payload)
    md = [f"# 逐页证据与备注\n\n- 成品：`{deck_name}`\n- 听众：{plan['audience']}\n",
          f"- 时长：{plan['duration_minutes']} 分钟；页数：{plan['slide_count']}\n",
          f"- 本文贡献/已有工作区分依据：{plan['attribution_basis']}\n"]
    for index, slide in enumerate(plan["slides"], start=1):
        md.append(f"\n## {index}. {slide['title']} (`{slide['id']}`)\n\n")
        md.append(f"- 主张：{slide['claim']}\n- 归属：{ATTRIBUTION_LABELS[slide['attribution']]}；强度：{slide['claim_strength']}\n")
        md.append(f"- 讲解：{slide['speaker_notes']}\n- 转场：{slide['transition']}\n- 建议时长：{slide['seconds']} 秒\n")
        visual = slide.get("visual", {"kind": "none"})
        md.append(f"- 图表：{visual.get('kind', 'none')}；{visual.get('caption', '无')}\n")
        md.append("- 证据：\n")
        for item in slide.get("evidence", []):
            md.append(f"  - `{item['id']}` {item['source_id']}，PDF p.{item['page']}，{item['locator']}：“{item['quote']}”\n")
    write_text((output / evidence_relative).with_suffix(".md"), "".join(md))
    notes = [f"# 讲者备注\n\n听众：{plan['audience']}；总时长：{plan['duration_minutes']} 分钟。\n"]
    for index, slide in enumerate(plan["slides"], start=1):
        notes.append(f"\n## {index}. {slide['title']}\n\n{_notes(slide)}\n")
    write_text(output / notes_relative, "".join(notes))


def _structural_validation(deck_path: Path, plan: dict[str, Any], warnings: list[str]) -> dict[str, Any]:
    prs = Presentation(deck_path)
    issues = list(warnings)
    errors = []
    if len(prs.slides) != plan["slide_count"]:
        errors.append(f"PPTX 页数 {len(prs.slides)} != {plan['slide_count']}")
    if not prs.slide_masters:
        errors.append("PPTX 不含母版")
    native_text_shapes = 0
    native_charts = 0
    native_tables = 0
    notes_count = 0
    out_of_bounds = []
    for index, slide in enumerate(prs.slides, start=1):
        native_charts += sum(1 for shape in slide.shapes if getattr(shape, "has_chart", False))
        native_tables += sum(1 for shape in slide.shapes if getattr(shape, "has_table", False))
        texts = [shape.text for shape in slide.shapes if getattr(shape, "has_text_frame", False) and shape.text.strip()]
        native_text_shapes += len(texts)
        if not texts:
            errors.append(f"第 {index} 页没有原生文本")
        notes = slide.notes_slide.notes_text_frame.text.strip()
        if all(term in notes for term in ("【主张】", "【证据】", "【讲解备注】", "【转场】")):
            notes_count += 1
        else:
            errors.append(f"第 {index} 页备注字段不完整")
        for shape in slide.shapes:
            if shape.left < -1000 or shape.top < -1000 or shape.left + shape.width > prs.slide_width + 1000 or shape.top + shape.height > prs.slide_height + 1000:
                out_of_bounds.append(f"第 {index} 页 {shape.name}")
    expected_charts = sum(1 for slide in plan["slides"] if slide.get("visual", {}).get("kind") == "redraw_chart")
    expected_tables = sum(1 for slide in plan["slides"] if slide.get("visual", {}).get("kind") == "redraw_table")
    if native_charts != expected_charts:
        errors.append(f"原生图表数 {native_charts} != 计划 {expected_charts}")
    if native_tables != expected_tables:
        errors.append(f"原生表格数 {native_tables} != 计划 {expected_tables}")
    if out_of_bounds:
        errors.extend(out_of_bounds)
    report = {
        "ok": not errors, "slide_count": len(prs.slides), "master_count": len(prs.slide_masters),
        "layout_names": [layout.name for layout in prs.slide_layouts], "native_text_shapes": native_text_shapes,
        "native_charts": native_charts, "native_tables": native_tables,
        "notes_complete": notes_count, "errors": errors, "warnings": issues,
        "visual_review": "pending: inspect exported PDF/PNG; structural checks cannot prove absence of overflow or font substitution",
        "deck_sha256": sha256(deck_path),
    }
    if errors:
        raise PlanError("PPTX 结构复核失败: " + "；".join(errors))
    return report


def build_case(run: CaseRun, plan_path: Path) -> dict[str, Any]:
    if not run.state.get("source_map") or not Path(run.state["source_map"]).is_file():
        raise FileNotFoundError("缺少 source-map.json；请先运行 extract")
    plan = read_json(plan_path)
    if not isinstance(plan, dict):
        raise PlanError("plan.json 顶层必须是对象")
    source_map = read_json(run.state["source_map"])
    warnings, _assets = validate_plan(run, plan, source_map)
    template = run.inputs.get("template")
    source_deck = run.inputs.get("source_deck")
    edit_mode = plan.get("mode") == "edit"
    if edit_mode:
        if source_deck is None:
            raise PlanError("mode=edit 必须提供 source_deck/original_pptx，并读取原稿")
        if template is not None and template != source_deck:
            raise PlanError("编辑模式同时提供独立模板和原稿时需先人工统一母版；本脚本不静默合并")
        base = source_deck
        original_text = [{"slide": i, "text": [shape.text for shape in slide.shapes if getattr(shape, "has_text_frame", False)]}
                         for i, slide in enumerate(Presentation(source_deck).slides, start=1)]
        write_json(run.work / "source-deck-original-text.json", original_text)
        run.state["sources"].append({"source_id": "source_deck", "role": "original_deck_read_before_edit", **input_record(source_deck)})
        run.add_changes(["从原稿副本读取文本与母版；原稿文件保持不变，可通过版本目录回退。"])
    else:
        base = template
    prs = Presentation(base) if base else Presentation()
    if base is None:
        run.add_limitations(["未提供真实模板，当前使用 python-pptx 默认母版；需人工确认是否满足模板要求。"])
    template_record = input_record(base)
    original_slide_count = len(prs.slides)
    original_masters = len(prs.slide_masters)
    _drop_all_slides(prs)
    deck_name = contract_output(run.case, ".pptx", "academic-presentation.pptx")
    deck_path = run.output / deck_name
    evidence_relative = contract_named_path(run.case, {"evidence", "slide_evidence", "evidence_json"}, ".json", "evidence/slide-evidence.json")
    notes_relative = contract_named_path(run.case, {"notes", "speaker_notes", "speaker_notes_md"}, ".md", "notes/speaker-notes.md")
    evidence_footer_by_slide = []

    for index, slide_plan in enumerate(plan["slides"], start=1):
        slide = prs.slides.add_slide(_layout(prs, slide_plan.get("layout"), index == 1))
        slide_id = slide_plan["id"]
        title_shape = slide.shapes.title or _box(slide, prs, .05, .05, .90, .11, f"{slide_id}_title")
        title_shape.text = slide_plan["title"]
        for paragraph in title_shape.text_frame.paragraphs:
            _font(paragraph, 28 if index > 1 else 30, True, "17365D")
        badge = _box(slide, prs, .05, .135, .30, .035, f"{slide_id}_attribution")
        _text(badge, ATTRIBUTION_LABELS[slide_plan["attribution"]], 10, True, "52677F")
        _add_claim(slide, prs, slide_id, slide_plan["claim"])
        visual = slide_plan.get("visual", {"kind": "none"})
        has_visual = visual.get("kind", "none") != "none"
        body = _box(slide, prs, .05, .325, .42 if has_visual else .90, .52, f"{slide_id}_bullets")
        frame = body.text_frame
        frame.clear()
        bullets = slide_plan.get("bullets", [])
        if not bullets:
            frame.paragraphs[0].text = slide_plan.get("subtitle", "")
        for bullet_index, bullet in enumerate(bullets):
            paragraph = frame.paragraphs[0] if bullet_index == 0 else frame.add_paragraph()
            paragraph.text = bullet["text"]
            paragraph.level = 0
            paragraph.space_after = Pt(10)
            paragraph.line_spacing = 1.08
            _font(paragraph, 18 if len(bullets) <= 4 else 16, False, "17243A")
            reference = paragraph.add_run()
            reference.text = "  [" + ",".join(bullet["evidence"]) + "]"
            reference.font.size = Pt(9)
            reference.font.color.rgb = RGBColor(82, 103, 127)
        if visual.get("kind") == "original_figure":
            asset = slide_plan["_resolved_asset"]
            _add_picture_contain(slide, prs, run.work / asset["image_path"], slide_id,
                                 f"论文原图 {asset['label']}，PDF 第 {asset['page']} 页。{visual['caption']}")
            source_text = f"原图引用：{asset['label']}，PDF p.{asset['page']}；{visual['caption']}"
        elif visual.get("kind") == "redraw_chart":
            _add_chart(slide, prs, visual, slide_id)
            source_text = f"可编辑原生重绘图：{visual['source_label']}；{visual['caption']}；数值证据见本页备注"
        elif visual.get("kind") == "redraw_table":
            _add_table(slide, prs, visual, slide_id)
            source_text = f"可编辑原生重绘表：{visual['source_label']}；{visual['caption']}；数值证据见本页备注"
        else:
            source_text = "本页无图表"
        if has_visual:
            caption = _box(slide, prs, .51, .815, .44, .075, f"{slide_id}_visual_source")
            _text(caption, source_text, 9, False, "52677F")
        locations = []
        for item in slide_plan.get("evidence", []):
            location = f"{item['id']}: PDF p.{item['page']} · {item['locator']}"
            if location not in locations:
                locations.append(location)
        footer_text = "证据  " + "  |  ".join(locations) if locations else "来源：论文首页题名与作者信息"
        footer = _box(slide, prs, .05, .925, .86, .035, f"{slide_id}_evidence_footer")
        _text(footer, footer_text, 8.5, False, "52677F")
        number = _box(slide, prs, .925, .925, .035, .035, f"{slide_id}_number")
        _text(number, f"{index}/{len(plan['slides'])}", 9, False, "52677F", PP_ALIGN.RIGHT)
        slide.notes_slide.notes_text_frame.text = _notes(slide_plan)
        evidence_footer_by_slide.append(footer_text)

    prs.core_properties.title = plan["paper_title"]
    prs.core_properties.subject = f"听众：{plan['audience']}；{plan['duration_minutes']} 分钟；证据可追溯学术汇报"
    prs.core_properties.comments = f"paper-to-academic-slides {VERSION}; plan sha256={sha256(plan_path)}"
    prs.core_properties.keywords = "evidence-linked, native-editable, academic-slides"
    prs.save(deck_path)
    _write_evidence(run.output, plan, deck_name, evidence_relative, notes_relative)
    shutil.copy2(run.state["source_map"], run.output / "evidence/source-map.json")
    shutil.copy2(run.state["paper_text"], run.output / "evidence/paper-text.md")
    if (run.work / "asset-review.json").is_file():
        shutil.copy2(run.work / "asset-review.json", run.output / "evidence/asset-review.json")
    validation = _structural_validation(deck_path, plan, warnings)
    validation.update({
        "template": template_record, "original_slide_count": original_slide_count,
        "master_count_before": original_masters, "master_count_after": len(prs.slide_masters),
        "plan_sha256": sha256(plan_path), "evidence_footers": evidence_footer_by_slide,
    })
    write_json(run.output / "validation.json", validation)

    version_log_path = run.output / "version-log.json"
    version_log = read_json(version_log_path) if version_log_path.is_file() else {"schema_version": "paper-slides-versions/v1", "versions": []}
    version_id = f"v{len(version_log['versions']) + 1:03d}"
    version_dir = run.output / "versions" / version_id
    version_dir.mkdir(parents=True, exist_ok=False)
    shutil.copy2(deck_path, version_dir / deck_name)
    shutil.copy2(run.output / evidence_relative, version_dir / Path(evidence_relative).name)
    record = {
        "version": version_id, "created_at": utc_now(), "skill_version": VERSION,
        "mode": plan.get("mode", "create"), "deck": f"versions/{version_id}/{deck_name}",
        "deck_sha256": sha256(deck_path), "plan_sha256": sha256(plan_path),
        "source_map_sha256": sha256(run.state["source_map"]), "template": template_record,
        "changes": plan.get("changes", []), "unchanged": ["输入论文", "真实模板/原稿文件"],
        "rollback": f"保留各版本 PPTX；原稿未被修改。需要回退时复制 versions/{version_id}/{deck_name} 或更早版本。",
    }
    version_log["versions"].append(record)
    write_json(version_log_path, version_log)
    write_json(version_dir / "version.json", record)
    run.state["main_pptx"] = str(deck_path.resolve())
    run.state["version"] = record
    run.state["plan"] = str(plan_path.resolve())
    run.state["human_confirmations"] = plan.get("human_confirmations", []) + ["查看真实 PDF/PNG，确认字体、溢出、遮挡、图号和图注。"]
    run.add_limitations(plan.get("limitations", []))
    run.add_changes(plan.get("changes", []))
    run.set_stage("build", "completed", deck=deck_name, slides=len(plan["slides"]),
                  deck_sha256=sha256(deck_path), warnings=warnings)
    return validation
