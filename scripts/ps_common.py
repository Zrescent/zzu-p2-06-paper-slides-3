"""Shared, deterministic I/O for the paper-to-academic-slides skill."""
from __future__ import annotations

import hashlib
import json
import os
import re
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

VERSION = "1.0.0"
PLAN_SCHEMA = "paper-slides-plan/v1"
SOURCE_SCHEMA = "paper-slides-sources/v1"


def utc_now() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def sha256(path: str | Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def read_json(path: str | Path) -> Any:
    return json.loads(Path(path).read_text(encoding="utf-8"))


def write_json(path: str | Path, payload: Any) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    text = json.dumps(payload, ensure_ascii=False, indent=2) + "\n"
    # Atomic replacement prevents a partial result.json after interruption.
    with tempfile.NamedTemporaryFile("w", encoding="utf-8", dir=target.parent,
                                     prefix=target.name + ".", suffix=".tmp", delete=False) as handle:
        handle.write(text)
        temporary = Path(handle.name)
    os.replace(temporary, target)


def write_text(path: str | Path, text: str) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(text, encoding="utf-8", newline="\n")


def normalize_text(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip().casefold()


def resolve_path(value: str | Path, root: Path) -> Path:
    path = Path(value)
    return path.resolve() if path.is_absolute() else (root / path).resolve()


def _walk_values(value: Any, prefix: str = ""):
    if isinstance(value, dict):
        for key, item in value.items():
            name = f"{prefix}.{key}" if prefix else str(key)
            yield name, item
            yield from _walk_values(item, name)
    elif isinstance(value, list):
        for index, item in enumerate(value):
            yield from _walk_values(item, f"{prefix}[{index}]")


def named_input(case: dict[str, Any], root: Path, names: set[str], suffix: str) -> Path | None:
    """Resolve only explicit input fields; output_contract filenames are never treated as inputs."""
    for key, value in _walk_values(case):
        leaf = re.split(r"\.|\[", key)[-1].rstrip("]").casefold()
        if leaf not in names or not isinstance(value, str) or not value.lower().endswith(suffix):
            continue
        if key.casefold().startswith("output_contract"):
            continue
        candidate = resolve_path(value, root)
        if candidate.is_file():
            return candidate
    return None


def unique_existing(paths: list[Path], kind: str) -> Path | None:
    if not paths:
        return None
    if len(paths) > 1:
        raise ValueError(f"多个{kind}候选，必须在 case.json 明确指定: " + ", ".join(p.name for p in paths))
    return paths[0]


def discover_inputs(case: dict[str, Any], input_root: Path) -> dict[str, Any]:
    paper = named_input(case, input_root, {"paper", "paper_pdf", "pdf", "main_pdf"}, ".pdf")
    if paper is None:
        paper = unique_existing(sorted(input_root.glob("*.pdf")), "论文 PDF")
    template = named_input(case, input_root, {"template", "template_pptx", "pptx_template"}, ".pptx")
    source_deck = named_input(case, input_root, {"source_deck", "original_pptx", "existing_deck"}, ".pptx")
    if template is None and source_deck is None:
        template = unique_existing(sorted(input_root.glob("*.pptx")), "模板 PPTX")
    return {
        "paper": paper,
        "template": template,
        "source_deck": source_deck,
        "task": input_root / "task.md" if (input_root / "task.md").is_file() else None,
        "resources": input_root / "environment/resources.yaml" if (input_root / "environment/resources.yaml").is_file() else None,
    }


def contract_output(case: dict[str, Any], suffix: str, default: str) -> str:
    """Honor a single explicit output filename while preventing path traversal."""
    values = []
    contract = case.get("output_contract", {})
    for _key, value in _walk_values(contract):
        if isinstance(value, str) and value.casefold().endswith(suffix):
            values.append(value)
    unique = sorted(set(values))
    if len(unique) > 1:
        raise ValueError(f"output_contract 含多个 {suffix} 文件名，无法确定主产物: {unique}")
    name = unique[0] if unique else default
    if Path(name).name != name or name in {".", ".."}:
        raise ValueError(f"输出文件名必须位于 /app/output 根目录: {name}")
    return name


def contract_named_path(case: dict[str, Any], names: set[str], suffix: str, default: str) -> str:
    """Resolve a named contract artifact, allowing safe subdirectories under output."""
    values = []
    for key, value in _walk_values(case.get("output_contract", {})):
        leaf = re.split(r"\.|\[", key)[-1].rstrip("]").casefold()
        if leaf in names and isinstance(value, str) and value.casefold().endswith(suffix):
            values.append(value)
    unique = sorted(set(values))
    if len(unique) > 1:
        raise ValueError(f"output_contract 为 {sorted(names)} 指定了多个路径: {unique}")
    relative = Path(unique[0] if unique else default)
    if relative.is_absolute() or ".." in relative.parts or relative.name in {"", ".", ".."}:
        raise ValueError(f"契约产物路径必须是 /app/output 内的安全相对路径: {relative}")
    return relative.as_posix()


def input_record(path: Path | None) -> dict[str, Any] | None:
    if path is None:
        return None
    return {"path": str(path), "sha256": sha256(path), "bytes": path.stat().st_size}


class CaseRun:
    """Keeps case identity and the original output contract intact on every exit path."""

    def __init__(self, case_path: Path, task_path: Path | None, input_root: Path,
                 work: Path, output: Path):
        self.case_path = case_path.resolve()
        self.input_root = input_root.resolve()
        self.work = work.resolve()
        self.output = output.resolve()
        self.work.mkdir(parents=True, exist_ok=True)
        self.output.mkdir(parents=True, exist_ok=True)
        self.case = read_json(self.case_path)
        if not isinstance(self.case, dict):
            raise TypeError("case.json 顶层必须是对象")
        self.task_path = task_path.resolve() if task_path and task_path.is_file() else None
        self.task_text = self.task_path.read_text(encoding="utf-8") if self.task_path else ""
        self.inputs = discover_inputs(self.case, self.input_root)
        if self.task_path is not None:
            self.inputs["task"] = self.task_path
        self.state_path = self.work / "run-state.json"
        self.state = read_json(self.state_path) if self.state_path.is_file() else {
            "schema_version": "paper-slides-run/v1",
            "created_at": utc_now(),
            "stages": {},
            "limitations": [],
            "changes": [],
            "sources": [],
        }

    def save_state(self) -> None:
        self.state["updated_at"] = utc_now()
        self.state["skill_version"] = VERSION
        write_json(self.state_path, self.state)

    def set_stage(self, name: str, status: str, **details: Any) -> None:
        self.state.setdefault("stages", {})[name] = {"status": status, "at": utc_now(), **details}
        self.save_state()

    def add_limitations(self, items: list[str]) -> None:
        current = self.state.setdefault("limitations", [])
        for item in items:
            if item and item not in current:
                current.append(item)

    def add_changes(self, items: list[str]) -> None:
        current = self.state.setdefault("changes", [])
        for item in items:
            if item and item not in current:
                current.append(item)

    def output_files(self) -> list[dict[str, Any]]:
        records = []
        if not self.output.is_dir():
            return records
        for path in sorted(self.output.rglob("*")):
            if not path.is_file() or path.name == "result.json" or path.is_symlink():
                continue
            records.append({
                "path": str(path.relative_to(self.output)).replace("\\", "/"),
                "bytes": path.stat().st_size,
                "sha256": sha256(path),
            })
        return records

    def write_result(self, status: str, error: str | None = None, **extra: Any) -> dict[str, Any]:
        result = {
            "case_id": self.case.get("case_id"),
            "output_contract": self.case.get("output_contract", {}),
            "status": status,
            "skill_version": VERSION,
            "files": self.output_files(),
            "sources": self.state.get("sources", []),
            "stages": self.state.get("stages", {}),
            "limitations": self.state.get("limitations", []),
            "changes": self.state.get("changes", []),
            "human_confirmations": self.state.get("human_confirmations", []),
            "version": self.state.get("version"),
            "updated_at": utc_now(),
        }
        if error:
            result["error"] = error
        result.update(extra)
        write_json(self.output / "result.json", result)
        return result
