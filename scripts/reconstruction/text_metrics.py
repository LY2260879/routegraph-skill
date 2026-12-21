"""Content-driven text measurement via PowerPoint COM (primary) with rich-text typographic fallback.

Standard-library only. Supports mixed CJK/Latin fonts, subscripts/superscripts, bold/italic,
and multi-paragraph spacing without naive fixed-character-width assumptions.
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

CM_TO_PT = 72.0 / 2.54  # 28.346456692913385 pt per cm
REPO_ROOT = Path(__file__).resolve().parents[2]
MEASURE_SCRIPT = REPO_ROOT / "scripts" / "measure_text.ps1"

_NARROW_CHARS = set("ilI1.,:;|!'()[]{}/\\`")
_WIDE_CHARS = set("WMm@%&")
_MATH_OPERATORS = set("−=+-<>±×÷≈≠≤≥ΣΔφσ·–—")


def cm_to_pt(cm: float) -> float:
    return float(cm) * CM_TO_PT


def pt_to_cm(pt: float) -> float:
    return float(pt) / CM_TO_PT


def _heuristic_run_width(run: dict[str, Any]) -> float:
    text = str(run.get("text", ""))
    fs = float(run.get("font_size", 18.0))
    scale = 1.0
    if run.get("subscript") or run.get("superscript"):
        scale *= 0.68
    if run.get("bold"):
        scale *= 1.05
    total = 0.0
    for ch in text:
        code = ord(ch)
        if ch.isspace():
            total += 0.27 * fs
        elif code >= 0x2E80:
            # SimHei full-width CJK glyph & CJK punctuation (calibrated against PowerPoint COM)
            total += 1.045 * fs
        elif ch in _NARROW_CHARS:
            total += 0.30 * fs
        elif ch in _WIDE_CHARS:
            total += 0.80 * fs
        elif ch in _MATH_OPERATORS:
            total += 0.56 * fs
        elif ch.isupper():
            total += 0.67 * fs
        else:
            total += 0.49 * fs
    return total * scale


def measure_item_heuristic(item: dict[str, Any]) -> dict[str, Any]:
    rich = item.get("rich_text")
    if not rich:
        fs = float(item.get("font_size", 18.0))
        lines = str(item.get("text", "")).replace("\r\n", "\n").replace("\r", "\n").split("\n")
        rich = [
            {
                "font_size": fs,
                "space_before": 0.0 if i == 0 else 3.0,
                "runs": [{"text": ln, "font_size": fs, "bold": bool(item.get("bold", False))}],
            }
            for i, ln in enumerate(lines)
        ]

    para_widths: list[float] = []
    total_h = 0.0
    for idx, para in enumerate(rich):
        runs = para.get("runs", [])
        pw = sum(_heuristic_run_width(r) for r in runs)
        para_widths.append(round(pw, 3))
        p_fs = float(para.get("font_size", 18.0))
        has_script = any(r.get("subscript") or r.get("superscript") for r in runs)
        line_h = p_fs * (1.28 if has_script else 1.22)
        total_h += line_h
        if idx > 0:
            total_h += float(para.get("space_before", 0.0))

    max_w = max(para_widths) if para_widths else 0.0
    wrap_w = item.get("wrap_width")
    line_count = len(para_widths)
    if wrap_w and max_w > float(wrap_w) and float(wrap_w) > 1.0:
        extra_lines = 0
        new_total_h = 0.0
        for idx, (para, pw) in enumerate(zip(rich, para_widths)):
            p_fs = float(para.get("font_size", 18.0))
            n_lines = max(1, int(pw / float(wrap_w)) + (1 if pw % float(wrap_w) > 1e-6 else 0))
            extra_lines += n_lines - 1
            new_total_h += n_lines * p_fs * 1.24 + (float(para.get("space_before", 0.0)) if idx > 0 else 0.0)
        line_count += extra_lines
        total_h = new_total_h
        max_w = min(max_w, float(wrap_w))

    return {
        "text_width_pt": round(max_w, 3),
        "text_height_pt": round(total_h, 3),
        "paragraph_widths_pt": para_widths,
        "line_count": line_count,
        "backend": "heuristic",
    }


def _find_powershell() -> str | None:
    for exe in ("pwsh", "powershell"):
        found = shutil.which(exe)
        if found:
            return found
    return None


def measure_items(
    items: list[dict[str, Any]],
    *,
    backend: str = "auto",
) -> dict[str, dict[str, Any]]:
    """Measure a batch of rich-text items using PowerPoint COM or typographic heuristic.

    backend:
      - "com": require PowerPoint COM measurement (raises RuntimeError if unavailable)
      - "heuristic": fast COM-independent typographic measurement
      - "auto": use PowerPoint COM on Windows when available (unless ROUTEGRAPH_TEXT_BACKEND=heuristic),
                otherwise fall back cleanly to heuristic.
    """
    if not items:
        return {}

    env_override = os.environ.get("ROUTEGRAPH_TEXT_BACKEND", "").strip().lower()
    effective_backend = env_override if (backend == "auto" and env_override in {"com", "heuristic"}) else backend

    use_com = False
    if effective_backend == "com":
        use_com = True
    elif effective_backend == "auto":
        use_com = (sys.platform == "win32" and MEASURE_SCRIPT.is_file() and _find_powershell() is not None)
    elif effective_backend != "heuristic":
        raise ValueError(f"Unsupported text measurement backend: {backend!r}")

    if use_com:
        shell = _find_powershell()
        if not shell or not MEASURE_SCRIPT.is_file():
            if effective_backend == "com":
                raise RuntimeError("PowerPoint COM measurement requested, but PowerShell/measure_text.ps1 is unavailable")
        else:
            with tempfile.TemporaryDirectory(prefix="rg_metrics_") as tmp:
                in_path = Path(tmp) / "input.json"
                out_path = Path(tmp) / "output.json"
                in_path.write_text(json.dumps({"items": items}, ensure_ascii=False), encoding="utf-8")
                proc = subprocess.run(
                    [shell, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(MEASURE_SCRIPT), "-InputPath", str(in_path), "-OutputPath", str(out_path)],
                    capture_output=True,
                    text=True,
                    timeout=90,
                )
                if proc.returncode == 0 and out_path.is_file():
                    data = json.loads(out_path.read_text(encoding="utf-8-sig"))
                    return data.get("measurements", {})
                if effective_backend == "com":
                    raise RuntimeError(f"PowerPoint COM text measurement failed: {proc.stderr or proc.stdout}")

    return {str(it["id"]): measure_item_heuristic(it) for it in items}
