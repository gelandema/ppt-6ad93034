"""Redraw a chart only when an explicit data table exists.

No digitization from a bitmap is attempted. Every generated chart points back
to the exact CSV/TSV/JSON/XLSX file and records its SHA-256.
"""

from __future__ import annotations

import csv
import json
import math
import os
import re
from pathlib import Path
from typing import Any

from .util import ensure_dir, fallback_font, normalize_ws, sha256_file


def _load_table(path: Path) -> tuple[list[str], list[list[Any]]]:
    ext = path.suffix.lower()
    if ext == ".csv":
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as fh:
            rows = list(csv.reader(fh))
    elif ext in {".tsv", ".tab"}:
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as fh:
            rows = list(csv.reader(fh, delimiter="\t"))
    elif ext in {".xlsx", ".xls"}:
        import pandas as pd  # type: ignore
        df = pd.read_excel(path)
        rows = [list(df.columns)] + df.values.tolist()
    elif ext == ".json":
        data = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            if "rows" in data and isinstance(data["rows"], list):
                rows = data["rows"]
                if rows and isinstance(rows[0], dict):
                    header = list(rows[0].keys())
                    rows = [header] + [[r.get(k) for k in header] for r in rows]
            elif "data" in data and isinstance(data["data"], list):
                header = data.get("columns") or []
                rows = ([header] if header else []) + data["data"]
            else:
                header = list(data.keys())
                rows = [header, [data[k] for k in header]]
        elif isinstance(data, list):
            if data and isinstance(data[0], dict):
                header = list(data[0].keys())
                rows = [header] + [[r.get(k) for k in header] for r in data]
            else:
                rows = data
        else:
            raise ValueError("Unsupported JSON table shape")
    else:
        raise ValueError(f"Unsupported data format: {ext}")
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    if not rows:
        raise ValueError("Empty table")
    header = [str(c).strip() for c in rows[0]]
    body = []
    for r in rows[1:]:
        r = list(r)
        if len(r) < len(header):
            r += [""] * (len(header) - len(r))
        body.append(r[: len(header)])
    return header, body


def _to_float(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value) if math.isfinite(float(value)) else None
    s = str(value).strip().replace(",", "")
    # Strip trailing units such as %, ms, nm, but retain the numeric value.
    m = re.match(r"^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?", s)
    if not m:
        return None
    try:
        v = float(m.group(0))
        return v if math.isfinite(v) else None
    except Exception:
        return None


def chart_spec_from_file(path: str | os.PathLike[str], page: int | None = None) -> dict[str, Any] | None:
    """Create a chart specification only from an explicit data file.

    This is used by the automatic planner when the case provides CSV/TSV/JSON/XLSX
    data. It does not read values from any bitmap figure.
    """
    p = Path(path)
    if not p.exists():
        return None
    try:
        header, body = _load_table(p)
    except Exception:
        return None
    if not header or not body:
        return None
    x_col = header[0]
    y_cols: list[str] = []
    for h in header[1:]:
        vals = [_to_float(r[header.index(h)]) for r in body[:40]]
        if sum(v is not None for v in vals) >= max(2, len(vals) // 2):
            y_cols.append(h)
    if not y_cols:
        return None
    x_vals = [str(r[header.index(x_col)]) for r in body]
    x_numeric = [_to_float(v) for v in x_vals]
    use_numeric_x = all(v is not None for v in x_numeric)
    chart_type = "line" if use_numeric_x else ("bar" if len(body) <= 12 else "line")
    safe = re.sub(r"[^A-Za-z0-9\u4e00-\u9fff]+", "_", p.stem).strip("_")[:40] or "data"
    return {
        "id": f"chart-{safe}",
        "kind": "chart",
        "label": f"Data chart: {p.stem}",
        "caption": f"Redrawn from explicit data file {p.name}: {x_col} vs {', '.join(y_cols)} ({len(body)} rows).",
        "page": page,
        "data_extracted": True,
        "source_type": "redrawn_from_explicit_data_table",
        "data_file": str(p).replace("\\", "/"),
        "data_sha256": sha256_file(p),
        "x": x_col,
        "y": y_cols,
        "chart_type": chart_type,
        "rows": len(body),
        "columns": header,
        "note": "Chart redrawn only from the explicit data file; the source file hash and columns are recorded.",
    }


def ensure_chart_files(plan: dict[str, Any], work_dir: str | os.PathLike[str], logger: Any = None) -> list[dict[str, Any]]:
    """Materialize chart PNGs for chart specs that carry an explicit data file."""
    built: list[dict[str, Any]] = []
    for slide in plan.get("slides") or []:
        for fig in slide.get("figures") or []:
            if fig.get("kind") != "chart" and fig.get("source_type") != "redrawn_from_explicit_data_table":
                continue
            data_file = fig.get("data_file") or fig.get("data_csv")
            if not data_file or not Path(str(data_file)).exists():
                continue
            result = build_chart(fig, work_dir, logger=logger)
            if not result:
                continue
            # Keep the semantic kind and explicit data binding; build_chart adds the PNG and hash.
            result["kind"] = "chart"
            result["chart_type"] = fig.get("chart_type") or result.get("chart_type")
            fig.update(result)
            built.append({"slide": slide.get("index"), "id": fig.get("id"), "data_file": fig.get("data_file")})
    return built


def build_chart(spec: dict[str, Any], work_dir: str | os.PathLike[str], logger: Any = None) -> dict[str, Any] | None:
    data_file = spec.get("data_file") or spec.get("data_csv") or spec.get("path")
    if not data_file or not Path(data_file).exists():
        if logger:
            logger.log("chart_skipped", "No existing data file; refusing to invent a chart", data_file=str(data_file))
        return None
    path = Path(data_file)
    try:
        header, body = _load_table(path)
    except Exception as exc:
        if logger:
            logger.log("chart_failed", f"Could not read data table: {exc}", data_file=str(path))
        return None
    if not header or not body:
        return None

    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    # Choose x and y columns.
    x_col = spec.get("x") or spec.get("x_column")
    y_cols = spec.get("y") or spec.get("y_columns") or spec.get("y_column")
    if isinstance(y_cols, str):
        y_cols = [y_cols]
    if x_col and x_col not in header:
        # Allow a 1-based column index.
        try:
            x_col = header[int(x_col) - 1]
        except Exception:
            x_col = None
    if not x_col:
        x_col = header[0]
    if not y_cols:
        y_cols = []
        for h in header:
            if h == x_col:
                continue
            nums = [_to_float(r[header.index(h)]) for r in body[:30]]
            if sum(v is not None for v in nums) >= max(2, len(nums) // 2):
                y_cols.append(h)
    if isinstance(y_cols, str):
        y_cols = [y_cols]
    clean_y = []
    for y in y_cols or []:
        if y in header:
            clean_y.append(y)
        else:
            try:
                clean_y.append(header[int(y) - 1])
            except Exception:
                pass
    if not clean_y:
        if logger:
            logger.log("chart_skipped", "No numeric y column found", data_file=str(path), header=header)
        return None

    x_idx = header.index(x_col)
    x_raw = [str(r[x_idx]).strip() for r in body]
    series = []
    for y in clean_y:
        yi = header.index(y)
        vals = [_to_float(r[yi]) for r in body]
        if sum(v is not None for v in vals) < 2:
            continue
        series.append({"name": y, "values": vals, "raw": [str(r[yi]) for r in body]})
    if not series:
        return None

    # Determine x numeric or categorical.
    x_numeric = [_to_float(v) for v in x_raw]
    use_numeric_x = all(v is not None for v in x_numeric) and len(x_numeric) == len(x_raw)
    chart_type = str(spec.get("chart_type") or spec.get("type") or "line").lower()
    if chart_type not in {"line", "bar", "scatter"}.copy():
        chart_type = "line"
    if chart_type == "line" and not use_numeric_x:
        # Categorical line charts are allowed, but bar is usually safer for categories.
        chart_type = "bar" if len(x_raw) <= 12 else "line"

    fig_dir = ensure_dir(Path(work_dir) / "charts")
    label = normalize_ws(str(spec.get("label") or spec.get("id") or "chart"))
    safe = re.sub(r"[^A-Za-z0-9\u4e00-\u9fff]+", "_", label).strip("_")[:50] or "chart"
    out_path = fig_dir / f"{safe}.png"

    # Use CJK-capable font if labels contain Chinese.
    cjk = any(re.search(r"[\u4e00-\u9fff]", s) for s in [spec.get("title", ""), spec.get("xlabel", ""), spec.get("ylabel", ""), *clean_y, *x_raw[:18]])
    rc = {"font.family": "sans-serif"}
    if cjk:
        rc["font.sans-serif"] = [fallback_font(prefer_cjk=True), "DejaVu Sans"]
    try:
        matplotlib.rcParams.update(rc)
    except Exception:
        pass

    width = float(spec.get("width_in") or 7.2)
    height = float(spec.get("height_in") or 4.2)
    fig, ax = plt.subplots(figsize=(width, height), dpi=200)
    colors = ["#1F4E79", "#C0504D", "#9BBB59", "#8064A2", "#4BACC6", "#F79646", "#2C4D75", "#7F7F7F"]
    if chart_type == "bar":
        n_series = len(series)
        bar_w = 0.8 / max(1, n_series)
        positions = list(range(len(x_raw)))
        for i, s in enumerate(series):
            xs = [p - 0.4 + bar_w / 2 + i * bar_w for p in positions]
            vals = [v if v is not None else float("nan") for v in s["values"]]
            ax.bar(xs, vals, width=bar_w, label=s["name"], color=colors[i % len(colors)])
        ax.set_xticks(positions)
        ax.set_xticklabels(x_raw, rotation=30 if len(x_raw) > 6 else 0, ha="right" if len(x_raw) > 6 else "center")
    elif chart_type == "scatter":
        for i, s in enumerate(series):
            xs = x_numeric if use_numeric_x else list(range(len(x_raw)))
            ys = [v if v is not None else float("nan") for v in s["values"]]
            ax.scatter(xs, ys, label=s["name"], color=colors[i % len(colors)], s=36)
        if not use_numeric_x:
            ax.set_xticks(list(range(len(x_raw))))
            ax.set_xticklabels(x_raw, rotation=30 if len(x_raw) > 6 else 0, ha="right" if len(x_raw) > 6 else "center")
    else:
        for i, s in enumerate(series):
            xs = x_numeric if use_numeric_x else list(range(len(x_raw)))
            ys = [v if v is not None else float("nan") for v in s["values"]]
            ax.plot(xs, ys, marker="o" if len(xs) <= 12 else None, label=s["name"], color=colors[i % len(colors)], linewidth=2)
        if not use_numeric_x:
            ax.set_xticks(list(range(len(x_raw))))
            ax.set_xticklabels(x_raw, rotation=30 if len(x_raw) > 6 else 0, ha="right" if len(x_raw) > 6 else "center")

    ax.set_title(str(spec.get("title") or ""), fontsize=12)
    ax.set_xlabel(str(spec.get("xlabel") or x_col), fontsize=10)
    ax.set_ylabel(str(spec.get("ylabel") or (clean_y[0] if len(clean_y) == 1 else "value")), fontsize=10)
    ax.grid(True, axis="y", alpha=0.25, linewidth=0.6)
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)
    if len(series) > 1:
        ax.legend(frameon=False, fontsize=8)
    fig.tight_layout()
    fig.savefig(out_path, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)

    caption = spec.get("caption") or f"Redrawn from {path.name}: {x_col} vs {', '.join(clean_y)}."
    return {
        "id": spec.get("id") or f"chart-{safe}",
        "kind": "figure",
        "label": spec.get("label") or "Chart",
        "caption": caption,
        "page": spec.get("page"),
        "crop_path": str(out_path).replace("\\", "/"),
        "crop_px": None,
        "data_extracted": True,
        "source_type": "redrawn_from_explicit_data_table",
        "data_file": str(path).replace("\\", "/"),
        "data_sha256": sha256_file(path),
        "data_csv": str(path).replace("\\", "/") if path.suffix.lower() == ".csv" else None,
        "rows": len(body),
        "columns": header,
        "x": x_col,
        "y": clean_y,
        "chart_type": chart_type,
        "note": "Chart redrawn only from the explicit data table; raw values and file hash are recorded.",
    }
