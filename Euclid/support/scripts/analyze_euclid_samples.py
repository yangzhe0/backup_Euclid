#!/usr/bin/env python3
"""Inspect local Euclid Q1/Q2 samples without loading full mosaics into RAM."""

from __future__ import annotations

import csv
import json
import re
import sqlite3
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

import numpy as np
from astropy.io import fits


ROOT = Path(__file__).resolve().parent.parent.parent
Q1 = ROOT / "data" / "09_样例数据" / "Q1_representative"
Q2 = ROOT / "data" / "09_样例数据" / "Q2_EGBS_extractor_and_cutouts"
OUT = ROOT / "support" / "研究分析" / "机器分析"

HEADER_KEYS = [
    "TELESCOP", "INSTRUME", "FILTER", "OBJECT", "OBSTYPE", "OBS_ID",
    "DATE-OBS", "EXPTIME", "RA", "DEC", "EQUINOX", "BUNIT", "PRODTYPE",
    "PRODUCT", "SOFTNAME", "SOFTVERS", "PIPELINE", "DATAMODEL",
]


def json_value(value):
    if isinstance(value, np.generic):
        return value.item()
    if isinstance(value, (str, int, float, bool)) or value is None:
        return value
    return str(value)


def sampled_stats(data) -> dict:
    """Read at most roughly 250k regularly spaced pixels from an image HDU."""
    if data is None or not getattr(data, "shape", None):
        return {}
    slices = []
    target_per_axis = max(8, round(250_000 ** (1 / max(data.ndim, 1))))
    for length in data.shape:
        slices.append(slice(None, None, max(1, length // target_per_axis)))
    try:
        sample = np.asarray(data[tuple(slices)])
        if sample.dtype.kind not in "biufc":
            return {}
        sample = sample.astype(np.float64, copy=False).ravel()
        finite = sample[np.isfinite(sample)]
        if not finite.size:
            return {"sample_count": int(sample.size), "finite_count": 0}
        percentiles = np.percentile(finite, [0, 1, 50, 99, 100])
        return {
            "sample_count": int(sample.size),
            "finite_count": int(finite.size),
            "finite_fraction": float(finite.size / sample.size),
            "min": float(percentiles[0]),
            "p01": float(percentiles[1]),
            "median": float(percentiles[2]),
            "p99": float(percentiles[3]),
            "max": float(percentiles[4]),
        }
    except Exception as exc:
        return {"stats_error": f"{type(exc).__name__}: {exc}"}


def inspect_fits(path: Path, with_stats: bool = True) -> dict:
    record = {
        "relative_path": path.relative_to(ROOT).as_posix(),
        "bytes": path.stat().st_size,
        "product_group": path.parent.name,
        "hdus": [],
    }
    try:
        with fits.open(
            path,
            memmap=True,
            lazy_load_hdus=True,
            ignore_missing_simple=True,
            do_not_scale_image_data=True,
        ) as hdul:
            record["hdu_count"] = len(hdul)
            primary = hdul[0].header
            record["primary_header"] = {
                key: json_value(primary[key]) for key in HEADER_KEYS if key in primary
            }
            # Preserve data-model/product-like keywords even when spellings vary.
            record["product_keywords"] = {
                key: json_value(value)
                for key, value in primary.items()
                if any(token in key.upper() for token in ("PROD", "MODEL", "PIPE", "SOFT"))
                and key not in {"COMMENT", "HISTORY"}
            }
            for index, hdu in enumerate(hdul):
                naxis = int(hdu.header.get("NAXIS", 0))
                header_shape = [
                    int(hdu.header.get(f"NAXIS{axis}", 0))
                    for axis in range(naxis, 0, -1)
                ] or None
                info = {
                    "index": index,
                    "name": hdu.name,
                    "class": type(hdu).__name__,
                    "shape": header_shape,
                }
                if isinstance(hdu, (fits.BinTableHDU, fits.TableHDU)):
                    columns = list(hdu.columns.names or [])
                    info.update({
                        "rows": int(hdu.header.get("NAXIS2", 0)),
                        "column_count": len(columns),
                        "columns": columns,
                        "column_formats": [str(fmt) for fmt in hdu.columns.formats],
                        "column_units": [str(unit) if unit else "" for unit in hdu.columns.units],
                    })
                elif hdu.data is not None:
                    info["dtype"] = str(hdu.data.dtype)
                    if with_stats:
                        info["sampled_stats"] = sampled_stats(hdu.data)
                info["header"] = {
                    key: json_value(hdu.header[key]) for key in HEADER_KEYS if key in hdu.header
                }
                record["hdus"].append(info)
    except Exception as exc:
        record["error"] = f"{type(exc).__name__}: {exc}"
    return record


def q1_analysis() -> list[dict]:
    paths = sorted(Q1.rglob("*.fits"))
    records = []
    for index, path in enumerate(paths, 1):
        print(f"Q1 {index}/{len(paths)} {path.parent.name}", flush=True)
        records.append(inspect_fits(path, with_stats=True))
    return records


def q2_analysis() -> dict:
    extractor = Q2 / "EuclidExtractor"
    fits_paths = sorted(extractor.rglob("*.fits"))
    pattern_counts = Counter()
    pattern_examples = {}
    for path in fits_paths:
        match = re.search(r"_(bkg|flg|rms|sci)\.fits$", path.name, re.I)
        kind = match.group(1).lower() if match else "other"
        pattern_counts[kind] += 1
        pattern_examples.setdefault(kind, path)

    examples = {
        kind: inspect_fits(path, with_stats=True)
        for kind, path in sorted(pattern_examples.items())
    }

    db_path = extractor / "euclid_index.db"
    database = {"path": db_path.relative_to(ROOT).as_posix(), "bytes": db_path.stat().st_size}
    with sqlite3.connect(db_path) as connection:
        tables = [
            row[0] for row in connection.execute(
                "SELECT name FROM sqlite_master WHERE type='table' ORDER BY name"
            )
        ]
        database["tables"] = []
        for table in tables:
            safe = table.replace('"', '""')
            columns = [
                {
                    "name": row[1],
                    "type": row[2],
                    "not_null": bool(row[3]),
                    "primary_key": bool(row[5]),
                }
                for row in connection.execute(f'PRAGMA table_info("{safe}")')
            ]
            count = connection.execute(f'SELECT COUNT(*) FROM "{safe}"').fetchone()[0]
            sample = connection.execute(f'SELECT * FROM "{safe}" LIMIT 3').fetchall()
            database["tables"].append({
                "name": table,
                "rows": count,
                "columns": columns,
                "sample_rows": [[json_value(value) for value in row] for row in sample],
            })

    notebook_path = extractor / "Euclid_data_extraction_v1.ipynb"
    notebook = json.loads(notebook_path.read_text(encoding="utf-8"))
    headings = []
    code_starts = []
    for cell in notebook.get("cells", []):
        source = "".join(cell.get("source", []))
        if cell.get("cell_type") == "markdown":
            headings.extend(line.strip() for line in source.splitlines() if line.lstrip().startswith("#"))
        elif cell.get("cell_type") == "code" and source.strip():
            code_starts.append(source.strip().splitlines()[0])

    return {
        "fits_file_count": len(fits_paths),
        "fits_bytes": sum(path.stat().st_size for path in fits_paths),
        "cutout_product_counts": dict(pattern_counts),
        "representative_fits": examples,
        "database": database,
        "notebook": {
            "path": notebook_path.relative_to(ROOT).as_posix(),
            "cell_count": len(notebook.get("cells", [])),
            "headings": headings,
            "code_cell_starts": code_starts,
        },
    }


def write_flat_csv(q1_records: list[dict]) -> None:
    rows = []
    for record in q1_records:
        for hdu in record.get("hdus", []):
            rows.append({
                "relative_path": record["relative_path"],
                "product_group": record["product_group"],
                "bytes": record["bytes"],
                "hdu_index": hdu["index"],
                "hdu_name": hdu["name"],
                "hdu_class": hdu["class"],
                "shape": "x".join(map(str, hdu["shape"])) if hdu.get("shape") else "",
                "rows": hdu.get("rows", ""),
                "column_count": hdu.get("column_count", ""),
                "columns": " | ".join(hdu.get("columns", [])),
                "dtype": hdu.get("dtype", ""),
                "median": hdu.get("sampled_stats", {}).get("median", ""),
                "p01": hdu.get("sampled_stats", {}).get("p01", ""),
                "p99": hdu.get("sampled_stats", {}).get("p99", ""),
            })
    with (OUT / "q1_fits_hdus.csv").open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=rows[0].keys())
        writer.writeheader()
        writer.writerows(rows)


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    q1 = q1_analysis()
    q2 = q2_analysis()
    payload = {
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "q1": q1,
        "q2": q2,
    }
    (OUT / "sample_analysis.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    write_flat_csv(q1)
    print(f"Wrote {len(q1)} Q1 records and Q2 summary to {OUT}", flush=True)


if __name__ == "__main__":
    main()
