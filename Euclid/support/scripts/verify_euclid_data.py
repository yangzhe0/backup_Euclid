#!/usr/bin/env python3
"""Validate the local Euclid corpus and generate a reproducible file inventory."""

from __future__ import annotations

import csv
import hashlib
import json
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path


ROOT = Path(__file__).resolve().parent.parent.parent
DATA = ROOT / "data"
INDEX = DATA / "00_索引"
SKIP_PARTS = {".git"}
GENERATED_REPORTS = {
    "file_inventory.csv",
    "duplicate_files.json",
    "verification_report.json",
    "数据源审查表.md",
}


def digest(path: Path) -> str:
    value = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(8 * 1024 * 1024), b""):
            value.update(block)
    return value.hexdigest()


def signature_status(path: Path) -> tuple[str, str]:
    suffix = path.suffix.lower()
    with path.open("rb") as handle:
        head = handle.read(4096)
    if path.name.endswith(".part"):
        return "partial", "unfinished download"
    checks = {
        ".pdf": (head.startswith(b"%PDF-"), "PDF magic"),
        ".fits": (head.startswith(b"SIMPLE  =") or head.startswith(b"XTENSION="), "FITS header"),
        ".fit": (head.startswith(b"SIMPLE  =") or head.startswith(b"XTENSION="), "FITS header"),
        ".jpg": (head.startswith(b"\xff\xd8\xff"), "JPEG magic"),
        ".jpeg": (head.startswith(b"\xff\xd8\xff"), "JPEG magic"),
        ".png": (head.startswith(b"\x89PNG\r\n\x1a\n"), "PNG magic"),
        ".tif": (head[:4] in (b"II*\x00", b"MM\x00*"), "TIFF magic"),
        ".tiff": (head[:4] in (b"II*\x00", b"MM\x00*"), "TIFF magic"),
        ".mp4": (b"ftyp" in head, "MP4 ftyp box"),
        ".sqlite": (head.startswith(b"SQLite format 3\x00"), "SQLite magic"),
    }
    if suffix in checks:
        valid, note = checks[suffix]
        return ("ok" if valid else "invalid"), note
    if suffix in {".html", ".htm"}:
        lowered = head.lstrip(b"\xef\xbb\xbf\x00\t\r\n ").lower()
        valid = lowered.startswith((b"<!doctype", b"<html", b"<?xml")) or b"<head" in lowered
        return ("ok" if valid else "invalid"), "HTML-like content"
    return "unchecked", "no binary signature rule"


def main() -> None:
    INDEX.mkdir(parents=True, exist_ok=True)
    files = sorted(
        path for path in DATA.rglob("*")
        if path.is_file()
        and not any(part in SKIP_PARTS for part in path.parts)
        and not (path.parent == INDEX and path.name in GENERATED_REPORTS)
    )
    records = []
    duplicate_map: dict[str, list[str]] = defaultdict(list)
    for number, path in enumerate(files, 1):
        relative = path.relative_to(DATA)
        status, note = signature_status(path)
        checksum = digest(path)
        duplicate_map[checksum].append(relative.as_posix())
        records.append({
            "relative_path": relative.as_posix(),
            "category": relative.parts[0],
            "extension": path.suffix.lower(),
            "bytes": path.stat().st_size,
            "sha256": checksum,
            "validation": status,
            "validation_note": note,
            "modified_at": datetime.fromtimestamp(path.stat().st_mtime).astimezone().isoformat(timespec="seconds"),
        })
        if number % 100 == 0:
            print(f"Validated {number}/{len(files)}", flush=True)

    duplicates = [
        {"sha256": checksum, "bytes": (DATA / paths[0]).stat().st_size, "paths": paths}
        for checksum, paths in duplicate_map.items()
        if len(paths) > 1
    ]
    categories = defaultdict(lambda: {"files": 0, "bytes": 0})
    for row in records:
        categories[row["category"]]["files"] += 1
        categories[row["category"]]["bytes"] += row["bytes"]
    counts = Counter(row["validation"] for row in records)
    report = {
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "file_count": len(records),
        "total_bytes": sum(row["bytes"] for row in records),
        "validation_counts": dict(counts),
        "invalid_or_partial": [
            row for row in records if row["validation"] in {"invalid", "partial"}
        ],
        "duplicate_groups": len(duplicates),
        "categories": dict(sorted(categories.items())),
    }

    with (INDEX / "file_inventory.csv").open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=records[0].keys())
        writer.writeheader()
        writer.writerows(records)
    (INDEX / "duplicate_files.json").write_text(
        json.dumps(duplicates, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    (INDEX / "verification_report.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(json.dumps(report, ensure_ascii=False, indent=2), flush=True)


if __name__ == "__main__":
    main()
