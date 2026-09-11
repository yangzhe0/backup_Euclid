#!/usr/bin/env python3
"""Download large, reusable Euclid media and a few supplementary resources.

Downloads are resumable: an interrupted file is kept as ``.part`` and the next
run requests the remaining byte range.  Successful files are recorded in JSON
and CSV manifests under data/00_索引.
"""

from __future__ import annotations

import csv
import hashlib
import json
import os
import time
from datetime import datetime
from pathlib import Path
from urllib.error import HTTPError
from urllib.request import Request, urlopen


ROOT = Path(__file__).resolve().parent.parent.parent
DATA = ROOT / "data"
MEDIA = DATA / "08_展项与传播素材"
TOOLS = DATA / "10_工具与教程"
DOCS = DATA / "04_数据产品与档案"
INDEX = DATA / "00_索引"

ITEMS = [
    {
        "name": "ESA_Euclid_mission_animation_source_1080p.mp4",
        "url": "https://dlmultimedia.esa.int/download/public/videos/2023/01/026/orig-2301_026_AR_EN.mp4",
        "target": MEDIA,
        "kind": "video",
        "note": "ESA mission animation, source MP4",
    },
    {
        "name": "ESA_Euclid_mission_video_source.mp4",
        "url": "https://dlmultimedia.esa.int/download/public/videos/2023/06/034/orig-2306_034_AR_EN.mp4",
        "target": MEDIA,
        "kind": "video",
        "note": "ESA Euclid mission video, source MP4",
    },
    {
        "name": "ESA_Q2_planets_video.mp4",
        "url": "https://dlmultimedia.esa.int/download/public/videos/2026/06/044/2606_044_AR_EN.mp4",
        "target": MEDIA,
        "kind": "video",
        "note": "Q2 planets video, web-resolution MP4",
    },
    {
        "name": "ESA_Q2_planets_video_source.mp4",
        "url": "https://dlmultimedia.esa.int/download/public/videos/2026/06/044/orig-2606_044_AR_EN.mp4",
        "target": MEDIA,
        "kind": "video",
        "note": "Q2 planets video, source-quality MP4",
    },
    {
        "name": "ESA_Q2_galactic_bulge_full_27K22K.tif",
        "url": "https://esamultimedia.esa.int/images/Science/EGBS-Full-27K22K_Black.tif",
        "target": MEDIA,
        "kind": "image",
        "note": "27k x 22k full-resolution Euclid Galactic Bulge Survey mosaic",
    },
    {
        "name": "ESA_ERO_Perseus_8K8K.tif",
        "url": "https://esamultimedia.esa.int/img/2023/11/Euclid-ERO-Perseus.8K8K.tif",
        "target": MEDIA,
        "kind": "image",
        "note": "Euclid first image: Perseus cluster, 8k x 8k TIFF",
    },
    {
        "name": "ESA_ERO_Horsehead_8K8K.tif",
        "url": "https://esamultimedia.esa.int/img/2023/11/Euclid-ERO-Horsehead.8K8K.tif",
        "target": MEDIA,
        "kind": "image",
        "note": "Euclid first image: Horsehead Nebula, 8k x 8k TIFF",
    },
    {
        "name": "ESA_ERO_IC342_8K8K.tif",
        "url": "https://esamultimedia.esa.int/img/2023/11/Euclid-ERO-IC342.8K8K.v2.tif",
        "target": MEDIA,
        "kind": "image",
        "note": "Euclid first image: spiral galaxy IC 342, 8k x 8k TIFF",
    },
    {
        "name": "ESA_ERO_NGC6822_8K8K.tif",
        "url": "https://esamultimedia.esa.int/img/2023/11/Euclid-ERO-NGC6822.8K8K.v2.tif",
        "target": MEDIA,
        "kind": "image",
        "note": "Euclid first image: irregular galaxy NGC 6822, 8k x 8k TIFF",
    },
    {
        "name": "ESA_ERO_NGC6397_8K8K.tif",
        "url": "https://esamultimedia.esa.int/img/2023/11/Euclid-ERO-NGC6397.8K8K.v2.tif",
        "target": MEDIA,
        "kind": "image",
        "note": "Euclid first image: globular cluster NGC 6397, 8k x 8k TIFF",
    },
    {
        "name": "ESA_ERO_Perseus_source_page.html",
        "url": "https://www.esa.int/ESA_Multimedia/Images/2023/11/Euclid_s_view_of_the_Perseus_cluster_of_galaxies",
        "target": MEDIA,
        "kind": "licence_page",
        "note": "ESA credit, description, technical details and licence for Perseus image",
    },
    {
        "name": "ESA_ERO_Horsehead_source_page.html",
        "url": "https://www.esa.int/ESA_Multimedia/Images/2023/11/Euclid_s_view_of_the_Horsehead_Nebula",
        "target": MEDIA,
        "kind": "licence_page",
        "note": "ESA credit, description, technical details and licence for Horsehead image",
    },
    {
        "name": "ESA_ERO_IC342_source_page.html",
        "url": "https://www.esa.int/ESA_Multimedia/Images/2023/11/Euclid_s_view_of_spiral_galaxy_IC_342",
        "target": MEDIA,
        "kind": "licence_page",
        "note": "ESA credit, description, technical details and licence for IC 342 image",
    },
    {
        "name": "ESA_ERO_NGC6822_source_page.html",
        "url": "https://www.esa.int/ESA_Multimedia/Images/2023/11/Euclid_s_view_of_irregular_galaxy_NGC_6822",
        "target": MEDIA,
        "kind": "licence_page",
        "note": "ESA credit, description, technical details and licence for NGC 6822 image",
    },
    {
        "name": "ESA_ERO_NGC6397_source_page.html",
        "url": "https://www.esa.int/ESA_Multimedia/Images/2023/11/Euclid_s_view_of_globular_cluster_NGC_6397",
        "target": MEDIA,
        "kind": "licence_page",
        "note": "ESA credit, description, technical details and licence for NGC 6397 image",
    },
    {
        "name": "Euclid_DataProducts.pdf",
        "url": "https://eas.esac.esa.int/archive-help/attachments/DataProducts.pdf",
        "target": DOCS,
        "kind": "document",
        "note": "Euclid Archive System data-products reference",
    },
    {
        "name": "query_euclid.ipynb",
        "url": "https://gist.githubusercontent.com/jfcrenshaw/14ddb008fdf668726abae54f4bc43dad/raw/query_euclid.ipynb",
        "target": TOOLS,
        "kind": "notebook",
        "note": "Community example notebook for querying Euclid data",
    },
]


def sha256(path: Path, block_size: int = 8 * 1024 * 1024) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        while chunk := handle.read(block_size):
            digest.update(chunk)
    return digest.hexdigest()


def download(item: dict) -> dict:
    item["target"].mkdir(parents=True, exist_ok=True)
    final = item["target"] / item["name"]
    part = final.with_name(final.name + ".part")
    if final.exists() and final.stat().st_size:
        return {
            **{k: v for k, v in item.items() if k != "target"},
            "relative_path": str(final.relative_to(ROOT)),
            "status": "existing",
            "bytes": final.stat().st_size,
            "sha256": sha256(final),
        }

    offset = part.stat().st_size if part.exists() else 0
    headers = {
        "User-Agent": "Euclid-research-corpus/1.0",
        "Accept-Encoding": "identity",
    }
    if offset:
        headers["Range"] = f"bytes={offset}-"

    req = Request(item["url"], headers=headers)
    try:
        response = urlopen(req, timeout=120)
    except HTTPError as exc:
        if exc.code == 416 and part.exists():
            part.replace(final)
            return download(item)
        raise

    status = getattr(response, "status", response.getcode())
    if offset and status != 206:
        offset = 0
        part.unlink(missing_ok=True)

    mode = "ab" if offset and status == 206 else "wb"
    received = offset
    started = time.time()
    last_report = started
    with part.open(mode) as handle:
        while True:
            chunk = response.read(4 * 1024 * 1024)
            if not chunk:
                break
            handle.write(chunk)
            received += len(chunk)
            now = time.time()
            if now - last_report >= 10:
                rate = received / max(now - started, 0.001) / 1024 / 1024
                print(f"  {received / 1024 / 1024:.1f} MiB ({rate:.1f} MiB/s)", flush=True)
                last_report = now
    response.close()
    part.replace(final)
    return {
        **{k: v for k, v in item.items() if k != "target"},
        "relative_path": str(final.relative_to(ROOT)),
        "status": "downloaded",
        "bytes": final.stat().st_size,
        "sha256": sha256(final),
    }


def main() -> None:
    INDEX.mkdir(parents=True, exist_ok=True)
    results = []
    for number, item in enumerate(ITEMS, 1):
        print(f"[{number}/{len(ITEMS)}] {item['name']}", flush=True)
        try:
            result = download(item.copy())
        except Exception as exc:  # Keep the batch moving and record exact failure.
            result = {
                **{k: str(v) for k, v in item.items() if k != "target"},
                "relative_path": str((item["target"] / item["name"]).relative_to(ROOT)),
                "status": "failed",
                "bytes": 0,
                "sha256": "",
                "error": repr(exc),
            }
            print(f"  ERROR: {exc!r}", flush=True)
        results.append(result)
        print(f"  {result['status']}: {result['bytes']} bytes", flush=True)

    payload = {
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "items": results,
    }
    json_path = INDEX / "media_downloads.json"
    csv_path = INDEX / "media_downloads.csv"
    json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    fields = ["name", "kind", "note", "url", "relative_path", "status", "bytes", "sha256", "error"]
    with csv_path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(results)
    failed = sum(row["status"] == "failed" for row in results)
    print(f"Done: {len(results) - failed} successful, {failed} failed", flush=True)


if __name__ == "__main__":
    os.chdir(ROOT)
    main()
