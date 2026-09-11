#!/usr/bin/env python3
"""Download a representative, size-bounded cross-section of Euclid Q1 products."""

from __future__ import annotations

import csv
import hashlib
import json
import re
import time
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup


ROOT = Path(__file__).resolve().parent.parent.parent
OUT = ROOT / "data" / "09_样例数据" / "Q1_representative"
INDEX = ROOT / "data" / "00_索引"
BASE = "https://irsa.ipac.caltech.edu/ibe/data/euclid/q1/"
SESSION = requests.Session()
SESSION.headers.update({"User-Agent": "EuclidMuseumResearchCorpus/1.0 (research sample download)"})
TIMEOUT = (20, 300)
MAX_TOTAL = 5_500_000_000
MAX_CATALOG_FILE = 150_000_000


FIXED = [
    (
        "MER_VIS_science_mosaic",
        "MER/102018211/VIS/EUC_MER_BGSUB-MOSAIC-VIS_TILE102018211-ACBD03_20241018T142710.276838Z_00.00.fits",
    ),
    (
        "MER_VIS_PSF_catalog",
        "MER/102018211/VIS/EUC_MER_CATALOG-PSF-VIS_TILE102018211-55C665_20241018T204235.689380Z_00.00.fits",
    ),
    (
        "MER_NISP_J_PSF_catalog",
        "MER/102018211/NISP/EUC_MER_CATALOG-PSF-NIR-J_TILE102018211-495237_20241018T204220.984734Z_00.00.fits",
    ),
    (
        "NIR_calibrated_H_image",
        "NIR/2681/EUC_NIR_W-CAL-IMAGE-BKG_H-2681-0_20240930T175032.222263Z.fits",
    ),
    (
        "SIR_calibrated_2D_spectrum",
        "SIR/2681/EUC_SIR_W-SCIFRM_BKGSUB_2681_11829_0_RGS000_0_2024-10-31T17:36:31.833383Z.fits",
    ),
    (
        "RAW_NISP_frame",
        "RAW/2681/EUC_LE1_NISP-02681-1-D_20240717T160629.000000Z_01_01_01.00.fits",
    ),
    (
        "VIS_PSF_model",
        "VIS/2681/EUC_VIS_GRD-PSF-000-000000-0000000__20240322T192915.424564Z.fits",
    ),
    (
        "VMPZ_depth_map",
        "VMPZ/VMPZ_HEALPIX_DEPTH_MAP/102018211/EUC_LE3_VMPZ-ID_HPDEPTHMAP-102018211_20241120T173733.835452Z_0.11.fits",
    ),
]


def directory_entries(url: str) -> list[dict]:
    response = SESSION.get(url, timeout=TIMEOUT)
    response.raise_for_status()
    soup = BeautifulSoup(response.content, "html.parser")
    entries: list[dict] = []
    for row in soup.find_all("tr"):
        anchor = row.find("a", href=True)
        if not anchor:
            continue
        href = anchor["href"]
        if href.startswith("?") or href.startswith("/") or href in ("../", "./"):
            continue
        cells = [cell.get_text(" ", strip=True) for cell in row.find_all("td")]
        size = cells[3] if len(cells) > 3 else ""
        entries.append({
            "name": anchor.get_text(strip=True) or href,
            "href": href,
            "url": urljoin(url, href),
            "is_dir": href.endswith("/"),
            "display_size": size,
        })
    return entries


def remote_size(url: str) -> int:
    response = SESSION.head(url, timeout=TIMEOUT, allow_redirects=True)
    response.raise_for_status()
    return int(response.headers.get("Content-Length", "0") or 0)


def discover_catalog_samples() -> tuple[list[tuple[str, str]], list[dict]]:
    selected: list[tuple[str, str]] = []
    inventory: list[dict] = []
    for product in directory_entries(urljoin(BASE, "catalogs/")):
        if not product["is_dir"]:
            continue
        product_name = product["name"].rstrip("/")
        product_url = product["url"]
        children = directory_entries(product_url)
        tile = next((item for item in children if item["is_dir"] and item["name"].startswith("102018211")), None)
        if tile is None:
            tile = next((item for item in children if item["is_dir"]), None)
        if tile is None:
            continue
        files = [item for item in directory_entries(tile["url"]) if not item["is_dir"]]
        for item in files:
            try:
                size = remote_size(item["url"])
            except Exception:
                size = 0
            item.update({"product": product_name, "bytes": size})
            inventory.append(item)
            if re.search(r"\.(fits?|fit\.gz|fits\.gz|csv|csv\.gz|parquet)$", item["name"], re.I):
                if 0 < size <= MAX_CATALOG_FILE:
                    relative = item["url"][len(BASE):]
                    selected.append((f"catalog_{product_name}", relative))
    return selected, inventory


def save_index_snapshots() -> list[dict]:
    inventory: list[dict] = []
    roots = ["", "MER/", "NIR/", "RAW/", "SIR/", "VIS/", "VMPZ/", "catalogs/", "checksums/"]
    index_dir = OUT / "remote_directory_indexes"
    index_dir.mkdir(parents=True, exist_ok=True)
    for relative in roots:
        url = urljoin(BASE, relative)
        response = SESSION.get(url, timeout=TIMEOUT)
        response.raise_for_status()
        name = (relative.strip("/").replace("/", "_") or "root") + ".html"
        (index_dir / name).write_bytes(response.content)
        for item in directory_entries(url):
            inventory.append({"parent": relative or "/", **item})
    return inventory


def download(url: str, destination: Path) -> dict:
    destination.parent.mkdir(parents=True, exist_ok=True)
    partial = destination.with_suffix(destination.suffix + ".part")
    existing = partial.stat().st_size if partial.exists() else 0
    headers = {"Range": f"bytes={existing}-"} if existing else {}
    digest = hashlib.sha256()
    if existing:
        with partial.open("rb") as handle:
            for chunk in iter(lambda: handle.read(1024 * 1024), b""):
                digest.update(chunk)
    mode = "ab" if existing else "wb"
    with SESSION.get(url, headers=headers, stream=True, timeout=TIMEOUT, allow_redirects=True) as response:
        if existing and response.status_code == 200:
            existing = 0
            mode = "wb"
            digest = hashlib.sha256()
        response.raise_for_status()
        with partial.open(mode) as handle:
            for chunk in response.iter_content(4 * 1024 * 1024):
                if chunk:
                    handle.write(chunk)
                    digest.update(chunk)
    partial.replace(destination)
    return {
        "url": url,
        "local_path": str(destination.relative_to(ROOT)),
        "bytes": destination.stat().st_size,
        "sha256": digest.hexdigest(),
        "status": "downloaded",
        "retrieved_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
    }


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(4 * 1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def main() -> int:
    OUT.mkdir(parents=True, exist_ok=True)
    INDEX.mkdir(parents=True, exist_ok=True)
    root_inventory = save_index_snapshots()
    catalog_items, catalog_inventory = discover_catalog_samples()
    targets = FIXED + catalog_items
    records: list[dict] = []
    total = 0
    for index, (label, relative) in enumerate(targets, 1):
        url = urljoin(BASE, relative)
        # IRSA timestamps contain colons, which are not valid in Windows names.
        filename = re.sub(r'[<>:"/\\|?*]', "_", relative.replace("/", "__"))
        destination = OUT / label / filename
        try:
            expected = remote_size(url)
            if destination.exists() and (not expected or destination.stat().st_size == expected):
                record = {
                    "url": url,
                    "local_path": str(destination.relative_to(ROOT)),
                    "bytes": destination.stat().st_size,
                    "sha256": sha256_file(destination),
                    "status": "already_present",
                    "retrieved_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
                    "label": label,
                }
                records.append(record)
                total += record["bytes"]
                print(f"[{index}/{len(targets)}] already present {label} {record['bytes']} bytes", flush=True)
                continue
            if expected and total + expected > MAX_TOTAL:
                records.append({"label": label, "url": url, "status": "skipped_size_budget", "expected_bytes": expected})
                print(f"[{index}/{len(targets)}] skip budget {expected} {relative}", flush=True)
                continue
            print(f"[{index}/{len(targets)}] {label} {expected} bytes", flush=True)
            record = download(url, destination)
            record["label"] = label
            records.append(record)
            total += record["bytes"]
        except Exception as exc:
            records.append({"label": label, "url": url, "status": "failed", "error": f"{type(exc).__name__}: {exc}"})
            print(f"  failed: {exc}", flush=True)
    (INDEX / "q1_remote_root_inventory.json").write_text(json.dumps(root_inventory, ensure_ascii=False, indent=2), encoding="utf-8")
    (INDEX / "q1_catalog_inventory.json").write_text(json.dumps(catalog_inventory, ensure_ascii=False, indent=2), encoding="utf-8")
    (INDEX / "q1_sample_downloads.json").write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
    fields = sorted({key for row in records for key in row})
    with (INDEX / "q1_sample_downloads.csv").open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fields)
        writer.writeheader()
        writer.writerows(records)
    print(f"Downloaded {sum(row.get('status') == 'downloaded' for row in records)} files, {total} bytes", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
