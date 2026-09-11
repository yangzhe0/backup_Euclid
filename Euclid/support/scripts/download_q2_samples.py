#!/usr/bin/env python3
"""Download the complete Q2 extraction toolkit/cutouts and inventory the full release."""

from __future__ import annotations

import csv
import concurrent.futures
import hashlib
import json
import stat
import time
from pathlib import Path

import paramiko


ROOT = Path(__file__).resolve().parent.parent.parent
OUT = ROOT / "data" / "09_样例数据" / "Q2_EGBS_extractor_and_cutouts"
INDEX = ROOT / "data" / "00_索引"
HOST = "ftp-bdt.cosmos.esa.int"
REMOTE_ROOT = "/pub/EUC_Q2/egbs-v1"
DOWNLOAD_TREES = ("EuclidExtractor", "PSFEx_model")
DOWNLOAD_ROOT_FILES = ("README.md", "integrity_check.sh", "splitsci.py", "checksums.sha256")
WORKERS = 4


def connect():
    transport = paramiko.Transport((HOST, 22))
    transport.connect(username="anonymous", password="")
    return transport, paramiko.SFTPClient.from_transport(transport)


def walk(sftp, path: str):
    stack = [path]
    while stack:
        current = stack.pop()
        for item in sftp.listdir_attr(current):
            remote = current.rstrip("/") + "/" + item.filename
            if stat.S_ISDIR(item.st_mode):
                stack.append(remote)
            else:
                yield remote, item


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(4 * 1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def download_file(sftp, remote: str, size: int) -> dict:
    relative = remote[len(REMOTE_ROOT):].lstrip("/")
    local = OUT / relative
    local.parent.mkdir(parents=True, exist_ok=True)
    if local.exists() and local.stat().st_size == size:
        return {
            "remote_path": remote,
            "local_path": str(local.relative_to(ROOT)),
            "bytes": size,
            "sha256": sha256(local),
            "status": "already_present",
        }
    partial = local.with_suffix(local.suffix + ".part")
    if partial.exists():
        partial.unlink()
    sftp.get(remote, str(partial))
    if partial.stat().st_size != size:
        raise IOError(f"size mismatch for {remote}: {partial.stat().st_size} != {size}")
    partial.replace(local)
    return {
        "remote_path": remote,
        "local_path": str(local.relative_to(ROOT)),
        "bytes": size,
        "sha256": sha256(local),
        "status": "downloaded",
    }


def download_chunk(numbered_targets: list[tuple[int, str, int]], total: int) -> list[dict]:
    """Download one independent shard over its own SFTP connection."""
    transport, sftp = connect()
    records = []
    try:
        for index, remote, size in numbered_targets:
            print(f"[{index}/{total}] {size} {remote}", flush=True)
            try:
                record = download_file(sftp, remote, size)
                record["retrieved_at"] = time.strftime("%Y-%m-%dT%H:%M:%S%z")
                records.append(record)
            except Exception as exc:
                records.append({
                    "remote_path": remote,
                    "bytes": size,
                    "status": "failed",
                    "error": f"{type(exc).__name__}: {exc}",
                })
    finally:
        sftp.close()
        transport.close()
    return records


def main() -> int:
    OUT.mkdir(parents=True, exist_ok=True)
    INDEX.mkdir(parents=True, exist_ok=True)
    transport, sftp = connect()
    try:
        full_inventory = []
        for remote, item in walk(sftp, REMOTE_ROOT):
            full_inventory.append({
                "remote_path": remote,
                "bytes": item.st_size,
                "mtime": item.st_mtime,
            })
        (INDEX / "q2_full_remote_inventory.json").write_text(
            json.dumps(full_inventory, ensure_ascii=False, indent=2), encoding="utf-8"
        )

        targets: list[tuple[str, int]] = []
        by_path = {row["remote_path"]: row["bytes"] for row in full_inventory}
        for tree in DOWNLOAD_TREES:
            prefix = f"{REMOTE_ROOT}/{tree}/"
            targets.extend((path, size) for path, size in by_path.items() if path.startswith(prefix))
        for name in DOWNLOAD_ROOT_FILES:
            path = f"{REMOTE_ROOT}/{name}"
            if path in by_path:
                targets.append((path, by_path[path]))
        targets.sort()

        # The release contains many small files.  Separate SFTP sessions avoid
        # serial round-trip latency while keeping each connection single-threaded.
        numbered = [(index, remote, size) for index, (remote, size) in enumerate(targets, 1)]
        shards = [numbered[offset::WORKERS] for offset in range(WORKERS)]
        records = []
        with concurrent.futures.ThreadPoolExecutor(max_workers=WORKERS) as pool:
            futures = [pool.submit(download_chunk, shard, len(targets)) for shard in shards if shard]
            for future in concurrent.futures.as_completed(futures):
                records.extend(future.result())
        records.sort(key=lambda row: row["remote_path"])
        (INDEX / "q2_sample_downloads.json").write_text(
            json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        fields = sorted({key for row in records for key in row})
        with (INDEX / "q2_sample_downloads.csv").open("w", newline="", encoding="utf-8-sig") as handle:
            writer = csv.DictWriter(handle, fieldnames=fields)
            writer.writeheader()
            writer.writerows(records)
        print(
            f"Downloaded/present {sum(row['status'] in ('downloaded', 'already_present') for row in records)} "
            f"files, {sum(row.get('bytes', 0) for row in records if row['status'] in ('downloaded', 'already_present'))} bytes",
            flush=True,
        )
    finally:
        sftp.close()
        transport.close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
