#!/usr/bin/env python3
"""Build a local, traceable Euclid research corpus."""

from __future__ import annotations

import csv
import hashlib
import json
import re
import time
from dataclasses import dataclass, asdict
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup


ROOT = Path(__file__).resolve().parent.parent.parent
DATA = ROOT / "data"
INDEX = DATA / "00_索引"
USER_AGENT = "EuclidMuseumResearchCorpus/1.0 (research archiving; contact via local operator)"
SESSION = requests.Session()
SESSION.headers.update({"User-Agent": USER_AGENT, "Accept": "*/*"})
TIMEOUT = (20, 180)
MAX_ITEM_BYTES = 2_200_000_000


@dataclass(frozen=True)
class Source:
    category: str
    filename: str
    url: str
    source_type: str
    priority: str
    authority: str
    license_note: str = ""
    research_note: str = ""


SOURCES = [
    # Mission overview and institutional context
    Source("01_任务总览", "ESA_Euclid_mission_overview.html", "https://www.esa.int/Science_Exploration/Space_Science/Euclid", "webpage", "P0", "ESA"),
    Source("01_任务总览", "ESA_Euclid_overview.html", "https://www.esa.int/Science_Exploration/Space_Science/Euclid_overview", "webpage", "P0", "ESA"),
    Source("01_任务总览", "NASA_JPL_Euclid_mission.html", "https://science.nasa.gov/mission/euclid/", "webpage", "P0", "NASA"),
    Source("01_任务总览", "ENSCI_about_the_mission.html", "https://euclid.caltech.edu/page/about-the-mission", "webpage", "P0", "NASA/IPAC"),
    Source("01_任务总览", "Euclid_Consortium_home.html", "https://www.euclid-ec.org/", "webpage", "P0", "Euclid Consortium"),
    Source("01_任务总览", "Euclid_timeline.html", "https://www.euclid-ec.org/public/timeline/", "webpage", "P1", "Euclid Consortium"),
    Source("01_任务总览", "ESA_Euclid_launch_kit.pdf", "https://esamultimedia.esa.int/docs/science/Euclid-LaunchKit.pdf", "pdf", "P1", "ESA"),

    # Instruments and spacecraft
    Source("02_仪器_VIS_NISP", "ESA_Euclid_instruments.html", "https://www.esa.int/Science_Exploration/Space_Science/Euclid/Euclid_s_instruments", "webpage", "P0", "ESA"),
    Source("02_仪器_VIS_NISP", "Euclid_VIS.html", "https://www.euclid-ec.org/public/mission/vis/", "webpage", "P0", "Euclid Consortium"),
    Source("02_仪器_VIS_NISP", "Euclid_NISP.html", "https://www.euclid-ec.org/public/mission/nisp/", "webpage", "P0", "Euclid Consortium"),
    Source("02_仪器_VIS_NISP", "Euclid_satellite.html", "https://www.euclid-ec.org/public/mission/satellite/", "webpage", "P1", "Euclid Consortium"),
    Source("02_仪器_VIS_NISP", "Euclid_telescope.html", "https://www.euclid-ec.org/public/mission/telescope/", "webpage", "P1", "Euclid Consortium"),
    Source("02_仪器_VIS_NISP", "ENSCI_instruments.html", "https://euclid.caltech.edu/page/instruments", "webpage", "P1", "NASA/IPAC"),
    Source("02_仪器_VIS_NISP", "ESA_early_commissioning_test_images.html", "https://www.esa.int/ESA_Multimedia/Images/2023/07/Euclid_early_commissioning_test_images", "webpage", "P1", "ESA", "CC BY-SA 3.0 IGO or ESA Standard Licence"),

    # Survey design and ground segment
    Source("03_巡天设计", "Euclid_surveys.html", "https://www.euclid-ec.org/public/data/surveys/", "webpage", "P0", "Euclid Consortium"),
    Source("03_巡天设计", "ESA_Euclid_survey.html", "https://www.cosmos.esa.int/web/euclid/euclid-survey", "webpage", "P0", "ESA"),
    Source("03_巡天设计", "Euclid_ground_segment.html", "https://www.euclid-ec.org/public/data/ground-segment/", "webpage", "P0", "Euclid Consortium"),
    Source("03_巡天设计", "Euclid_simulations.html", "https://www.euclid-ec.org/public/data/simulations/", "webpage", "P1", "Euclid Consortium"),
    Source("03_巡天设计", "ESA_timeline.html", "https://www.cosmos.esa.int/web/euclid/timeline", "webpage", "P1", "ESA"),

    # Data products, archives and release documentation
    Source("04_数据产品与档案", "ENSCI_data_products.html", "https://euclid.caltech.edu/page/data-products", "webpage", "P0", "NASA/IPAC"),
    Source("04_数据产品与档案", "ENSCI_release_timeline.html", "https://euclid.caltech.edu/page/data-release-timeline", "webpage", "P0", "NASA/IPAC"),
    Source("04_数据产品与档案", "ENSCI_DR1.html", "https://euclid.caltech.edu/page/euclid-dr1", "webpage", "P1", "NASA/IPAC"),
    Source("04_数据产品与档案", "ENSCI_technical_FAQ.html", "https://euclid.caltech.edu/page/euclid-faq-tech/", "webpage", "P1", "NASA/IPAC"),
    Source("04_数据产品与档案", "IRSA_Euclid_mission.html", "https://irsa.ipac.caltech.edu/Missions/euclid.html", "webpage", "P0", "NASA/IPAC IRSA"),
    Source("04_数据产品与档案", "IRSA_Q1_overview.html", "https://irsa.ipac.caltech.edu/data/Euclid/docs/overview_q1.html", "webpage", "P0", "NASA/IPAC IRSA"),
    Source("04_数据产品与档案", "IRSA_Euclid_archive_user_guide.pdf", "https://irsa.ipac.caltech.edu/data/Euclid/docs/euclid_archive_at_irsa_user_guide.pdf", "pdf", "P0", "NASA/IPAC IRSA"),
    Source("04_数据产品与档案", "IRSA_Euclid_explorer_help.pdf", "https://irsa.ipac.caltech.edu/onlinehelp/euclid/help.pdf", "pdf", "P1", "NASA/IPAC IRSA"),
    Source("04_数据产品与档案", "IRSA_downloading_data.html", "https://irsa.ipac.caltech.edu/onlinehelp/euclid/euclid/downloads.html", "webpage", "P1", "NASA/IPAC IRSA"),
    Source("04_数据产品与档案", "IRSA_searching.html", "https://irsa.ipac.caltech.edu/onlinehelp/euclid/euclid/searching.html", "webpage", "P1", "NASA/IPAC IRSA"),
    Source("04_数据产品与档案", "ESA_Q1_contents.html", "https://www.cosmos.esa.int/web/euclid/q1-contents", "webpage", "P0", "ESA"),
    Source("04_数据产品与档案", "ESA_Q1_tutorials.html", "https://www.cosmos.esa.int/web/euclid/q1-tutorials-help", "webpage", "P1", "ESA"),
    Source("04_数据产品与档案", "Q1_Explanatory_Supplement_master.html", "https://euclid.esac.esa.int/dr/q1/expsup/master.html", "webpage", "P0", "ESA/Euclid Consortium"),
    Source("04_数据产品与档案", "Q1_Data_Product_Description_master.html", "https://euclid.esac.esa.int/dr/q1/dpdd/frontpage.html", "webpage", "P0", "ESA/Euclid Consortium"),

    # ERO, Q1 and Q2 releases
    Source("05_ERO_Q1_Q2", "ESA_ERO_public_release.html", "https://www.cosmos.esa.int/web/euclid/ero-public-release", "webpage", "P0", "ESA"),
    Source("05_ERO_Q1_Q2", "Euclid_ERO_first_science_results.html", "https://www.euclid-ec.org/public/press-releases/first-science-results-and-exclusive-ero-data/", "webpage", "P0", "Euclid Consortium"),
    Source("05_ERO_Q1_Q2", "ESA_Q1_release.html", "https://www.esa.int/Science_Exploration/Space_Science/Euclid/Euclid_opens_data_treasure_trove_offers_glimpse_of_deep_fields", "webpage", "P0", "ESA"),
    Source("05_ERO_Q1_Q2", "Euclid_Q1_release.html", "https://www.euclid-ec.org/science/q1/", "webpage", "P0", "Euclid Consortium"),
    Source("05_ERO_Q1_Q2", "Euclid_Q2_release.html", "https://www.euclid-ec.org/science/q2/", "webpage", "P0", "Euclid Consortium"),
    Source("05_ERO_Q1_Q2", "Euclid_Q2_overview_paper.pdf", "https://pubs.euclid-ec.org/public/coordinated_release/beaulieu_etal.pdf", "pdf", "P0", "Euclid Consortium", "Open-access preprint"),
    Source("05_ERO_Q1_Q2", "Euclid_Q2_arXiv_2606.25883.pdf", "https://arxiv.org/pdf/2606.25883", "pdf", "P0", "arXiv"),
    Source("05_ERO_Q1_Q2", "ESA_Q2_galactic_bulge_release.html", "https://www.esa.int/Science_Exploration/Space_Science/Euclid/ESA_s_Euclid_captures_the_Milky_Way_s_crowded_heart", "webpage", "P0", "ESA"),

    # Core reference papers and methods
    Source("06_核心论文", "2011_Euclid_Red_Book_arXiv_1110.3193.pdf", "https://arxiv.org/pdf/1110.3193", "pdf", "P0", "arXiv/ESA"),
    Source("06_核心论文", "2022_Euclid_Wide_Survey_arXiv_2108.01201.pdf", "https://arxiv.org/pdf/2108.01201", "pdf", "P0", "arXiv/A&A"),
    Source("06_核心论文", "2025_Euclid_I_Overview_arXiv_2405.13491.pdf", "https://arxiv.org/pdf/2405.13491", "pdf", "P0", "arXiv/A&A"),
    Source("06_核心论文", "2025_Euclid_II_VIS_arXiv_2405.13492.pdf", "https://arxiv.org/pdf/2405.13492", "pdf", "P0", "arXiv/A&A"),
    Source("06_核心论文", "2025_Euclid_III_NISP_arXiv_2405.13493.pdf", "https://arxiv.org/pdf/2405.13493", "pdf", "P0", "arXiv/A&A"),
    Source("06_核心论文", "2025_Euclid_IV_NISP_calibration_arXiv_2405.13494.pdf", "https://arxiv.org/pdf/2405.13494", "pdf", "P1", "arXiv/A&A"),
    Source("06_核心论文", "2025_Euclid_V_Flagship_simulation_arXiv_2405.13495.pdf", "https://arxiv.org/pdf/2405.13495", "pdf", "P1", "arXiv/A&A"),
    Source("06_核心论文", "2025_ERO_programme_pipeline_arXiv_2405.13496.pdf", "https://arxiv.org/pdf/2405.13496", "pdf", "P0", "arXiv/A&A"),
    Source("06_核心论文", "2015_Cosmology_with_cosmic_shear_arXiv_1411.0115.pdf", "https://arxiv.org/pdf/1411.0115", "pdf", "P1", "arXiv"),
    Source("06_核心论文", "2018_Photometric_redshift_review_arXiv_1805.12574.pdf", "https://arxiv.org/pdf/1805.12574", "pdf", "P1", "arXiv"),
    Source("06_核心论文", "2005_BAO_detection_SDSS_arXiv_astro-ph_0501171.pdf", "https://arxiv.org/pdf/astro-ph/0501171", "pdf", "P2", "arXiv"),
    Source("06_核心论文", "AandA_Euclid_I_Overview_aa50810-24.pdf", "https://www.aanda.org/articles/aa/pdf/2025/05/aa50810-24.pdf", "pdf", "P1", "A&A", "CC BY 4.0"),
    Source("06_核心论文", "AandA_Euclid_II_VIS_aa50996-24.pdf", "https://www.aanda.org/articles/aa/pdf/2025/05/aa50996-24.pdf", "pdf", "P1", "A&A", "CC BY 4.0"),
    Source("06_核心论文", "AandA_Euclid_III_NISP_aa50786-24.pdf", "https://www.aanda.org/articles/aa/pdf/2025/05/aa50786-24.pdf", "pdf", "P1", "A&A", "CC BY 4.0"),
    Source("06_核心论文", "AandA_ERO_programme_pipeline_aa50803-24.pdf", "https://www.aanda.org/articles/aa/pdf/2025/05/aa50803-24.pdf", "pdf", "P0", "A&A", "CC BY 4.0"),
    Source("06_核心论文", "AandA_ERO_globular_clusters_aa49696-24.pdf", "https://www.aanda.org/articles/aa/pdf/2025/05/aa49696-24.pdf", "pdf", "P2", "A&A", "CC BY 4.0"),
    Source("06_核心论文", "AandA_ERO_Perseus_aa50808-24.pdf", "https://www.aanda.org/articles/aa/pdf/2025/05/aa50808-24.pdf", "pdf", "P1", "A&A", "CC BY 4.0"),
    Source("06_核心论文", "AandA_ERO_lens_search_aa51868-24.pdf", "https://www.aanda.org/articles/aa/pdf/2025/05/aa51868-24.pdf", "pdf", "P1", "A&A", "CC BY 4.0"),
    Source("06_核心论文", "AandA_ERO_high_redshift_preview_aa50776-24.pdf", "https://www.aanda.org/articles/aa/pdf/2025/05/aa50776-24.pdf", "pdf", "P2", "A&A", "CC BY 4.0"),

    # Survey concept and exhibit logic
    Source("07_巡天概念与方法", "IAU_Astro4Edu_astronomical_survey.html", "https://astro4edu.org/resources/glossary/term/529/", "webpage", "P1", "IAU OAE"),
    Source("07_巡天概念与方法", "Wikipedia_Astronomical_survey.html", "https://en.wikipedia.org/wiki/Astronomical_survey", "webpage", "P2", "Wikipedia", "CC BY-SA"),
    Source("07_巡天概念与方法", "Wikipedia_巡天调查.html", "https://zh.wikipedia.org/wiki/%E5%B7%A1%E5%A4%A9%E8%AA%BF%E6%9F%A5", "webpage", "P2", "Wikipedia", "CC BY-SA"),
    Source("07_巡天概念与方法", "Xinhua_为什么要巡天.html", "http://www.news.cn/tech/20211123/7c018a8202f541c58d7d9cd3cf67d6e9/c.html", "webpage", "P2", "新华社"),

    # Public communication and exhibit-ready assets
    Source("08_展项与传播素材", "ESA_first_images_release.html", "https://www.esa.int/Newsroom/Press_Releases/Euclid_s_first_images_the_dazzling_edge_of_darkness", "webpage", "P0", "ESA"),
    Source("08_展项与传播素材", "ESA_first_images_gallery.html", "https://www.esa.int/ESA_Multimedia/Images/2023/11/Euclid_s_first_images_the_dazzling_edge_of_darkness", "webpage", "P0", "ESA", "CC BY-SA 3.0 IGO or ESA Standard Licence"),
    Source("08_展项与传播素材", "ESA_Q2_galactic_bulge_27k.jpg", "https://www.esa.int/var/esa/storage/images/esa_multimedia/images/2026/06/euclid_s_galactic_bulge_survey/27320643-1-eng-GB/Euclid_s_galactic_bulge_survey.jpg", "image", "P0", "ESA", "CC BY-SA 3.0 IGO or ESA Standard Licence"),
    Source("08_展项与传播素材", "ESA_Q2_galactic_bulge_page.html", "https://www.esa.int/ESA_Multimedia/Images/2026/06/Euclid_s_galactic_bulge_survey", "webpage", "P0", "ESA", "CC BY-SA 3.0 IGO or ESA Standard Licence"),
    Source("08_展项与传播素材", "ESA_Euclid_animation_page.html", "https://www.esa.int/ESA_Multimedia/Videos/2023/01/Euclid_animation_from_all_sides", "webpage", "P1", "ESA", "ESA Standard Licence"),
    Source("08_展项与传播素材", "ESA_Euclid_mission_video_page.html", "https://www.esa.int/ESA_Multimedia/Videos/2023/06/Euclid_ESA_s_mission_into_the_unknown/%28lang%29", "webpage", "P1", "ESA", "ESA Standard Licence"),
    Source("08_展项与传播素材", "ESA_Q2_planets_video_page.html", "https://www.esa.int/ESA_Multimedia/Videos/2026/06/Thousands_of_planets_are_hidden_in_this_photo", "webpage", "P1", "ESA", "ESA Standard Licence; includes third-party content"),
]


def safe_text(html: bytes, url: str) -> str:
    soup = BeautifulSoup(html, "html.parser")
    for node in soup(["script", "style", "noscript", "svg"]):
        node.decompose()
    title = soup.title.get_text(" ", strip=True) if soup.title else ""
    text = "\n".join(line.strip() for line in soup.get_text("\n").splitlines() if line.strip())
    return f"Source URL: {url}\nTitle: {title}\n\n{text}\n"


def download_one(source: Source) -> dict:
    destination = DATA / source.category / source.filename
    destination.parent.mkdir(parents=True, exist_ok=True)
    record = asdict(source) | {
        "status": "pending",
        "http_status": "",
        "bytes": 0,
        "sha256": "",
        "local_path": str(destination.relative_to(ROOT)),
        "retrieved_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "error": "",
    }
    try:
        with SESSION.get(source.url, stream=True, timeout=TIMEOUT, allow_redirects=True) as response:
            record["http_status"] = response.status_code
            record["final_url"] = response.url
            response.raise_for_status()
            expected = int(response.headers.get("Content-Length", "0") or 0)
            if expected > MAX_ITEM_BYTES:
                raise RuntimeError(f"item too large: {expected} bytes")
            digest = hashlib.sha256()
            count = 0
            with destination.open("wb") as handle:
                for chunk in response.iter_content(1024 * 1024):
                    if not chunk:
                        continue
                    count += len(chunk)
                    if count > MAX_ITEM_BYTES:
                        raise RuntimeError(f"item exceeded {MAX_ITEM_BYTES} byte limit")
                    handle.write(chunk)
                    digest.update(chunk)
            record["bytes"] = count
            record["sha256"] = digest.hexdigest()
            record["content_type"] = response.headers.get("Content-Type", "")
            record["status"] = "downloaded"
        if source.source_type == "webpage":
            text_path = destination.with_suffix(".txt")
            text_path.write_text(safe_text(destination.read_bytes(), source.url), encoding="utf-8")
            record["text_path"] = str(text_path.relative_to(ROOT))
    except Exception as exc:
        record["status"] = "failed"
        record["error"] = f"{type(exc).__name__}: {exc}"
        if destination.exists() and destination.stat().st_size == 0:
            destination.unlink()
    return record


def mirror_html_tree(start_url: str, output_dir: Path, allowed_prefix: str, max_pages: int = 250) -> list[dict]:
    """Mirror documentation HTML pages on one URL prefix, without large binary assets."""
    output_dir.mkdir(parents=True, exist_ok=True)
    queue = [start_url]
    visited: set[str] = set()
    results: list[dict] = []
    while queue and len(visited) < max_pages:
        url = queue.pop(0).split("#", 1)[0]
        if url in visited or not url.startswith(allowed_prefix):
            continue
        visited.add(url)
        try:
            response = SESSION.get(url, timeout=TIMEOUT, allow_redirects=True)
            response.raise_for_status()
            ctype = response.headers.get("Content-Type", "")
            if "html" not in ctype:
                continue
            rel = url[len(allowed_prefix):].strip("/") or "index.html"
            rel = re.sub(r"[^A-Za-z0-9._/-]+", "_", rel)
            if not Path(rel).suffix:
                rel += ".html"
            path = output_dir / rel
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(response.content)
            path.with_suffix(".txt").write_text(safe_text(response.content, url), encoding="utf-8")
            digest = hashlib.sha256(response.content).hexdigest()
            results.append({"url": url, "local_path": str(path.relative_to(ROOT)), "bytes": len(response.content), "sha256": digest, "status": "downloaded"})
            soup = BeautifulSoup(response.content, "html.parser")
            for anchor in soup.find_all("a", href=True):
                candidate = urljoin(url, anchor["href"]).split("#", 1)[0]
                if candidate.startswith(allowed_prefix) and candidate not in visited:
                    if not re.search(r"\.(pdf|zip|fits?|fz|jpg|jpeg|png|tiff?|mp4)(\?|$)", candidate, re.I):
                        queue.append(candidate)
            time.sleep(0.12)
        except Exception as exc:
            results.append({"url": url, "status": "failed", "error": f"{type(exc).__name__}: {exc}"})
    return results


def write_indexes(records: list[dict], mirrored: list[dict]) -> None:
    INDEX.mkdir(parents=True, exist_ok=True)
    fields = sorted({key for row in records for key in row})
    with (INDEX / "download_manifest.csv").open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fields)
        writer.writeheader()
        writer.writerows(records)
    (INDEX / "download_manifest.json").write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
    (INDEX / "mirrored_documentation.json").write_text(json.dumps(mirrored, ensure_ascii=False, indent=2), encoding="utf-8")
    summary = {
        "generated_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "source_count": len(records),
        "downloaded": sum(row["status"] == "downloaded" for row in records),
        "failed": sum(row["status"] == "failed" for row in records),
        "bytes_downloaded": sum(int(row.get("bytes", 0)) for row in records),
        "mirrored_pages": sum(row.get("status") == "downloaded" for row in mirrored),
    }
    (INDEX / "collection_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")


def main() -> int:
    for category in sorted({source.category for source in SOURCES}):
        (DATA / category).mkdir(parents=True, exist_ok=True)
    records: list[dict] = []
    for index, source in enumerate(SOURCES, 1):
        print(f"[{index}/{len(SOURCES)}] {source.category}/{source.filename}", flush=True)
        record = download_one(source)
        records.append(record)
        print(f"  {record['status']} {record.get('bytes', 0)} bytes {record.get('error', '')}", flush=True)
        time.sleep(0.15)

    mirrored: list[dict] = []
    print("[mirror] Q1 Explanatory Supplement", flush=True)
    mirrored.extend(mirror_html_tree(
        "https://euclid.esac.esa.int/dr/q1/expsup/master.html",
        DATA / "04_数据产品与档案" / "Q1_Explanatory_Supplement",
        "https://euclid.esac.esa.int/dr/q1/expsup/",
        max_pages=220,
    ))
    print("[mirror] Q1 Data Product Description Document", flush=True)
    mirrored.extend(mirror_html_tree(
        "https://euclid.esac.esa.int/dr/q1/dpdd/frontpage.html",
        DATA / "04_数据产品与档案" / "Q1_DPDD",
        "https://euclid.esac.esa.int/dr/q1/dpdd/",
        max_pages=220,
    ))
    write_indexes(records, mirrored)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
