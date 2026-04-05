from __future__ import annotations

import argparse
import csv
import json
import re
import subprocess
import sys
import time
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Iterable
from urllib.parse import quote, urljoin
from urllib.request import Request, urlopen

from lxml import html


ROOT = Path(r"D:\codex\gdm\ref\downloaded_articles")
DEFAULT_REPORT_ROOT = ROOT / "reports"
DEFAULT_PDF_ROOT = ROOT / "pdf"
DEFAULT_INPUT_CSV = DEFAULT_REPORT_ROOT / "doi_records_unique.csv"
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/136.0 Safari/537.36"


def sanitize(name: str) -> str:
    text = re.sub(r'[<>:"/\\|?*]+', " ", (name or "").strip())
    text = re.sub(r"\s+", " ", text).strip(" .")
    return (text[:140].strip() or "untitled")


def is_pdf(path: Path) -> bool:
    try:
        with path.open("rb") as f:
            return f.read(4) == b"%PDF"
    except OSError:
        return False


def curl_download(url: str, destination: Path, timeout: int = 90) -> bool:
    temp = destination.with_suffix(destination.suffix + ".download")
    if temp.exists():
        temp.unlink()
    try:
        result = subprocess.run(
            [
                "curl.exe",
                "-L",
                "-A",
                UA,
                "--retry",
                "2",
                "--retry-delay",
                "2",
                "--fail",
                "--silent",
                "--show-error",
                "--output",
                str(temp),
                url,
            ],
            timeout=timeout,
            check=False,
        )
        if result.returncode != 0 or not is_pdf(temp):
            if temp.exists():
                temp.unlink()
            return False
        if destination.exists():
            destination.unlink()
        temp.replace(destination)
        return True
    except Exception:
        if temp.exists():
            temp.unlink()
        return False


def fetch_json(url: str) -> dict:
    req = Request(url, headers={"User-Agent": UA, "Accept": "application/json"})
    with urlopen(req, timeout=35) as response:
        return json.loads(response.read().decode("utf-8"))


def fetch_bytes(url: str) -> tuple[bytes, str, str]:
    req = Request(
        url,
        headers={
            "User-Agent": UA,
            "Accept": "text/html,application/xhtml+xml,application/xml,application/pdf;q=0.9,*/*;q=0.8",
        },
    )
    with urlopen(req, timeout=35) as response:
        data = response.read()
        final_url = response.geturl()
        content_type = response.headers.get_content_type()
        return data, final_url, content_type


def add_unique(items: list[str], seen: set[str], value: str | None) -> None:
    if not value:
        return
    value = value.strip()
    if value and value not in seen:
        seen.add(value)
        items.append(value)


def collect_openalex_candidates(metadata: dict, doi: str, doi_link: str) -> tuple[list[str], list[str], str, str]:
    pdf_urls: list[str] = []
    landing_urls: list[str] = []
    pdf_seen: set[str] = set()
    landing_seen: set[str] = set()

    for key in ("best_oa_location", "primary_location"):
        location = metadata.get(key)
        if isinstance(location, dict):
            add_unique(pdf_urls, pdf_seen, location.get("pdf_url"))
            add_unique(landing_urls, landing_seen, location.get("landing_page_url"))

    for location in metadata.get("locations", []) or []:
        if isinstance(location, dict):
            add_unique(pdf_urls, pdf_seen, location.get("pdf_url"))
            add_unique(landing_urls, landing_seen, location.get("landing_page_url"))

    add_unique(landing_urls, landing_seen, doi_link)
    add_unique(landing_urls, landing_seen, f"https://doi.org/{doi}")

    oa = metadata.get("open_access") or {}
    is_oa = str(oa.get("is_oa", ""))
    oa_status = str(oa.get("oa_status", ""))
    return pdf_urls, landing_urls, is_oa, oa_status


def html_pdf_candidates(url: str) -> tuple[list[str], str]:
    candidates: list[str] = []
    seen: set[str] = set()
    data, final_url, content_type = fetch_bytes(url)

    if content_type == "application/pdf" or data[:4] == b"%PDF":
        add_unique(candidates, seen, final_url)
        return candidates, final_url

    tree = html.fromstring(data)
    tree.make_links_absolute(final_url)
    xpaths = [
        "//meta[translate(@name,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz')='citation_pdf_url']/@content",
        "//meta[translate(@property,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz')='citation_pdf_url']/@content",
        "//meta[contains(translate(@name,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'pdf')]/@content",
        "//meta[contains(translate(@property,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'pdf')]/@content",
        "//a[contains(translate(@href,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'.pdf')]/@href",
        "//a[contains(translate(normalize-space(string(.)),'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'pdf')]/@href",
        "//link[contains(translate(@href,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'.pdf')]/@href",
        "//iframe[contains(translate(@src,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'.pdf')]/@src",
        "//embed[contains(translate(@src,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'.pdf')]/@src",
    ]
    for xp in xpaths:
        for raw in tree.xpath(xp):
            add_unique(candidates, seen, urljoin(final_url, str(raw)))

    return candidates, final_url


def load_records(path: Path) -> list[dict]:
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", default=str(DEFAULT_INPUT_CSV))
    parser.add_argument("--pdf-root", default=str(DEFAULT_PDF_ROOT))
    parser.add_argument("--report-root", default=str(DEFAULT_REPORT_ROOT))
    args = parser.parse_args()

    input_csv = Path(args.input)
    pdf_root = Path(args.pdf_root)
    report_root = Path(args.report_root)

    report_root.mkdir(parents=True, exist_ok=True)
    pdf_root.mkdir(parents=True, exist_ok=True)
    records = load_records(input_csv)
    results: list[dict] = []

    for index, row in enumerate(records, start=1):
        title = (row.get("Title") or "").strip()
        doi = (row.get("DOI") or "").strip()
        doi_link = (row.get("DoiLink") or "").strip()
        source_oa = (row.get("OpenAccess") or "").strip()
        safe_name = f"{index:03d}_{sanitize(title)}.pdf"
        pdf_path = pdf_root / safe_name

        status = "not_attempted"
        method = ""
        note = ""
        pdf_url_used = ""
        landing_url_used = ""
        openalex_is_oa = ""
        openalex_oa_status = ""

        if pdf_path.exists() and is_pdf(pdf_path):
            status = "existing_pdf"
        else:
            try:
                metadata = fetch_json(f"https://api.openalex.org/works/https://doi.org/{quote(doi, safe='')}")
                pdf_urls, landing_urls, openalex_is_oa, openalex_oa_status = collect_openalex_candidates(metadata, doi, doi_link)

                downloaded = False
                for pdf_url in pdf_urls:
                    if curl_download(pdf_url, pdf_path):
                        status = "downloaded_pdf"
                        method = "openalex_pdf_url"
                        pdf_url_used = pdf_url
                        downloaded = True
                        break

                should_probe_pages = not downloaded and (
                    openalex_is_oa.lower() == "true" or bool(source_oa)
                )
                if should_probe_pages:
                    for landing_url in landing_urls:
                        try:
                            candidate_urls, resolved_landing = html_pdf_candidates(landing_url)
                        except Exception:
                            continue
                        landing_url_used = resolved_landing or landing_url
                        for candidate_url in candidate_urls:
                            if curl_download(candidate_url, pdf_path):
                                status = "downloaded_pdf"
                                method = "html_pdf_candidate"
                                pdf_url_used = candidate_url
                                downloaded = True
                                break
                        if downloaded:
                            break

                if not downloaded and status != "existing_pdf":
                    if openalex_is_oa.lower() == "true" or bool(source_oa):
                        status = "oa_found_but_not_downloaded"
                        note = "Open access indicated, but no direct PDF could be fetched automatically."
                    else:
                        status = "no_open_pdf_found"
                        note = "No open-access PDF detected automatically."
            except Exception as exc:
                status = "metadata_lookup_failed"
                note = str(exc)

        results.append(
            {
                "Index": index,
                "RefFile": row.get("RefFile", ""),
                "Row": row.get("Row", ""),
                "Title": title,
                "DOI": doi,
                "SourceOpenAccess": source_oa,
                "OpenAlexIsOa": openalex_is_oa,
                "OpenAlexOaStatus": openalex_oa_status,
                "Method": method,
                "Status": status,
                "PdfUrlUsed": pdf_url_used,
                "LandingUrlUsed": landing_url_used,
                "LocalFile": str(pdf_path) if pdf_path.exists() and is_pdf(pdf_path) else "",
                "Note": note,
            }
        )
        print(f"[{index}/{len(records)}] {status}: {title[:90]}")
        sys.stdout.flush()
        time.sleep(0.15)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_csv = report_root / f"download_report_{timestamp}.csv"
    summary_txt = report_root / f"download_summary_{timestamp}.txt"

    with report_csv.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=list(results[0].keys()) if results else [])
        writer.writeheader()
        writer.writerows(results)

    counts = Counter(item["Status"] for item in results)
    lines = [
        f"Report: {report_csv}",
        f"Generated: {datetime.now():%Y-%m-%d %H:%M:%S}",
        "",
        "Status summary:",
    ]
    for status, count in counts.most_common():
        lines.append(f"{status}: {count}")
    lines.append("")
    lines.append("Downloaded files:")
    for item in results:
        if item["LocalFile"]:
            lines.append(item["LocalFile"])
    summary_txt.write_text("\n".join(lines), encoding="utf-8")

    print(f"\nPDF folder: {pdf_root}")
    print(f"Report CSV: {report_csv}")
    print(f"Summary TXT: {summary_txt}")
    for status, count in counts.most_common():
        print(f"{status}: {count}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
