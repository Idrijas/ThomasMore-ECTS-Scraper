"""Thomas More Programme & Syllabus Scraper.

Fetches public course and syllabus pages from onderwijsaanbod.thomasmore.be
within the allowed /opleidingen/e/ and /syllabi/e/ scopes, caches HTML locally
under cache/, and exports structured data to JSON, Markdown, and Word (.docx).
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import time
from pathlib import Path
from typing import Any
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup
from docx import Document

DEFAULT_PROGRAM_URL = (
    "https://onderwijsaanbod.thomasmore.be/opleidingen/e/SC_53605009"
    "?faseIds=1%2C2%2C3&ids=5360501057308579"
)

ALLOWED_HOST = "onderwijsaanbod.thomasmore.be"
ALLOWED_PATH_PREFIXES = ("/opleidingen/e/", "/opleidingen/n/", "/syllabi/e/", "/syllabi/n/")
DISALLOWED_PATH_FRAGMENTS = (
    "/pdf",
    "/archief",
    "/prev",
    "/opleidingen/v",
    "/syllabi/v",
)
DISALLOWED_YEARS = tuple(str(year) for year in range(2010, 2025))

MIN_REQUEST_DELAY = 0.5
REQUEST_TIMEOUT = 20

HEADERS = {
    "User-Agent": (
        "ThomasMore-ECTS-CourseExporter/1.0 "
        "(academic course-export script; sequential polite requests)"
    )
}


def is_allowed_url(url: str) -> bool:
    """Return True only if *url* is within the permitted public English scope."""
    parsed = urlparse(url.strip())
    if parsed.scheme != "https" or parsed.netloc.lower() != ALLOWED_HOST:
        return False

    path_lower = parsed.path.lower()
    if not any(path_lower.startswith(prefix) for prefix in ALLOWED_PATH_PREFIXES):
        return False

    for fragment in DISALLOWED_PATH_FRAGMENTS:
        if fragment in path_lower:
            return False

    segments = [seg for seg in path_lower.split("/") if seg]
    for year in DISALLOWED_YEARS:
        if year in segments:
            return False

    return True


def validate_url(url: str) -> str:
    """Validate *url* against scope and robots.txt rules, raising ValueError if disallowed."""
    if not is_allowed_url(url):
        raise ValueError(
            f"Scraping this URL is blocked by Thomas More's robots.txt or outside the supported "
            f"public programme/syllabus scope: {url}\n"
            f"If you need details for this course or programme, please contact Thomas More directly "
            f"or check the official programme guide."
        )
    return url


def clean_text(el: Any) -> str:
    """Normalize whitespace in a BeautifulSoup element's text."""
    if not el:
        return ""
    return re.sub(r"\s+", " ", el.get_text(" ", strip=True)).strip()


def extract_pane_lines(pane: Any) -> list[str]:
    """Extract readable lines from a Bootstrap tab-pane element."""
    if not pane:
        return []
    lines: list[str] = []
    for node in pane.find_all(["p", "li", "tr"]):
        if node.name == "tr":
            cells = [clean_text(c) for c in node.find_all(["th", "td"]) if clean_text(c)]
            if cells:
                lines.append(" | ".join(cells))
        else:
            text = clean_text(node)
            if text:
                lines.append(text)
    if not lines:
        fallback = clean_text(pane)
        if fallback:
            lines.append(fallback)
    return lines


def program_cache_path(url: str, cache_dir: Path) -> Path:
    """Return a URL-specific local cache file path for a programme URL."""
    parsed = urlparse(url)
    slug = Path(parsed.path.rstrip("/")).name or "program"
    safe_slug = re.sub(r"[^A-Za-z0-9_-]", "_", slug)
    digest = hashlib.sha256(url.encode("utf-8")).hexdigest()[:10]
    return cache_dir / "programs" / f"{safe_slug}_{digest}.html"


def syllabus_cache_path(url: str, cache_dir: Path) -> Path:
    """Return the local cache file path for a syllabus URL."""
    parsed = urlparse(url)
    code = Path(parsed.path.rstrip("/")).name or "unknown"
    safe_code = re.sub(r"[^A-Za-z0-9_-]", "_", code)
    return cache_dir / "syllabi" / f"{safe_code}.html"


def fetch_html(
    url: str,
    cache_path: Path,
    *,
    session: requests.Session | None = None,
    refresh: bool = False,
    cache_only: bool = False,
    delay: float = MIN_REQUEST_DELAY,
    last_request_time: list[float] | None = None,
) -> tuple[str, bool]:
    """Return HTML for *url* using *cache_path* when available.

    Returns ``(html, fetched_from_network)``.
    """
    validate_url(url)

    if cache_path.exists() and not refresh:
        return cache_path.read_text(encoding="utf-8"), False

    if cache_only:
        raise FileNotFoundError(f"Cache miss in cache-only mode for {url}: {cache_path}")

    effective_delay = max(delay, MIN_REQUEST_DELAY)
    if last_request_time is not None and last_request_time[0] > 0:
        elapsed = time.monotonic() - last_request_time[0]
        if elapsed < effective_delay:
            time.sleep(effective_delay - elapsed)

    client = session or requests
    resp = client.get(url, headers=HEADERS, timeout=REQUEST_TIMEOUT)
    if last_request_time is not None:
        last_request_time[0] = time.monotonic()
    resp.raise_for_status()

    cache_path.parent.mkdir(parents=True, exist_ok=True)
    cache_path.write_text(resp.text, encoding="utf-8")
    return resp.text, True


def extract_program_tracks(html: str) -> list[tuple[str, int]]:
    """Return top-level accordion track names and their course-row counts."""
    soup = BeautifulSoup(html, "html.parser")
    tracks: list[tuple[str, int]] = []
    for acc in soup.select("div.accordion"):
        if acc.find_parent("div", class_="accordion"):
            continue
        btn = acc.select_one(":scope > .collapse-button button")
        row_count = len(acc.select("tr.module-row"))
        if btn and row_count > 0:
            name = clean_text(btn)
            if name:
                tracks.append((name, row_count))
    return tracks


def resolve_track_selection(
    tracks: list[tuple[str, int]],
    selection: str,
) -> list[str] | None:
    """Resolve a user selection (number, comma-separated numbers, 'all'/'0', or name) to track names.

    Returns ``None`` when all tracks are selected, or a list of selected track names.
    Raises ``ValueError`` if *selection* cannot be matched.
    """
    raw = selection.strip()
    if not raw or raw.lower() in ("0", "all"):
        return None

    track_names = [name for name, _ in tracks]
    chosen: list[str] = []

    for part in [p.strip() for p in raw.split(",") if p.strip()]:
        if part.isdigit():
            idx = int(part)
            if 1 <= idx <= len(track_names):
                name = track_names[idx - 1]
                if name not in chosen:
                    chosen.append(name)
            else:
                raise ValueError(f"Option {idx} is out of range (1-{len(track_names)}).")
        else:
            matches = [n for n in track_names if part.lower() in n.lower()]
            if not matches:
                raise ValueError(f"No track matched '{part}'.")
            for m in matches:
                if m not in chosen:
                    chosen.append(m)

    if not chosen:
        raise ValueError("No tracks selected.")
    return chosen


def prompt_for_tracks(tracks: list[tuple[str, int]]) -> list[str] | None:
    """Display numbered tracks in the terminal and prompt the user to pick one or more."""
    print(f"\nFound {len(tracks)} programme tracks / variations:")
    for idx, (name, count) in enumerate(tracks, start=1):
        print(f"  {idx}. {name} ({count} course rows)")
    print("  0. All tracks")

    while True:
        answer = input(
            "\nWhich track is yours? Enter number(s) or name (e.g. 1, 1,7, or 0 for all): "
        )
        try:
            return resolve_track_selection(tracks, answer)
        except ValueError as exc:
            print(f"Invalid selection: {exc} Please try again.")


def parse_program_html(
    html: str,
    program_url: str,
    selected_tracks: list[str] | None = None,
) -> list[dict[str, Any]]:
    """Parse course stubs from the programme overview HTML, deduplicating by URL."""
    soup = BeautifulSoup(html, "html.parser")
    by_url: dict[str, dict[str, Any]] = {}
    allowed_tracks = set(selected_tracks) if selected_tracks is not None else None

    for row in soup.select("tr.module-row"):
        link = row.select_one("td.module-title a[href]") or row.select_one("a[href*='/syllabi/']")
        if not link:
            continue

        url = urljoin(program_url, link["href"].strip())
        if not is_allowed_url(url):
            continue

        categories: list[str] = []
        parent = row.find_parent("div", class_="accordion")
        while parent:
            btn = parent.select_one(":scope > .collapse-button button")
            if btn:
                categories.append(clean_text(btn))
            parent = parent.find_parent("div", class_="accordion")
        categories.reverse()

        if allowed_tracks is not None:
            top_track = categories[0] if categories else ""
            if top_track not in allowed_tracks:
                continue

        path_str = " > ".join(categories)

        tooltips = [
            span.get("data-text", "").strip()
            for span in row.select("td.stage span.tooltip[data-text]")
            if span.get("data-text", "").strip()
        ]

        instructors = [
            clean_text(span)
            for span in row.select(".only-print .instructors > span")
            if clean_text(span)
        ]

        if url not in by_url:
            code = clean_text(row.select_one("td.stage-code"))
            if not code:
                code = Path(urlparse(url).path.rstrip("/")).name
            ects_el = (
                row.select_one("td.stage-credits-e strong")
                or row.select_one("td.stage-credits-n strong")
                or row.select_one("td.stage-credits strong")
            )
            by_url[url] = {
                "title": clean_text(link),
                "url": url,
                "code": code,
                "ects": clean_text(ects_el),
                "fases": row.get("data-fases", ""),
                "paths": [path_str] if path_str else [],
                "badges": tooltips,
                "instructors": instructors,
            }
        else:
            if path_str and path_str not in by_url[url]["paths"]:
                by_url[url]["paths"].append(path_str)
            for badge in tooltips:
                if badge not in by_url[url]["badges"]:
                    by_url[url]["badges"].append(badge)

    return list(by_url.values())


def _extract_card_tabs(body: Any) -> dict[str, list[str]]:
    """Extract Bootstrap tab-pane contents from an activity or assessment card body."""
    tabs_data: dict[str, list[str]] = {}
    if not body:
        return tabs_data
    for tab_link in body.select("ul.nav-tabs a[data-bs-target]"):
        tab_name = clean_text(tab_link)
        target_id = tab_link["data-bs-target"].lstrip("#")
        pane = body.find(id=target_id)
        tabs_data[tab_name] = extract_pane_lines(pane)
    return tabs_data


def parse_syllabus_html(html: str) -> dict[str, Any]:
    """Parse full syllabus details from a syllabus page HTML string."""
    soup = BeautifulSoup(html, "html.parser")
    main = soup.select_one("main") or soup

    banner_h2 = main.select_one(".jumbotron-corp h2")
    banner_meta = [
        clean_text(p)
        for p in main.select(".jumbotron-corp .card-body-right p")
        if clean_text(p)
    ]

    objectives: list[str] = []
    obj_heading = main.find(id="doelstelling")
    if obj_heading:
        for sib in obj_heading.find_next_siblings():
            if sib.name in ("h1", "h2", "h3", "h4", "h5", "h6"):
                break
            if sib.name in ("ul", "ol"):
                for li in sib.find_all("li"):
                    txt = clean_text(li)
                    if txt:
                        objectives.append(txt)
            elif sib.name in ("p", "div"):
                objectives.extend(extract_pane_lines(sib))

    learning_activities: list[dict[str, Any]] = []
    for card in main.select("#accordiononderwijsleeractiviteiten .card"):
        header = clean_text(card.select_one(".collapse-button button"))
        body = card.select_one(".card-body")
        legends = [
            clean_text(el)
            for el in (
                body.select(".activity-legend-horizontal, .activity-legend, .opo-legend")
                if body
                else []
            )
            if clean_text(el)
        ]
        learning_activities.append(
            {
                "activity": header,
                "meta": legends,
                "details": _extract_card_tabs(body),
            }
        )

    assessments: list[dict[str, Any]] = []
    for card in main.select("#accordionevaluatieactiviteiten .card"):
        header = clean_text(card.select_one(".collapse-button button"))
        body = card.select_one(".card-body")
        summary_p = body.find("p", recursive=False) if body else None
        assessments.append(
            {
                "assessment": header,
                "meta": clean_text(summary_p),
                "details": _extract_card_tabs(body),
            }
        )

    return {
        "banner_title": clean_text(banner_h2),
        "banner_meta": banner_meta,
        "objectives": objectives,
        "learning_activities": learning_activities,
        "assessments": assessments,
    }


def _format_stages(fases: str) -> str:
    """Format data-fases attribute like '[1]' or '[1, 2]' into readable stage labels."""
    nums = re.findall(r"\d+", str(fases))
    return ", ".join(nums) if nums else str(fases)


def export_markdown(records: list[dict[str, Any]], path: Path) -> None:
    """Write course records to a Markdown file with a summary table."""
    lines: list[str] = [
        "# Thomas More Programme & Course Syllabi\n",
        "## Course Summary\n",
        "| Code | Title | Stage(s) | ECTS | Status / Semester |",
        "| --- | --- | --- | --- | --- |",
    ]
    for c in records:
        title = (c.get("title") or c.get("banner_title") or "").replace("|", "\\|")
        badges = ", ".join(c.get("badges", [])).replace("|", "\\|")
        lines.append(
            f"| {c.get('code', '')} | {title} | {_format_stages(c.get('fases', ''))} "
            f"| {c.get('ects', '')} | {badges} |"
        )
    lines.append("")

    for c in records:
        lines.append(f"## {c.get('banner_title') or c.get('title', '')} ({c.get('code', '')})")
        lines.append(f"- **URL:** {c['url']}")
        lines.append(f"- **ECTS:** {c.get('ects', '')} | **Stage(s):** {_format_stages(c.get('fases', ''))}")
        if c.get("badges"):
            lines.append(f"- **Schedule / Status:** {', '.join(c['badges'])}")
        if c.get("paths"):
            lines.append(f"- **Curriculum Path:** {' ; '.join(c['paths'])}")
        if c.get("instructors"):
            lines.append(f"- **Instructors:** {' '.join(c['instructors'])}")
        if c.get("banner_meta"):
            lines.append(f"- **Banner Info:** {' | '.join(c['banner_meta'])}")
        if c.get("error"):
            lines.append(f"- **Fetch Error:** {c['error']}")

        if c.get("objectives"):
            lines.append("\n### Course Objectives")
            for obj in c["objectives"]:
                lines.append(f"- {obj}")

        if c.get("learning_activities"):
            lines.append("\n### Learning Activities")
            for act in c["learning_activities"]:
                lines.append(f"- **{act['activity']}**")
                if act.get("meta"):
                    lines.append(f"  - *Info:* {' | '.join(act['meta'])}")
                for tab, vals in act.get("details", {}).items():
                    lines.append(f"  - *{tab}:* {' | '.join(vals)}")

        if c.get("assessments"):
            lines.append("\n### Assessment Activities")
            for ev in c["assessments"]:
                lines.append(f"- **{ev['assessment']}**")
                if ev.get("meta"):
                    lines.append(f"  - *Summary:* {ev['meta']}")
                for tab, vals in ev.get("details", {}).items():
                    lines.append(f"  - *{tab}:* {' | '.join(vals)}")

        lines.append("\n---\n")

    path.write_text("\n".join(lines), encoding="utf-8")


def export_docx(records: list[dict[str, Any]], path: Path) -> None:
    """Write course records to a Word (.docx) file with a summary overview table."""
    doc = Document()
    doc.add_heading("Thomas More Programme & Course Syllabi", level=0)

    if records:
        doc.add_heading("Course Summary", level=1)
        table = doc.add_table(rows=1, cols=5)
        table.style = "Table Grid"
        headers = ["Code", "Title", "Stage(s)", "ECTS", "Status / Semester"]
        for idx, text in enumerate(headers):
            cell = table.rows[0].cells[idx]
            cell.text = text
            if cell.paragraphs and cell.paragraphs[0].runs:
                cell.paragraphs[0].runs[0].bold = True

        for c in records:
            row_cells = table.add_row().cells
            row_cells[0].text = str(c.get("code", ""))
            row_cells[1].text = str(c.get("title") or c.get("banner_title") or "")
            row_cells[2].text = _format_stages(c.get("fases", ""))
            row_cells[3].text = str(c.get("ects", ""))
            row_cells[4].text = ", ".join(c.get("badges", []))

    for c in records:
        doc.add_heading(
            f"{c.get('banner_title') or c.get('title', '')} ({c.get('code', '')})",
            level=1,
        )
        meta_p = doc.add_paragraph()
        meta_p.add_run(
            f"ECTS: {c.get('ects', '')} | Stage(s): {_format_stages(c.get('fases', ''))}\n"
        ).bold = True
        if c.get("badges"):
            meta_p.add_run(f"Status/Semester: {', '.join(c['badges'])}\n")
        if c.get("paths"):
            meta_p.add_run(f"Curriculum Path: {' ; '.join(c['paths'])}\n")
        if c.get("instructors"):
            meta_p.add_run(f"Instructors: {' '.join(c['instructors'])}\n")
        if c.get("banner_meta"):
            meta_p.add_run(f"Banner Info: {' | '.join(c['banner_meta'])}\n")
        meta_p.add_run(f"URL: {c['url']}")

        if c.get("error"):
            err_p = doc.add_paragraph()
            err_p.add_run(f"Fetch Error: {c['error']}").bold = True

        if c.get("objectives"):
            doc.add_heading("Course Objectives", level=2)
            for obj in c["objectives"]:
                doc.add_paragraph(obj, style="List Bullet")

        if c.get("learning_activities"):
            doc.add_heading("Learning Activities", level=2)
            for act in c["learning_activities"]:
                p = doc.add_paragraph(style="List Bullet")
                p.add_run(act["activity"]).bold = True
                if act.get("meta"):
                    doc.add_paragraph(f"Info: {' | '.join(act['meta'])}")
                for tab, vals in act.get("details", {}).items():
                    doc.add_paragraph(f"{tab}: {' | '.join(vals)}")

        if c.get("assessments"):
            doc.add_heading("Assessment Activities", level=2)
            for ev in c["assessments"]:
                p = doc.add_paragraph(style="List Bullet")
                p.add_run(ev["assessment"]).bold = True
                if ev.get("meta"):
                    doc.add_paragraph(f"Summary: {ev['meta']}")
                for tab, vals in ev.get("details", {}).items():
                    doc.add_paragraph(f"{tab}: {' | '.join(vals)}")

    doc.save(str(path))


def _stub_from_syllabus(url: str, details: dict[str, Any]) -> dict[str, Any]:
    """Build a course stub when scraping a standalone syllabus URL directly."""
    banner_title = details.get("banner_title", "")
    code_match = re.search(r"\(([^)]+)\)\s*$", banner_title)
    code = code_match.group(1) if code_match else Path(urlparse(url).path.rstrip("/")).name
    title = re.sub(r"\s*\([^)]+\)\s*$", "", banner_title).strip() or code
    ects = ""
    for meta in details.get("banner_meta", []):
        m = re.search(r"(\d+)\s*ECTS", meta, re.IGNORECASE)
        if m:
            ects = m.group(1)
            break
    return {
        "title": title,
        "url": url,
        "code": code,
        "ects": ects,
        "fases": "",
        "paths": [],
        "badges": [],
        "instructors": [],
    }


def _matches_stages(fases: str, stages: tuple[str, ...] | None) -> bool:
    """Return True if *fases* matches any requested stage number, or if no filter is set."""
    if not stages:
        return True
    course_stages = set(re.findall(r"\d+", str(fases)))
    return bool(course_stages & set(stages))


def run_pipeline(
    program_url: str = DEFAULT_PROGRAM_URL,
    syllabus_urls: tuple[str, ...] = (),
    stages: tuple[str, ...] | None = None,
    track: str | None = None,
    interactive: bool = False,
    cache_dir: Path = Path("cache"),
    output_dir: Path = Path("exports"),
    formats: tuple[str, ...] = ("json", "md", "docx"),
    refresh: bool = False,
    cache_only: bool = False,
    delay: float = MIN_REQUEST_DELAY,
) -> list[dict[str, Any]]:
    """Run the full scrape/cache/parse/export pipeline and return course records."""
    last_request_time = [0.0]

    with requests.Session() as session:
        stubs: list[dict[str, Any]] = []
        direct_urls = list(syllabus_urls)

        if program_url:
            validate_url(program_url)
            path_lower = urlparse(program_url).path.lower()
            if path_lower.startswith("/syllabi/e/") or path_lower.startswith("/syllabi/n/"):
                direct_urls.append(program_url)
            else:
                p_cache = program_cache_path(program_url, cache_dir)
                program_html, from_net = fetch_html(
                    program_url,
                    p_cache,
                    session=session,
                    refresh=refresh,
                    cache_only=cache_only,
                    delay=delay,
                    last_request_time=last_request_time,
                )
                source_label = "network" if from_net else "cache"
                print(f"Loaded programme page from {source_label}: {p_cache}")

                selected_tracks: list[str] | None = None
                tracks = extract_program_tracks(program_html)
                if len(tracks) > 1:
                    if track is not None:
                        selected_tracks = resolve_track_selection(tracks, track)
                    elif interactive:
                        selected_tracks = prompt_for_tracks(tracks)

                if selected_tracks:
                    print(f"Selected track(s): {', '.join(selected_tracks)}")

                stubs = [
                    s for s in parse_program_html(program_html, program_url, selected_tracks=selected_tracks)
                    if _matches_stages(s.get("fases", ""), stages)
                ]
                print(f"Found {len(stubs)} unique courses.")

        results: list[dict[str, Any]] = []
        for idx, stub in enumerate(stubs, start=1):
            c_path = syllabus_cache_path(stub["url"], cache_dir)
            print(f"[{idx}/{len(stubs)}] Processing {stub['code']} - {stub['title']}...")
            try:
                html, fetched = fetch_html(
                    stub["url"],
                    c_path,
                    session=session,
                    refresh=refresh,
                    cache_only=cache_only,
                    delay=delay,
                    last_request_time=last_request_time,
                )
                if fetched:
                    print(f"  -> Cached to {c_path}")
                details = parse_syllabus_html(html)
            except Exception as exc:
                details = {"error": str(exc)}
            results.append({**stub, **details})

        seen_urls = {r["url"] for r in results}
        for s_url in direct_urls:
            validate_url(s_url)
            if s_url in seen_urls:
                continue
            seen_urls.add(s_url)
            c_path = syllabus_cache_path(s_url, cache_dir)
            print(f"Processing direct syllabus {s_url}...")
            try:
                html, fetched = fetch_html(
                    s_url,
                    c_path,
                    session=session,
                    refresh=refresh,
                    cache_only=cache_only,
                    delay=delay,
                    last_request_time=last_request_time,
                )
                if fetched:
                    print(f"  -> Cached to {c_path}")
                details = parse_syllabus_html(html)
                stub = _stub_from_syllabus(s_url, details)
            except Exception as exc:
                details = {"error": str(exc)}
                stub = _stub_from_syllabus(s_url, details)
            results.append({**stub, **details})

    output_dir.mkdir(parents=True, exist_ok=True)
    if "json" in formats:
        json_path = output_dir / "courses_export.json"
        json_path.write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")
    if "md" in formats:
        export_markdown(results, output_dir / "courses_export.md")
    if "docx" in formats:
        export_docx(results, output_dir / "courses_export.docx")

    return results


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Scrape Thomas More programme courses and export to JSON, Markdown, and Word."
    )
    parser.add_argument(
        "--program-url",
        default=None,
        help="Programme overview URL (or a direct /syllabi/e/ URL). Prompts if omitted interactively.",
    )
    parser.add_argument("--syllabus-url", nargs="*", default=[], help="One or more direct /syllabi/e/ URLs to include")
    parser.add_argument("--stages", nargs="*", help="Optional stage numbers to filter (e.g. --stages 1 2)")
    parser.add_argument(
        "--track",
        default=None,
        help="Track/variation number(s) or name to scrape (e.g. '1', '1,7', 'Data Intelligence', or 'all').",
    )
    parser.add_argument("--cache-dir", type=Path, default=Path("cache"), help="HTML cache directory")
    parser.add_argument("--output-dir", type=Path, default=Path("exports"), help="Output directory (default: exports)")
    parser.add_argument(
        "--format",
        nargs="+",
        choices=("json", "md", "docx"),
        default=["json", "md", "docx"],
        help="Output formats to generate",
    )
    parser.add_argument("--refresh", action="store_true", help="Re-fetch HTML instead of using cache")
    parser.add_argument("--cache-only", action="store_true", help="Only read from local cache")
    parser.add_argument(
        "--delay",
        type=float,
        default=MIN_REQUEST_DELAY,
        help=f"Seconds between sequential requests (minimum {MIN_REQUEST_DELAY}s)",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> None:
    args = parse_args(argv)
    is_interactive = sys.stdin.isatty()

    program_url = args.program_url
    if program_url is None and not args.syllabus_url:
        if is_interactive:
            entered = input(
                f"Enter your Thomas More programme URL (or press Enter for default):\n> "
            ).strip()
            program_url = entered or DEFAULT_PROGRAM_URL
        else:
            program_url = DEFAULT_PROGRAM_URL

    try:
        run_pipeline(
            program_url=program_url or "",
            syllabus_urls=tuple(args.syllabus_url),
            stages=tuple(args.stages) if args.stages else None,
            track=args.track,
            interactive=is_interactive,
            cache_dir=args.cache_dir,
            output_dir=args.output_dir,
            formats=tuple(args.format),
            refresh=args.refresh,
            cache_only=args.cache_only,
            delay=args.delay,
        )
    except ValueError as exc:
        print(f"\n[Blocked] {exc}", file=sys.stderr)
        sys.exit(1)
    print("Finished generating exports.")


if __name__ == "__main__":
    main()
