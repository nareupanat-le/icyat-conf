#!/usr/bin/env python3
"""
Clean raw ICYAT participant data, generate privacy-safe aggregated statistics
for the public Conference Report dashboard (data/report_stats.json), and sync
static HTML sections from data/site_data.json.

Usage:
    python3 scripts/build_stats.py                      # rebuild stats & sync HTML
    python3 scripts/build_stats.py path/to/AllData.csv  # import CSV/XLSX, rebuild & sync
"""

from __future__ import annotations

import csv
import html
import json
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PRIVATE_JSON = ROOT / "private_data" / "all_data.json"
PUBLIC_STATS = ROOT / "data" / "report_stats.json"
SITE_DATA = ROOT / "data" / "site_data.json"

AFFILIATION_MAP = {
    "Khon Kean University": "Khon Kaen University",
    "Department of Mathematics Faculty of Science Khon Kaen University": "Khon Kaen University",
    "King Mongkut of University if Technology North Bangkok, Rayong Campus": "King Mongkut's University of Technology North Bangkok, Rayong Campus",
    "Faculty of Science and Technology Prince of Songkla University, Pattani Campus": "Prince of Songkla University, Pattani Campus",
    "Korea Institute For Advanced Study": "Korea Institute for Advanced Study",
    "Mindanao State University-Iligan Institute of Technology": "Mindanao State University - Iligan Institute of Technology",
    "Mataram University": "University of Mataram",
    "Silpakorn University, Sanam Chan Palace Campus": "Silpakorn University, Sanam Chandra Palace Campus",
    "Suratthani Rajabhat University": "Surat Thani Rajabhat University",
}

NON_INSTITUTION_AFFILIATIONS = {
    "",
    "unknown",
    "independent researcher",
    "n/a",
    "none",
}

NAME_MAP = {
    "Anantaya Anantayasethi": "Ananya Anantayasethi",
    "Aveya Chaloenpol": "Aveya Charoenpol",
    "Carl-Fredrik Nyberg Brodda": "Carl-Fredrik Nyberg-Brodda",
    "Chaweewan Ratanaprasert": "Chawewan Ratanaprasert",
    "Jaluluk Boonsol": "Julaluk Boonsol",
    "Kiitsak Tinpun": "Kittisak Tinpun",
    "Patipan Nillaphan": "Patipan Nillaphant",
    "Josef Slapal": "Josef Šlapal",
}

PREFIX_MAP = {
    "Assoc. Prof": "Assoc. Prof.",
    "Asst. Prof": "Asst. Prof.",
    "Prof": "Prof.",
}

COUNTRY_CODE_MAP = {
    "PHI": "PHL",
    "THAILAND": "THA",
    "GERMANY": "DEU",
    "JAPAN": "JPN",
    "CZECHIA": "CZE",
    "CZECH REPUBLIC": "CZE",
    "INDONESIA": "IDN",
    "INDIA": "IND",
    "PHILIPPINES": "PHL",
    "SOUTH KOREA": "KOR",
    "KOREA": "KOR",
    "UAE": "ARE",
    "UNITED ARAB EMIRATES": "ARE",
    "FINLAND": "FIN",
    "SWEDEN": "SWE",
    "MALAYSIA": "MYS",
    "VIETNAM": "VNM",
    "SINGAPORE": "SGP",
    "CHINA": "CHN",
    "TAIWAN": "TWN",
    "USA": "USA",
    "UNITED STATES": "USA",
    "UK": "GBR",
    "UNITED KINGDOM": "GBR",
}

# Standardize country to the country of institutional affiliation for public reporting
AFFILIATION_COUNTRY_OVERRIDE = {
    "Khalifa University": "ARE",
    "Korea Institute for Advanced Study": "KOR",
    "FernUniversität in Hagen": "DEU",
    "Mindanao State University - Iligan Institute of Technology": "PHL",
    "Brno University of Technology": "CZE",
    "University of Potsdam": "DEU",
    "Akita University": "JPN",
    "University of Mataram": "IDN",
    "University of Indonesia": "IDN",
    "Manipal Institute of Technology, Manipal Academy of Higher Education": "IND",
}

COUNTRY_NAMES = {
    "ARE": "United Arab Emirates",
    "AUS": "Australia",
    "AUT": "Austria",
    "CAN": "Canada",
    "CHN": "China",
    "CZE": "Czechia",
    "DEU": "Germany",
    "FIN": "Finland",
    "FRA": "France",
    "GBR": "United Kingdom",
    "HUN": "Hungary",
    "IDN": "Indonesia",
    "IND": "India",
    "ITA": "Italy",
    "JPN": "Japan",
    "KOR": "South Korea",
    "MYS": "Malaysia",
    "NLD": "Netherlands",
    "PHL": "Philippines",
    "POL": "Poland",
    "SGP": "Singapore",
    "SVK": "Slovakia",
    "SWE": "Sweden",
    "THA": "Thailand",
    "TWN": "Taiwan",
    "USA": "United States",
    "VNM": "Vietnam",
}


def clean_text(value: str | None) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip())


def ascii_fold(text: str) -> str:
    return "".join(
        ch for ch in unicodedata.normalize("NFKD", text) if not unicodedata.combining(ch)
    ).lower()


def ordinal(n: int) -> str:
    if 11 <= (n % 100) <= 13:
        suffix = "th"
    else:
        suffix = {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
    return f"{n}{suffix}"


def normalize_record(rec: dict) -> dict:
    year = clean_text(rec.get("year"))
    name = clean_text(rec.get("name"))
    name = NAME_MAP.get(name, name)

    prefix = clean_text(rec.get("prefix")) or "No position"
    prefix = PREFIX_MAP.get(prefix, prefix)

    affiliation = clean_text(rec.get("affiliation"))
    affiliation = AFFILIATION_MAP.get(affiliation, affiliation)

    country = clean_text(rec.get("country")).upper()
    country = COUNTRY_CODE_MAP.get(country, country)
    if affiliation in AFFILIATION_COUNTRY_OVERRIDE:
        country = AFFILIATION_COUNTRY_OVERRIDE[affiliation]
    if not country:
        country = "THA"

    talk_raw = clean_text(rec.get("talk")).lower()
    talk = "Yes" if talk_raw in {"yes", "y", "true", "1", "oral", "presenter", "talk", "ใช่"} else "No"

    status = clean_text(rec.get("status")) or "Faculty Member"

    return {
        "id": clean_text(rec.get("id")),
        "year": year,
        "prefix": prefix,
        "name": name,
        "affiliation": affiliation,
        "country": country,
        "talk": talk,
        "status": status,
    }


def year_sort_key(year_label: str) -> tuple[int, str]:
    match = re.search(r"(\d{4})", year_label)
    return (int(match.group(1)) if match else 0, year_label)


def classify_status(status: str) -> str:
    s = status.strip()
    if s == "Student":
        return "Student"
    if s in {
        "Faculty Member",
        "Prof.",
        "Assoc. Prof.",
        "Asst. Prof.",
        "Researcher",
        "Independent Researcher",
        "Retirement",
        "Non-student",
    }:
        return "Faculty & Researchers"
    return "Keynote & Invited"


def classify_detailed_role(status: str, talk: str) -> str:
    sl = status.lower()
    if "keynote" in sl:
        return "Keynote Speaker"
    if "invited" in sl:
        return "Invited Speaker"
    if talk == "Yes":
        return "Contributed Presenter"
    return "Attendee"


def classify_academic_rank(prefix: str, status: str) -> str:
    combined = f"{prefix} {status}".lower()
    if "assoc" in combined:
        return "Assoc. Prof."
    if "asst" in combined:
        return "Asst. Prof."
    if "prof" in combined:
        return "Prof."
    if "dr." in combined or re.search(r"\bdr\b", combined):
        return "Dr. / Lecturer"
    return "Student / Other"


def sort_speakers(items: list[dict]) -> list[dict]:
    def key_fn(item: dict) -> tuple[str, str]:
        parts = item["name"].split()
        last = ascii_fold(parts[-1]) if parts else ""
        return (last, ascii_fold(item["name"]))

    return sorted(items, key=key_fn)


def is_presenter(rec: dict) -> bool:
    sl = rec["status"].lower()
    return rec["talk"] == "Yes" or "keynote" in sl or "invited" in sl


def compute_slice(records: list[dict], top_n: int = 8) -> dict:
    total = len(records)
    presentations = sum(1 for r in records if is_presenter(r))
    attendees = total - presentations

    country_counter = Counter(r["country"] for r in records if r["country"])
    country_codes = sorted(country_counter.keys())
    country_names = sorted(COUNTRY_NAMES.get(c, c) for c in country_codes)
    country_counts = [
        {
            "code": code,
            "name": COUNTRY_NAMES.get(code, code),
            "count": count,
            "isHost": code == "THA",
        }
        for code, count in sorted(
            country_counter.items(),
            key=lambda x: (-x[1], COUNTRY_NAMES.get(x[0], x[0])),
        )
    ]

    intl_count = sum(1 for r in records if r["country"] and r["country"] != "THA")
    intl_share = round((intl_count / total) * 100, 1) if total else 0.0

    students = [r for r in records if r["status"] == "Student"]
    student_count = len(students)
    student_talks = sum(1 for r in students if r["talk"] == "Yes")
    student_talk_rate = round((student_talks / student_count) * 100, 1) if student_count else 0.0

    non_students = [r for r in records if r["status"] != "Student"]
    non_student_talks = sum(1 for r in non_students if is_presenter(r))
    non_student_talk_rate = round((non_student_talks / len(non_students)) * 100, 1) if non_students else 0.0

    valid_affils = [
        r["affiliation"]
        for r in records
        if r["affiliation"].lower() not in NON_INSTITUTION_AFFILIATIONS
    ]
    affil_counts = Counter(valid_affils)
    top_institutions = [
        {"name": name, "count": count}
        for name, count in sorted(affil_counts.items(), key=lambda x: (-x[1], x[0]))[:top_n]
    ]

    status_counts = Counter(classify_status(r["status"]) for r in records)
    role_detailed_counts = Counter(classify_detailed_role(r["status"], r["talk"]) for r in records)
    rank_counts = Counter(classify_academic_rank(r["prefix"], r["status"]) for r in records)

    keynotes = sort_speakers(
        [
            {
                "name": r["name"],
                "affiliation": r["affiliation"],
                "countryCode": r["country"],
                "countryName": COUNTRY_NAMES.get(r["country"], r["country"]),
            }
            for r in records
            if "keynote" in r["status"].lower()
        ]
    )

    invited = sort_speakers(
        [
            {
                "name": r["name"],
                "affiliation": r["affiliation"],
                "countryCode": r["country"],
                "countryName": COUNTRY_NAMES.get(r["country"], r["country"]),
            }
            for r in records
            if "invited" in r["status"].lower()
        ]
    )

    return {
        "totalParticipants": total,
        "presentations": presentations,
        "attendees": attendees,
        "countries": len(country_codes),
        "countryNames": country_names,
        "countryCounts": country_counts,
        "intlCount": intl_count,
        "intlShare": intl_share,
        "institutions": len(affil_counts),
        "studentMetrics": {
            "students": student_count,
            "studentShare": round((student_count / total) * 100, 1) if total else 0.0,
            "studentTalks": student_talks,
            "studentTalkRate": student_talk_rate,
            "nonStudents": len(non_students),
            "nonStudentTalks": non_student_talks,
            "nonStudentTalkRate": non_student_talk_rate,
        },
        "status": {
            "Student": status_counts["Student"],
            "Faculty & Researchers": status_counts["Faculty & Researchers"],
            "Keynote & Invited": status_counts["Keynote & Invited"],
        },
        "role": {
            "Presenter": presentations,
            "Attendee": attendees,
        },
        "roleDetailed": {
            "Keynote Speaker": role_detailed_counts["Keynote Speaker"],
            "Invited Speaker": role_detailed_counts["Invited Speaker"],
            "Contributed Presenter": role_detailed_counts["Contributed Presenter"],
            "Attendee": role_detailed_counts["Attendee"],
        },
        "academicProfile": {
            "Prof.": rank_counts["Prof."],
            "Assoc. Prof.": rank_counts["Assoc. Prof."],
            "Asst. Prof.": rank_counts["Asst. Prof."],
            "Dr. / Lecturer": rank_counts["Dr. / Lecturer"],
            "Student / Other": rank_counts["Student / Other"],
        },
        "topInstitutions": top_institutions,
        "keynotes": keynotes,
        "invitedSpeakers": invited,
    }


def load_records(source_path: Path) -> list[dict]:
    ext = source_path.suffix.lower()
    if ext == ".csv":
        rows = []
        with source_path.open("r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            for row in reader:
                if clean_text(row.get("year")) and clean_text(row.get("name")):
                    rows.append(normalize_record(row))
        return rows
    if ext in {".xlsx", ".xls"}:
        import pandas as pd

        df = pd.read_excel(source_path).fillna("")
        rows = []
        for row in df.to_dict(orient="records"):
            if clean_text(row.get("year")) and clean_text(row.get("name")):
                rows.append(normalize_record(row))
        return rows
    with source_path.open("r", encoding="utf-8") as f:
        raw = json.load(f)
    return [
        normalize_record(r)
        for r in raw
        if clean_text(r.get("year")) and clean_text(r.get("name"))
    ]


def build_stats(records: list[dict]) -> dict:
    years_sorted = sorted({r["year"] for r in records}, key=year_sort_key)

    person_years: dict[str, set[str]] = defaultdict(set)
    for r in records:
        key = r["name"].lower()
        if key:
            person_years[key].add(r["year"])

    freq_counts = Counter(len(yrs) for yrs in person_years.values())
    max_ed = max(freq_counts.keys(), default=1)
    loyalty_dist = [
        {"editions": k, "count": freq_counts.get(k, 0)}
        for k in range(1, max_ed + 1)
    ]

    one_time = freq_counts.get(1, 0)
    returning_total = sum(v for k, v in freq_counts.items() if k >= 2)

    overview = compute_slice(records, top_n=10)
    overview["totalAttendances"] = overview.pop("totalParticipants")
    overview["uniqueParticipants"] = len(person_years)
    overview["retention"] = {
        "oneTime": one_time,
        "returning": returning_total,
        "distribution": loyalty_dist,
    }
    overview["trend"] = []

    # Build all-time Keynote Speakers roster
    kn_years: dict[str, list[str]] = defaultdict(list)
    kn_latest: dict[str, dict] = {}
    for y in years_sorted:
        yr_num = re.search(r"(\d{4})", y)
        yr_str = yr_num.group(1) if yr_num else y
        for r in records:
            if r["year"] == y and "keynote" in r["status"].lower():
                key = r["name"].lower()
                if yr_str not in kn_years[key]:
                    kn_years[key].append(yr_str)
                kn_latest[key] = {
                    "name": r["name"],
                    "affiliation": r["affiliation"],
                    "countryCode": r["country"],
                    "countryName": COUNTRY_NAMES.get(r["country"], r["country"]),
                }

    all_keynotes = []
    for key, info in kn_latest.items():
        yrs = sorted(kn_years[key])
        all_keynotes.append({**info, "years": yrs, "count": len(yrs)})

    all_keynotes.sort(
        key=lambda x: (
            -x["count"],
            ascii_fold(x["name"].split()[-1]) if x["name"].split() else "",
            ascii_fold(x["name"]),
        )
    )
    overview["allKeynotes"] = all_keynotes

    by_year = {}
    seen_so_far: set[str] = set()
    for idx, y in enumerate(years_sorted):
        yr_records = [r for r in records if r["year"] == y]
        yr_slice = compute_slice(yr_records, top_n=8)

        yr_names = {r["name"].lower() for r in yr_records if r["name"]}
        yr_returning = len(yr_names & seen_so_far)
        yr_newcomers = len(yr_names - seen_so_far)
        seen_so_far |= yr_names

        yr_slice["newcomers"] = yr_newcomers
        yr_slice["returning"] = yr_returning
        yr_slice["isBaseline"] = idx == 0

        by_year[y] = yr_slice
        overview["trend"].append(
            {
                "year": y,
                "presenters": yr_slice["presentations"],
                "attendees": yr_slice["attendees"],
                "total": yr_slice["totalParticipants"],
                "countries": yr_slice["countries"],
                "intlCount": yr_slice["intlCount"],
                "intlShare": yr_slice["intlShare"],
                "students": yr_slice["studentMetrics"]["students"],
                "studentShare": yr_slice["studentMetrics"]["studentShare"],
                "studentTalks": yr_slice["studentMetrics"]["studentTalks"],
                "studentTalkRate": yr_slice["studentMetrics"]["studentTalkRate"],
                "newcomers": yr_newcomers,
                "returning": yr_returning,
                "isBaseline": idx == 0,
            }
        )

    overview.pop("keynotes", None)
    overview.pop("invitedSpeakers", None)

    min_yr = years_sorted[0] if years_sorted else ""
    max_yr = years_sorted[-1] if years_sorted else ""
    coverage = (
        "CYAT 2018 & ICYAT 2023–2026"
        if years_sorted == ["CYAT 2018", "ICYAT 2023", "ICYAT 2024", "ICYAT 2025", "ICYAT 2026"]
        else f"{min_yr} – {max_yr} ({len(years_sorted)} digitized editions)"
    )

    return {
        "meta": {
            "coverage": coverage,
            "note": "Country counts reflect institutional affiliation; independent researchers are excluded from institution counts. No conference was held during 2020–2022 (COVID-19), and participant records for CYAT 1996–2017 and ICYAT 2019 are not yet digitized.",
            "years": years_sorted,
            "generatedAt": datetime.now(timezone.utc).strftime("%Y-%m-%d"),
        },
        "overview": overview,
        "byYear": by_year,
    }


def _replace_marker(content: str, marker: str, replacement: str) -> str:
    pattern = re.compile(
        rf"(<!-- AUTO:{re.escape(marker)}:START -->).*?(<!-- AUTO:{re.escape(marker)}:END -->)",
        re.DOTALL,
    )
    if not pattern.search(content):
        return content
    return pattern.sub(rf"\1\n{replacement}\n\2", content)


EXT_ICON_SVG = (
    '<svg class="icon" viewBox="0 0 20 20" fill="none" stroke="currentColor" '
    'stroke-width="1.8" aria-hidden="true">'
    '<path d="M11 3h6v6M17 3l-9 9M15 11v5a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V6a1 1 0 0 1 1-1h5" '
    'stroke-linecap="round" stroke-linejoin="round"/></svg>'
)

CHART_ICON_SVG = (
    '<svg class="icon" viewBox="0 0 20 20" fill="none" stroke="currentColor" '
    'stroke-width="1.8" aria-hidden="true">'
    '<path d="M4 16V9m5 7V4m5 12v-5m3 5H2" stroke-linecap="round" stroke-linejoin="round"/></svg>'
)


def sync_site_html(stats: dict | None = None) -> None:
    """Sync static HTML sections in index.html and previous-conf.html from data/site_data.json."""
    if not SITE_DATA.exists():
        return
    site = json.loads(SITE_DATA.read_text(encoding="utf-8"))
    if stats is None and PUBLIC_STATS.exists():
        stats = json.loads(PUBLIC_STATS.read_text(encoding="utf-8"))

    editions = sorted(site.get("editions", []), key=lambda e: (-int(e["year"]), -int(e["edition"])))
    upcoming = site.get("upcoming", {})
    committees = site.get("committees", {})
    by_year = (stats or {}).get("byYear", {})

    # 1. Sync index.html
    index_path = ROOT / "index.html"
    if index_path.exists():
        idx_html = index_path.read_text(encoding="utf-8")

        ed_count = len(editions)
        hero_meta = "\n".join([
            '      <div class="hero-meta" aria-label="Conference highlights">',
            '        <span class="hero-pill">Established 1996</span>',
            f'        <span class="hero-pill">{ed_count} Past Editions</span>',
            '        <span class="hero-pill">Thailand &amp; International Community</span>',
            '      </div>',
        ])
        idx_html = _replace_marker(idx_html, "HERO_META", hero_meta)

        up_detail = f'Hosted by {html.escape(upcoming.get("host", ""))}'
        if upcoming.get("location"):
            up_detail += f', {html.escape(upcoming["location"])}'
        if upcoming.get("dates"):
            up_detail += f' · {html.escape(upcoming["dates"])}'
        up_url = html.escape(upcoming.get("url", ""))
        up_label = html.escape(upcoming.get("label", "Upcoming ICYAT"))
        spotlight_btn = (
            f'      <a class="btn btn-primary" href="{up_url}" target="_blank" rel="noopener noreferrer">\n'
            f'        Visit {up_label} Website\n        {EXT_ICON_SVG}\n      </a>'
            if up_url
            else '      <span class="count-pill">Website Coming Soon</span>'
        )
        spotlight = "\n".join([
            '    <section class="spotlight-card" aria-labelledby="upcoming-heading">',
            '      <div>',
            '        <span class="spotlight-badge">Upcoming Conference</span>',
            f'        <h2 id="upcoming-heading" class="spotlight-title">{up_label}</h2>',
            f'        <p class="spotlight-detail">{up_detail}</p>',
            '      </div>',
            spotlight_btn,
            '    </section>',
        ])
        idx_html = _replace_marker(idx_html, "UPCOMING", spotlight)

        def render_committee(title: str, members: list[dict]) -> str:
            items = "\n".join(
                f'            <li class="member-item">\n'
                f'              <span class="member-name">{html.escape(m["name"])}</span>\n'
                f'              <span class="member-affil">{html.escape(m["affiliation"])}</span>\n'
                f'            </li>'
                for m in members
            )
            return (
                '        <article class="card">\n'
                '          <div class="committee-card-head">\n'
                f'            <h3>{html.escape(title)}</h3>\n'
                f'            <span class="count-pill">{len(members)} Members</span>\n'
                '          </div>\n'
                '          <ul class="member-grid">\n'
                f'{items}\n'
                '          </ul>\n'
                '        </article>'
            )

        comm_html = "\n\n".join([
            render_committee("Advisory Committee", committees.get("advisory", [])),
            render_committee("International Committee", committees.get("international", [])),
            render_committee("Academic Committee", committees.get("academic", [])),
        ])
        idx_html = _replace_marker(idx_html, "COMMITTEES", comm_html)
        index_path.write_text(idx_html, encoding="utf-8")

    # 2. Sync previous-conf.html
    prev_path = ROOT / "previous-conf.html"
    if prev_path.exists():
        prev_html = prev_path.read_text(encoding="utf-8")

        intl_eds = [e for e in editions if e.get("series") == "ICYAT"]
        nat_eds = [e for e in editions if e.get("series") != "ICYAT"]
        min_year = min((int(e["year"]) for e in editions), default=1996)
        max_year = max((int(e["year"]) for e in editions), default=2026)
        span_years = max_year - min_year

        host_counts: Counter[str] = Counter()
        for e in editions:
            for h in e.get("hosts", []):
                host_counts[h] += 1

        # Archive summary strip + host rotation
        host_pills = "\n".join(
            f'          <span class="host-chip">'
            f'<span class="host-chip-name">{html.escape(h)}</span>'
            f'<span class="host-chip-count">{c}&times;</span>'
            f'</span>'
            for h, c in sorted(host_counts.items(), key=lambda x: (-x[1], x[0]))
        )
        summary_html = "\n".join([
            '    <section class="archive-summary" aria-label="Conference series summary">',
            '      <div class="archive-kpis">',
            '        <div class="archive-kpi">',
            f'          <span class="archive-kpi-val">{span_years} Years</span>',
            f'          <span class="archive-kpi-label">{min_year}–{max_year} Heritage</span>',
            '        </div>',
            '        <div class="archive-kpi">',
            f'          <span class="archive-kpi-val">{len(editions)}</span>',
            '          <span class="archive-kpi-label">Past Editions</span>',
            '        </div>',
            '        <div class="archive-kpi">',
            f'          <span class="archive-kpi-val">{len(host_counts)}</span>',
            '          <span class="archive-kpi-label">Host Universities</span>',
            '        </div>',
            '        <div class="archive-kpi">',
            f'          <span class="archive-kpi-val">{len(intl_eds)}</span>',
            '          <span class="archive-kpi-label">International Editions</span>',
            '        </div>',
            '      </div>',
            '      <div class="host-rotation">',
            '        <div class="host-rotation-head">',
            '          <span class="report-filter-label">Host Institution Rotation</span>',
            '          <span class="chart-caption">Includes co-hosted editions (2002 &amp; 2014)</span>',
            '        </div>',
            '        <div class="host-chips">',
            host_pills,
            '        </div>',
            '      </div>',
            '    </section>',
        ])
        prev_html = _replace_marker(prev_html, "ARCHIVE_SUMMARY", summary_html)

        # International Series 2-column rich cards
        intl_cards = []
        for e in intl_eds:
            ed_tag = f'{ordinal(int(e["edition"]))} Edition · ICYAT {e["year"]}'
            meta_parts = [p for p in [e.get("location", ""), e.get("dates", "")] if p]
            meta_str = " · ".join(meta_parts)
            rk = e.get("reportKey")
            yr_stat = by_year.get(rk) if rk else None

            stat_html = ""
            if yr_stat:
                stat_html = (
                    '          <div class="edition-stats">\n'
                    f'            <span class="edition-stat">{yr_stat["totalParticipants"]} participants</span>\n'
                    f'            <span class="edition-stat">{yr_stat["countries"]} countries</span>\n'
                    f'            <span class="edition-stat">{yr_stat["presentations"]} talks</span>\n'
                    '          </div>\n'
                )
            elif e.get("note"):
                stat_html = (
                    '          <div class="edition-stats">\n'
                    f'            <span class="edition-stat edition-stat--accent">{html.escape(e["note"])}</span>\n'
                    '          </div>\n'
                )

            actions = []
            if e.get("url"):
                lbl = html.escape(e.get("linkLabel") or "Website")
                actions.append(
                    f'            <a class="edition-btn edition-btn--primary" href="{html.escape(e["url"])}" '
                    f'target="_blank" rel="noopener noreferrer">{lbl} {EXT_ICON_SVG}</a>'
                )
            if rk and yr_stat:
                q = rk.replace(" ", "%20")
                actions.append(
                    f'            <a class="edition-btn" href="conf-report.html?year={q}">'
                    f'{CHART_ICON_SVG} View Report</a>'
                )
            actions_html = "\n".join(actions)

            intl_cards.append(
                '        <article class="edition-card">\n'
                '          <div class="edition-card-top">\n'
                f'            <span class="year-badge year-badge--intl">{e["year"]}</span>\n'
                f'            <span class="edition-ordinal">{html.escape(ed_tag)}</span>\n'
                '          </div>\n'
                '          <div class="edition-card-body">\n'
                f'            <h3 class="edition-host">{html.escape(e["hostDisplay"])}</h3>\n'
                f'            <p class="edition-meta">{html.escape(meta_str)}</p>\n'
                f'{stat_html}'
                '          </div>\n'
                '          <div class="edition-actions">\n'
                f'{actions_html}\n'
                '          </div>\n'
                '        </article>'
            )
        prev_html = _replace_marker(prev_html, "INTL_EDITIONS", "\n\n".join(intl_cards))

        # National Series compact 2-column grid
        nat_cards = []
        for e in nat_eds:
            ed_tag = f'{ordinal(int(e["edition"]))} CYAT'
            meta_parts = [p for p in [e.get("location", ""), e.get("dates", "")] if p]
            meta_str = " · ".join(meta_parts)
            rk = e.get("reportKey")
            yr_stat = by_year.get(rk) if rk else None

            chips = []
            if e.get("note"):
                chips.append(f'<span class="edition-stat edition-stat--accent">{html.escape(e["note"])}</span>')
            if yr_stat:
                chips.append(f'<span class="edition-stat">{yr_stat["totalParticipants"]} participants · {yr_stat["presentations"]} talks</span>')
            chips_html = (
                '          <div class="edition-stats">\n            ' + "\n            ".join(chips) + '\n          </div>\n'
                if chips else ""
            )

            links = []
            if e.get("url"):
                lbl = html.escape(e.get("linkLabel") or "Archive")
                links.append(
                    f'            <a class="compact-link" href="{html.escape(e["url"])}" '
                    f'target="_blank" rel="noopener noreferrer">{lbl} {EXT_ICON_SVG}</a>'
                )
            if rk and yr_stat:
                q = rk.replace(" ", "%20")
                links.append(
                    f'            <a class="compact-link" href="conf-report.html?year={q}">{CHART_ICON_SVG} Report</a>'
                )
            links_html = (
                '          <div class="compact-links">\n' + "\n".join(links) + '\n          </div>\n'
                if links else ""
            )

            nat_cards.append(
                '        <article class="compact-edition-card">\n'
                '          <div class="compact-edition-head">\n'
                f'            <span class="year-badge">{e["year"]}</span>\n'
                f'            <span class="edition-ordinal">{html.escape(ed_tag)}</span>\n'
                '          </div>\n'
                f'          <h3 class="compact-edition-host">{html.escape(e["hostDisplay"])}</h3>\n'
                f'          <p class="edition-meta">{html.escape(meta_str)}</p>\n'
                f'{chips_html}'
                f'{links_html}'
                '        </article>'
            )
        prev_html = _replace_marker(prev_html, "NATIONAL_EDITIONS", "\n\n".join(nat_cards))

        # Update year range labels in page hero / era pills
        intl_min = min((int(e["year"]) for e in intl_eds), default=2019)
        intl_max = max((int(e["year"]) for e in intl_eds), default=2026)
        nat_min = min((int(e["year"]) for e in nat_eds), default=1996)
        nat_max = max((int(e["year"]) for e in nat_eds), default=2018)
        prev_html = _replace_marker(prev_html, "ARCHIVE_EYEBROW", f'Conference Archive · {min_year}–{max_year}')
        prev_html = _replace_marker(prev_html, "INTL_RANGE", f'{intl_min}–{intl_max}')
        prev_html = _replace_marker(prev_html, "NATIONAL_RANGE", f'{nat_min}–{nat_max}')

        prev_path.write_text(prev_html, encoding="utf-8")


def main() -> None:
    args = [a for a in sys.argv[1:] if a != "--replace-all"]
    replace_all = "--replace-all" in sys.argv[1:]
    source = Path(args[0]).resolve() if args else PRIVATE_JSON
    if not source.exists():
        raise SystemExit(f"Source file not found: {source}")

    incoming = load_records(source)

    if source != PRIVATE_JSON and PRIVATE_JSON.exists() and not replace_all:
        existing = load_records(PRIVATE_JSON)
        incoming_years = {r["year"] for r in incoming}
        kept = [r for r in existing if r["year"] not in incoming_years]
        cleaned = kept + incoming
    else:
        cleaned = incoming

    PRIVATE_JSON.parent.mkdir(parents=True, exist_ok=True)
    with PRIVATE_JSON.open("w", encoding="utf-8") as f:
        json.dump(cleaned, f, ensure_ascii=False, indent=2)

    stats = build_stats(cleaned)
    PUBLIC_STATS.parent.mkdir(parents=True, exist_ok=True)
    with PUBLIC_STATS.open("w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)

    sync_site_html(stats)

    print(
        f"Generated {PUBLIC_STATS.relative_to(ROOT)} from {len(cleaned)} cleaned records "
        f"({stats['overview']['uniqueParticipants']} unique participants, "
        f"{stats['overview']['institutions']} institutions, "
        f"{stats['overview']['countries']} countries)."
    )


if __name__ == "__main__":
    main()
