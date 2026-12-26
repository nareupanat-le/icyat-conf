#!/usr/bin/env python3
"""
Clean raw ICYAT participant data and generate privacy-safe aggregated statistics
for the public Conference Report dashboard (data/report_stats.json).

Usage:
    python3 scripts/build_stats.py                      # reads private_data/all_data.json
    python3 scripts/build_stats.py path/to/AllData.csv  # reads CSV and updates private_data/all_data.json
"""

from __future__ import annotations

import csv
import json
import os
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PRIVATE_JSON = ROOT / "private_data" / "all_data.json"
PUBLIC_STATS = ROOT / "data" / "report_stats.json"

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

    talk = clean_text(rec.get("talk"))
    talk = "Yes" if talk.lower() == "yes" else "No"

    status = clean_text(rec.get("status"))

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


def compute_slice(records: list[dict], top_n: int = 8) -> dict:
    presentations = sum(1 for r in records if r["talk"] == "Yes")
    attendees = len(records) - presentations

    country_codes = sorted({r["country"] for r in records if r["country"]})
    country_names = sorted(COUNTRY_NAMES.get(c, c) for c in country_codes)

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
    rank_counts = Counter(classify_academic_rank(r["prefix"], r["status"]) for r in records)

    def sort_speakers(items: list[dict]) -> list[dict]:
        def ascii_fold(text: str) -> str:
            return "".join(
                ch for ch in unicodedata.normalize("NFKD", text) if not unicodedata.combining(ch)
            ).lower()

        def key_fn(item: dict) -> tuple[str, str]:
            parts = item["name"].split()
            last = ascii_fold(parts[-1]) if parts else ""
            return (last, ascii_fold(item["name"]))

        return sorted(items, key=key_fn)

    keynotes = sort_speakers(
        [
            {
                "prefix": "" if r["prefix"].lower() == "no position" else r["prefix"],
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
                "prefix": "" if r["prefix"].lower() == "no position" else r["prefix"],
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
        "totalParticipants": len(records),
        "presentations": presentations,
        "attendees": attendees,
        "countries": len(country_codes),
        "countryNames": country_names,
        "institutions": len(affil_counts),
        "status": {
            "Student": status_counts["Student"],
            "Faculty & Researchers": status_counts["Faculty & Researchers"],
            "Keynote & Invited": status_counts["Keynote & Invited"],
        },
        "role": {
            "Presenter": presentations,
            "Attendee": attendees,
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
    if source_path.suffix.lower() == ".csv":
        rows = []
        with source_path.open("r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            for row in reader:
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

    # Unique participant retention (counted by distinct years attended per person)
    person_years: dict[str, set[str]] = defaultdict(set)
    for r in records:
        key = r["name"].lower()
        if key:
            person_years[key].add(r["year"])

    one_time = sum(1 for yrs in person_years.values() if len(yrs) == 1)
    returning = sum(1 for yrs in person_years.values() if len(yrs) >= 2)

    overview = compute_slice(records, top_n=10)
    overview["totalAttendances"] = overview.pop("totalParticipants")
    overview["uniqueParticipants"] = len(person_years)
    overview["retention"] = {
        "oneTime": one_time,
        "returning": returning,
    }
    overview["trend"] = []

    by_year = {}
    for y in years_sorted:
        yr_records = [r for r in records if r["year"] == y]
        yr_slice = compute_slice(yr_records, top_n=8)
        by_year[y] = yr_slice
        overview["trend"].append(
            {
                "year": y,
                "presenters": yr_slice["presentations"],
                "attendees": yr_slice["attendees"],
                "total": yr_slice["totalParticipants"],
            }
        )

    # Remove per-year duplicate speaker lists from overview; expose count instead
    overview.pop("keynotes", None)
    overview.pop("invitedSpeakers", None)

    return {
        "meta": {
            "coverage": "CYAT 2018 & ICYAT 2023–2026",
            "note": "Country counts reflect institutional affiliation. Records for CYAT/ICYAT 1996–2017 and ICYAT 2019 are not yet digitized.",
            "years": years_sorted,
            "generatedAt": datetime.now(timezone.utc).strftime("%Y-%m-%d"),
        },
        "overview": overview,
        "byYear": by_year,
    }


def main() -> None:
    source = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else PRIVATE_JSON
    if not source.exists():
        raise SystemExit(f"Source file not found: {source}")

    cleaned = load_records(source)

    PRIVATE_JSON.parent.mkdir(parents=True, exist_ok=True)
    with PRIVATE_JSON.open("w", encoding="utf-8") as f:
        json.dump(cleaned, f, ensure_ascii=False, indent=2)

    stats = build_stats(cleaned)
    PUBLIC_STATS.parent.mkdir(parents=True, exist_ok=True)
    with PUBLIC_STATS.open("w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)

    print(
        f"Generated {PUBLIC_STATS.relative_to(ROOT)} from {len(cleaned)} cleaned records "
        f"({stats['overview']['uniqueParticipants']} unique participants, "
        f"{stats['overview']['institutions']} institutions, "
        f"{stats['overview']['countries']} countries)."
    )


if __name__ == "__main__":
    main()
