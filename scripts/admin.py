#!/usr/bin/env python3
"""
ICYAT Local Admin UI — Manage conference participants, import arbitrary host
CSV/Excel registration files, edit editions & committees, and rebuild the
public static site + privacy-safe analytics JSON.

Runs strictly on localhost (127.0.0.1) and never deploys private data.

Usage:
    python3 scripts/admin.py
    python3 scripts/admin.py --port 8787 --no-open
"""

from __future__ import annotations

import argparse
import base64
import csv
import io
import json
import mimetypes
import re
import sys
import webbrowser
from difflib import SequenceMatcher
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
sys.path.insert(0, str(SCRIPT_DIR))

import build_stats as bs  # noqa: E402

ADMIN_HTML = SCRIPT_DIR / "admin_ui.html"

HEADER_HINTS = {
    "full_name": ["full name", "fullname", "name", "participant", "ชื่อ-นามสกุล", "ชื่อ-สกุล", "ชื่อ นามสกุล", "ชื่อผู้เข้าร่วม"],
    "first_name": ["first name", "firstname", "given name", "ชื่อจริง", "ชื่อ"],
    "last_name": ["last name", "lastname", "surname", "family name", "นามสกุล"],
    "prefix": ["prefix", "title", "academic title", "position", "คำนำหน้า", "ตำแหน่ง", "ตำแหน่งทางวิชาการ"],
    "affiliation": ["affiliation", "institution", "university", "organization", "org", "หน่วยงาน", "สถาบัน", "มหาวิทยาลัย", "สังกัด"],
    "country": ["country", "nation", "nationality", "ประเทศ"],
    "status": ["status", "category", "role", "participant type", "type", "สถานะ", "ประเภท"],
    "talk": ["talk", "presentation", "presenting", "presenter", "oral", "abstract", "นำเสนอ", "การนำเสนอ", "บรรยาย"],
}

STANDARD_STATUSES = [
    "Faculty Member",
    "Student",
    "Keynote Speaker",
    "Invited Speaker",
    "Independent Researcher",
    "Retirement",
    "Non-student",
]

STANDARD_PREFIXES = [
    "No position",
    "Dr.",
    "Asst. Prof.",
    "Asst. Prof. Dr.",
    "Assoc. Prof.",
    "Assoc. Prof. Dr.",
    "Prof.",
    "Prof. Dr.",
]


def read_private_records() -> list[dict]:
    if not bs.PRIVATE_JSON.exists():
        return []
    return json.loads(bs.PRIVATE_JSON.read_text(encoding="utf-8"))


def save_and_rebuild_records(records: list[dict]) -> dict:
    cleaned = [bs.normalize_record(r) for r in records if bs.clean_text(r.get("year")) and bs.clean_text(r.get("name"))]
    bs.PRIVATE_JSON.parent.mkdir(parents=True, exist_ok=True)
    bs.PRIVATE_JSON.write_text(json.dumps(cleaned, ensure_ascii=False, indent=2), encoding="utf-8")

    stats = bs.build_stats(cleaned)
    bs.PUBLIC_STATS.parent.mkdir(parents=True, exist_ok=True)
    bs.PUBLIC_STATS.write_text(json.dumps(stats, ensure_ascii=False, indent=2), encoding="utf-8")
    bs.sync_site_html(stats)
    return stats


def read_site_data() -> dict:
    if not bs.SITE_DATA.exists():
        return {"upcoming": {}, "editions": [], "committees": {"advisory": [], "international": [], "academic": []}}
    return json.loads(bs.SITE_DATA.read_text(encoding="utf-8"))


def save_site_data(site: dict) -> dict:
    bs.SITE_DATA.parent.mkdir(parents=True, exist_ok=True)
    bs.SITE_DATA.write_text(json.dumps(site, ensure_ascii=False, indent=2), encoding="utf-8")
    stats = json.loads(bs.PUBLIC_STATS.read_text(encoding="utf-8")) if bs.PUBLIC_STATS.exists() else None
    bs.sync_site_html(stats)
    return site


def parse_uploaded_table(filename: str, content_b64: str) -> tuple[list[str], list[dict[str, str]]]:
    raw_bytes = base64.b64decode(content_b64)
    ext = Path(filename).suffix.lower()

    if ext in {".xlsx", ".xls"}:
        import openpyxl

        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
        ws = wb.active
        all_rows = list(ws.iter_rows(values_only=True))
        if not all_rows:
            return [], []
        headers = [bs.clean_text(h) or f"Column_{i + 1}" for i, h in enumerate(all_rows[0])]
        rows = []
        for raw_row in all_rows[1:]:
            if not any(v is not None and str(v).strip() for v in raw_row):
                continue
            row_dict = {}
            for i, h in enumerate(headers):
                val = raw_row[i] if i < len(raw_row) else ""
                row_dict[h] = bs.clean_text("" if val is None else str(val))
            rows.append(row_dict)
        return headers, rows

    # CSV / TSV decoding with graceful fallback for Thai encodings
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp874", "tis-620", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError("Unable to decode CSV file encoding.")

    delimiter = "\t" if ext == ".tsv" else ","
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",\t;")
        delimiter = dialect.delimiter
    except csv.Error:
        pass

    reader = csv.DictReader(io.StringIO(text), delimiter=delimiter)
    headers = [bs.clean_text(h) for h in (reader.fieldnames or []) if h is not None]
    rows = []
    for raw_row in reader:
        cleaned_row = {bs.clean_text(k): bs.clean_text(v) for k, v in raw_row.items() if k is not None}
        if any(cleaned_row.values()):
            rows.append(cleaned_row)
    return headers, rows


def guess_mapping(headers: list[str]) -> dict[str, str]:
    mapping = {k: "" for k in HEADER_HINTS}
    lowered = [(h, h.lower()) for h in headers]

    for field, hints in HEADER_HINTS.items():
        # Exact match first
        for orig, low in lowered:
            if low in hints:
                mapping[field] = orig
                break
        if mapping[field]:
            continue
        # Substring match
        for orig, low in lowered:
            if any(hint in low for hint in hints):
                # Avoid matching 'first name' to 'full_name'
                if field == "full_name" and ("first" in low or "last" in low or "sur" in low):
                    continue
                mapping[field] = orig
                break

    name_mode = "split" if (mapping["first_name"] and mapping["last_name"] and not mapping["full_name"]) else "single"
    mapping["name_mode"] = name_mode
    return mapping


def guess_status_value(raw: str) -> str:
    low = raw.lower().strip()
    if not low:
        return "Faculty Member"
    if "keynote" in low or "plenary" in low:
        return "Keynote Speaker"
    if "invited" in low or "รับเชิญ" in low:
        return "Invited Speaker"
    if any(k in low for k in ["student", "phd", "ph.d", "master", "msc", "bachelor", "undergrad", "grad", "นักศึกษา", "นิสิต"]):
        return "Student"
    if any(k in low for k in ["retire", "emeritus", "เกษียณ"]):
        return "Retirement"
    if any(k in low for k in ["independent", "อิสระ"]):
        return "Independent Researcher"
    return "Faculty Member"


def guess_talk_value(raw: str) -> str:
    low = raw.lower().strip()
    if any(k in low for k in ["yes", "oral", "present", "talk", "speaker", "contributed", "keynote", "invited", "true", "1", "นำเสนอ", "บรรยาย", "ใช่"]):
        if not any(neg in low for neg in ["no ", "not ", "non-", "ไม่", "listen", "attendee only", "participant only"]):
            return "Yes"
    return "No"


def find_best_fuzzy_match(value: str, candidates: list[str], threshold: float = 0.80) -> tuple[str, float] | None:
    if not value:
        return None
    val_low = value.lower()
    for c in candidates:
        if c.lower() == val_low:
            return None  # Exact match already
    best_cand = ""
    best_score = 0.0
    for c in candidates:
        score = SequenceMatcher(None, val_low, c.lower()).ratio()
        if score > best_score:
            best_score = score
            best_cand = c
    if best_score >= threshold:
        return best_cand, round(best_score, 2)
    return None


def preview_import(payload: dict) -> dict:
    edition = bs.clean_text(payload.get("edition"))
    rows = payload.get("rows", [])
    mapping = payload.get("mapping", {})
    status_map = payload.get("statusMap", {})
    talk_map = payload.get("talkMap", {})

    existing = read_private_records()
    known_names = sorted({r["name"] for r in existing if r["name"]})
    known_affils = sorted({r["affiliation"] for r in existing if r["affiliation"]})

    preview_rows = []
    name_suggestions: dict[str, dict] = {}
    affil_suggestions: dict[str, dict] = {}

    for idx, row in enumerate(rows, start=1):
        if mapping.get("name_mode") == "split":
            fn = bs.clean_text(row.get(mapping.get("first_name", ""), ""))
            ln = bs.clean_text(row.get(mapping.get("last_name", ""), ""))
            raw_name = f"{fn} {ln}".strip()
        else:
            raw_name = bs.clean_text(row.get(mapping.get("full_name", ""), ""))

        if not raw_name:
            continue

        raw_prefix = bs.clean_text(row.get(mapping.get("prefix", ""), "")) or "No position"
        raw_affil = bs.clean_text(row.get(mapping.get("affiliation", ""), ""))
        raw_country = bs.clean_text(row.get(mapping.get("country", ""), ""))
        raw_status = bs.clean_text(row.get(mapping.get("status", ""), ""))
        raw_talk = bs.clean_text(row.get(mapping.get("talk", ""), ""))

        mapped_status = status_map.get(raw_status, guess_status_value(raw_status))
        mapped_talk = talk_map.get(raw_talk, guess_talk_value(raw_talk))

        # Apply built-in normalization rules
        norm = bs.normalize_record(
            {
                "id": f"{re.sub(r'[^A-Za-z0-9]+', '', edition)}-{idx:03d}",
                "year": edition,
                "prefix": raw_prefix,
                "name": raw_name,
                "affiliation": raw_affil,
                "country": raw_country,
                "talk": mapped_talk,
                "status": mapped_status,
            }
        )

        # Check fuzzy matches against existing DB
        if norm["name"] not in name_suggestions:
            fm = find_best_fuzzy_match(norm["name"], known_names, threshold=0.82)
            if fm:
                name_suggestions[norm["name"]] = {"raw": norm["name"], "suggested": fm[0], "score": fm[1]}

        if norm["affiliation"] and norm["affiliation"] not in affil_suggestions:
            fm = find_best_fuzzy_match(norm["affiliation"], known_affils, threshold=0.78)
            if fm:
                affil_suggestions[norm["affiliation"]] = {"raw": norm["affiliation"], "suggested": fm[0], "score": fm[1]}

        preview_rows.append(norm)

    return {
        "rows": preview_rows,
        "nameSuggestions": sorted(name_suggestions.values(), key=lambda x: -x["score"]),
        "affilSuggestions": sorted(affil_suggestions.values(), key=lambda x: -x["score"]),
        "summary": {
            "total": len(preview_rows),
            "presenters": sum(1 for r in preview_rows if bs.is_presenter(r)),
            "students": sum(1 for r in preview_rows if r["status"] == "Student"),
            "countries": len({r["country"] for r in preview_rows if r["country"]}),
        },
    }


class AdminHandler(BaseHTTPRequestHandler):
    def log_message(self, format: str, *args) -> None:
        # Keep terminal output tidy
        pass

    def _send_json(self, data: dict | list, status: int = 200) -> None:
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _read_json(self) -> dict:
        length = int(self.headers.get("Content-Length", "0"))
        raw = self.rfile.read(length) if length > 0 else b"{}"
        return json.loads(raw.decode("utf-8"))

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path

        if path == "/" or path == "/admin":
            body = ADMIN_HTML.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)
            return

        if path == "/api/state":
            records = read_private_records()
            site = read_site_data()
            stats = json.loads(bs.PUBLIC_STATS.read_text(encoding="utf-8")) if bs.PUBLIC_STATS.exists() else {}
            known_names = sorted({r["name"] for r in records if r["name"]})
            known_affils = sorted({r["affiliation"] for r in records if r["affiliation"]})
            years = sorted({r["year"] for r in records if r["year"]}, key=bs.year_sort_key, reverse=True)
            self._send_json(
                {
                    "records": records,
                    "site": site,
                    "stats": stats,
                    "meta": {
                        "knownNames": known_names,
                        "knownAffils": known_affils,
                        "years": years,
                        "statuses": STANDARD_STATUSES,
                        "prefixes": STANDARD_PREFIXES,
                        "countries": bs.COUNTRY_NAMES,
                    },
                }
            )
            return

        # Serve local website preview under /preview/...
        if path.startswith("/preview/"):
            rel = path[len("/preview/") :] or "index.html"
            target = (ROOT / rel).resolve()
            if ROOT in target.parents and target.is_file() and "private_data" not in target.parts:
                mime, _ = mimetypes.guess_type(str(target))
                body = target.read_bytes()
                self.send_response(200)
                self.send_header("Content-Type", mime or "application/octet-stream")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
                return

        self.send_error(404, "Not Found")

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path

        try:
            payload = self._read_json()

            if path == "/api/import/parse":
                headers, rows = parse_uploaded_table(payload["filename"], payload["contentBase64"])
                mapping = guess_mapping(headers)

                # Extract unique values for guessed status & talk columns
                status_col = mapping.get("status", "")
                talk_col = mapping.get("talk", "")
                status_values = sorted({r.get(status_col, "") for r in rows if status_col}) if status_col else []
                talk_values = sorted({r.get(talk_col, "") for r in rows if talk_col}) if talk_col else []

                self._send_json(
                    {
                        "headers": headers,
                        "rows": rows,
                        "rowCount": len(rows),
                        "sampleRows": rows[:5],
                        "guessedMapping": mapping,
                        "guessedStatusMap": {v: guess_status_value(v) for v in status_values},
                        "guessedTalkMap": {v: guess_talk_value(v) for v in talk_values},
                    }
                )
                return

            if path == "/api/import/values":
                rows = payload.get("rows", [])
                col = payload.get("column", "")
                kind = payload.get("kind", "status")
                vals = sorted({r.get(col, "") for r in rows}) if col else []
                if kind == "talk":
                    mapped = {v: guess_talk_value(v) for v in vals}
                else:
                    mapped = {v: guess_status_value(v) for v in vals}
                self._send_json({"values": mapped})
                return

            if path == "/api/import/preview":
                result = preview_import(payload)
                self._send_json(result)
                return

            if path == "/api/import/commit":
                edition = bs.clean_text(payload.get("edition"))
                mode = payload.get("mode", "replace")
                new_rows = payload.get("rows", [])
                name_fixes = payload.get("nameFixes", {})
                affil_fixes = payload.get("affilFixes", {})

                applied = []
                for r in new_rows:
                    rec = dict(r)
                    if rec.get("name") in name_fixes:
                        rec["name"] = name_fixes[rec["name"]]
                    if rec.get("affiliation") in affil_fixes:
                        rec["affiliation"] = affil_fixes[rec["affiliation"]]
                    applied.append(bs.normalize_record(rec))

                existing = read_private_records()
                if mode == "replace":
                    existing = [r for r in existing if r["year"] != edition]
                combined = existing + applied
                stats = save_and_rebuild_records(combined)
                self._send_json({"ok": True, "imported": len(applied), "totalRecords": len(combined), "stats": stats})
                return

            if path == "/api/records/save":
                records = payload.get("records", [])
                stats = save_and_rebuild_records(records)
                self._send_json({"ok": True, "totalRecords": len(records), "stats": stats})
                return

            if path == "/api/site/save":
                site = save_site_data(payload.get("site", {}))
                self._send_json({"ok": True, "site": site})
                return

            if path == "/api/rebuild":
                records = read_private_records()
                stats = save_and_rebuild_records(records)
                self._send_json({"ok": True, "totalRecords": len(records), "stats": stats})
                return

            self.send_error(404, "Unknown API endpoint")
        except Exception as exc:
            self._send_json({"ok": False, "error": str(exc)}, status=400)


def main() -> None:
    parser = argparse.ArgumentParser(description="Run ICYAT Local Admin UI")
    parser.add_argument("--port", type=int, default=8787, help="Local port (default: 8787)")
    parser.add_argument("--no-open", action="store_true", help="Do not auto-open browser")
    args = parser.parse_args()

    url = f"http://127.0.0.1:{args.port}/"
    server = ThreadingHTTPServer(("127.0.0.1", args.port), AdminHandler)
    print(f"ICYAT Local Manager running at {url}")
    print("Press Ctrl+C to stop.")
    if not args.no_open:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped ICYAT Local Manager.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
