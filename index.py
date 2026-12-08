#!/usr/bin/env python3
r"""
NCD (Non-Convertible Debenture) - Daily Active Bond Tracker
=============================================================

Runs once a day (via Task Scheduler / cron / Windows Service), discovers all
currently ongoing ("active") NCD bonds offered on each configured online bond
platform, keeps a snapshot, and compares the fresh snapshot against the
previous one.

If a NEW bond shows up on a platform that was not tracked before, it is added
to the daily report / alerts so the user can reach out to the relevant
provider(s) to compare / follow up.

Usage:
    python index.py                # normal daily run (writes state + reports)
    python index.py --dry-run     # run discovery only, print summary, write nothing
    python index.py --platforms Jiraaf,BondsIndia   # run for selected platforms

Outputs:
    data/state.json    - last snapshot per platform
    data/alerts.json   - newly detected bonds for the latest run
    reports/<date>.md  - human readable daily report
    reports/<date>.json - machine readable daily report

Scheduling (Windows Task Scheduler example):
    1. Open Task Scheduler -> Create Task
    2. Trigger: Daily at e.g. 07:00
    3. Action: Start a program -> python.exe -> arguments: "C:\Users\ERCA\Desktop\NCD bonds\index.py"
    4. Run whether user is logged on or not, and configure restart on failure.

Dependencies:
    pip install requests beautifulsoup4 lxml
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import re
import sys
import time
from pathlib import Path
from typing import Any
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
STATE_FILE = DATA_DIR / "state.json"
ALERTS_FILE = DATA_DIR / "alerts.json"
REPORTS_DIR = BASE_DIR / "reports"

REQUEST_TIMEOUT = 30
REQUEST_DELAY_SECONDS = 0.6
TASK_NAME = "NCD_Daily_Bond_Tracker"
TASK_TIME = "07:00"
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
)

ISIN_RE = re.compile(r"\bINE[A-Z0-9]{9,}\b")
COUPON_RE = re.compile(r"coupon[^%\n]{0,40}?([\d]*\.?\d+)\s*%", re.IGNORECASE)
YIELD_RE = re.compile(r"yield[^%\n]{0,40}?([\d]*\.?\d+)\s*%", re.IGNORECASE)
MATURITY_RE = re.compile(r"(\d{1,2})\s+([A-Za-z]{3,9})\s+(\d{4})", re.IGNORECASE)
MATURITY_YM_RE = re.compile(r"(\d{1,2})/(\d{1,2})/(\d{4})")

MONTHS = {
    "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
    "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12,
}

ACTIVE_KEYWORDS = [
    "listed", "ongoing", "open", "available", "accepting", "invest",
    "retail", "institutional", "trading", "eligible", "subscription",
    "book open", "public issue", "private placement", "issue", "preferential",
    "retention", "allotment", "allocation",
]
INACTIVE_KEYWORDS = [
    "redeemed", "matured", "expired", "closed", "delisted", "unlisted",
    "fully subscribed", "subscription closed", "book closed", "retired",
    "not available", "no longer available", "unsubscribed", "withdrawn",
]

GRADES = ["AAA", "AA+", "AA", "A+", "A", "BBB+", "BBB", "BB+", "BB", "B+", "B", "CCC+", "CCC", "CC", "C+"]


# --------------------------------------------------------------------------- #
# HTTP / parsing helpers
# --------------------------------------------------------------------------- #

def make_session() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": USER_AGENT,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9",
    })
    return s


def http_get(session: requests.Session, url: str) -> str:
    resp = session.get(url, timeout=REQUEST_TIMEOUT)
    resp.raise_for_status()
    return resp.text


def normalize_status(text: str) -> str:
    t = (text or "").lower()
    if any(k in t for k in INACTIVE_KEYWORDS):
        return "inactive"
    if any(k in t for k in ACTIVE_KEYWORDS):
        return "active"
    return "unknown"


def clean_issuer_name(raw: str) -> str:
    s = (raw or "").upper()
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    stop = {
        "THE", "AND", "FOR", "WITH", "FROM", "THIS", "THAT", "THESE", "THOSE",
        "IS", "ARE", "NOT", "NO", "YES", "ITS", "IT", "AT", "IN", "ON", "TO",
        "BY", "OR", "AS", "AN", "ALL", "CAN", "MAY", "MUST", "SHALL", "WILL",
        "WOULD", "CO", "COMPANY", "COMPANIES", "CAPITAL", "LIMITED", "SECURITY",
        "SECURITIES", "NAME", "ISSUER", "NCD", "NON", "CONVERTIBLE", "DEBENTURE",
        "INTEREST", "PAYING", "FIXED", "RATE", "RATES", "RETURN", "RETURNS",
        "YIELD", "YIELDS", "FACE", "VALUE", "FREQUENCY", "RATING", "RATINGS",
        "INVEST", "INVESTOR", "INVESTORS", "INVESTMENT", "INVESTMENTS", "BOND",
        "BONDS", "CORPORATE", "PUBLIC", "PRIVATE", "ISSUE", "ISSUANCE", "PREFERENTIAL",
        "TAX", "EXEMPT", "ELIGIBLE", "ELIGIBILITY", "NBFC", "BANK", "BANKS",
        "MUTUAL", "FUND", "FUNDS", "ASSET", "MANAGER", "TRUST", "TRUSTS",
        "LLC", "PVT", "PLC", "PLC", "INC", "GROUP", "GROUPS", "ENTERPRISES",
    }
    tokens = [t for t in s.split(" ") if len(t) > 2 and t not in stop]
    return " ".join(tokens)


def extract_issuer(heading: str, fallback: str = "") -> str:
    for source in (heading, fallback):
        name = clean_issuer_name(source)
        if name:
            return name
    return clean_issuer_name(fallback) or "Unknown"


def parse_bond_from_page(html: str, platform: dict, isin: str) -> dict:
    soup = BeautifulSoup(html, "lxml")
    title = soup.title.get_text(strip=True) if soup.title else ""
    h1 = soup.find("h1")
    heading = h1.get_text(" ", strip=True) if h1 else ""
    text = soup.get_text(" ", strip=True)

    coupon_m = COUPON_RE.search(text)
    coupon = float(coupon_m.group(1)) if coupon_m else None

    yld_m = YIELD_RE.search(text)
    yld = float(yld_m.group(1)) if yld_m else None

    maturity = None
    mat = MATURITY_RE.search(text)
    if mat:
        maturity = f"{mat.group(3)}-{MONTHS.get(mat.group(2)[:3].upper(), 1):02d}-{int(mat.group(1)):02d}"
    else:
        ym = MATURITY_YM_RE.search(text)
        if ym:
            maturity = f"{ym.group(3)}-{int(ym.group(2)):02d}-{int(ym.group(1)):02d}"

    status = normalize_status(text)
    issuer = extract_issuer(heading, f"{platform.get('name', '')} {isin}")

    security = clean_issuer_name(heading)
    security = re.sub(r"\b\d+(\.\d+)?\s*%?\s*$", "", security).strip()
    security = re.sub(r"\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}", "", security, flags=re.IGNORECASE)
    security = re.sub(r"\b(IN[A-Z0-9]{9,})\b", "", security)
    security = re.sub(r"\s+", " ", security).strip()

    rating = next((g for g in GRADES if re.search(rf"\b{g}\b", text)), None)

    return {
        "isin": isin,
        "issuer": issuer,
        "security_name": security or issuer,
        "coupon_percent": coupon,
        "yield_percent": yld,
        "maturity_date": maturity,
        "status": status,
        "rating": rating,
        "source_url": None,
        "platform": platform.get("name", ""),
    }


def collect_isin_candidates(html: str) -> list[tuple[str | None, str]]:
    soup = BeautifulSoup(html, "lxml")
    found: list[tuple[str | None, str]] = []
    for a in soup.find_all("a", href=True):
        m = ISIN_RE.search(a["href"])
        if m:
            found.append((a["href"], m.group(0).upper()))
    if not found:
        for m in ISIN_RE.finditer(html):
            found.append((None, m.group(0).upper()))
    return found


def build_detail_url(base_url: str, href: str | None, isin: str) -> str:
    if href:
        clean = re.split(r"[#?]", href.strip())[0]
        if not clean.lower().startswith("http"):
            base = base_url if base_url.endswith("/") else base_url + "/"
            clean = base + clean.lstrip("/")
        return clean
    return f"{base_url.rstrip('/')}/bond-detail/{isin}"


# --------------------------------------------------------------------------- #
# Platform registry
# --------------------------------------------------------------------------- #

PLATFORMS: list[dict[str, Any]] = [
    {
        "name": "Jiraaf",
        "base_url": "https://www.jiraaf.com",
        "listing_urls": [
            "https://www.jiraaf.com/bonds/listed-bonds",
            "https://www.jiraaf.com/bonds/long-term-bonds",
            "https://www.jiraaf.com/bonds/fixed-rate-bonds",
            "https://www.jiraaf.com/bonds/monthly-interest-bonds",
        ],
    },
    {
        "name": "Tippsons",
        "base_url": "https://www.tippsons.com",
        "listing_urls": [],
        "note": "Listing page URL not confirmed yet - add it under 'listing_urls'.",
    },
    {
        "name": "Stable Money",
        "base_url": "https://stablemoney.in",
        "listing_urls": [
            "https://stablemoney.in/bonds/listed-bond",
            "https://stablemoney.in/bonds",
        ],
    },
    {
        "name": "BondsIndia",
        "base_url": "https://www.bondsindia.com",
        "listing_urls": [
            "https://www.bondsindia.com/bond-directory",
            "https://www.bondsindia.com/bond-directory/bonds",
        ],
    },
    {
        "name": "GRIP",
        "base_url": "https://www.gripinvest.in",
        "listing_urls": [
            "https://www.gripinvest.in/bond-directory/bonds",
            "https://www.gripinvest.in/bonds",
        ],
    },
    {
        "name": "IDBI Capital",
        "base_url": "https://www.idbicapital.com",
        "listing_urls": [],
        "note": "Listing page URL not confirmed yet - add it under 'listing_urls'.",
    },
    {
        "name": "Phillip Capital",
        "base_url": "https://www.phillipcapital.com",
        "listing_urls": [],
        "note": "Listing page URL not confirmed yet - add it under 'listing_urls'.",
    },
    {
        "name": "Wint Wealth",
        "base_url": "https://www.wintwealth.com",
        "listing_urls": [
            "https://www.wintwealth.com/bonds/listing",
            "https://www.wintwealth.com/bonds/corporate-bonds",
        ],
    },
    {
        "name": "Liquid Loans",
        "base_url": "https://www.liquidloans.com",
        "listing_urls": [],
        "note": "Listing page URL not confirmed yet - add it under 'listing_urls'.",
    },
    {
        "name": "Golden Pi",
        "base_url": "https://www.goldenpi.com",
        "listing_urls": [
            "https://www.goldenpi.com/bonds",
        ],
    },
    {
        "name": "SMEST",
        "base_url": "https://smest.in",
        "listing_urls": [
            "https://smest.in/bonds",
            "https://smest.in",
        ],
    },
    {
        "name": "Capri Global",
        "base_url": "https://www.capribonds.in",
        "listing_urls": [],
        "note": "Listing page URL not confirmed yet - add it under 'listing_urls'.",
    },
    {
        "name": "FinStars",
        "base_url": "https://www.finstars.com",
        "listing_urls": [],
        "note": "Listing page URL not confirmed yet - add it under 'listing_urls'.",
    },
]


# --------------------------------------------------------------------------- #
# Discovery
# --------------------------------------------------------------------------- #

def discover_bonds(platform: dict[str, Any], session: requests.Session) -> list[dict[str, Any]]:
    bonds_by_isin: dict[str, dict[str, Any]] = {}
    listing_urls = platform.get("listing_urls") or []
    if not listing_urls:
        return []

    seen_detail_urls: set[str] = set()
    last_error: str | None = None
    for url in listing_urls:
        try:
            html = http_get(session, url)
        except Exception as exc:  # noqa: BLE001
            last_error = f"{url} -> {type(exc).__name__}: {exc}"
            continue
        candidates = collect_isin_candidates(html)
        for href, isin in candidates:
            detail_url = build_detail_url(platform.get("base_url", ""), href, isin)
            if detail_url in seen_detail_urls:
                continue
            seen_detail_urls.add(detail_url)
            try:
                detail_html = http_get(session, detail_url)
            except Exception:  # noqa: BLE001
                continue
            bond = parse_bond_from_page(detail_html, platform, isin)
            bond["source_url"] = detail_url
            bond["platform"] = platform["name"]
            bonds_by_isin[isin] = bond

    platform["_last_error"] = last_error
    return list(bonds_by_isin.values())


def bond_key(bond: dict[str, Any]) -> str:
    isin = (bond.get("isin") or "").upper()
    if isin:
        return f"ISIN:{isin}"
    issuer = (bond.get("issuer") or "").lower().strip()
    sec = (bond.get("security_name") or bond.get("name") or "").lower().strip()
    return f"{issuer}|{sec}"


def is_ongoing(bond: dict[str, Any]) -> bool:
    # Treat anything that is not explicitly marked inactive/redeemed/matured
    # as ongoing for monitoring purposes.
    return bond.get("status") != "inactive"


# --------------------------------------------------------------------------- #
# State / diff / reports
# --------------------------------------------------------------------------- #

def load_json(path: Path, default: Any) -> Any:
    if not path.exists():
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save_json(path: Path, payload: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)


def run_check(platforms: list[dict[str, Any]] | None = None, session: requests.Session | None = None) -> dict[str, Any]:
    session = session or make_session()
    targets = platforms if platforms is not None else PLATFORMS
    results: dict[str, Any] = {}
    new_bonds: list[dict[str, Any]] = []

    for platform in targets:
        name = platform["name"]
        entry: dict[str, Any] = {"status": "error", "bonds": [], "error": None, "note": platform.get("note")}
        if not platform.get("listing_urls"):
            entry["status"] = "skipped"
            entry["note"] = platform.get("note") or "No listing URLs configured."
            results[name] = entry
            continue
        try:
            bonds = discover_bonds(platform, session)
            ongoing = [b for b in bonds if is_ongoing(b)]
            entry["status"] = "ok"
            entry["bonds"] = ongoing
            entry["error"] = platform.get("_last_error")
            results[name] = entry
        except Exception as exc:  # noqa: BLE001
            entry["status"] = "error"
            entry["error"] = f"{type(exc).__name__}: {exc}"
            results[name] = entry
        time.sleep(REQUEST_DELAY_SECONDS)

    # ---- diff against previous snapshot -> new bonds ----
    state = load_json(STATE_FILE, {})
    prev_platforms = state.get("platforms") or {}
    seen_new_keys: set[str] = set()
    for platform in targets:
        name = platform["name"]
        entry = results.get(name) or {}
        if entry.get("status") != "ok":
            continue
        prev_entry = prev_platforms.get(name) or {}
        prev_keys = {bond_key(b) for b in prev_entry.get("bonds") or []}
        for bond in entry.get("bonds") or []:
            key = bond_key(bond)
            if key in prev_keys or key in seen_new_keys:
                continue
            seen_new_keys.add(key)
            new_bonds.append({**bond, "platform": name})

    return {
        "date": dt.date.today().isoformat(),
        "generated_at": dt.datetime.now().astimezone().isoformat(),
        "summary": {
            "platforms_scanned": len(targets),
            "platforms_ok": sum(1 for e in results.values() if e.get("status") == "ok"),
            "platforms_failed": sum(1 for e in results.values() if e.get("status") == "error"),
            "platforms_skipped": sum(1 for e in results.values() if e.get("status") == "skipped"),
            "active_bonds_found": sum(len(e.get("bonds") or []) for e in results.values() if e.get("status") == "ok"),
            "new_bonds_detected": len(new_bonds),
        },
        "new_bonds": new_bonds,
        "platforms": results,
    }


CSV_COLUMNS = [
    "platform", "isin", "issuer", "security_name", "coupon_percent",
    "yield_percent", "maturity_date", "rating", "status", "source_url",
]


def write_csv_report(report: dict[str, Any], path: Path) -> None:
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_COLUMNS, extrasaction="ignore")
        writer.writeheader()
        for name, entry in sorted(report["platforms"].items()):
            if entry.get("status") != "ok":
                continue
            for bond in entry.get("bonds") or []:
                writer.writerow({k: bond.get(k) for k in CSV_COLUMNS})


def write_xlsx_report(report: dict[str, Any], path: Path) -> None:
    wb = Workbook()
    ws_summary = wb.active
    ws_summary.title = "Summary"
    ws_summary.append(["platform", "status", "active_bonds", "new_bonds_detected"])
    for name, entry in sorted(report["platforms"].items()):
        ws_summary.append([
            name,
            entry.get("status"),
            len(entry.get("bonds") or []),
            len([b for b in report.get("new_bonds") or [] if b.get("platform") == name]),
        ])

    ws_new = wb.create_sheet("New Bonds")
    ws_new.append(CSV_COLUMNS)
    for b in report.get("new_bonds") or []:
        ws_new.append([b.get(k) for k in CSV_COLUMNS])

    ws_active = wb.create_sheet("Active Bonds")
    ws_active.append(CSV_COLUMNS)
    for name, entry in sorted(report["platforms"].items()):
        if entry.get("status") != "ok":
            continue
        for bond in entry.get("bonds") or []:
            ws_active.append([bond.get(k) for k in CSV_COLUMNS])

    wb.save(path)


def write_outputs(report: dict[str, Any], dry_run: bool) -> None:
    if dry_run:
        return
    save_json(STATE_FILE, {
        "last_run": report["generated_at"],
        "last_run_date": report["date"],
        "platforms": report["platforms"],
    })
    save_json(ALERTS_FILE, {
        "last_run": report["generated_at"],
        "last_run_date": report["date"],
        "new_bonds": report["new_bonds"],
    })

    REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    md_path = REPORTS_DIR / f"{report['date']}.md"
    json_path = REPORTS_DIR / f"{report['date']}.json"
    csv_path = REPORTS_DIR / f"{report['date']}.csv"
    xlsx_path = REPORTS_DIR / f"{report['date']}.xlsx"
    md_path.write_text(render_markdown(report), encoding="utf-8")
    json_path.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    write_csv_report(report, csv_path)
    write_xlsx_report(report, xlsx_path)


def fmt(v: Any) -> str:
    return "-" if v is None else str(v)


def render_markdown(report: dict[str, Any]) -> str:
    lines: list[str] = []
    lines.append(f"# NCD Bonds - Daily Active Tracker")
    lines.append("")
    lines.append(f"**Date:** {report['date']}  ")
    lines.append(f"**Generated at:** {report['generated_at']}  ")
    lines.append("")
    lines.append("## Summary")
    lines.append("")
    s = report["summary"]
    lines.append(f"- Platforms scanned: {s['platforms_scanned']}")
    lines.append(f"- Platforms OK: {s['platforms_ok']}")
    lines.append(f"- Platforms failed / skipped: {s['platforms_failed'] + s['platforms_skipped']}")
    lines.append(f"- Active bonds found: {s['active_bonds_found']}")
    lines.append(f"- New bonds detected since last run: {s['new_bonds_detected']}")
    lines.append("")

    lines.append("## New bonds detected since last run")
    lines.append("")
    if not report["new_bonds"]:
        lines.append("_No new bonds detected. _")
        lines.append("")
    for b in report["new_bonds"]:
        lines.append(
            f"- **{b.get('platform')}** | Issuer: {b.get('issuer')} | ISIN: {b.get('isin')} | "
            f"Security: {b.get('security_name')} | Coupon: {fmt(b.get('coupon_percent'))}% | "
            f"Yield: {fmt(b.get('yield_percent'))}% | Maturity: {fmt(b.get('maturity_date'))} | "
            f"Rating: {b.get('rating')} | Status: {b.get('status')} | {b.get('source_url')}"
        )
    lines.append("")

    lines.append("## Active bonds by platform")
    lines.append("")
    for name, entry in sorted(report["platforms"].items()):
        lines.append(f"### {name} - {entry.get('status')}")
        lines.append("")
        if entry.get("status") == "error":
            lines.append(f"Error: {entry.get('error')}")
            lines.append("")
            continue
        if entry.get("status") == "skipped":
            lines.append(f"{entry.get('note') or 'Skipped - no listing URLs configured.'}")
            lines.append("")
            continue
        bonds = entry.get("bonds") or []
        lines.append(f"- Active bonds: {len(bonds)}")
        lines.append("")
        if not bonds:
            lines.append("_None found._")
            lines.append("")
            continue
        lines.append("| ISIN | Issuer | Security | Coupon | Yield | Maturity | Rating | Status |")
        lines.append("|---|---|---|---|---|---|---|---|")
        for b in bonds:
            lines.append(
                f"| {b.get('isin')} | {b.get('issuer')} | {b.get('security_name')} | "
                f"{fmt(b.get('coupon_percent'))} | {fmt(b.get('yield_percent'))} | {fmt(b.get('maturity_date'))} | "
                f"{b.get('rating')} | {b.get('status')} |"
            )
        lines.append("")

    return "\n".join(lines)


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #

def install_windows_task(script_path: Path) -> bool:
    """Registers a daily Windows Task Scheduler task that runs the tracker."""
    try:
        import subprocess
        cmd = [
            "schtasks", "/Create",
            "/TN", TASK_NAME,
            "/TR", f'"{sys.executable}" "{script_path}"',
            "/SC", "DAILY",
            "/ST", TASK_TIME,
            "/F",
            "/RL", "HIGHEST",
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        return res.returncode == 0
    except Exception:
        return False


def uninstall_windows_task() -> bool:
    try:
        import subprocess
        res = subprocess.run(["schtasks", "/Delete", "/TN", TASK_NAME, "/F"], capture_output=True, text=True, timeout=60)
        return res.returncode == 0
    except Exception:
        return False


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Daily NCD active bond tracker")
    parser.add_argument("--dry-run", action="store_true", help="Discover bonds but do not write state/reports")
    parser.add_argument("--platforms", type=str, default=None, help="Comma separated list of platform names to run for")
    parser.add_argument("--install-task", action="store_true", help="Register daily Windows Task Scheduler task")
    parser.add_argument("--uninstall-task", action="store_true", help="Delete daily Windows Task Scheduler task")
    args = parser.parse_args(argv)

    if args.install_task:
        ok = install_windows_task(BASE_DIR / "index.py")
        print(f"Task '{TASK_NAME}' install: {'OK' if ok else 'FAILED'}")
        if not ok:
            print("Manual step required: run 'schtasks /Create /TN NCD_Daily_Bond_Tracker /TR \"python C:\\Users\\ERCA\\Desktop\\NCD bonds\\index.py\" /SC DAILY /ST 07:00 /F' in an elevated prompt.")
        return 0 if ok else 1
    if args.uninstall_task:
        ok = uninstall_windows_task()
        print(f"Task '{TASK_NAME}' uninstall: {'OK' if ok else 'FAILED'}")
        return 0 if ok else 1


    selected: list[dict[str, Any]] | None = None
    if args.platforms:
        wanted = {p.strip() for p in args.platforms.split(",") if p.strip()}
        selected = [p for p in PLATFORMS if p["name"] in wanted]
        missing = wanted - {p["name"] for p in PLATFORMS}
        if missing:
            print(f"Unknown platforms requested: {', '.join(sorted(missing))}", file=sys.stderr)

    session = make_session()
    report = run_check(selected, session=session)

    print(f"NCD Daily Tracker - {report['date']}")
    print(f"Platforms scanned: {report['summary']['platforms_scanned']}")
    print(f"Platforms OK: {report['summary']['platforms_ok']}")
    print(f"Platforms failed/skipped: {report['summary']['platforms_failed'] + report['summary']['platforms_skipped']}")
    print(f"Active bonds found: {report['summary']['active_bonds_found']}")
    print(f"New bonds detected: {report['summary']['new_bonds_detected']}")

    for name, entry in sorted(report["platforms"].items()):
        if entry.get("status") == "ok":
            print(f"  OK   {name}: {len(entry.get('bonds') or [])} active bonds")
        elif entry.get("status") == "error":
            print(f"  FAIL {name}: {entry.get('error')}")
        else:
            print(f"  SKIP {name}: {entry.get('note')}")

    if report["new_bonds"]:
        print("\nNew bonds detected:")
        for b in report["new_bonds"]:
            print(
                f"  - [{b.get('platform')}] {b.get('issuer')} | ISIN {b.get('isin')} | "
                f"Coupon {b.get('coupon_percent')}% | Maturity {b.get('maturity_date')} | "
                f"Rating {b.get('rating')}"
            )

    write_outputs(report, dry_run=args.dry_run)
    return 0


if __name__ == "__main__":
    sys.exit(main())
