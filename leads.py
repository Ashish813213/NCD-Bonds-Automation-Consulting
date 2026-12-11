"""
Lead workbook for bond placement – reports/NCD_Leads.xlsx

A *lead* = one bond-issuing company x one platform where some of its live bonds are NOT listed.
The consultancy pitches the company's bonds to that platform (or the platform to the company).

The file is permanent: every run refreshes the data but KEEPS what you typed in the Lead Tracker
(Status, Owner, Next follow-up, Notes). That is also saved in data/leads_state.json as a backup.

    python leads.py              # rebuild from the latest snapshot
    python leads.py 2026-12-11   # rebuild from a given day
"""
from __future__ import annotations

import datetime as dt
import json
import re
import shutil
import sys
from pathlib import Path

import pandas as pd

import analysis
from analysis import REPORTS, _to_date, missing_bonds, writable

BASE = Path(__file__).resolve().parent
STATE_FILE = BASE / "data" / "leads_state.json"
LEADS_NAME = "NCD_Leads"
ARCHIVE = REPORTS / "archive"

STATUSES = ["New", "Contacted", "In discussion", "Proposal sent", "Placed ✓", "Not interested", "On hold"]
USER_COLS = ["Status", "Owner", "Next follow-up", "Notes"]
HIGH_MIN, MEDIUM_MIN = 6, 3        # company already on this many platforms -> HIGH / MEDIUM
PRIORITY_RULES = {"HIGH": f"company already on {HIGH_MIN}+ platforms",
                  "MEDIUM": f"company on {MEDIUM_MIN}–{HIGH_MIN - 1} platforms",
                  "LOW": f"company on only 1–{MEDIUM_MIN - 1} platforms"}


def _priority(n_present):
    return "HIGH" if n_present >= HIGH_MIN else ("MEDIUM" if n_present >= MEDIUM_MIN else "LOW")


_RATING_RANK = {"AAA": 1, "AA": 2, "A": 3, "BBB": 4, "BB": 5, "B": 6}


def _rating_rank(r):
    m = re.search(r"(?<![A-Za-z])(AAA|AA|A|BBB|BB|B)(?:\s*[+-])?(?![A-Za-z])", str(r or ""))
    return _RATING_RANK.get(m.group(1), 9) if m else 9


def _bond_label(b):
    return b["ISIN"] or "Public issue (NCD IPO)"


# --------------------------------------------------------------------------- data
def compute(df, platforms):
    _, _, bonds = missing_bonds(df, platforms)
    ipo_platforms = {p for p in platforms if any(b["is_ipo"] and p in b["carriers"] for b in bonds)}
    ipo_only = {p for p in platforms
                if any(p in b["carriers"] for b in bonds) and all(b["is_ipo"] for b in bonds if p in b["carriers"])}

    def applies(b, p):
        return (p in ipo_platforms) if b["is_ipo"] else (p not in ipo_only)

    issuers = {}
    for b in bonds:
        i = issuers.setdefault(b["issuer_key"], {"key": b["issuer_key"], "name": b["Issuer"], "bonds": []})
        i["bonds"].append(b)
    for i in issuers.values():
        i["present"] = sorted({p for b in i["bonds"] for p in b["carriers"]}, key=platforms.index)
        ys = [b["Best yield %"] for b in i["bonds"] if b["Best yield %"] is not None]
        i["best_yield"] = max(ys) if ys else None
        rs = sorted((b["Rating"] for b in i["bonds"] if str(b["Rating"]).strip()), key=_rating_rank)
        i["rating"] = rs[0] if rs else ""
        i["missing"] = [p for p in platforms if p not in i["present"]
                        and any(applies(b, p) for b in i["bonds"])]
        i["priority"] = _priority(len(i["present"]))

    leads = []
    for i in issuers.values():
        for p in platforms:
            todo = [b for b in i["bonds"] if p not in b["carriers"] and applies(b, p)]
            if not todo:
                continue
            new_co = p not in i["present"]
            leads.append({
                "key": f"{i['key']}|{p}", "Priority": i["priority"], "Platform": p, "Company": i["name"],
                "Lead type": "NEW company for this platform" if new_co else "Company there – add missing bonds",
                "Why": f"Already on {len(i['present'])} platform{'s' if len(i['present']) != 1 else ''}",
                "n_present": len(i["present"]), "Bonds to place": len(todo),
                "ISINs": ", ".join(_bond_label(b) for b in todo),
                "Best yield %": max([b["Best yield %"] for b in todo if b["Best yield %"] is not None], default=None),
                "Rating": i["rating"], "Present on": ", ".join(i["present"]), "new_co": new_co,
            })
    order = {"HIGH": 0, "MEDIUM": 1, "LOW": 2}
    leads.sort(key=lambda l: (order[l["Priority"]], not l["new_co"], -l["n_present"], _rating_rank(l["Rating"]),
                              -(l["Best yield %"] or 0), l["Company"], l["Platform"]))
    return bonds, issuers, leads, ipo_platforms, ipo_only, applies


# --------------------------------------------------------------------------- keep user input
def _leads_files():
    """NCD_Leads.xlsx plus any copies saved while it was open (NCD_Leads_HHMMSS.xlsx), oldest first."""
    files = [f for f in REPORTS.glob(f"{LEADS_NAME}*.xlsx") if not f.name.startswith("~$")]
    return sorted(files, key=lambda f: f.stat().st_mtime)


def load_state():
    state = json.loads(STATE_FILE.read_text("utf-8")) if STATE_FILE.exists() else {}
    for f in _leads_files():               # newer files overwrite older ones
        _read_edits(f, state)
    return state


def _read_edits(f, state):
    try:
        from openpyxl import load_workbook
        ws = load_workbook(f, data_only=True)["Lead Tracker"]
    except Exception as e:  # noqa: BLE001
        print(f"  note: could not read your edits from {f.name} ({e}) – using saved backup")
        return state
    hdr_row = next((r for r in range(1, 12) if ws.cell(r, 1).value == "#"), None)
    if not hdr_row:
        return state
    col = {ws.cell(hdr_row, c).value: c for c in range(1, ws.max_column + 1)}
    if "Lead key" not in col:
        return state
    for r in range(hdr_row + 1, ws.max_row + 1):
        key = ws.cell(r, col["Lead key"]).value
        if not key:
            continue
        s = state.setdefault(key, {})
        for u in USER_COLS:
            v = ws.cell(r, col[u]).value if u in col else None
            if isinstance(v, (dt.datetime, dt.date)):
                v = v.strftime("%Y-%m-%d")
            s[u] = "" if v is None else str(v)
    return state


def merge_state(state, leads, today):
    live = {l["key"] for l in leads}
    for l in leads:
        s = state.setdefault(l["key"], {})
        s.setdefault("first_seen", today)
        s["last_seen"] = today
        s.pop("closed_on", None)
        s.setdefault("Status", "New")
        l.update({u: s.get(u, "") for u in USER_COLS})
        l["First seen"], l["Open?"] = s["first_seen"], "Open"
    closed = []
    for key, s in list(state.items()):
        if key in live:
            continue
        worked = any(str(s.get(u, "")).strip() for u in ("Owner", "Next follow-up", "Notes")) or \
            s.get("Status", "New") not in ("", "New")
        if not worked:
            del state[key]            # nobody touched it and the gap is gone – forget it
            continue
        s.setdefault("closed_on", today)
        comp, plat = s.get("company", key.split("|")[0]), key.split("|", 1)[1]
        closed.append({"key": key, "Priority": "", "Platform": plat, "Company": comp, "Lead type": "",
                       "Why": "", "Bonds to place": 0, "ISINs": "", "Best yield %": None, "Rating": "",
                       "Present on": "", **{u: s.get(u, "") for u in USER_COLS},
                       "First seen": s.get("first_seen", ""),
                       "Open?": f"Gap closed {s['closed_on']} (bond now listed there, or sold out)"})
    for l in leads:
        state[l["key"]]["company"] = l["Company"]
    STATE_FILE.parent.mkdir(exist_ok=True)
    STATE_FILE.write_text(json.dumps(state, indent=1, ensure_ascii=False), "utf-8")
    return closed


# --------------------------------------------------------------------------- workbook
def write(date, df, platforms):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.hyperlink import Hyperlink

    bonds, issuers, leads, ipo_platforms, ipo_only, applies = compute(df, platforms)
    state = load_state()
    closed = merge_state(state, leads, date)
    day = _to_date(date)
    day_txt = day.strftime("%d %b %Y") if day else date
    govt = int(df.loc[~df["isin"].astype(str).str.startswith("INE") & (df["isin"].astype(str) != ""), "isin"].nunique())

    NAVY = "1F3864"
    F = lambda c: PatternFill("solid", fgColor=c)  # noqa: E731
    hdr_fill, band, edit_hdr = F(NAVY), F("D9E1F2"), F("2E75B6")
    pr_fill = {"HIGH": F("F8CBAD"), "MEDIUM": F("FFE699"), "LOW": F("EDEDED")}
    ok_fill, x_fill, na_fill, edit_fill = F("C6EFCE"), F("FFC7CE"), F("F2F2F2"), F("FFFFFF")
    newco_fill, addb_fill = F("FCE4D6"), F("FFF2CC")
    thin = Side(style="thin", color="D9D9D9")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    title = Font(size=18, bold=True, color=NAVY)
    h2 = Font(size=13, bold=True, color=NAVY)
    white_b = Font(bold=True, color="FFFFFF")
    link = Font(color="0563C1", underline="single", bold=True)
    muted = Font(italic=True, color="595959")
    PCT, INR = '0.00"%"', '[>=10000000]##\\,##\\,##\\,##0;[>=100000]##\\,##\\,##0;##,##0'

    def jump(cell, sheet, row=1):
        cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!A{row}", display=str(cell.value))
        cell.font = link

    def header(ws, r, heads, widths=None, fills=None):
        for i, h in enumerate(heads, start=1):
            c = ws.cell(r, i, h)
            c.font, c.fill, c.border = white_b, (fills or {}).get(h, hdr_fill), box
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
            if widths:
                ws.column_dimensions[get_column_letter(i)].width = widths[i - 1]
        ws.row_dimensions[r].height = 42

    def back(ws):
        c = ws.cell(2, 1, "← Back to Summary")
        jump(c, "Summary")

    def landscape(ws):
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    companies = wb.create_sheet("Companies (all issuers)")
    tracker = wb.create_sheet("Lead Tracker")
    byplat = wb.create_sheet("Leads by Platform")
    allb = wb.create_sheet("All Bonds")
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False

    n_high = sum(1 for l in leads if l["Priority"] == "HIGH")
    n_newco = sum(1 for l in leads if l["new_co"])

    # ---------------------------------------------------------------- Lead Tracker (editable)
    ws = tracker
    ws.cell(1, 1, f"Lead Tracker – {len(leads)} open leads   (data from scan {day_txt})").font = Font(size=14, bold=True, color=NAVY)
    back(ws)
    ws.cell(2, 4, "✍ Fill in the 4 BLUE columns (Status, Owner, Next follow-up, Notes). "
                  "They are kept when the file is refreshed every morning.").font = Font(bold=True, color="2E75B6")
    ws.cell(3, 1, "Filter with the ▼ arrows: e.g. Platform = Jiraaf, or Priority = HIGH.  "
                  "Lead = a company whose bonds are not (all) on that platform.").font = muted
    heads = ["#", "Priority", "Pitch to platform", "Company (issuer)", "Lead type", "Why it's a good lead",
             "Bonds to place", "Bond IDs (ISIN)", "Best yield %", "Credit rating", "Company already on",
             "Status", "Owner", "Next follow-up", "Notes", "First seen", "Open?", "Lead key"]
    widths = [5, 9, 20, 32, 22, 18, 8, 34, 8, 18, 40, 14, 14, 12, 34, 11, 14, 4]
    H = 5
    header(ws, H, heads, widths, fills={u: edit_hdr for u in USER_COLS})
    dv = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"', allow_blank=True,
                        promptTitle="Status", prompt="Pick from the list", showDropDown=False)
    ws.add_data_validation(dv)
    rows = leads + closed
    for n, l in enumerate(rows, start=1):
        r = H + n
        vals = [n, l["Priority"], l["Platform"], l["Company"], l["Lead type"], l["Why"], l["Bonds to place"] or "",
                l["ISINs"], l["Best yield %"] if l["Best yield %"] is not None else "", l["Rating"], l["Present on"],
                l.get("Status", ""), l.get("Owner", ""), _to_date(l.get("Next follow-up")) or l.get("Next follow-up", ""),
                l.get("Notes", ""), _to_date(l.get("First seen")) or l.get("First seen", ""), l["Open?"], l["key"]]
        for i, v in enumerate(vals, start=1):
            c = ws.cell(r, i, v)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=i in (4, 8, 11, 15))
        if l["Priority"]:
            ws.cell(r, 2).fill = pr_fill[l["Priority"]]
            ws.cell(r, 2).font = Font(bold=True)
            ws.cell(r, 5).fill = newco_fill if l["new_co"] else addb_fill
        else:
            for i in range(1, 12):
                ws.cell(r, i).font = Font(color="808080")
        if l["Best yield %"] is not None:
            ws.cell(r, 9).number_format = PCT
        ws.cell(r, 14).number_format = "dd-mmm-yyyy"
        ws.cell(r, 16).number_format = "dd-mmm-yyyy"
        ws.cell(r, 18).font = Font(color="BFBFBF", size=8)
        for i in (12, 13, 14, 15):
            ws.cell(r, i).fill = edit_fill
            ws.cell(r, i).border = Border(left=Side(style="thin", color="2E75B6"), right=Side(style="thin", color="2E75B6"),
                                          top=thin, bottom=thin)
    dv.add(f"L{H + 1}:L{H + max(len(rows), 1) + 500}")       # one range (+ room for growth); a long cell list breaks Excel
    ws.auto_filter.ref = f"A{H}:{get_column_letter(len(heads))}{H + max(len(rows), 1)}"
    ws.freeze_panes = ws.cell(H + 1, 5)
    ws.print_title_rows = f"{H}:{H}"
    landscape(ws)

    # ---------------------------------------------------------------- Leads by Platform (read-only view)
    ws = byplat
    ws.cell(1, 1, f"Leads grouped by platform – what to pitch to each platform   (scan {day_txt})").font = Font(size=14, bold=True, color=NAVY)
    back(ws)
    ws.cell(3, 1, "Read-only view. Update Status / Notes in the 'Lead Tracker' sheet.  "
                  "Orange = company not on that platform yet; yellow = company there, more bonds to add.").font = muted
    gheads = ["Priority", "Company (issuer)", "Lead type", "Why", "Bonds to place", "Bond IDs (ISIN)",
              "Best yield %", "Credit rating", "Company already on", "Status"]
    gw = [9, 32, 22, 18, 8, 34, 8, 18, 40, 14]
    for i, w in enumerate(gw, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    plat_row = {}
    r = 4
    per = sorted(platforms, key=lambda p: (-sum(1 for l in leads if l["Platform"] == p and l["Priority"] == "HIGH"),
                                           -sum(1 for l in leads if l["Platform"] == p)))
    for p in per:
        pl = [l for l in leads if l["Platform"] == p]
        r += 2
        plat_row[p] = r
        c = ws.cell(r, 1, f"{p}  –  {len(pl)} leads  ({sum(1 for l in pl if l['Priority'] == 'HIGH')} HIGH, "
                          f"{sum(1 for l in pl if l['new_co'])} new companies)")
        c.font = Font(size=12, bold=True, color=NAVY)
        for i in range(1, len(gheads) + 1):
            ws.cell(r, i).fill = band
        if not pl:
            r += 1
            ws.cell(r, 2, "No gaps – has every bond it could carry ✓").font = Font(color="006100", bold=True)
            continue
        r += 1
        header(ws, r, gheads)
        for l in pl:
            r += 1
            vals = [l["Priority"], l["Company"], l["Lead type"], l["Why"], l["Bonds to place"], l["ISINs"],
                    l["Best yield %"] if l["Best yield %"] is not None else "", l["Rating"], l["Present on"],
                    l.get("Status", "")]
            for i, v in enumerate(vals, start=1):
                c = ws.cell(r, i, v)
                c.border = box
                c.alignment = Alignment(vertical="top", wrap_text=i in (2, 6, 9))
            ws.cell(r, 1).fill, ws.cell(r, 1).font = pr_fill[l["Priority"]], Font(bold=True)
            ws.cell(r, 3).fill = newco_fill if l["new_co"] else addb_fill
            if l["Best yield %"] is not None:
                ws.cell(r, 7).number_format = PCT
    ws.freeze_panes = "A4"
    landscape(ws)

    # ---------------------------------------------------------------- Companies (all issuers)
    ws = companies
    ws.cell(1, 1, f"All bond-issuing companies – {len(issuers)} companies with live bonds   (scan {day_txt})").font = Font(size=14, bold=True, color=NAVY)
    back(ws)
    ws.cell(3, 1, "Companies on the most platforms are at the top – they are the easiest to place on the platforms "
                  "they are still missing.").font = muted
    cheads = ["#", "Company (issuer)", "Company code (ISIN prefix)", "Live bonds", "Best yield %", "Credit rating",
              "On how many platforms", "Present on", "Missing on (how many)", "Missing on", "Lead priority"]
    cw = [5, 34, 12, 8, 8, 18, 10, 45, 10, 45, 10]
    H = 5
    header(ws, H, cheads, cw)
    clist = sorted(issuers.values(), key=lambda i: (-len(i["present"]), _rating_rank(i["rating"]),
                                                    -(i["best_yield"] or 0), i["name"]))
    for n, i in enumerate(clist, start=1):
        r = H + n
        code = "" if i["key"].startswith("NAME:") else i["key"]
        vals = [n, i["name"], code, len(i["bonds"]), i["best_yield"] if i["best_yield"] is not None else "",
                i["rating"], len(i["present"]), ", ".join(i["present"]), len(i["missing"]), ", ".join(i["missing"]),
                i["priority"] if i["missing"] else "—"]
        for k, v in enumerate(vals, start=1):
            c = ws.cell(r, k, v)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=k in (2, 8, 10))
        if i["best_yield"] is not None:
            ws.cell(r, 5).number_format = PCT
        if i["missing"]:
            ws.cell(r, 11).fill, ws.cell(r, 11).font = pr_fill[i["priority"]], Font(bold=True)
    ws.auto_filter.ref = f"A{H}:{get_column_letter(len(cheads))}{H + max(len(clist), 1)}"
    ws.freeze_panes = ws.cell(H + 1, 3)
    landscape(ws)

    # ---------------------------------------------------------------- All Bonds (grid)
    ws = allb
    ws.cell(1, 1, f"All live bonds – {len(bonds)} bonds, ✓ = platform sells it, ✗ = missing   (scan {day_txt})").font = Font(size=14, bold=True, color=NAVY)
    back(ws)
    ws.cell(3, 1, "n/a = that platform does not sell this kind of bond (e.g. public issues).  "
                  "Government securities are not included.").font = muted
    fixed = ["#", "Company (issuer)", "Bond ID (ISIN)", "Repays on", "Yield %", "Credit rating", "Min. investment (₹)",
             "Sold on (how many)"]
    fw = [5, 30, 16, 12, 8, 16, 12, 9]
    H = 5
    header(ws, H, fixed + list(platforms) + ["Missing on"], fw + [9] * len(platforms) + [40])
    blist = sorted(bonds, key=lambda b: (-b["# platforms"], b["Issuer"], b["ISIN"]))
    for n, b in enumerate(blist, start=1):
        r = H + n
        mat = _to_date(b["Maturity"])
        vals = [n, b["Issuer"], _bond_label(b), mat or (b["Maturity"] or ""),
                b["Best yield %"] if b["Best yield %"] is not None else "", b["Rating"],
                b["Min investment ₹"] if b["Min investment ₹"] is not None else "", b["# platforms"]]
        for k, v in enumerate(vals, start=1):
            c = ws.cell(r, k, v)
            c.border = box
        if mat:
            ws.cell(r, 4).number_format = "dd-mmm-yyyy"
        if b["Best yield %"] is not None:
            ws.cell(r, 5).number_format = PCT
        if b["Min investment ₹"] is not None:
            ws.cell(r, 7).number_format = INR
        miss = []
        for j, p in enumerate(platforms):
            c = ws.cell(r, len(fixed) + 1 + j)
            c.border, c.alignment = box, Alignment(horizontal="center")
            if p in b["carriers"]:
                c.value, c.fill = "✓", ok_fill
            elif not applies(b, p):
                c.value, c.fill = "n/a", na_fill
            else:
                c.value, c.fill = "✗", x_fill
                miss.append(p)
        ws.cell(r, len(fixed) + len(platforms) + 1, ", ".join(miss)).border = box
    ws.auto_filter.ref = f"A{H}:{get_column_letter(len(fixed) + len(platforms) + 1)}{H + max(len(blist), 1)}"
    ws.freeze_panes = ws.cell(H + 1, 4)
    landscape(ws)

    # ---------------------------------------------------------------- Summary (first sheet)
    ws = summary
    ws.column_dimensions["A"].width = 3
    for col, w in zip("BCDEFGHIJ", (28, 13, 13, 13, 13, 12, 12, 14, 16)):
        ws.column_dimensions[col].width = w
    ws.cell(2, 2, "Bond Placement Leads").font = title
    ws.cell(3, 2, f"Scan of {len(platforms)} bond platforms on {day_txt}.  Goal: find bonds that platforms are "
                  "missing and place them there.").font = muted
    tiles = [("Live bonds (total)", len(bonds)), ("Bond-issuing companies", len(issuers)),
             ("Platforms compared", len(platforms)), ("Open leads", len(leads)), ("HIGH-priority leads", n_high)]
    r = 5
    for k, (lab, val) in enumerate(tiles):
        col = 2 + k * 2 if k else 2
        col = [2, 4, 6, 8, 10][k]
        c = ws.cell(r, col, val)
        c.font = Font(size=22, bold=True, color=NAVY)
        c.alignment = Alignment(horizontal="left")
        ws.cell(r + 1, col, lab).font = Font(color="595959")
    ws.cell(r + 2, 2, f"Bonds = corporate bonds/NCDs incl. open public issues; {govt} government securities "
                      f"(G-Sec, state loans, T-bills) are not counted.  {n_newco} of the leads are companies "
                      "that a platform does not have at all.").font = muted

    r = 10
    ws.cell(r, 2, "Platform summary – bonds present vs missing").font = h2
    r += 1
    sh = ["Platform", "Bonds present", "Bonds missing (sold elsewhere)", "Companies present",
          "Companies missing", "Leads (company × platform)", "HIGH-priority leads", "Open the leads"]
    for i, h in enumerate(sh):
        c = ws.cell(r, 2 + i, h)
        c.font, c.fill, c.border = white_b, hdr_fill, box
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[r].height = 45
    prow = []
    for p in platforms:
        present_b = sum(1 for b in bonds if p in b["carriers"])
        missing_b = sum(1 for b in bonds if p not in b["carriers"] and applies(b, p))
        present_c = sum(1 for i in issuers.values() if p in i["present"])
        missing_c = sum(1 for i in issuers.values() if p in i["missing"] and p not in i["present"])
        pl = [l for l in leads if l["Platform"] == p]
        prow.append((p, present_b, missing_b, present_c, missing_c, len(pl), sum(1 for l in pl if l["Priority"] == "HIGH")))
    prow.sort(key=lambda x: -x[1])
    for vals in prow:
        r += 1
        for i, v in enumerate(vals):
            c = ws.cell(r, 2 + i, v)
            c.border = box
            if i == 1:
                c.fill = ok_fill
            if i in (2, 4):
                c.fill = x_fill
            if i == 6 and v:
                c.fill, c.font = pr_fill["HIGH"], Font(bold=True)
        c = ws.cell(r, 9, "Open →")
        jump(c, "Leads by Platform", plat_row.get(vals[0], 1))
        c.border = box
    tot = r + 1
    ws.cell(tot, 2, "Notes:").font = Font(bold=True)
    ws.cell(tot + 1, 2, "• 'Bonds missing' counts only bonds that platform could sell: public issues are only counted "
                        f"for platforms that sell public issues ({', '.join(sorted(ipo_platforms)) or 'none'}).")
    if ipo_only:
        ws.cell(tot + 2, 2, f"• {', '.join(sorted(ipo_only))}: sells only public issues, so it is compared on those only.")

    r = tot + 4
    ws.cell(r, 2, "Top companies to pitch – on the most platforms, still missing on others").font = h2
    r += 1
    th = ["Company (issuer)", "Already on", "Missing on", "Best yield %", "Credit rating", "Priority"]
    for i, h in enumerate(th):
        c = ws.cell(r, 2 + i, h)
        c.font, c.fill, c.border = white_b, hdr_fill, box
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    top = [i for i in sorted(issuers.values(), key=lambda i: (-len(i["present"]), _rating_rank(i["rating"]),
                                                              -(i["best_yield"] or 0))) if i["missing"]][:15]
    for i in top:
        r += 1
        pl_ = lambda n: f"{n} platform" + ("" if n == 1 else "s")  # noqa: E731
        vals = [i["name"], pl_(len(i["present"])), pl_(len(i["missing"])),
                i["best_yield"] if i["best_yield"] is not None else "", i["rating"], i["priority"]]
        for k, v in enumerate(vals):
            c = ws.cell(r, 2 + k, v)
            c.border = box
        if i["best_yield"] is not None:
            ws.cell(r, 5).number_format = PCT
        ws.cell(r, 7).fill, ws.cell(r, 7).font = pr_fill[i["priority"]], Font(bold=True)
    r += 1
    c = ws.cell(r, 2, "See all companies →")
    jump(c, "Companies (all issuers)")

    r += 2
    ws.cell(r, 2, "How to use this file").font = h2
    steps = [
        ("1.", "Companies (all issuers)", "– every company with live bonds, where it is listed and where it is missing."),
        ("2.", "Lead Tracker", "– your work list. One row = one company to pitch to one platform. "
                               "Fill in Status / Owner / Next follow-up / Notes (blue columns)."),
        ("3.", "Leads by Platform", "– the same leads grouped per platform, ready to send to that platform."),
        ("4.", "All Bonds", "– every bond with ✓ / ✗ for each platform."),
    ]
    for num, sheet, txt in steps:
        r += 1
        ws.cell(r, 2, f"{num} {sheet}")
        jump(ws.cell(r, 2), sheet)
        ws.cell(r, 4, txt)
    r += 2
    ws.cell(r, 2, "Priority").font = h2
    for p, why in PRIORITY_RULES.items():
        r += 1
        c = ws.cell(r, 2, p)
        c.fill, c.font = pr_fill[p], Font(bold=True)
        ws.cell(r, 3, f"means {why}. The more platforms already sell a company's bonds, the easier it is to "
                      "place them on one more." if p == "HIGH" else f"means {why}.")
    r += 1
    ws.cell(r, 2, "Lead type").font = Font(bold=True)
    c = ws.cell(r, 3, "NEW company for this platform")
    c.fill = newco_fill
    c = ws.cell(r, 6, "Company there – add missing bonds")
    c.fill = addb_fill
    r += 2
    ws.cell(r, 2, "Good to know").font = h2
    for line in ("Your Status / Owner / Follow-up / Notes are kept every morning, also in data/leads_state.json (backup).",
                 "When a gap closes (bond now listed there, or sold out) a lead you worked on stays at the bottom of "
                 "the Lead Tracker marked 'Gap closed'. Untouched leads simply disappear.",
                 "Close this file before 10:00, when the daily run refreshes it.",
                 "Not compared: " + analysis.NOT_COMPARED_TEXT):
        r += 1
        ws.cell(r, 2, "• " + line)

    wb.active = 0
    REPORTS.mkdir(exist_ok=True)
    main = REPORTS / f"{LEADS_NAME}.xlsx"
    path = writable(main)
    wb.save(path)
    if path == main:                      # main file written: extra copies are merged, remove them
        for f in REPORTS.glob(f"{LEADS_NAME}_*.xlsx"):
            try:
                f.unlink()
            except OSError:
                pass
    ARCHIVE.mkdir(exist_ok=True)
    try:
        shutil.copyfile(path, ARCHIVE / f"{LEADS_NAME}_{date}.xlsx")
    except OSError:
        pass
    return path, {"bonds": len(bonds), "issuers": len(issuers), "leads": len(leads), "high": n_high,
                  "new_company_leads": n_newco, "closed_kept": len(closed)}


def build(date=None):
    date, df = analysis.load(date)
    platforms, *_ = analysis.tables(df)
    path, stats = write(date, df, platforms)
    print(f"Lead workbook: {path}  ({stats['bonds']} bonds, {stats['issuers']} companies, "
          f"{stats['leads']} open leads, {stats['high']} HIGH)")
    return path


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass
    build(sys.argv[1] if len(sys.argv) > 1 else None)
