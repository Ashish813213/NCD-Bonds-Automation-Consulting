"""
Master bond database + daily "what's new" analysis.

  data/ncd_master.db                    the MASTER DATABASE (SQLite) – every bond, company (issuer) and ISIN
                                         ever seen on any platform, with first-seen / last-seen dates.
                                         Nothing is ever deleted: a bond that leaves a platform is marked, not removed.
  reports/NCD_Master_DB.xlsx            the same database as an Excel file (rewritten every run)
  reports/daily/NCD_Daily_<date>.xlsx   ONLY what is new today (not in the database before) + the analysis
                                         for the consultancy goal: new issuers to call, new bonds to place,
                                         companies moving to new platforms, bonds removed.

Safety rules (no false "new" alerts):
  * a company is new only if neither its ISIN company code (first 7 chars), its key, nor any of its name
    spellings is already in the database;
  * a platform that failed / returned 0 bonds today is not used to mark bonds "removed";
  * a platform that suddenly returns less than half of its usual bonds (partial scan) is not used either;
  * a bond counts as removed from a platform only after 2 scans in a row without it;
  * the first scan of a newly added platform is flagged "first scan of <platform>" so it is not mistaken
    for market news;
  * running twice on the same day gives the same answer (new = first seen today).

The first time, the database is filled from every saved daily scan in data/snapshots (from 07 Dec 2026).

    python master.py               # update from the latest snapshot and write today's daily file
    python master.py 2026-12-22    # same, for a given snapshot date
    python master.py --rebuild     # delete the database and rebuild it from all snapshots
"""
from __future__ import annotations

import datetime as dt
import json
import re
import sqlite3
import sys
from pathlib import Path

import pandas as pd

from analysis import IPO_ONLY_PLATFORMS, REFERENCE_PLATFORMS, REPORTS, SNAP, _to_date, writable
from leads import _nice_name, _rating_rank, _rating_short

BASE = Path(__file__).resolve().parent
DB_FILE = BASE / "data" / "ncd_master.db"
MASTER_XLSX = REPORTS / "NCD_Master_DB.xlsx"
DAILY_DIR = REPORTS / "daily"
ISIN_RE = re.compile(r"^IN[A-Z0-9]{10}$")
MISS_SCANS = 2             # a bond counts as removed from a platform after 2 scans in a row without it
PARTIAL_SCAN = 0.5          # a platform returning < 50% of its usual bonds is treated as a partial scan
STOP = {"limited", "ltd", "private", "pvt", "the", "co", "company", "corp", "corporation", "inc", "bonds", "bond",
        "ncd", "plc", "llp"}

SCHEMA = """
CREATE TABLE IF NOT EXISTS issuers (
    key TEXT PRIMARY KEY, name TEXT, codes TEXT, aliases TEXT, govt INTEGER,
    first_seen TEXT, first_source TEXT, last_seen TEXT);
CREATE TABLE IF NOT EXISTS bonds (
    bond_id TEXT PRIMARY KEY, isin TEXT, issuer_key TEXT, bond_name TEXT, kind TEXT, rating TEXT,
    coupon REAL, yld REAL, maturity TEXT, govt INTEGER, public_issue INTEGER,
    first_seen TEXT, first_source TEXT, last_seen TEXT, url TEXT);
CREATE TABLE IF NOT EXISTS listings (
    bond_id TEXT, platform TEXT, first_seen TEXT, last_seen TEXT, active INTEGER, gone_on TEXT, url TEXT,
    missed INTEGER DEFAULT 0, last_miss TEXT, PRIMARY KEY (bond_id, platform));
CREATE TABLE IF NOT EXISTS runs (
    date TEXT PRIMARY KEY, scanned TEXT, not_checked TEXT, partial TEXT, rows INTEGER,
    new_issuers INTEGER, new_bonds INTEGER, seeded INTEGER, ran_at TEXT);
CREATE INDEX IF NOT EXISTS ix_list_plat ON listings(platform);
CREATE INDEX IF NOT EXISTS ix_bond_issuer ON bonds(issuer_key);
"""


# --------------------------------------------------------------------------- helpers
def _norm(name):
    s = str(name or "").lower().replace("&", " and ")
    s = re.sub(r"[^a-z0-9 ]+", " ", s)
    return " ".join(t for t in s.split() if t not in STOP)


def _s(v):
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) or str(v) == "nan" else str(v).strip()


def _f(v):
    try:
        x = float(v)
        return None if pd.isna(x) else x
    except (TypeError, ValueError):
        return None


def _fit(rating):
    r = _rating_rank(rating)
    return "HIGH" if r in (3, 4) else ("MEDIUM" if r == 2 else "LOW")


def _day(d):
    x = _to_date(d)
    return x.strftime("%d %b %Y") if x else str(d)


def connect():
    DB_FILE.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(DB_FILE)
    con.row_factory = sqlite3.Row
    con.executescript(SCHEMA)
    return con


def prepare(df):
    """Snapshot rows -> clean frame with bond_id / issuer columns."""
    d = df.copy()
    for c in ("isin", "type", "rating", "maturity", "url", "instrument", "issuer", "issuer_name", "issuer_key"):
        if c not in d:
            d[c] = ""
        d[c] = d[c].fillna("").astype(str)
    for c in ("yield_pct", "coupon_pct"):
        if c not in d:
            d[c] = None
    d["isin"] = d["isin"].str.strip().str.upper()
    d = d[d["issuer"].str.strip() != ""].copy()
    d["valid"] = d["isin"].str.match(ISIN_RE)
    d["is_ipo"] = ~d["valid"] & d["type"].str.contains("Public Issue", case=False)
    d = d[d["valid"] | d["is_ipo"]].copy()             # rows with neither ISIN nor public issue are not bonds
    d.loc[d["issuer_name"] == "", "issuer_name"] = d["issuer"]
    miss = d["issuer_key"] == ""
    d.loc[miss, "issuer_key"] = d.loc[miss].apply(
        lambda r: r["isin"][:7] if r["valid"] else "NAME:" + _norm(r["issuer"]), axis=1)
    d["bond_id"] = d.apply(lambda r: r["isin"] if r["valid"] else "IPO:" + r["issuer_key"], axis=1)
    d["govt"] = d["valid"] & ~d["isin"].str.startswith("INE")
    d["ref"] = d["platform"].isin(REFERENCE_PLATFORMS)
    return d


# --------------------------------------------------------------------------- database update
def update(con, date, df, scanned=None, seeded=False):
    """Add one day's scan to the database. `scanned` = platforms whose scan worked today
    (None = every platform that has rows). Returns a dict with notes about the day."""
    d = prepare(df)
    counts = d.groupby("platform")["bond_id"].nunique().to_dict()
    if scanned is None:
        scanned = set(counts)
    scanned = {p for p in scanned if counts.get(p, 0) > 0}       # "OK" with 0 bonds is not a real scan
    cur = con.cursor()

    # usual size of each platform -> detect partial scans before touching anything
    prev = {r["platform"]: r["n"] for r in cur.execute(
        "SELECT platform, COUNT(*) n FROM listings WHERE active=1 AND last_seen < ? GROUP BY platform", (date,))}
    partial = {p for p in scanned if prev.get(p, 0) >= 10 and counts.get(p, 0) < PARTIAL_SCAN * prev[p]}

    # ---- issuers: map today's issuer groups onto database issuers
    code_ix, alias_ix, known = {}, {}, {}
    for r in cur.execute("SELECT key, codes, aliases, first_seen FROM issuers ORDER BY first_seen, key"):
        known[r["key"]] = r
        for c in filter(None, (r["codes"] or "").split(",")):
            code_ix.setdefault(c, r["key"])
        for a in json.loads(r["aliases"] or "[]"):
            alias_ix.setdefault(a, r["key"])

    # selling platforms first, so a company's name/first source comes from a platform rather than exchange data
    d = d.sort_values(["ref", "platform"])
    keymap = {}
    for k, g in d.groupby("issuer_key", sort=False):
        codes = sorted({i[:7] for i in g.loc[g["valid"], "isin"]})
        aliases = sorted({a for a in (_norm(x) for x in set(g["issuer"]) | set(g["issuer_name"])) if a})
        mk = (k if k in known else next((code_ix[c] for c in codes if c in code_ix), None)
              or next((alias_ix[a] for a in aliases if a in alias_ix), None))
        sell = g[~g["ref"]]
        name = (sell if len(sell) else g)["issuer_name"].iloc[0]
        if mk is None:                                    # genuinely new company
            mk = k
            src = (sell if len(sell) else g)["platform"].iloc[0]
            cur.execute("INSERT INTO issuers VALUES (?,?,?,?,?,?,?,?)",
                        (mk, name, ",".join(codes), json.dumps(aliases), int(g["govt"].all()), date, src, date))
            known[mk] = {"key": mk, "codes": ",".join(codes), "aliases": json.dumps(aliases), "first_seen": date}
        else:
            row = cur.execute("SELECT name, codes, aliases, first_seen FROM issuers WHERE key=?", (mk,)).fetchone()
            c2 = sorted(set(filter(None, (row["codes"] or "").split(","))) | set(codes))
            a2 = sorted(set(json.loads(row["aliases"] or "[]")) | set(aliases))
            nm = row["name"] if (row["name"] and not (row["name"].isupper() and len(sell))) else name
            cur.execute("UPDATE issuers SET name=?, codes=?, aliases=?, last_seen=MAX(last_seen, ?) WHERE key=?",
                        (nm, ",".join(c2), json.dumps(a2), date, mk))
        for c in codes:
            code_ix.setdefault(c, mk)
        for a in aliases:
            alias_ix.setdefault(a, mk)
        keymap[k] = mk
    d["mkey"] = d["issuer_key"].map(keymap)
    d["bond_id"] = d.apply(lambda r: r["bond_id"] if r["valid"] else "IPO:" + r["mkey"], axis=1)

    # ---- bonds and listings
    have = {r[0] for r in cur.execute("SELECT bond_id FROM bonds")}
    for bid, g in d.groupby("bond_id", sort=False):
        first = lambda col: next((_s(v) for v in g[col] if _s(v)), "")  # noqa: E731
        ys, cs = g["yield_pct"].map(_f).dropna(), g["coupon_pct"].map(_f).dropna()
        ratings = sorted({_s(x) for x in g["rating"] if _s(x)}, key=_rating_rank)
        vals = dict(isin=g["isin"].iloc[0] if g["valid"].iloc[0] else "", issuer_key=g["mkey"].iloc[0],
                    bond_name=first("instrument"), kind=first("type"), rating=ratings[0] if ratings else "",
                    coupon=float(cs.max()) if len(cs) else None, yld=float(ys.max()) if len(ys) else None,
                    maturity=first("maturity"), govt=int(g["govt"].iloc[0]), public_issue=int(g["is_ipo"].iloc[0]),
                    url=next((u for u in g["url"] if str(u).startswith("http")), ""))
        if bid not in have:
            cur.execute("INSERT INTO bonds VALUES (:bid,:isin,:issuer_key,:bond_name,:kind,:rating,:coupon,:yld,"
                        ":maturity,:govt,:public_issue,:date,:src,:date,:url)",
                        dict(vals, bid=bid, date=date, src=g["platform"].iloc[0]))
            have.add(bid)
        else:   # keep the latest details, but never blank out something we knew
            cur.execute("""UPDATE bonds SET issuer_key=:issuer_key,
                   bond_name=COALESCE(NULLIF(:bond_name,''), bond_name), kind=COALESCE(NULLIF(:kind,''), kind),
                   rating=COALESCE(NULLIF(:rating,''), rating), coupon=COALESCE(:coupon, coupon),
                   yld=COALESCE(:yld, yld), maturity=COALESCE(NULLIF(:maturity,''), maturity),
                   url=COALESCE(NULLIF(:url,''), url), last_seen=MAX(last_seen, :date) WHERE bond_id=:bid""",
                        dict(vals, bid=bid, date=date))
        for p, gp in g.groupby("platform"):
            url = next((u for u in gp["url"] if str(u).startswith("http")), "")
            cur.execute("""INSERT INTO listings VALUES (?,?,?,?,1,NULL,?,0,NULL)
                   ON CONFLICT(bond_id, platform) DO UPDATE SET last_seen=MAX(last_seen, excluded.last_seen),
                   active=1, gone_on=NULL, missed=0, last_miss=NULL, url=COALESCE(NULLIF(excluded.url,''), url)""",
                        (bid, p, date, date, url))

    # ---- removed: only on platforms scanned fully today, and only after MISS_SCANS scans in a row without
    #      the bond (some shelves, e.g. SMEST, swing by 30-50 bonds from one day to the next)
    for p in scanned - partial:
        cur.execute("""UPDATE listings SET missed=missed+1, last_miss=? WHERE platform=? AND active=1
                       AND last_seen < ? AND (last_miss IS NULL OR last_miss <> ?)""", (date, p, date, date))
        cur.execute("UPDATE listings SET active=0, gone_on=? WHERE platform=? AND active=1 AND missed >= ?",
                    (date, p, MISS_SCANS))

    n_new_i = cur.execute("SELECT COUNT(*) FROM issuers WHERE first_seen=? AND govt=0", (date,)).fetchone()[0]
    n_new_b = cur.execute("SELECT COUNT(*) FROM bonds WHERE first_seen=?", (date,)).fetchone()[0]
    not_checked = sorted(p for p in prev if p not in scanned)
    cur.execute("INSERT OR REPLACE INTO runs VALUES (?,?,?,?,?,?,?,?,?)",
                (date, ", ".join(sorted(scanned)), ", ".join(not_checked), ", ".join(sorted(partial)), len(d),
                 n_new_i, n_new_b, int(seeded), dt.datetime.now().isoformat(timespec="seconds")))
    con.commit()
    return {"scanned": scanned, "partial": partial, "not_checked": not_checked}


def seed(con, upto=None):
    """Fill an empty database from every saved daily scan (oldest first)."""
    done = {r[0] for r in con.execute("SELECT date FROM runs")}
    files = [f for f in sorted(SNAP.glob("*.csv")) if f.stem not in done and (upto is None or f.stem < upto)]
    for f in files:
        update(con, f.stem, pd.read_csv(f, dtype={"isin": str}), None, seeded=True)
        print(f"  master DB: added saved scan {f.stem}")


# --------------------------------------------------------------------------- what is new today
def today_view(con, date):
    q = lambda sql, *a: [dict(r) for r in con.execute(sql, a)]  # noqa: E731
    sell_today = {r["platform"] for r in q("SELECT DISTINCT platform FROM listings WHERE last_seen=?", date)
                  if r["platform"] not in REFERENCE_PLATFORMS}
    compare = sorted(sell_today)
    earlier = q("SELECT COUNT(*) n FROM runs WHERE date < ?", date)[0]["n"]
    first_scan = {r["platform"] for r in q("SELECT platform, MIN(first_seen) f FROM listings GROUP BY platform")
                  if r["f"] == date and earlier}

    names = {r["key"]: r["name"] for r in q("SELECT key, name FROM issuers")}
    live = {}           # issuer -> {platform: n bonds live today}
    for r in q("""SELECT b.issuer_key k, l.platform p, COUNT(*) n FROM listings l JOIN bonds b USING(bond_id)
                  WHERE l.last_seen=? GROUP BY 1,2""", date):
        live.setdefault(r["k"], {})[r["p"]] = r["n"]

    def on(k):
        return sorted(p for p in live.get(k, {}) if p not in REFERENCE_PLATFORMS)

    def missing(k, ipo_only=False):
        here = set(on(k))
        return [p for p in compare if p not in here and (ipo_only or p not in IPO_ONLY_PLATFORMS)]

    bonds = {r["bond_id"]: r for r in q("SELECT * FROM bonds")}
    lst = {}
    for r in q("SELECT bond_id, platform, first_seen FROM listings WHERE last_seen=?", date):
        lst.setdefault(r["bond_id"], []).append(r)

    # ---- new companies
    new_iss = []
    for r in q("SELECT * FROM issuers WHERE first_seen=? AND govt=0", date):
        k = r["key"]
        bs = [b for b in bonds.values() if b["issuer_key"] == k]
        ratings = sorted({_rating_short(b["rating"]) for b in bs if b["rating"]}, key=_rating_rank)
        ys = [b["yld"] for b in bs if b["yld"] is not None]
        plats = on(k)
        exch_only = not plats
        base = bool(plats) and set(plats) <= first_scan
        miss = missing(k, all(b["public_issue"] for b in bs))
        if exch_only:
            pitch = "Has listed bonds but NO platform sells them – pitch as a new client to every platform"
        else:
            pitch = (f"New on {', '.join(plats)} – pitch its bonds to the {len(miss)} other platform"
                     f"{'s' if len(miss) != 1 else ''}")
        new_iss.append({
            "Fit": _fit(ratings[0] if ratings else ""), "Company": _nice_name(r["name"]),
            "Code": "" if k.startswith("NAME:") else (r["codes"] or k).split(",")[0],
            "Rating": ratings[0] if ratings else "", "Best yield %": max(ys) if ys else None,
            "Bonds": len(bs), "Appeared on": ", ".join(plats) if plats else "Exchange only (EZBond)",
            "# platforms": len(plats), "Missing on (#)": 0 if exch_only else len(miss),
            "Missing on": "all platforms" if exch_only else ", ".join(miss),
            "What to do": pitch, "Why new": f"first scan of {', '.join(plats)}" if base else "never seen before",
            "ISINs": ", ".join(sorted(b["isin"] or "Public issue" for b in bs)),
            "Link": next((b["url"] for b in bs if b["url"]), ""), "_exch": exch_only, "_base": base, "_key": k})
    order = {"HIGH": 0, "MEDIUM": 1, "LOW": 2}
    new_iss.sort(key=lambda x: (x["_exch"], x["_base"], order[x["Fit"]], -x["# platforms"], _rating_rank(x["Rating"]),
                                -(x["Best yield %"] or 0), x["Company"]))
    new_keys = {x["_key"] for x in new_iss}

    # ---- new bonds
    new_b = []
    for b in bonds.values():
        if b["first_seen"] != date:
            continue
        plats = sorted(x["platform"] for x in lst.get(b["bond_id"], []) if x["platform"] not in REFERENCE_PLATFORMS)
        here = set(plats)
        miss = [p for p in compare if p not in here and (b["public_issue"] or p not in IPO_ONLY_PLATFORMS)]
        new_b.append({
            "Type": "Government" if b["govt"] else ("Public issue (NCD IPO)" if b["public_issue"] else "Corporate"),
            "Company": _nice_name(names.get(b["issuer_key"], "")),
            "New company?": "YES – new company" if b["issuer_key"] in new_keys else "No – already in database",
            "ISIN": b["isin"] or "(public issue – no ISIN yet)", "Bond": b["bond_name"],
            "Rating": _rating_short(b["rating"]), "Coupon %": b["coupon"], "Yield %": b["yld"],
            "Maturity": _to_date(b["maturity"]) or b["maturity"],
            "On platforms": ", ".join(plats) if plats else "Exchange only (EZBond)", "# platforms": len(plats),
            "Missing on (#)": len(miss) if plats else len([p for p in compare if p not in IPO_ONLY_PLATFORMS]),
            "Missing on": ", ".join(miss) if plats else "all platforms",
            "Why new": f"first scan of {', '.join(plats)}" if plats and here <= first_scan else "never seen before",
            "Link": b["url"] or "", "_govt": b["govt"], "_exch": not plats})
    new_b.sort(key=lambda x: (x["_govt"], x["New company?"] != "YES – new company", x["_exch"], -x["# platforms"],
                              _rating_rank(x["Rating"]), x["Company"]))

    # ---- platform moves (selling platforms only; bonds/companies already in the database)
    moved, removed = [], []
    pairs_new = {}
    for r in q("""SELECT b.issuer_key k, l.platform p, l.bond_id, b.isin FROM listings l JOIN bonds b USING(bond_id)
                  WHERE l.first_seen=? AND b.first_seen<? AND b.govt=0""", date, date):
        if r["p"] in REFERENCE_PLATFORMS or r["p"] in first_scan or r["k"] in new_keys:
            continue
        pairs_new.setdefault((r["k"], r["p"]), []).append(r["isin"] or "Public issue")
    before = {(r["k"], r["p"]) for r in q("""SELECT DISTINCT b.issuer_key k, l.platform p FROM listings l
                  JOIN bonds b USING(bond_id) WHERE l.first_seen < ?""", date)}
    for (k, p), isins in pairs_new.items():
        newco = (k, p) not in before
        moved.append({"Company": _nice_name(names.get(k, "")), "Platform": p,
                      "What happened": "Company NEW on this platform" if newco else "Extra bond added on this platform",
                      "Bonds": ", ".join(sorted(isins)), "Now on (#)": len(on(k)), "Now on": ", ".join(on(k)),
                      "Still missing on": ", ".join(missing(k)), "Still missing (#)": len(missing(k)),
                      "What to do": ("Warm lead – the company is actively raising; pitch the platforms it is still missing"
                                     if newco else "Check whether the other platforms have this bond"),
                      "_newco": newco})
    moved.sort(key=lambda x: (not x["_newco"], -x["Now on (#)"], x["Company"]))
    gone = {}
    for r in q("""SELECT b.issuer_key k, l.platform p, b.isin FROM listings l JOIN bonds b USING(bond_id)
                  WHERE l.gone_on=? AND b.govt=0 AND l.platform NOT IN (%s)""" % ",".join("?" * len(REFERENCE_PLATFORMS)),
               date, *REFERENCE_PLATFORMS):
        gone.setdefault((r["k"], r["p"]), []).append(r["isin"] or "Public issue")
    for (k, p), isins in gone.items():
        left = p not in live.get(k, {})
        removed.append({"Company": _nice_name(names.get(k, "")), "Platform": p,
                        "What happened": "Company GONE from this platform" if left else "Bond removed (company still there)",
                        "Bonds": ", ".join(sorted(isins)), "Still on (#)": len(on(k)), "Still on": ", ".join(on(k)),
                        "What to do": ("Sold out or delisted – the platform may want a replacement deal from this company"
                                       if left else "Probably sold out / matured – usually no action"),
                        "_left": left})
    removed.sort(key=lambda x: (not x["_left"], x["Platform"], x["Company"]))

    run = q("SELECT * FROM runs WHERE date=?", date)
    tot = q("""SELECT (SELECT COUNT(*) FROM bonds) b, (SELECT COUNT(*) FROM issuers WHERE govt=0) i,
                      (SELECT MIN(date) FROM runs) f""")[0]
    return {"new_iss": new_iss, "new_b": new_b, "moved": moved, "removed": removed, "compare": compare,
            "first_scan": sorted(first_scan), "run": run[0] if run else {}, "tot": tot}


# --------------------------------------------------------------------------- Excel helpers
def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    F = lambda c: PatternFill("solid", fgColor=c)  # noqa: E731
    thin = Side(style="thin", color="D9D9D9")
    return {"F": F, "box": Border(left=thin, right=thin, top=thin, bottom=thin), "A": Alignment, "Font": Font,
            "navy": "1F3864", "fit": {"HIGH": F("F8CBAD"), "MEDIUM": F("FFE699"), "LOW": F("EDEDED")}}


def _table(ws, r0, rows, cols, widths=None, st=None, fmt=None, wrap=(), fills=None, link_col=None, filt=True):
    """Write a header + rows starting at row r0. Returns the next free row."""
    from openpyxl.utils import get_column_letter
    st = st or _styles()
    A, Font, box = st["A"], st["Font"], st["box"]
    for i, h in enumerate(cols, 1):
        c = ws.cell(r0, i, h)
        c.font, c.fill, c.border = Font(bold=True, color="FFFFFF"), st["F"](st["navy"]), box
        c.alignment = A(wrap_text=True, vertical="center", horizontal="center")
        if widths and i <= len(widths):
            ws.column_dimensions[get_column_letter(i)].width = widths[i - 1]
    ws.row_dimensions[r0].height = 32
    for n, row in enumerate(rows, 1):
        r = r0 + n
        for i, h in enumerate(cols, 1):
            v = row.get(h)
            if isinstance(v, str) and v.startswith("="):
                v = "'" + v
            c = ws.cell(r, i, "" if v is None else v)
            c.border = box
            c.alignment = A(vertical="top", wrap_text=h in wrap)
            if fmt and h in fmt and v not in (None, ""):
                c.number_format = fmt[h]
            if fills and h in fills:
                f = fills[h](v, row)
                if f is not None:
                    c.fill = f
            if h == link_col and isinstance(v, str) and v.startswith("http"):
                c.hyperlink, c.value = v, "Open"
                c.font = Font(color="0563C1", underline="single")
    if filt and rows:
        ws.auto_filter.ref = f"A{r0}:{get_column_letter(len(cols))}{r0 + len(rows)}"
    return r0 + len(rows) + 1


def _save(wb, path):
    target = writable(path)
    wb.save(target)
    if target == path:      # main file saved -> drop leftover "_HHMMSS" copies made while it was open
        for old in path.parent.glob(f"{path.stem}_[0-9][0-9][0-9][0-9][0-9][0-9]{path.suffix}"):
            try:
                old.unlink()
            except OSError:
                pass
    return target


PCT, DATE = '0.00"%"', "dd-mmm-yyyy"


# --------------------------------------------------------------------------- daily workbook
PW_ALERT = ("NEW platform registered", "Now ENABLED – can start selling bonds")


def write_daily(con, date, status_df=None, pw=None):
    from openpyxl import Workbook
    from openpyxl.worksheet.hyperlink import Hyperlink
    v = today_view(con, date)
    st = _styles()
    A, Font, F = st["A"], st["Font"], st["F"]
    navy = st["navy"]
    run = v["run"]
    corp_b = [b for b in v["new_b"] if not b["_govt"]]
    govt_b = [b for b in v["new_b"] if b["_govt"]]
    iss_plat = [x for x in v["new_iss"] if not x["_exch"] and not x["_base"]]
    iss_base = [x for x in v["new_iss"] if x["_base"]]
    iss_exch = [x for x in v["new_iss"] if x["_exch"]]
    co_moves = [m for m in v["moved"] if m["_newco"]]
    co_gone = [m for m in v["removed"] if m["_left"]]
    pw = pw or {}
    pw_today = pw.get("events_today", [])
    pw_new = [e for e in pw_today if e["type"] in PW_ALERT]
    for e in pw_today:
        e["Change"], e["Platform (company)"], e["Website"], e["Detail"] = e["type"], e["name"], e["website"], e["detail"]
        e["In our daily scan?"] = e.get("coverage", "")
        e["What to do"] = ("A new place to sell bonds – ask Claude to check it and add it to the daily scan"
                           if e["type"] in PW_ALERT and e.get("coverage") != "Scanned daily" else "For information")

    wb = Workbook()
    ws = wb.active
    ws.title = "Today's Analysis"
    s_iss, s_b, s_mv, s_pf, s_sc = (wb.create_sheet(n) for n in ("New Issuers", "New Bonds", "Platform Moves",
                                                                  "Bond Platforms", "Scan Status"))
    for w in wb.worksheets:
        w.sheet_view.showGridLines = False

    def jump(cell, sheet):
        cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!A1", display=str(cell.value))
        cell.font = Font(color="0563C1", underline="single", bold=True)

    fitfill = {"Fit": lambda val, row: st["fit"].get(val)}
    pct = {"Best yield %": PCT, "Yield %": PCT, "Coupon %": PCT, "Maturity": DATE}

    # ---------------- Today's Analysis
    ws.column_dimensions["A"].width = 4
    ws["B1"] = f"NCD daily analysis – {_day(date)}"
    ws["B1"].font = Font(size=18, bold=True, color=navy)
    tot = v["tot"]
    ws["B2"] = (f"Compared with the master database: {tot['b']:,} bonds from {tot['i']:,} companies collected since "
                f"{_day(tot['f'])}.  Only things NOT in the database before today are counted as new.")
    ws["B2"].font = Font(italic=True, color="595959")
    scanned = [p for p in (run.get("scanned") or "").split(", ") if p]
    sell_ok = [p for p in scanned if p not in REFERENCE_PLATFORMS]
    probs = []
    if status_df is not None:
        for _, r in status_df.iterrows():
            if (r["platform"] not in scanned and r["status"] != "NO PUBLIC LISTING"
                    and r["platform"] not in REFERENCE_PLATFORMS):
                probs.append(f"{r['platform']} ({'0 bonds' if r['status'] == 'OK' else r['status'].lower()})")
    else:
        probs = [p for p in (run.get("not_checked") or "").split(", ") if p and p not in REFERENCE_PLATFORMS]
    part = [p for p in (run.get("partial") or "").split(", ") if p]
    ez = any(p in REFERENCE_PLATFORMS for p in scanned)
    health = (f"Scan: {len(sell_ok)} platforms read OK"
              + (f".  NOT checked today: {', '.join(probs)} – new bonds there will show up the day they are read again"
                 if probs else ".  All platforms read OK")
              + (f".  Partial scan (removals ignored): {', '.join(part)}" if part else "")
              + ("" if ez else ".  Exchange data (EZBond) not read today – 'new on exchange' cannot be checked") + ".")
    ws["B3"] = health
    ws["B3"].font = Font(bold=True, color="C00000" if (probs or not ez) else "375623")
    ws["B3"].alignment = A(wrap_text=True, vertical="top")
    ws.merge_cells("B3:M3")
    ws.row_dimensions[3].height = 34
    if pw.get("ok"):
        asof = (pw.get("as_of") or {}).get("NSE", "")
        nc = len(pw.get("not_covered", []))
        ws["B4"] = (f"Bond platforms (SEBI's official NSE + BSE lists{', NSE list dated ' + asof if asof else ''}): "
                    + (f"{len(pw_today)} change(s) today – see section 6." if pw_today else "no change today.")
                    + (f"  {nc} registered platforms are not in the daily scan yet – see 'Bond Platforms'." if nc else ""))
        ws["B4"].font = Font(bold=bool(pw_new), color="7030A0")
    else:
        ws["B4"] = "Bond platforms: SEBI's official lists could not be downloaded today – checked again tomorrow."
        ws["B4"].font = Font(italic=True, color="808080")

    tiles = [("NEW ISSUERS", len(iss_plat), "on the platforms – call them", "New Issuers", "C00000"),
             ("NEW BONDS", len(corp_b), "corporate bonds new to the database", "New Bonds", "C55A11"),
             ("NEW PLATFORM", len(co_moves), "companies that joined another platform", "Platform Moves", "2E75B6"),
             ("LEFT A PLATFORM", len(co_gone), "companies gone from a platform", "Platform Moves", "7F7F7F"),
             ("NEW ON EXCHANGE", len(iss_exch), "companies with listed bonds, no platform", "New Issuers", "548235"),
             ("NEW BOND PLATFORM", len(pw_new), "registered / enabled with SEBI today", "Bond Platforms", "7030A0")]
    col = 2
    for label, n, sub, sheet, colr in tiles:
        for rr, (val, fnt) in enumerate([(label, Font(bold=True, color="FFFFFF", size=10)),
                                         (n, Font(bold=True, color="FFFFFF", size=24)),
                                         (sub, Font(color="FFFFFF", size=9))], start=5):
            ws.merge_cells(start_row=rr, start_column=col, end_row=rr, end_column=col + 1)
            c = ws.cell(rr, col, val)
            c.font, c.fill = fnt, F(colr)
            c.alignment = A(horizontal="center", vertical="center", wrap_text=True)
            ws.cell(rr, col + 1).fill = F(colr)
        lk = ws.cell(8, col, f"see '{sheet}' →")
        jump(lk, sheet)
        col += 2
    ws.row_dimensions[6].height = 36
    ws.row_dimensions[7].height = 26

    r = 10
    ws.cell(r, 2, "What to do today").font = Font(size=14, bold=True, color=navy)
    todo = []
    if pw_new:
        todo.append(f"NEW BOND PLATFORM{'S' if len(pw_new) != 1 else ''}: "
                    + "; ".join(f"{e['name']} ({e['website'] or 'no website given'}) – {e['type'].lower()}" for e in pw_new)
                    + ".  A new place to place bonds – ask Claude to add it to the daily scan (section 6).")
    hi = sum(1 for x in iss_plat if x["Fit"] == "HIGH")
    if iss_plat:
        todo.append(f"Call the {len(iss_plat)} NEW issuer{'s' if len(iss_plat) != 1 else ''} "
                    f"({hi} HIGH fit) – they just appeared on a platform and are missing on the others (section 1).")
    if corp_b:
        nb = sum(1 for b in corp_b if b["New company?"].startswith("No") and not b["_exch"])
        if nb:
            todo.append(f"Pitch the {nb} new bond{'s' if nb != 1 else ''} of companies you already know to the "
                        f"platforms that don't have them yet (section 2).")
    if co_moves:
        todo.append(f"Follow up with the {len(co_moves)} compan{'ies' if len(co_moves) != 1 else 'y'} that joined a new "
                    f"platform today – they are actively raising money (section 3).")
    if iss_exch:
        todo.append(f"{len(iss_exch)} compan{'ies' if len(iss_exch) != 1 else 'y'} appeared on the exchange with no "
                    f"platform selling them – brand-new clients for every platform (section 4).")
    if co_gone:
        todo.append(f"{len(co_gone)} compan{'ies' if len(co_gone) != 1 else 'y'} left a platform – the bond probably "
                    f"sold out; ask the company if a new issue is coming (section 5).")
    if iss_base:
        todo.append(f"{len(iss_base)} compan{'ies' if len(iss_base) != 1 else 'y'} came from the first scan of "
                    f"{', '.join(v['first_scan'])} (a newly added platform) – worth a look, not market news.")
    if not todo:
        todo.append("Nothing new today ✓ – no new issuer or bond on any platform that was read. "
                    "Keep working the Lead Tracker in NCD_Leads.xlsx.")
    for t in todo:
        r += 1
        ws.cell(r, 2, f"•  {t}").alignment = A(wrap_text=False)
    r += 2

    def section(r, title, rows, cols, widths=None, note=None, cap=25, sheet=None, wrap=()):
        ws.cell(r, 2, title).font = Font(size=13, bold=True, color=navy)
        if note:
            ws.cell(r + 1, 2, note).font = Font(italic=True, color="595959")
        r += 2
        if not rows:
            ws.cell(r, 2, "— none today —").font = Font(color="808080")
            return r + 2
        shown = rows[:cap]
        # write the table shifted one column to the right (column A is a margin)
        from openpyxl.utils import get_column_letter
        for i, h in enumerate(cols, 2):
            c = ws.cell(r, i, h)
            c.font, c.fill, c.border = Font(bold=True, color="FFFFFF"), F(navy), st["box"]
            c.alignment = A(wrap_text=True, vertical="center", horizontal="center")
        ws.row_dimensions[r].height = 30
        for n, row in enumerate(shown, 1):
            for i, h in enumerate(cols, 2):
                val = row.get(h)
                c = ws.cell(r + n, i, "" if val is None else val)
                c.border = st["box"]
                c.alignment = A(vertical="top", wrap_text=isinstance(val, str))
                if h in pct and val not in (None, ""):
                    c.number_format = pct[h]
                if h == "Fit" and val in st["fit"]:
                    c.fill = st["fit"][val]
                if h == "Link" and isinstance(val, str) and val.startswith("http"):
                    c.hyperlink, c.value = val, "Open"
                    c.font = Font(color="0563C1", underline="single")
        r += len(shown) + 1
        if len(rows) > cap and sheet:
            jump(ws.cell(r, 2, f"+ {len(rows) - cap} more – see '{sheet}' →"), sheet)
            r += 1
        return r + 1

    r = section(r, "1.  NEW ISSUERS on the platforms – call these companies first",
                iss_plat, ["Company", "Fit", "Rating", "Best yield %", "Appeared on", "Missing on (#)", "What to do", "Link"],
                note="Fit: HIGH = rated A/BBB (what platforms sell most) · MEDIUM = AA · LOW = AAA, below BBB or unrated.",
                sheet="New Issuers", wrap=("Company", "What to do"))
    r = section(r, "2.  NEW BONDS from companies already in the database – place them on the missing platforms",
                [b for b in corp_b if b["New company?"].startswith("No") and not b["_exch"]],
                ["Company", "ISIN", "Rating", "Yield %", "On platforms", "Missing on (#)", "Missing on", "Link"],
                sheet="New Bonds", wrap=("Company", "On platforms"))
    r = section(r, "3.  Companies that joined ANOTHER platform today – warm leads",
                co_moves, ["Company", "Platform", "Now on (#)", "Bonds", "Now on", "Still missing (#)", "What to do"],
                sheet="Platform Moves", wrap=("Company", "Still missing on", "What to do"))
    r = section(r, "4.  NEW ON THE EXCHANGE – listed bonds that NO platform sells (untapped)",
                iss_exch, ["Company", "Fit", "Rating", "Best yield %", "Appeared on", "Bonds", "What to do", "Link"],
                sheet="New Issuers", wrap=("Company", "What to do"))
    r = section(r, "5.  Companies that LEFT a platform today",
                co_gone, ["Company", "Platform", "Still on (#)", "Bonds", "Still on", "What happened", "What to do"],
                sheet="Platform Moves", wrap=("Company", "Bonds", "What to do"))
    if pw_today:
        r = section(r, "6.  BOND PLATFORMS – changes in SEBI's official list today",
                    pw_today, ["Platform (company)", "Change", "Website", "In our daily scan?", "Detail", "What to do"],
                    sheet="Bond Platforms")
    if iss_base:
        r = section(r, f"7.  From the first scan of {', '.join(v['first_scan'])} (newly added platform)",
                    iss_base, ["Company", "Fit", "Rating", "Best yield %", "Appeared on", "Missing on (#)", "What to do", "Link"],
                    sheet="New Issuers", wrap=("Company",))
    if govt_b:
        ws.cell(r, 2, f"Also new: {len(govt_b)} government securities (G-Sec / SDL) – not NCDs, listed in 'New Bonds' "
                      f"only.").font = Font(italic=True, color="595959")
    for c, w in zip("BCDEFGHI", (36, 14, 10, 11, 28, 12, 50, 8)):
        ws.column_dimensions[c].width = w
    ws.freeze_panes = "A5"

    # ---------------- New Issuers
    w = s_iss
    w["A1"] = f"New issuers – {len(v['new_iss'])} companies not in the database before {_day(date)}"
    w["A1"].font = Font(size=14, bold=True, color=navy)
    w["A2"] = "Sorted: platform companies first, then by Fit (HIGH first). Filter with the ▼ arrows."
    w["A2"].font = Font(italic=True, color="595959")
    cols = ["Fit", "Company", "Code", "Rating", "Best yield %", "Bonds", "Appeared on", "# platforms",
            "Missing on (#)", "Missing on", "What to do", "Why new", "ISINs", "Link"]
    if v["new_iss"]:
        _table(w, 4, v["new_iss"], cols, [8, 34, 10, 9, 9, 7, 26, 8, 8, 40, 44, 18, 40, 7], st, pct,
               wrap=("Company", "Missing on", "What to do", "ISINs"), fills=fitfill, link_col="Link")
        w.freeze_panes = "C5"
    else:
        w["A4"] = "No new issuers today."

    # ---------------- New Bonds
    w = s_b
    w["A1"] = (f"New bonds – {len(v['new_b'])} bonds not in the database before {_day(date)}"
               f"  ({len(corp_b)} corporate, {len(govt_b)} government)")
    w["A1"].font = Font(size=14, bold=True, color=navy)
    cols = ["Type", "Company", "New company?", "ISIN", "Bond", "Rating", "Coupon %", "Yield %", "Maturity",
            "On platforms", "# platforms", "Missing on (#)", "Missing on", "Why new", "Link"]
    if v["new_b"]:
        _table(w, 3, v["new_b"], cols, [13, 34, 20, 15, 24, 8, 8, 8, 12, 30, 8, 8, 40, 18, 7], st, pct,
               wrap=("Company", "On platforms", "Missing on"), link_col="Link",
               fills={"New company?": lambda val, row: F("FCE4D6") if str(val).startswith("YES") else None})
        w.freeze_panes = "C4"
    else:
        w["A3"] = "No new bonds today."

    # ---------------- Platform Moves
    w = s_mv
    w["A1"] = f"Platform moves – {_day(date)}  (companies already in the database)"
    w["A1"].font = Font(size=14, bold=True, color=navy)
    w["A3"] = f"Added to a platform ({len(v['moved'])})"
    w["A3"].font = Font(size=12, bold=True, color=navy)
    r = 4
    if v["moved"]:
        r = _table(w, r, v["moved"], ["Company", "Platform", "What happened", "Bonds", "Now on (#)", "Now on",
                                      "Still missing on", "What to do"],
                   [34, 20, 28, 34, 9, 40, 40, 50], st, wrap=("Company", "Bonds", "Now on", "Still missing on", "What to do"),
                   fills={"What happened": lambda val, row: F("DDEBF7") if row["_newco"] else None}, filt=False)
    else:
        w.cell(r, 1, "— none —")
        r += 1
    r += 2
    w.cell(r, 1, f"Removed from a platform ({len(v['removed'])})").font = Font(size=12, bold=True, color=navy)
    r += 1
    if v["removed"]:
        _table(w, r, v["removed"], ["Company", "Platform", "What happened", "Bonds", "Still on (#)", "Still on", "What to do"],
               None, st, wrap=("Company", "Bonds", "Still on", "What to do"), filt=False,
               fills={"What happened": lambda val, row: F("EDEDED") if row["_left"] else None})
    else:
        w.cell(r, 1, "— none —")

    # ---------------- Bond Platforms
    w = s_pf
    w["A1"] = f"Bond platforms registered with SEBI (NSE + BSE lists) – {_day(date)}"
    w["A1"].font = Font(size=14, bold=True, color=navy)
    w["A2"] = ("Source: sebi.gov.in/online-bond-platform-providers.html.  Every bond platform in India must be on these "
               "lists, so a new name here = a new place to place bonds.")
    w["A2"].font = Font(italic=True, color="595959")
    r = 4
    w.cell(r, 1, f"Changes today ({len(pw_today)})").font = Font(size=12, bold=True, color=navy)
    r += 1
    if pw_today:
        r = _table(w, r, pw_today, ["Platform (company)", "Change", "Website", "In our daily scan?", "Detail", "What to do"],
                   [40, 34, 30, 26, 40, 60], st, filt=False)
    else:
        w.cell(r, 1, "— no change today —" if pw.get("ok") else "— lists could not be downloaded today —")
        r += 1
    r += 2
    todo_p = [x for x in pw.get("rows", []) if x["Status"] == "Active" and x["In our daily scan?"] != "Scanned daily"]
    w.cell(r, 1, f"Registered and active, but NOT in the daily scan ({len(todo_p)})").font = Font(size=12, bold=True, color=navy)
    r += 1
    if todo_p:
        _table(w, r, todo_p, ["Platform (company)", "Website", "NSE", "BSE", "In our daily scan?", "Note"],
               [40, 34, 30, 26, 30, 60], st, filt=False,
               fills={"In our daily scan?": lambda val, row: F("FFC7CE") if val == "NOT CHECKED YET"
                      else (F("FFE699") if val == "CAN BE ADDED" else F("EDEDED"))})
    for col_, wd in zip("ABCDEF", (40, 34, 30, 26, 30, 60)):
        w.column_dimensions[col_].width = wd

    # ---------------- Scan Status
    w = s_sc
    w["A1"] = f"Scan status – {_day(date)}"
    w["A1"].font = Font(size=14, bold=True, color=navy)
    if status_df is not None:
        rows = [{"Platform": x["platform"], "Status": x["status"], "Bonds": x["bonds"],
                 "Used for removals?": ("yes" if x["platform"] in scanned and x["platform"] not in part else "no"),
                 "Note": x["note"]} for _, x in status_df.iterrows()]
    else:
        rows = [{"Platform": p, "Status": "OK", "Bonds": "", "Used for removals?": "yes", "Note": ""} for p in scanned]
    _table(w, 3, rows, ["Platform", "Status", "Bonds", "Used for removals?", "Note"], [28, 18, 8, 12, 90], st,
           wrap=("Note",), fills={"Status": lambda val, row: F("C6EFCE") if val == "OK" and row["Bonds"] else F("FFC7CE")},
           filt=False)

    DAILY_DIR.mkdir(parents=True, exist_ok=True)
    out = _save(wb, DAILY_DIR / f"NCD_Daily_{date}.xlsx")
    return out, {"new_platforms": len(pw_new), "new_issuers": len(iss_plat), "new_exch": len(iss_exch), "new_bonds": len(corp_b),
                 "moves": len(co_moves), "left": len(co_gone)}


# --------------------------------------------------------------------------- master workbook
def write_master(con, date, pw=None):
    from openpyxl import Workbook
    st = _styles()
    Font, F = st["Font"], st["F"]
    navy = st["navy"]
    q = lambda sql, *a: [dict(r) for r in con.execute(sql, a)]  # noqa: E731
    last_run = q("SELECT MAX(date) d FROM runs")[0]["d"]
    names = {r["key"]: r for r in q("SELECT * FROM issuers")}
    lst = {}
    for r in q("SELECT * FROM listings"):
        lst.setdefault(r["bond_id"], []).append(r)
    bonds = q("SELECT * FROM bonds")

    fresh = {p for p in (q("SELECT scanned FROM runs WHERE date=?", last_run)[0]["scanned"] or "").split(", ") if p}

    def is_live(l):      # live = still listed AND the platform was read in the latest run
        return l["active"] == 1 and l["platform"] in fresh and l["last_seen"] == last_run

    brow, by_issuer = [], {}
    for b in bonds:
        ls = lst.get(b["bond_id"], [])
        sell = [l for l in ls if l["platform"] not in REFERENCE_PLATFORMS]
        now = sorted(l["platform"] for l in sell if is_live(l))
        ever = sorted(l["platform"] for l in sell)
        exch = any(l["platform"] in REFERENCE_PLATFORMS for l in ls)
        status = "Live" if now else (f"Exchange only" if exch and not ever else f"Not on any platform since {_day(b['last_seen'])}")
        rec = {"ISIN": b["isin"] or "(public issue)", "Company": _nice_name(names.get(b["issuer_key"], {}).get("name", "")),
               "Type": "Government" if b["govt"] else ("Public issue (NCD IPO)" if b["public_issue"] else "Corporate"),
               "Bond": b["bond_name"], "Rating": _rating_short(b["rating"]), "Coupon %": b["coupon"], "Yield %": b["yld"],
               "Maturity": _to_date(b["maturity"]) or b["maturity"], "First seen": _to_date(b["first_seen"]),
               "First seen on": b["first_source"], "Last seen": _to_date(b["last_seen"]), "Status": status,
               "Platforms now": ", ".join(now), "# now": len(now), "Ever on": ", ".join(ever),
               "On exchange (EZBond)": "✓" if exch else "", "Link": b["url"] or "", "_k": b["issuer_key"]}
        brow.append(rec)
        by_issuer.setdefault(b["issuer_key"], []).append((b, rec))
    brow.sort(key=lambda x: (x["Type"] == "Government", x["Company"], x["ISIN"]))

    irow = []
    for k, i in names.items():
        items = by_issuer.get(k, [])
        now = sorted({p for _, rec in items for p in rec["Platforms now"].split(", ") if p})
        ever = sorted({p for _, rec in items for p in rec["Ever on"].split(", ") if p})
        exch = any(rec["On exchange (EZBond)"] for _, rec in items)
        ratings = sorted({_rating_short(b["rating"]) for b, _ in items if b["rating"]}, key=_rating_rank)
        ys = [b["yld"] for b, _ in items if b["yld"] is not None]
        irow.append({"Company": _nice_name(i["name"]), "ISIN code(s)": i["codes"] or "",
                     "Type": "Government" if i["govt"] else "Corporate",
                     "First seen": _to_date(i["first_seen"]), "First seen on": i["first_source"],
                     "Last seen": _to_date(i["last_seen"]),
                     "Status": "On platforms" if now else ("Exchange only – no platform (untapped)" if exch and not ever
                                                         else "Not on any platform now"),
                     "Platforms now": ", ".join(now), "# platforms now": len(now), "Ever on": ", ".join(ever),
                     "On exchange (EZBond)": "✓" if exch else "", "Bonds (all time)": len(items),
                     "Bonds live on platforms": sum(1 for _, rec in items if rec["# now"]),
                     "Best rating": ratings[0] if ratings else "", "Best yield %": max(ys) if ys else None,
                     "Fit": _fit(ratings[0] if ratings else "") if not i["govt"] else ""})
    irow.sort(key=lambda x: (x["Type"] == "Government", x["Company"].lower()))

    lrow = [{"ISIN": (b["isin"] or b["bond_id"]), "Company": rec["Company"], "Platform": l["platform"],
             "First seen there": _to_date(l["first_seen"]), "Last seen there": _to_date(l["last_seen"]),
             "Status": ("Live" if is_live(l) else f"Removed {_day(l['gone_on'])}" if l["gone_on"]
                        else f"Platform not read since {_day(l['last_seen'])}" if l["active"] else "Removed"),
             "Link": l["url"] or ""}
            for b, rec in ((b, rec) for items in by_issuer.values() for b, rec in items)
            for l in lst.get(b["bond_id"], [])]
    lrow.sort(key=lambda x: (x["Company"], x["ISIN"], x["Platform"]))
    runs = q("SELECT * FROM runs ORDER BY date DESC")

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    for n in ("Issuers", "Bonds", "Platform Listings", "Bond Platforms (SEBI)", "Run Log"):
        wb.create_sheet(n)
    for w in wb.worksheets:
        w.sheet_view.showGridLines = False
    corp_i = [x for x in irow if x["Type"] == "Corporate"]
    corp_b = [x for x in brow if x["Type"] != "Government"]
    ws["A1"] = "NCD MASTER DATABASE"
    ws["A1"].font = Font(size=20, bold=True, color=navy)
    ws["A2"] = (f"Every bond, company and ISIN seen on any platform since {_day(runs[-1]['date'])} – "
                f"updated {_day(last_run)}.  Nothing is ever deleted.")
    ws["A2"].font = Font(italic=True, color="595959")
    facts = [
        ("Companies (corporate issuers)", len(corp_i)),
        ("…on at least one platform now", sum(1 for x in corp_i if x["# platforms now"])),
        ("…exchange only – no platform sells them (untapped)", sum(1 for x in corp_i if x["Status"].startswith("Exchange"))),
        ("Corporate bonds (ISINs + public issues)", len(corp_b)),
        ("…live on a platform now", sum(1 for x in corp_b if x["# now"])),
        ("Government securities (not NCDs)", len(brow) - len(corp_b)),
        ("Days in the database", len(runs)),
    ]
    if pw and pw.get("rows"):
        act = [x for x in pw["rows"] if x["Status"] == "Active"]
        facts += [("Bond platforms registered with SEBI (active)", len(act)),
                  ("…in our daily scan", sum(1 for x in act if x["In our daily scan?"] == "Scanned daily")),
                  ("…not checked yet", sum(1 for x in act if x["In our daily scan?"] == "NOT CHECKED YET"))]
    for n, (k, val) in enumerate(facts, 4):
        ws.cell(n, 1, k).font = Font(bold=not k.startswith("…"))
        c = ws.cell(n, 2, val)
        c.font = Font(bold=True, size=12, color=navy)
        c.number_format = "#,##0"
    r = len(facts) + 6
    ws.cell(r, 1, "Sheets").font = Font(size=13, bold=True, color=navy)
    for t in ("Issuers – one row per company: where it is sold now, where it has ever been, first/last seen.",
              "Bonds – one row per ISIN (or public issue): rating, coupon, yield, maturity, platforms now.",
              "Platform Listings – one row per bond × platform: when it appeared and when it was removed.",
              "Bond Platforms (SEBI) – every platform on SEBI's official NSE/BSE lists and whether we scan it.",
              "Run Log – one row per day: platforms read, new companies and new bonds that day.",
              "Today's new items and the analysis are in reports\\daily\\NCD_Daily_<date>.xlsx."):
        r += 1
        ws.cell(r, 1, "•  " + t)
    ws.column_dimensions["A"].width = 58
    ws.column_dimensions["B"].width = 14

    pct = {"Best yield %": PCT, "Yield %": PCT, "Coupon %": PCT, "Maturity": DATE, "First seen": DATE,
           "Last seen": DATE, "First seen there": DATE, "Last seen there": DATE}
    _table(wb["Issuers"], 1, irow, list(irow[0].keys()) if irow else ["Company"],
           [36, 14, 11, 12, 18, 12, 24, 40, 8, 40, 9, 8, 8, 9, 9, 8], st, pct,
           wrap=("Platforms now", "Ever on"), fills={"Fit": lambda val, row: st["fit"].get(val)})
    wb["Issuers"].freeze_panes = "B2"
    bcols = [c for c in (brow[0].keys() if brow else ["ISIN"]) if not c.startswith("_")]
    _table(wb["Bonds"], 1, brow, bcols, [15, 34, 13, 24, 8, 8, 8, 12, 12, 18, 12, 22, 40, 6, 40, 9, 7], st, pct,
           wrap=("Platforms now", "Ever on"), link_col="Link")
    wb["Bonds"].freeze_panes = "C2"
    _table(wb["Platform Listings"], 1, lrow, ["ISIN", "Company", "Platform", "First seen there", "Last seen there",
                                              "Status", "Link"],
           [15, 36, 22, 13, 13, 20, 7], st, pct, link_col="Link",
           fills={"Status": lambda val, row: None if val == "Live" else F("EDEDED")})
    wb["Platform Listings"].freeze_panes = "C2"
    PWS = wb["Bond Platforms (SEBI)"]
    if pw and pw.get("rows"):
        PWS["A1"] = "Bond platforms on SEBI's official lists (NSE + BSE) – checked every day"
        PWS["A1"].font = Font(size=14, bold=True, color=navy)
        nr = _table(PWS, 3, [dict(x, **{"In the list since": _to_date(x["In the list since"])}) for x in pw["rows"]],
                    ["Platform (company)", "Website", "NSE", "BSE", "Status", "In our daily scan?", "Note", "In the list since"],
                    [40, 34, 26, 30, 14, 28, 50, 12], st, {"In the list since": DATE},
                    fills={"In our daily scan?": lambda val, row: (F("C6EFCE") if val == "Scanned daily" else F("FFC7CE")
                           if val == "NOT CHECKED YET" else F("FFE699") if val == "CAN BE ADDED" else F("EDEDED"))})
        PWS.cell(nr + 2, 1, "Change history").font = Font(size=12, bold=True, color=navy)
        hist = [{"Date": _to_date(e["date"]), "Platform (company)": e["name"], "Change": e["type"], "Detail": e["detail"]}
                for e in pw.get("history", [])]
        if hist:
            _table(PWS, nr + 3, hist, ["Date", "Platform (company)", "Change", "Detail"], None, st, {"Date": DATE}, filt=False)
        else:
            PWS.cell(nr + 3, 1, "No changes yet (the lists were first recorded on "
                                f"{_day(min(x['In the list since'] for x in pw['rows']))}).")
        PWS.freeze_panes = "B4"
    else:
        PWS["A1"] = "SEBI's lists could not be downloaded in this run."
    _table(wb["Run Log"], 1, [{"Date": _to_date(x["date"]), "Platforms read": x["scanned"],
                               "Not checked": x["not_checked"], "Partial scan": x["partial"], "Rows": x["rows"],
                               "New companies": x["new_issuers"], "New bonds": x["new_bonds"],
                               "Source": "from saved scan" if x["seeded"] else "daily run"} for x in runs],
           ["Date", "Platforms read", "Not checked", "Partial scan", "Rows", "New companies", "New bonds", "Source"],
           [12, 70, 30, 16, 8, 10, 10, 14], st, {"Date": DATE}, wrap=("Platforms read", "Not checked"))
    return _save(wb, MASTER_XLSX), {"issuers": len(corp_i), "bonds": len(corp_b)}


# --------------------------------------------------------------------------- entry points
def run(date, df, status_df=None):
    """Called by the daily scan with today's full snapshot (platforms + exchange data)."""
    con = connect()
    try:
        seed(con, upto=date)                            # first time: fill from saved scans before today
        scanned = None
        if status_df is not None:
            scanned = {r["platform"] for _, r in status_df.iterrows() if r["status"] == "OK"}
        update(con, date, df, scanned)
        pw = None
        try:                                            # SEBI's official list of bond platforms
            import platform_watch
            pw = platform_watch.check(date)
        except Exception as e:  # noqa: BLE001
            print(f"  platform watch failed: {e}")
        daily, ds = write_daily(con, date, status_df, pw)
        master, ms = write_master(con, date, pw)
    finally:
        con.close()
    if pw:
        for n in pw["notes"]:
            print(f"  platform watch: {n}")
        for e in pw["events_today"]:
            print(f"  ** BOND PLATFORM {e['type']}: {e['name']} ({e['website']}) {e['detail']}")
        print(f"BOND PLATFORMS: {len(pw['rows'])} on SEBI's lists, {len(pw['events_today'])} change(s) today, "
              f"{len(pw['not_covered'])} active ones not checked yet")
    print(f"MASTER DB: {master}  ({ms['issuers']} companies, {ms['bonds']} corporate bonds in total)")
    print(f"DAILY NEW: {daily}  ({ds['new_issuers']} new issuers, {ds['new_bonds']} new bonds, "
          f"{ds['moves']} companies on a new platform, {ds['left']} left a platform, "
          f"{ds['new_exch']} new on exchange only)")
    return daily, master


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if "--rebuild" in sys.argv and DB_FILE.exists():
        DB_FILE.unlink()
        print("Old master database deleted – rebuilding from all saved scans.")
    files = sorted(SNAP.glob("*.csv"))
    day = args[0] if args else files[-1].stem
    run(day, pd.read_csv(SNAP / f"{day}.csv", dtype={"isin": str}))
