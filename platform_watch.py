"""
Watch the OFFICIAL lists of SEBI-registered Online Bond Platform Providers (OBPPs).

Every bond platform in India must register with SEBI through NSE or BSE. SEBI's page
https://www.sebi.gov.in/online-bond-platform-providers.html links the two lists, which the exchanges
update about once a month:
    NSE  List_of_Registered_OBPPs_NSE.xlsx
    BSE  OBP_MEMBER_LIST.zip   (Excel inside)

Each daily run downloads both, compares them with data/obpp_registry.json and reports:
    * NEW platform registered            -> a new place to place bonds: ask for it to be added to the scan
    * Now enabled (can start selling)     -> it was "Not enabled" before
    * Stopped / closed its OBPP business
    * Removed from the official lists
and tells, for every registered platform, whether the daily scan already covers it.

The first run only records the lists (baseline) – nothing is reported as new that day.

    python platform_watch.py      # check now and print the result
"""
from __future__ import annotations

import datetime as dt
import io
import json
import re
import sys
import zipfile
from pathlib import Path

import pandas as pd
import requests

BASE = Path(__file__).resolve().parent
STATE_FILE = BASE / "data" / "obpp_registry.json"
SEBI_PAGE = "https://www.sebi.gov.in/online-bond-platform-providers.html"
NSE_URL = "https://nsearchives.nseindia.com/web/sites/default/files/inline-files/List_of_Registered_OBPPs_NSE.xlsx"
BSE_URL = "https://www.bseindia.com/downloads1/OBP_MEMBER_LIST.zip"
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/124.0 Safari/537.36", "Accept": "*/*"}

# website domain -> platform name in the daily scan (ncd_tracker.PLATFORMS)
SCANNED = {"jiraaf.com": "Jiraaf", "thefixedincome.com": "Tippsons (TheFixedIncome)", "stablebonds.in": "Stable Money",
           "stablemoney.in": "Stable Money", "bondsindia.com": "BondsIndia (Digifinn)",
           "digifinn.com": "BondsIndia (Digifinn)", "gripinvest.in": "GRIP", "wintwealth.com": "Wint Wealth",
           "goldenpi.com": "Golden Pi", "smest.in": "SMEST", "indiabonds.com": "IndiaBonds", "upstox.com": "Upstox",
           "bondscanner.com": "BondScanner", "groww.in": "Groww", "altifi.ai": "Altifi",
           # added 22-Dec-2026
           "bondskart.com": "BondsKart (JM Financial)", "jmfinancialservices.in": "BondsKart (JM Financial)",
           "aspero.in": "Aspero", "equirize.com": "Equirize", "pbmoney.com": "PB Money",
           "meradhan.co": "MeraDhan (Bondnest)", "motilaloswal.com": "Motilal Oswal", "mybond.in": "MyBond",
           "bondspartners.com": "Bonds Partners", "cholasecurities.com": "Chola Securities",
           "bondsmart.com": "BondSmart", "bondvue.com": "BondVue", "biddeasy.com": "InCred Money (Biddeasy)",
           "incredmoney.com": "InCred Money (Biddeasy)", "allvest.co": "Allvest",
           # added 24-Dec-2026 (public home-page list only; full offers after login)
           "bondbazaar.com": "Bondbazaar (public list)"}
# checked 22-Dec-2026, re-checked 24-Dec-2026: no public list of live bonds (bonds only after login / in the app / not selling)
LOGIN = "bonds only after login / in the app"
CHECKED_NO_LIST = {
    "icicidirect.com": "bond list (NCDList) only after login", "indmoney.com": LOGIN, "dhan.co": LOGIN, "swastika.co.in": LOGIN,
    "njwealth.in": LOGIN, "altcredit.ai": "pre-launch page, no bonds listed", "shoonya.com": LOGIN,
    "fundzbazar.com": LOGIN, "prosperbonds.com": LOGIN, "inrbonds.com": "information site, no bond list",
    "dbfsindia.com": LOGIN, "alankit.co.in": LOGIN, "bondbay.in": "website down (404 – deployment not found)", "trustgroup.in": LOGIN,
    "trustsecurities.in": "only a current-IPO page (product note); no bond list", "angelone.in": LOGIN, "5paisa.com": "bonds only after login; website also blocks automated visitors", "axisdirect.in": LOGIN,
    "indiainfoline.com": "only its own IIFL NCD issue page; other bonds after login", "kunvarji.com": LOGIN, "arihantcapital.com": LOGIN, "sovereignglobal.in": LOGIN,
    "eurekasec.com": LOGIN, "pesb.co.in": LOGIN, "wealthy.in": LOGIN, "arhamshare.com": LOGIN,
    "mnclgroup.com": LOGIN, "dimensiongroup.co.in": "information page only, no bond list",
    "liquibonds.in": "website does not open (security error)", "capribonds.in": "registered but not enabled yet",
    "zerodha.com": "registered but not enabled yet", "mastertrust.co.in": "registered but not enabled yet",
    "centrumbroking.com": "closed its bond platform", "neo-wealth.com": "closed its bond platform",
    "sunrisegilts.com": "closed its bond platform"}
CAN_ADD = {}
COVER_ORDER = {"NOT CHECKED YET": 0, "CAN BE ADDED": 1, "Checked – no public bond list": 2, "Scanned daily": 3}
_STOP = {"private", "pvt", "limited", "ltd", "limi", "limite", "the", "co", "company"}


def _key(name):
    s = re.sub(r"[^a-z0-9 ]+", " ", str(name).lower())
    return " ".join([t for t in s.split() if t not in _STOP][:3])


def _domains(text):
    out = []
    for d in re.findall(r"(?:https?://)?(?:www\.)?((?:[a-z0-9-]+\.)+[a-z]{2,})", str(text).lower()):
        if "@" not in d and d not in out:
            out.append(d)
    return out


def _match(domains, table):
    for d in domains:
        for k in table:
            if d == k or d.endswith("." + k):
                return k
    return None


def coverage(domains):
    k = _match(domains, SCANNED)
    if k:
        return "Scanned daily", SCANNED[k]
    k = _match(domains, CAN_ADD)
    if k:
        return "CAN BE ADDED", CAN_ADD[k]
    k = _match(domains, CHECKED_NO_LIST)
    if k:
        return "Checked – no public bond list", CHECKED_NO_LIST[k]
    return "NOT CHECKED YET", "ask Claude to check this platform and add it to the daily scan"


def _date_txt(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, (dt.date, dt.datetime, pd.Timestamp)):
        return pd.Timestamp(v).strftime("%d-%b-%Y")
    return str(v).strip()


def _col(df, *words):
    for c in df.columns:
        if all(w.lower() in str(c).lower() for w in words):
            return c
    raise KeyError(words)


# --------------------------------------------------------------------------- download + parse
def fetch_nse():
    r = requests.get(NSE_URL, headers=UA, timeout=60)
    r.raise_for_status()
    df = pd.read_excel(io.BytesIO(r.content), header=0)
    as_of = next((str(v) for v in df.iloc[:, 0] if "updated" in str(v).lower()), "")
    df = df[pd.to_numeric(df.iloc[:, 0], errors="coerce").notna()]
    name, reg, web, en = (_col(df, "Member Name"), _col(df, "SEBI"), _col(df, "Website"), _col(df, "Enablement"))
    rows = []
    for _, x in df.iterrows():
        e = _date_txt(x[en])
        enabled = bool(e) and "not" not in e.lower()
        rows.append({"name": str(x[name]).strip(), "reg": str(x[reg]).strip(), "website": str(x[web]).strip(),
                     "status": f"Enabled {e}" if enabled else "Not enabled yet", "active": enabled, "enabled": enabled})
    return rows, as_of.replace("Updated as on", "").strip()


def fetch_bse():
    r = requests.get(BSE_URL, headers=dict(UA, Referer="https://www.bseindia.com/"), timeout=60)
    r.raise_for_status()
    z = zipfile.ZipFile(io.BytesIO(r.content))
    f = next(n for n in z.namelist() if n.lower().endswith((".xlsx", ".xls")))
    df = pd.read_excel(io.BytesIO(z.read(f)), header=0)
    df = df[pd.to_numeric(df.iloc[:, 0], errors="coerce").notna()]
    name, reg, web = _col(df, "Member Name"), _col(df, "SEBI"), _col(df, "Website")
    st, en = _col(df, "Status"), _col(df, "Enablement")
    rem = next((c for c in df.columns if "remark" in str(c).lower()), None)
    rows = []
    for _, x in df.iterrows():
        active = str(x[st]).strip().lower() == "active"
        note = "" if rem is None or pd.isna(x[rem]) else str(x[rem]).strip()
        rows.append({"name": str(x[name]).strip(), "reg": str(x[reg]).strip(), "website": str(x[web]).strip(),
                     "status": (f"Active since {_date_txt(x[en])}" if active else f"Inactive{' – ' + note if note else ''}"),
                     "active": active, "enabled": True})
    return rows, ""


def _overall(e):
    on = e.get("on", {})
    if any(v.get("active") for v in on.values()):
        return "Active"
    if any(not v.get("enabled") for v in on.values()):
        return "Not enabled yet"
    return "Stopped"


# --------------------------------------------------------------------------- check
def check(date=None):
    """Download both lists, update data/obpp_registry.json, return today's view. Never raises."""
    date = date or dt.date.today().isoformat()
    state = json.loads(STATE_FILE.read_text("utf-8")) if STATE_FILE.exists() else {"entries": {}, "events": [], "checks": {}}
    entries = state["entries"]
    baseline = not entries
    got, notes, as_of = {}, [], {}
    for exch, fn in (("NSE", fetch_nse), ("BSE", fetch_bse)):
        try:
            got[exch], as_of[exch] = fn()
        except Exception as e:  # noqa: BLE001
            notes.append(f"{exch} list could not be downloaded today ({type(e).__name__}) – checked again tomorrow")

    events = []
    seen = {}
    before = {k: _overall(e) for k, e in entries.items() if e["on"]}
    for exch, rows in got.items():
        for x in rows:
            k = _key(x["name"])
            seen.setdefault(k, set()).add(exch)
            e = entries.get(k)
            if e is None:
                e = entries[k] = {"name": x["name"].title() if x["name"].isupper() else x["name"], "first_seen": date,
                                  "on": {}, "websites": []}
                if not baseline:
                    events.append({"date": date, "type": "NEW platform registered", "key": k,
                                   "detail": f"Registered with {exch}: {x['status']}"})
            elif exch not in e["on"] and not baseline and e["first_seen"] != date:
                events.append({"date": date, "type": f"Now also registered with {exch}", "key": k, "detail": x["status"]})
            if not x["name"].isupper():
                e["name"] = x["name"]
            e["on"][exch] = {"status": x["status"], "active": x["active"], "enabled": x["enabled"], "reg": x["reg"]}
            e["websites"] = sorted(set(e["websites"]) | set(_domains(x["website"])), key=lambda d: d)
            e["last_seen"] = date
    # gone from a list (only judged for lists downloaded today)
    for k, e in entries.items():
        for exch in list(e["on"]):
            if exch in got and exch not in seen.get(k, set()):
                e["on"].pop(exch)
                if not baseline:
                    events.append({"date": date, "type": f"Removed from the {exch} list", "key": k, "detail": ""})

    for k, was in before.items():
        e = entries[k]
        now = _overall(e) if e["on"] else None
        if now and now != was and not baseline:
            kind = {"Active": "Now ENABLED – can start selling bonds", "Stopped": "STOPPED its bond platform business",
                    "Not enabled yet": "Registered but not enabled any more"}[now]
            events.append({"date": date, "type": kind, "key": k,
                           "detail": "; ".join(f"{x}: {v['status']}" for x, v in e["on"].items())})

    state["events"] = [ev for ev in state["events"] if not (ev["date"] == date and ev in events)] + events
    state["checks"][date] = {"ok": sorted(got), "notes": notes, "as_of": as_of, "baseline": baseline}
    if got:
        STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
        STATE_FILE.write_text(json.dumps(state, indent=1, ensure_ascii=False), "utf-8")

    rows = []
    for k, e in entries.items():
        cov, why = coverage(e["websites"])
        overall = _overall(e) if e["on"] else "Removed from lists"
        rows.append({"Platform (company)": e["name"], "Website": ", ".join(e["websites"]),
                     "NSE": e["on"].get("NSE", {}).get("status", "–"), "BSE": e["on"].get("BSE", {}).get("status", "–"),
                     "Status": overall, "In our daily scan?": cov, "Note": why,
                     "In the list since": e["first_seen"], "_key": k})
    rows.sort(key=lambda r: (r["Status"] != "Active", COVER_ORDER.get(r["In our daily scan?"], 9), r["Platform (company)"]))
    names = {k: e["name"] for k, e in entries.items()}
    web = {k: ", ".join(e["websites"]) for k, e in entries.items()}
    today = [dict(ev, name=names.get(ev["key"], ev["key"]), website=web.get(ev["key"], ""),
                  coverage=coverage(entries[ev["key"]]["websites"])[0] if ev["key"] in entries else "")
             for ev in state["events"] if ev["date"] == date]
    history = [dict(ev, name=names.get(ev["key"], ev["key"])) for ev in reversed(state["events"])]
    return {"ok": bool(got), "lists": sorted(got), "notes": notes, "as_of": as_of, "baseline": baseline,
            "rows": rows, "events_today": today, "history": history,
            "not_covered": [r for r in rows if r["Status"] == "Active" and r["In our daily scan?"] == "NOT CHECKED YET"]}


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass
    v = check()
    print(f"Lists read: {', '.join(v['lists']) or 'none'}  {v['as_of']}  baseline={v['baseline']}")
    for n in v["notes"]:
        print("  note:", n)
    for ev in v["events_today"]:
        print(f"  ** {ev['type']}: {ev['name']} ({ev['website']}) {ev['detail']}")
    for r in v["rows"]:
        print(f"  {r['Status']:16s} {r['In our daily scan?']:30s} {r['Platform (company)'][:45]:45s} {r['Website'][:40]}")
