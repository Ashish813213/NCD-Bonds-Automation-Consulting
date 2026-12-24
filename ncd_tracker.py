"""
NCD / Bond platform tracker
---------------------------
Runs once a day, collects every LIVE bond / NCD listed on each platform,
and produces an Excel report that shows:

  * NEW issuers (bond providers never seen before on any platform)  -> outreach list
  * Issuers that appeared on a platform for the first time
  * Issuers that disappeared from a platform since the last run
  * An issuer x platform matrix (who is listed where)
  * Every active bond with yield / rating / maturity

Usage
    python ncd_tracker.py               # normal daily run
    python ncd_tracker.py --only grip   # run just one platform (debugging)
    python ncd_tracker.py --login wint  # one-time: log in to Wint Wealth (OTP) in a visible browser

Outputs (next to this file)
    reports/NCD_Report_YYYY-MM-DD.xlsx
    reports/summary_YYYY-MM-DD.txt
    data/snapshots/YYYY-MM-DD.csv      (raw list of all bonds that day)
    data/history.json                  (first-seen / last-seen per issuer per platform)
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import html
import json
import os
import re
import sys
import time
import traceback
from pathlib import Path

import pandas as pd
import requests
from bs4 import BeautifulSoup

BASE = Path(__file__).resolve().parent
DATA = BASE / "data"
SNAP = DATA / "snapshots"
REPORTS = BASE / "reports"
PROFILES = BASE / "profiles"
HISTORY_FILE = DATA / "history.json"
PAGEWATCH_FILE = DATA / "pagewatch.json"

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/130.0 Safari/537.36")
TIMEOUT = 45

# Issuer names to look for across ALL platforms (they are on your list but are
# issuers rather than platforms with a public bond shelf).
WATCH_ISSUERS = ["Capri Global", "FinStars", "Finstars Capital"]

ISIN_RE = re.compile(r"^IN[A-Z0-9]{10}$")


# --------------------------------------------------------------------------- #
# HTTP helpers
# --------------------------------------------------------------------------- #
_session = requests.Session()
_session.headers.update({"User-Agent": UA, "Accept": "application/json, text/html;q=0.9, */*;q=0.8"})


def get(url, **kw):
    return _request("GET", url, **kw)


def post(url, **kw):
    return _request("POST", url, **kw)


def _request(method, url, retries=3, **kw):
    kw.setdefault("timeout", TIMEOUT)
    last = None
    for attempt in range(retries):
        try:
            r = _session.request(method, url, **kw)
            if r.status_code in (429, 500, 502, 503, 504):
                raise requests.HTTPError(f"HTTP {r.status_code}")
            r.raise_for_status()
            return r
        except Exception as e:  # noqa: BLE001
            last = e
            time.sleep(2 * (attempt + 1))
    raise last


def fnum(x):
    try:
        if x is None or x == "":
            return None
        return round(float(str(x).replace(",", "").replace("%", "").replace("₹", "").strip()), 4)
    except ValueError:
        return None


_CTRL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")   # characters Excel refuses to store


def _clean(v):
    return re.sub(r"\s{2,}", " ", _CTRL.sub(" ", v)).strip() if isinstance(v, str) else v


def row(issuer, isin=None, name=None, kind="Secondary", rating=None, yld=None,
        coupon=None, maturity=None, tenure=None, min_inv=None, payout=None,
        status="LIVE", url=None, extra=None):
    issuer, isin, name, kind, rating, maturity, tenure, payout, extra = map(
        _clean, (issuer, isin, name, kind, rating, maturity, tenure, payout, extra))
    return {
        "issuer": (issuer or "").strip(),
        "isin": (isin or "").strip().upper() or None,
        "instrument": (name or "").strip() or None,
        "type": kind,
        "rating": rating,
        "yield_pct": fnum(yld),
        "coupon_pct": fnum(coupon),
        "maturity": maturity,
        "tenure": tenure,
        "min_investment": fnum(min_inv),
        "payout": payout,
        "status": status,
        "url": url,
        "notes": extra,
    }


# --------------------------------------------------------------------------- #
# Platform adapters  – each returns a list of row() dicts
# --------------------------------------------------------------------------- #
def jiraaf():
    out, page = [], 1
    while True:
        d = get("https://www.jiraaf.com/api/opportunities-and-bonds/filters",
                params={"status": "open", "type": "bond", "page": page, "limit": 50}).json()
        ent = d.get("entity") or {}
        rows = ent.get("rows") or []
        for b in rows:
            out.append(row(b.get("title"), b.get("isin"), b.get("slug"),
                           kind=b.get("instrument") or "Bond",
                           rating=b.get("displayRating") or b.get("riskRating"),
                           yld=b.get("displayIRR"), tenure=b.get("tenure"),
                           min_inv=b.get("minInvestmentAmount"),
                           payout=b.get("interestPayoutFrequency"),
                           status=b.get("state"),
                           url=f"https://www.jiraaf.com/opportunity/{b.get('slug')}"))
        if not rows or len(out) >= (ent.get("count") or 0) or page > 20:
            break
        page += 1
    return out


def stable_money():
    d = get("https://broking-api.stablebonds.in/v1/collection/bonds_all_bonds_new_user").json()
    out = []
    for b in d.get("collectionItem") or []:
        inst = b.get("aboutTheInstitution") or {}
        status = b.get("investabilityStatus") or "LIVE"
        if status.upper() not in ("LIVE", "ACTIVE"):
            continue
        slug = inst.get("slug") or ""
        out.append(row(inst.get("title") or inst.get("bondInstitutionName") or b.get("displayTitle"),
                       b.get("isinCode"), b.get("displayTitle"),
                       rating=" ".join(x for x in [b.get("ratingAgency"), b.get("rating")] if x),
                       yld=b.get("xirr"), maturity=b.get("maturityDate"), tenure=b.get("tenure"),
                       min_inv=b.get("minimumInvestment"), payout=b.get("interestPayment"),
                       status=status,
                       url=f"https://stablebonds.in/bonds/{slug}/{b.get('isinCode')}" if slug else None,
                       extra=f"{b.get('soldOutPercentage')}% sold" if b.get("soldOutPercentage") is not None else None))
    return out


def bondsindia():
    """BondsIndia now redirects to Digifinn (digifinn.com)."""
    hdr = {"Origin": "https://digifinn.com", "Referer": "https://digifinn.com/"}
    out, offset = [], 0
    while True:
        d = get("https://prod-api.digifinn.com/retail/partner/api/v1/partner/public/bonds",
                params={"limit": 100, "offset": offset}, headers=hdr).json()
        items = d.get("data") or []
        for b in items:
            out.append(row(b.get("issuer_name"), b.get("isin"), None,
                           rating=" ".join(x for x in [b.get("rating_agency"), b.get("rating")] if x),
                           yld=b.get("yield"), maturity=b.get("maturity_date"), tenure=b.get("tenure"),
                           min_inv=b.get("min_amount"), payout=b.get("payout_type"),
                           url=f"https://digifinn.com/bonds/{b.get('alias')}/{b.get('isin')}"))
        meta = d.get("meta") or {}
        if not items or not meta.get("has_next_page") or offset > 2000:
            break
        offset += len(items)
    d = get("https://prod-api.digifinn.com/retail/ipo/api/v1/ipo/issues", params={"bucket": "LIVE"}, headers=hdr).json()
    for i in (d.get("data") or {}).get("issues") or []:
        out.append(row(i.get("issueName"), None, f"Public issue tranche {i.get('trancheLabel') or ''}".strip(),
                       kind="Public Issue (NCD IPO)", rating=i.get("ratingText"), yld=i.get("highestYieldPct"),
                       tenure=i.get("displayTenure"), min_inv=i.get("minInvestment"),
                       status=i.get("status"),
                       url=f"https://digifinn.com/ipo/{i.get('issuerAlias')}",
                       extra=f"open {str(i.get('openAt'))[:10]} close {str(i.get('closeAt'))[:10]}"))
    return out


def grip():
    d = get("https://www.gripinvest.in/api/v3/assets/public/bonds", params={"type": "all"}).json()
    out = []
    for b in d.get("bonds") or []:
        if (b.get("assetStatus") or "active").lower() != "active":
            continue
        m = b.get("assetMappingData") or {}
        out.append(row(b.get("partnerName"), b.get("isinNumber"), b.get("name"),
                       kind=b.get("financeProductType") or b.get("category"),
                       rating=b.get("rating"), yld=b.get("irr"), coupon=m.get("couponRate"),
                       maturity=m.get("maturityDate"), tenure=f"{b.get('tenure')}M" if b.get("tenure") else None,
                       min_inv=b.get("minInvestmentAmount"),
                       payout=m.get("couponInterestReturnFrequency"), status=b.get("assetStatus"),
                       url=f"https://www.gripinvest.in/assetdetails/{b.get('assetID')}",
                       extra=f"closes {str(b.get('closingDate'))[:10]}" if b.get("closingDate") else None))
    return out


def golden_pi():
    url = "https://goldenpi.com/api/gpi/v0/bonds/collections/details-cms"
    slugs = ["nbfc-bonds", "non-nbfc-bonds", "best-ongoing-ipos", "newly-launched-bonds", "high-yield-bonds",
             "highly-rated-bonds", "gold-backed-bonds", "bonds-for-short-term-investment",
             "bonds-to-earn-monthly-fixed-income", "bonds-at-30000"]
    seen, out = set(), []
    for slug in slugs:
        page = 1
        while page < 40:
            try:
                d = post(url, json={"slug": slug, "limit": 25, "offset": page, "sortBy": "ytmc-desc"}).json()
            except Exception:  # noqa: BLE001  (a collection may be retired – skip it)
                break
            data = d.get("data") or {}
            for b in data.get("instList") or []:
                key = (b.get("isin") or b.get("gpiId"), b.get("maturityDate"), b.get("trancheId"))
                if key in seen:
                    continue
                seen.add(key)
                issuer = _goldenpi_issuer(b)
                is_ipo = "IPO" in str(b.get("assetClass") or "").upper()
                ratings = ", ".join(f"{k} {v}" for r in (b.get("sortedCreditRating") or []) for k, v in r.items())
                link = (f"https://goldenpi.com/bond-ipo/{b.get('issuerId')}/{(b.get('issuerSlug') or '')}"
                        if is_ipo else f"https://goldenpi.com/bonds/{b.get('issuerSlug')}/{b.get('isin')}")
                out.append(row(issuer, b.get("isin"), b.get("name"),
                               kind="Public Issue (NCD IPO)" if is_ipo else (b.get("assetClass") or "Bond"),
                               rating=ratings, yld=b.get("ytmc") or b.get("ytm"), coupon=b.get("coupon"),
                               maturity=b.get("maturityDate"),
                               tenure=f"{b.get('tenureMonth')}M" if b.get("tenureMonth") else None,
                               min_inv=b.get("settlementAmount"), url=link,
                               extra=(f"IPO {b.get('ipoOpenDate')} – {b.get('ipoCloseDate')}" if is_ipo else None)))
            if not (data.get("pagination") or {}).get("nextPage"):
                break
            page += 1
    return out


def _goldenpi_issuer(b):
    # The full legal name is embedded in the logo file name: ".../GPID102720.AKARA CAPITAL ADVISORS PRIVATE LIMITED@2x.png"
    logo = b.get("issuerLogoPath") or ""
    m = re.search(r"/GPID\d+\.([^/@]+?)(?:@\dx)?\.(?:png|jpe?g|webp|svg)$", logo, re.I)
    if m:
        cand = clean_name(m.group(1).replace("_", " "))
        if (len(cand.split()) >= 2 and re.search(r"(?i)\b(limited|ltd|bank|corporation|board|authority)\b", cand)
                and not re.search(r"(?i)screenshot|image|logo|11zon", cand)):
            return cand.title()
    slug = (b.get("issuerSlug") or "").removesuffix("-bonds")
    if slug and not re.search(r"ipo", slug):
        return slug.replace("-", " ").title()
    return (b.get("name") or "").title()


def smest():
    out = []
    quotes = post("https://admin-api.smestbonds.com/admin/quotes/filter/v2/", json={}).json()
    for b in quotes or []:
        name = b.get("security_name") or ""
        ratings = ", ".join(f"{v} {k}" for r in (b.get("ratings_org_name") or []) for k, v in r.items()
                            if k != "rating_date")
        out.append(row(_issuer_from_security_name(name), b.get("isin"), name,
                       kind=b.get("mode_of_issue") or "Bond", rating=ratings, yld=b.get("sell_yield"),
                       maturity=b.get("maturity_or_call_date"), min_inv=b.get("minimum_quantity"),
                       payout=b.get("frequency_of_interest"),
                       url=f"https://smest.in/bond-details/{re.sub(r'[^A-Za-z0-9.]+', '-', name).strip('-')}/{b.get('isin')}"))
    for i in get("https://admin-api.smestbonds.com/ipo/ipo_security_master/formatted/list/").json() or []:
        m = i.get("ipo_security_master") or {}
        iss = ((m.get("issuer_of_security") or {}).get("issuerName") or {}).get("name")
        ratings = ", ".join(f"{(r.get('rating_organization') or {}).get('organization', {}).get('name')} "
                            f"{(r.get('rating_organization') or {}).get('rating', {}).get('rating')}"
                            for r in i.get("rating_organization_relationships") or [])
        out.append(row(iss, None, "Public issue", kind="Public Issue (NCD IPO)", rating=ratings,
                       yld=m.get("max_interest_description"), min_inv=m.get("price_per_bond"),
                       url="https://smest.in/explore-bonds#ipo-grid",
                       extra=f"open {m.get('issue_open_date')} close {m.get('issue_close_date')}"))
    return out


def _issuer_from_security_name(name):
    s = re.sub(r"^\s*[\d.]+\s*%\s*", "", name)                       # leading coupon "11.50% "
    s = re.sub(r"\s+(Series|Sr\.?|Tranche|NCD|Bond)\b.*$", "", s, flags=re.I)
    return clean_name(s)                                              # trailing date "30 Mar 2030" etc.


def tipsons():
    """Tipsons Group's bond platform TheFixedIncome.com (rebuilt as 'Techwealth' in Dec-2026). Its /bonds page
    loads the full list (~120 bonds, one page) through a Next.js server call that only runs inside a browser,
    so it is read in a hidden browser; the reply holds a plain JSON line with every bond."""
    texts = _browser_json("https://www.thefixedincome.com/bonds", "thefixedincome.com/bonds", scrolls=4, wait=8000, raw=True,
                          until=lambda t: '"isin"' in t and '"success"' in t)
    out, seen = [], set()
    for t in texts:
        for line in t.split("\n"):
            _, _, v = line.partition(":")
            if not v.startswith('{"success"'):
                continue
            try:
                lst = ((json.loads(v).get("data") or {}).get("data")) or []
            except ValueError:
                continue
            for o in lst:
                if not isinstance(o, dict) or not isinstance(o.get("product"), dict):
                    continue
                p = o["product"]
                isin = p.get("isin")
                if not isin or isin in seen:
                    continue
                seen.add(isin)
                rt = " / ".join(f"{(r.get('agency') or {}).get('agency_name', '')} {r.get('rating', '')}".strip()
                                for r in (p.get("product_rating") or [])[:2])
                out.append(row(p.get("issuer_name") or o.get("offer_title"), isin, p.get("security_name"),
                               kind="Bond", rating=rt or None, yld=o.get("yield"), coupon=p.get("coupon_rate"),
                               maturity=(p.get("maturity_date") or "").replace("/", "-") or None, tenure=o.get("tenure"),
                               min_inv=o.get("min_investment_amount"),
                               url="https://www.thefixedincome.com/bonds"))
    if not out:
        raise RuntimeError("TheFixedIncome page loaded but no bond list found (site may have changed)")
    return out


def phillip_capital():
    r = get("https://classplus.phillipcapital.in/FixedIncome/IPO")
    soup = BeautifulSoup(r.text, "html.parser")
    out = []
    for t in soup.find_all("table"):
        rows = [[c.get_text(" ", strip=True) for c in tr.find_all(["td", "th"])] for tr in t.find_all("tr")]
        if not rows or "IPO" not in rows[0]:
            continue
        hdr = rows[0]
        for rr in rows[1:]:
            rec = dict(zip(hdr, rr))
            if not rec.get("IPO"):
                continue
            out.append(row(rec["IPO"], None, "Public issue", kind="Public Issue (NCD IPO)",
                           url="https://classplus.phillipcapital.in/FixedIncome/IPO",
                           extra=f"{rec.get('Start Date', '')} → {rec.get('End Date', '')}"))
    return out


def wint_wealth():
    """Wint shows live bonds only after login. Run `python ncd_tracker.py --login wint` once."""
    profile = PROFILES / "wint"
    if not profile.exists():
        raise NeedsLogin("Not logged in yet – run:  python ncd_tracker.py --login wint")
    from playwright.sync_api import sync_playwright
    payloads = []
    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(str(profile), headless=True, user_agent=UA,
                                                   viewport={"width": 1400, "height": 900})
        page = ctx.new_page()

        def on_resp(r):
            if r.request.resource_type in ("xhr", "fetch") and "wintwealth.com" in r.url:
                try:
                    payloads.append(r.json())
                except Exception:  # noqa: BLE001
                    pass
        page.on("response", on_resp)
        page.goto("https://www.wintwealth.com/bonds/listing/", wait_until="networkidle", timeout=90000)
        page.wait_for_timeout(4000)
        for _ in range(6):
            page.mouse.wheel(0, 5000)
            page.wait_for_timeout(700)
        body = page.inner_text("body")
        ctx.close()
    if "Get OTP" in body or "Login/Signup" in body:
        raise NeedsLogin("Wint login has expired (page shows 'Get OTP') – run:  python ncd_tracker.py --login wint")
    # products/all returns {"CURRENT": [...], "COMPLETED": [...sold out], "FULLY_REPAID": [...]}: keep only CURRENT (live)
    out, seen = [], set()
    for pl in payloads:
        if not isinstance(pl, dict):
            continue
        data = pl.get("data") if isinstance(pl.get("data"), dict) else pl
        for b in (data.get("CURRENT") or []) if isinstance(data, dict) else []:
            if not isinstance(b, dict) or not b.get("isin") or b["isin"] in seen:
                continue
            seen.add(b["isin"])
            ent = b.get("entity") if isinstance(b.get("entity"), dict) else {}
            issuer = (next((ent[k] for k in ("legalName", "entityLegalName", "name", "entityName") if ent.get(k)), None)
                      or b.get("entityDisplayName") or b.get("productName"))
            if b.get("productType") == "GOVERNMENT_BOND_ZERO_COUPON" or str(issuer).upper() == "GOVERNMENT_SECURITY":
                issuer = b.get("productName") or "Government security"
            rating = " ".join(filter(None, [b.get("bondRatingAgency"), b.get("bondRating")]))
            out.append(row(issuer, b["isin"], b.get("productName"), kind=(b.get("productType") or "Bond").replace("_", " ").title(),
                           rating=rating or None, yld=b.get("targetXirr") or b.get("reportedXirr"), coupon=b.get("couponRate"),
                           maturity=(b.get("maturityDate") or "")[:10] or None, tenure=b.get("maturityPeriod"),
                           payout=b.get("interestRepayment"),
                           url="https://www.wintwealth.com/bonds/listing/",
                           extra=f"{b.get('percentSubscribed')}% sold" if b.get("percentSubscribed") is not None else None))
    if not out:
        raise RuntimeError("Logged in page loaded but no live-bond list found (site layout may have changed)")
    return out


def rows_from_any_json(payloads, url):
    """Generic extractor: walk JSON, take every object that carries an Indian ISIN."""
    out, seen = [], set()
    name_keys = re.compile(r"issuer|company|partner|institution|organisation|organization|entity", re.I)
    fallback_keys = re.compile(r"^(name|title|displayName|display_title|displayTitle)$", re.I)

    def walk(o):
        if isinstance(o, dict):
            isin = next((v for k, v in o.items() if isinstance(v, str) and ISIN_RE.match(v.upper())
                         and "isin" in k.lower()), None)
            if isin:
                issuer = _pick_name(o, name_keys) or _pick_name(o, fallback_keys)
                key = (isin, issuer)
                if issuer and key not in seen:
                    seen.add(key)
                    y = next((v for k, v in o.items() if re.search(r"yield|xirr|irr|ytm", k, re.I)
                              and isinstance(v, (int, float, str)) and fnum(v) is not None), None)
                    r = next((v for k, v in o.items() if re.search(r"rating", k, re.I) and isinstance(v, str)), None)
                    m = next((v for k, v in o.items() if re.search(r"maturity", k, re.I) and isinstance(v, str)), None)
                    out.append(row(issuer, isin, None, rating=r, yld=y, maturity=m, url=url))
            for v in o.values():
                walk(v)
        elif isinstance(o, list):
            for v in o:
                walk(v)

    for pl in payloads:
        walk(pl)
    return out


def _pick_name(o, rx):
    for k, v in o.items():
        if rx.search(k):
            if isinstance(v, str) and len(v) > 2 and not ISIN_RE.match(v.upper()) and not v.startswith("http"):
                return v
            if isinstance(v, dict):
                n = _pick_name(v, re.compile(r"name|title", re.I))
                if n:
                    return n
    return None


def _slug(s):
    return re.sub(r"[^a-z0-9]+", "-", str(s).lower()).strip("-")


def _ms_to_date(ms):
    try:
        return dt.datetime.fromtimestamp(int(ms) / 1000, dt.timezone(dt.timedelta(hours=5, minutes=30))).date().isoformat()
    except (TypeError, ValueError, OSError):
        return None


def indiabonds():
    hdr = {"Origin": "https://www.indiabonds.com", "Referer": "https://www.indiabonds.com/explore/"}
    out, page = [], 1
    while page <= 20:
        d = get("https://prod-api.indiabonds.com/api/v3/web/bond-list/", headers=hdr,
                params={"page_no": page, "page_size": 500, "sort_by": "yield_high_to_low",
                        "tag_name": "All Bonds"}).json()
        for b in d.get("bond_list") or []:
            out.append(row(b.get("issuer_name") or b.get("issuer"), b.get("isin"), b.get("type_of_bond"),
                           kind=b.get("type_of_bond") or "Bond", rating=b.get("rating_combined"),
                           yld=b.get("yield_value"), coupon=b.get("coupon_rate"), maturity=b.get("maturity_date"),
                           min_inv=b.get("price"), payout=(b.get("frequency") or "").title() or None,
                           url=b.get("url") if str(b.get("url", "")).startswith("http") else None))
        if not (d.get("page_details") or {}).get("next"):
            break
        page += 1
    return out


def upstox():
    """Upstox's NCD shelf (supplied by IndiaBonds)."""
    out, page = [], 0
    while page < 20:
        d = get("https://service.upstox.com/gbsec-r/open/indiabonds/v1/bonds/all",
                params={"page": page, "pageSize": 100}).json()
        items = (d.get("data") or {}).get("bonds") or []
        for b in items:
            out.append(row(b.get("issuerName"), b.get("isin"), None, rating=b.get("creditRating"),
                           yld=b.get("yieldRaw"), maturity=_ms_to_date(b.get("maturityCallDate")),
                           min_inv=b.get("minInvestment"),
                           url=f"https://upstox.com/ncd/{_slug(b.get('issuerName'))}/{b.get('isin')}/"))
        if len(items) < 100:
            break
        page += 1
    return out


def bondscanner():
    d = get("https://loom.bondscanner.com/v1/issuer/ipc", params={"size": 1000, "bond_type": "ALL_BONDS"}).json()
    out = []
    for b in ((d.get("data") or {}).get("data")) or []:
        if str(b.get("state")).upper() != "LIVE" or b.get("isSoldout"):
            continue
        is_ipo = bool(b.get("ipoId"))
        out.append(row(b.get("issuerName"), b.get("isin"), b.get("issuerName"),
                       kind="Public Issue (NCD IPO)" if is_ipo else "Bond", rating=b.get("ratings"),
                       yld=b.get("yield"), maturity=str(b.get("maturityDate") or "")[:10] or None,
                       min_inv=b.get("minInvestmentAmount"), payout=b.get("payoutFrequency"),
                       url=f"https://bondscanner.com/deal-details/{b.get('isin')}/{b.get('id')}"))
    return out


def groww():
    """Groww's bond shelf (supplied by Aspero/Yubi) + its open NCD public issues."""
    out = []
    r = get("https://groww.in/bonds/corporate-bonds", headers={"Accept": "text/html"})
    m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', r.text, re.S)
    if not m:
        raise RuntimeError("Groww page layout changed (no __NEXT_DATA__)")
    pp = json.loads(m.group(1)).get("props", {}).get("pageProps", {})
    for b in pp.get("bonds") or []:
        out.append(row(b.get("name"), b.get("isin"), b.get("name"), rating=b.get("rating"),
                       yld=b.get("yieldPercentage"), tenure=f"{b.get('tenure')}M" if b.get("tenure") else None,
                       min_inv=b.get("minInvestmentAmount"), payout=b.get("payoutType"),
                       url=f"https://groww.in/bonds/{b.get('searchId')}" if b.get("searchId") else None))
    extra = " (more bonds exist than Groww's page shows)" if pp.get("hasNext") else None
    if extra and out:
        out[0]["notes"] = extra
    r = get("https://groww.in/bonds/ipo", headers={"Accept": "text/html"})
    for slug in sorted(set(re.findall(r'href="/bonds/ipo/([a-z0-9-]+)"', r.text))):
        if "ncd" not in slug:          # skip menu links such as /bonds/ipo/closed
            continue
        name = re.sub(r"-(tranche-[a-z0-9]+-)?ncd-.*$", "", slug).replace("-", " ").title()
        out.append(row(name, None, "Public issue", kind="Public Issue (NCD IPO)",
                       url=f"https://groww.in/bonds/ipo/{slug}"))
    return out


def altifi():
    """Altifi (Northern Arc) renders bond cards server-side, 9 per page: walk ?page=1,2,...
    until a page brings no new ISIN (past the end it repeats the last page)."""
    out, seen = [], set()
    for page in range(1, 31):
        r = get("https://altifi.ai/bonds/corporate-bonds", params={"page": page},
                headers={"Accept": "text/html"})
        soup = BeautifulSoup(r.text, "html.parser")
        fresh = 0
        for a in soup.select("a[href*='/bonds/corporate-bonds/']"):
            m = re.search(r"/bonds/corporate-bonds/([a-z0-9-]+)/(IN[A-Z0-9]{10})", a.get("href", ""))
            if not m or m.group(2) in seen:
                continue
            seen.add(m.group(2))
            fresh += 1
            card = a.parent.parent if a.parent is not None and a.parent.parent is not None else a
            parts = card.get_text("|", strip=True).split("|")

            def after(label):
                for i, t in enumerate(parts[:-1]):
                    if t.lower() == label:
                        return parts[i + 1]
                return None
            # card text: <logo letter> | <security> | <rating> | <company> | YTM | ...
            name_txt = a.get_text(strip=True)
            k = parts.index(name_txt) if name_txt in parts else -1
            rating = parts[k - 1] if k > 0 and re.fullmatch(r"(AAA|AA|A|BBB|BB|B|C|D)[+-]?", parts[k - 1]) else None
            tenure = after("tenure")
            out.append(row(a.get_text(strip=True) or m.group(1).replace("-", " ").title(), m.group(2), None,
                           rating=rating, yld=after("ytm"),
                           tenure=tenure.replace(" Months", "M") if tenure else None,
                           payout=after("principal repayment"),
                           url="https://altifi.ai" + a["href"] if a["href"].startswith("/") else a["href"]))
        if not fresh:
            break
    if not out:
        raise RuntimeError("No bonds found on Altifi's page (layout may have changed)")
    return out


EZ_CACHE = DATA / "ezbond_cache.json"
EZ_HDR = {"Accept": "text/html", "User-Agent": "NCD-tracker/1.0 (python-requests)"}  # it refuses scripts posing as Chrome


def _ez_issuer_page(slug):
    """One EZBond company page -> list of row() dicts. Returns ('wait', seconds) when EZBond asks us to slow down."""
    r = _session.get(f"https://ezbond.in/issuer/{slug}", headers=EZ_HDR, timeout=TIMEOUT)
    if r.status_code == 429:
        return "wait", int(fnum(r.headers.get("retry-after")) or 60)
    if r.status_code == 404:
        return "gone", None
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "html.parser")
    h1 = soup.find("h1")
    issuer = re.sub(r"\s+Bonds\s*&\s*NCDs\s*$", "", h1.get_text(" ", strip=True)) if h1 else slug.replace("-", " ").title()
    rows = []
    for tr in soup.select("tr"):
        cells = [c.get_text(" ", strip=True) for c in tr.find_all("td")]
        isin = next((c for c in cells if ISIN_RE.match(c)), None)
        if not isin or len(cells) < 6:
            continue
        i = cells.index(isin)
        rest = cells[i + 1:] + [None] * 4
        rating = re.search(r"(?<![A-Z])(AAA|AA|A|BBB|BB|B|C|D)([+-])?(?![A-Z])",
                           re.sub(r"PP-MLD|MLD", " ", rest[1] or ""))
        rows.append(row(issuer, isin, cells[i - 1] if i else None, kind="Listed bond (trade data)",
                        rating=(rating.group(1) + (rating.group(2) or "")) if rating else rest[1], yld=rest[2],
                        coupon=rest[0], maturity=rest[3], url=f"https://ezbond.in/bond/{slug}-{isin}"))
    return "ok", rows


def ezbond(budget=300):
    """EZBond: an NSE/BSE trade-data site (NOT a selling platform – it says so itself). Reference source only.
    * The full bond list (company + ISIN, ~1,700 bonds) comes from its sitemap: ONE request, always complete.
    * Rating / yield / coupon / maturity come from the company pages. EZBond allows only ~5 pages a minute,
      so those details are kept in data/ezbond_cache.json and only changed or missing companies are re-read,
      at EZBond's pace, for at most `budget` seconds a run. The rest are picked up on the next runs."""
    sm = _session.get("https://ezbond.in/sitemap.xml", headers=EZ_HDR, timeout=TIMEOUT)
    sm.raise_for_status()
    bonds = dict((isin, slug) for slug, isin in
                 re.findall(r"<loc>https://ezbond\.in/bond/([a-z0-9-]+?)-(IN[A-Z0-9]{10})</loc>", sm.text))
    lastmod = dict(re.findall(r"<loc>https://ezbond\.in/issuer/([a-z0-9-]+)</loc>\s*<lastmod>([^<]+)</lastmod>", sm.text))
    if not bonds:
        raise RuntimeError("EZBond sitemap has no bond links (layout may have changed)")

    cache = json.loads(EZ_CACHE.read_text(encoding="utf-8")) if EZ_CACHE.exists() else {}
    cbonds, cfetched = cache.setdefault("bonds", {}), cache.setdefault("fetched", {})
    if not cbonds:            # first time: start from the EZBond rows saved in earlier daily snapshots
        for f in sorted(SNAP.glob("*.csv")):
            try:
                d = pd.read_csv(f, dtype={"isin": str})
            except Exception:  # noqa: BLE001
                continue
            d = d[d["platform"].astype(str).str.startswith("EZBond")]
            for rec in d.to_dict("records"):
                rec = {k: (None if isinstance(v, float) and pd.isna(v) else v) for k, v in rec.items()}
                if rec.get("isin"):
                    cbonds[rec["isin"]] = {k: rec.get(k) for k in row("x").keys()} | {"notes": None}
                    m = re.search(r"/bond/([a-z0-9-]+?)-IN[A-Z0-9]{10}", str(rec.get("url") or ""))
                    if m:
                        cfetched[m.group(1)] = f.stem

    slugs = sorted(set(bonds.values()) | set(lastmod))
    missing = {s for i, s in bonds.items() if i not in cbonds}
    def priority(s):          # 0 = has bonds we know nothing about, 1 = page changed since we read it, 2 = oldest read
        if s in missing:
            return (0, "")
        if lastmod.get(s, "")[:10] > cfetched.get(s, ""):
            return (1, cfetched.get(s, ""))
        return (2, cfetched.get(s, ""))
    todo = sorted(slugs, key=priority)
    todo = [s for s in todo if priority(s)[0] < 2] + [s for s in todo if priority(s)[0] == 2 and
            cfetched.get(s, "") < (dt.date.today() - dt.timedelta(days=14)).isoformat()]

    end, read, today = time.time() + budget, 0, dt.date.today().isoformat()
    queue = list(todo)
    while queue and time.time() < end:
        slug = queue[0]
        try:
            status, val = _ez_issuer_page(slug)
        except Exception:  # noqa: BLE001
            queue.pop(0)
            continue
        if status == "wait":
            if time.time() + min(val, 65) >= end:
                break
            time.sleep(min(val, 65) + 1)
            continue
        queue.pop(0)
        read += 1
        cfetched[slug] = today
        for r in (val or []):
            cbonds[r["isin"]] = r
            bonds.setdefault(r["isin"], slug)
        time.sleep(1)
    EZ_CACHE.write_text(json.dumps(cache, ensure_ascii=False, indent=0), encoding="utf-8")

    out, bare = [], 0
    for isin, slug in sorted(bonds.items()):
        r = cbonds.get(isin)
        if r:
            out.append(dict(r, url=f"https://ezbond.in/bond/{slug}-{isin}", notes=None))
        else:
            bare += 1
            out.append(row(slug.replace("-", " ").title(), isin, kind="Listed bond (trade data)",
                           url=f"https://ezbond.in/bond/{slug}-{isin}"))
    note = f"{len(bonds)} bonds from sitemap; {read} company pages refreshed"
    if queue:
        note += f"; {len(queue)} left for the next runs (EZBond allows ~5 pages a minute)"
    if bare:
        note += f"; {bare} bonds without rating/yield yet"
    out[0]["notes"] = note
    return out


# --------------------------------------------------------------------------- #
# Platforms added 22-Dec-2026 (from SEBI's official list of registered bond platforms)
# --------------------------------------------------------------------------- #
def _browser_json(url, match, scrolls=12, wait=6000, js=None, raw=False, until=None):
    """Open the page in a hidden browser (as a visitor would) and return the JSON the page itself loads
    from addresses containing `match`. Used for sites whose bond list only appears inside a browser."""
    from playwright.sync_api import sync_playwright
    got = []
    with sync_playwright() as p:
        b = p.chromium.launch(headless=True)
        pg = b.new_page(user_agent=UA, viewport={"width": 1400, "height": 900})

        def on(r):
            if match in r.url:
                try:
                    got.append(r.text() if raw else r.json())
                except Exception:  # noqa: BLE001
                    pass
        pg.on("response", on)
        pg.goto(url, wait_until="domcontentloaded", timeout=90000)
        pg.wait_for_timeout(wait)
        if js:
            try:
                pg.evaluate(js)
                pg.wait_for_timeout(4000)
            except Exception:  # noqa: BLE001
                pass
        for _ in range(scrolls):
            pg.mouse.wheel(0, 5000)
            pg.wait_for_timeout(900)
        if until:                       # keep waiting (up to ~30 s) for the reply that carries the bond list
            for _ in range(30):
                if any(until(g) for g in got):
                    break
                pg.wait_for_timeout(1000)
        b.close()
    if not got:
        raise RuntimeError("page loaded but its bond list did not arrive (site may have changed)")
    return got


def _next_data(html_text):
    m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', html_text, re.S)
    return json.loads(m.group(1)) if m else {}


def _rating_txt(cr):
    if isinstance(cr, list) and cr:
        cr = cr[0]
    if isinstance(cr, dict):
        return " ".join(filter(None, [cr.get("agency_display_name") or cr.get("agency"), cr.get("rating")])).strip()
    return cr


def bondskart():
    """BondsKart (JM Financial): the sitemap lists every live bond page; each page carries the details."""
    from concurrent.futures import ThreadPoolExecutor
    sm = get("https://bondskart.com/sitemap.xml", headers={"Accept": "application/xml"}).text
    urls = [u for u in re.findall(r"<loc>\s*([^<]+?)\s*</loc>", sm) if "/bonds/" in u or "/issue/" in u]

    def one(u):
        slug = u.rstrip("/").split("/")[-1]
        isin = slug.rsplit("_", 1)[-1] if "_" in slug else None
        isin = isin if isin and ISIN_RE.match(isin.upper()) else None
        guess = re.sub(r"[-_]", " ", re.sub(r"^.*?-by-", "", slug.rsplit("_", 1)[0])).title()
        try:
            sd = (_next_data(get(u, headers={"Accept": "text/html"}).text).get("props", {})
                  .get("pageProps", {}).get("securityData") or {})
        except Exception:  # noqa: BLE001
            sd = {}
        iss = sd.get("issuer")
        issuer = (iss.get("name") if isinstance(iss, dict) else iss) or guess
        cpn = next((v for k, v in sd.items() if "coupon" in k.lower() and isinstance(v, (int, float))), None)
        ytm = sd.get("ytm")
        return row(issuer, isin, sd.get("name") or slug,
                   kind="Public Issue (NCD IPO)" if "/issue/" in u else (sd.get("assetClass") or "Bond"),
                   rating=_rating_txt(sd.get("creditRatings")), yld=ytm * 100 if isinstance(ytm, (int, float)) and ytm < 1 else ytm,
                   coupon=cpn * 100 if isinstance(cpn, (int, float)) and cpn < 1 else cpn, maturity=sd.get("maturityDate"),
                   min_inv=sd.get("minimumInvestment"), payout=sd.get("paymentFrequencyPeriod"), url=u)
    with ThreadPoolExecutor(4) as ex:
        return list(ex.map(one, urls))


def _nuxt(html_text):
    """Decode Nuxt 3's __NUXT_DATA__ (a flat list where values point to other indexes)."""
    m = re.search(r'<script[^>]*id="__NUXT_DATA__"[^>]*>(.*?)</script>', html_text, re.S)
    if not m:
        return {}
    data, memo = json.loads(m.group(1)), {}
    wrappers = ("Reactive", "ShallowReactive", "Ref", "ShallowRef", "EmptyRef", "Set", "Map", "Date", "Object")

    def res(i):
        if i in memo:
            return memo[i]
        x = data[i]
        if isinstance(x, list):
            if x and isinstance(x[0], str) and x[0] in wrappers and len(x) <= 2:
                memo[i] = res(x[1]) if len(x) > 1 and isinstance(x[1], int) else None
                return memo[i]
            out = []
            memo[i] = out
            out.extend(res(j) if isinstance(j, int) else j for j in x)
            return out
        if isinstance(x, dict):
            out = {}
            memo[i] = out
            for k, v in x.items():
                out[k] = res(v) if isinstance(v, int) else v
            return out
        return x
    return res(0)


def equirize():
    root = _nuxt(get("https://www.equirize.com/products/explore", headers={"Accept": "text/html"}).text)
    lst = ((root.get("data") or {}).get("bonds-listings") or {}).get("listings") or []
    if not lst:
        raise RuntimeError("bond list not found on the explore page (site may have changed)")
    out = []
    for L in lst:
        ins = L.get("instrument") or {}
        isin = ins.get("isin")
        out.append(row(ins.get("issuerName") or ins.get("name"), isin, ins.get("name"), kind=ins.get("category") or "Bond",
                       rating=ins.get("creditRating"), yld=L.get("listedYield"), maturity=ins.get("maturityDate"),
                       min_inv=L.get("minInvestment"), payout=ins.get("couponFrequency"),
                       url=f"https://www.equirize.com/products/bonds/{isin}-{_slug(ins.get('issuerName') or '')}"))
    return out


def incred_money():
    """InCred Money / Biddeasy (Oro Financial): public bond feed; only 'live' deals are taken."""
    d = get("https://api.biddeasy.com/orobonds/bonds/?payload1=",
            headers={"Origin": "https://www.biddeasy.com", "Referer": "https://www.biddeasy.com/"}).json().get("data") or []
    out = []
    for b in d:
        if str(b.get("category")).lower() != "live" or b.get("isActive") is False:
            continue
        kind = {"ipo": "Public Issue (NCD IPO)", "mld": "MLD"}.get(str(b.get("productType")).lower(), "Bond")
        out.append(row(b.get("issuer"), b.get("ISIN"), b.get("displayName") or b.get("productName"), kind=kind,
                       rating=b.get("rating"), yld=b.get("baseXirr"), coupon=b.get("couponRate"),
                       maturity=b.get("maturityDate"), min_inv=b.get("minAmt"), payout=b.get("couponType"),
                       url="https://www.incredmoney.com/"))
    return out


def bondvue():
    r = get("https://bondvue.com/bondvue_api/api/bond_universe.php", headers={"Referer": "https://bondvue.com/"})
    d = json.loads(r.content.decode("utf-8-sig")).get("result") or []
    pick = lambda b, rx: next((v for k, v in b.items() if re.search(rx, k, re.I) and v not in (None, "")), None)  # noqa: E731
    return [row(b.get("issuer"), b.get("isin"), b.get("plan"), kind="Bond", rating=pick(b, r"rating"),
                yld=pick(b, r"yield|ytm|xirr"), coupon=pick(b, r"coupon"), maturity=b.get("redemption_date"),
                min_inv=b.get("face_value"), url="https://bondvue.com/explore_new_ind") for b in d]


def allvest():
    d = post("https://bonds-api.allvest.co/api/v1/bonds/getAllBondsUser", json={},
             headers={"Origin": "https://www.allvest.co", "Referer": "https://www.allvest.co/"}).json()
    lst = (d.get("data") or {}).get("data") or []
    pick = lambda b, rx: next((v for k, v in b.items() if re.search(rx, k, re.I) and v not in (None, "")), None)  # noqa: E731
    return [row(b.get("name"), b.get("isin"), b.get("bond_short_name"), kind="Bond", rating=pick(b, r"rating"),
                yld=pick(b, r"yield|ytm|xirr"), coupon=pick(b, r"coupon"), maturity=b.get("maturity_date"),
                payout=b.get("ip_frequency"), url=f"https://www.allvest.co/new-bond-details/{b.get('isin')}") for b in lst]


def bondbazaar():
    """Bondbazaar: live offers need a login, but its home page carries a public 'Available Bonds' list
    (PSU, NBFC, tax-free and G-Sec bonds with ISIN, yield, coupon, minimum investment and tenure).
    Gold bonds (SGB) and bond ETFs are skipped."""
    soup = BeautifulSoup(get("https://www.bondbazaar.com/", headers={"Accept": "text/html"}).text, "html.parser")
    out = []
    for art in soup.find_all("article"):
        txt = " ".join(art.get_text(" ", strip=True).split())
        m = re.search(r"ISIN:\s*(IN[A-Z0-9]{10})", txt)
        h3 = art.find_previous("h3")
        cat = re.sub(r"\s*Available Bonds\s*$", "", h3.get_text(" ", strip=True)) if h3 else ""
        if not m or m.group(1).startswith("INF") or cat.upper().startswith("SGB"):
            continue
        h4 = art.find("h4")
        name = h4.get_text(" ", strip=True) if h4 else ""
        f = lambda lbl: (re.search(lbl + r":\s*([^.]+(?:\.\d+)?)\.", txt) or [None, None])[1]  # noqa: E731
        mi = f("Minimum investment")
        out.append(row(name, m.group(1), name, kind=cat or "Bond", yld=f("Yield"), coupon=f("Coupon rate"),
                       tenure=f("Tenure"), payout=f("Interest payment"),
                       min_inv=re.sub(r",(\d\d)$", r".\1", mi).replace(",", "") if mi and mi != "NA" else None,
                       url="https://www.bondbazaar.com/"))
    if not out:
        raise RuntimeError("No bonds found in Bondbazaar's home-page list (layout may have changed)")
    return out


def bondsmart():
    out, page = [], 1
    while page <= 20:
        d = get("https://api.bondsmart.com/v1/api/opportunities", params={"page": page, "perPage": 50, "search": ""},
                headers={"Origin": "https://www.bondsmart.com", "Referer": "https://www.bondsmart.com/"}).json().get("data") or {}
        for b in d.get("bonds") or []:
            out.append(row(b.get("issuerName") or b.get("name"), b.get("isin"), b.get("name"),
                           kind=(b.get("issueType") or "Bond").strip(), rating=" ".join(filter(None, [b.get("ratingAgency"), b.get("rating")])),
                           yld=b.get("yieldToMaturity"), coupon=b.get("coupenRate"),
                           maturity=(b.get("dateOfMaturity") or "")[:10] or None, min_inv=b.get("minInvestment"),
                           payout=b.get("coupenFrequency"), url="https://www.bondsmart.com/"))
        pg = d.get("pagination") or {}
        if page >= (pg.get("totalPages") or 1):
            break
        page += 1
    return out


def meradhan():
    """MeraDhan (Bondnest): /bonds/page/N, 9 bonds per page; data sits in the page's embedded payload."""
    out, seen, page, pages = [], set(), 1, 1
    while page <= min(pages, 30):
        t = get(f"https://www.meradhan.co/bonds{'' if page == 1 else f'/page/{page}'}", headers={"Accept": "text/html"}).text
        t = t.replace('\\"', '"')
        m = re.search(r'"meta":\{"total":(\d+),"page":\d+,"limit":\d+,"totalPages":(\d+)', t)
        if m:
            pages = int(m.group(2))
        for blk in re.split(r'\{"id":\d+,"isin":', t)[1:]:
            isin = blk[1:13]
            if not ISIN_RE.match(isin) or isin in seen:
                continue
            g = lambda k: (re.search(rf'"{k}":"([^"]*)"', blk[:6000]) or [None, None])[1]  # noqa: E731
            name = g("bondName")
            if not name:
                continue
            seen.add(isin)
            cpn = re.search(r'"couponRate":"?([\d.]+)', blk[:6000])
            out.append(row(name, isin, g("instrumentName"), kind=g("bondType") or "Bond",
                           rating=g("creditRating") or g("rating"), coupon=cpn.group(1) if cpn else None,
                           maturity=(g("maturityDate") or "")[:10] or None,
                           url=f"https://www.meradhan.co/bonds/detail/{isin}"))
        page += 1
    return out


def mybond():
    s = BeautifulSoup(get("https://www.mybond.in/", headers={"Accept": "text/html"}).text, "html.parser")
    out = []
    for card in s.select(".investment-card"):
        img = card.select_one("img[src*='/logo/']")
        isin = re.search(r"/logo/(IN[A-Z0-9]{10})", img["src"]).group(1) if img else None
        name = card.select_one(".company-name")
        txt = card.get_text("|", strip=True)
        parts = txt.split("|")
        rating = next((p for p in parts if re.fullmatch(r"(AAA|AA|A|BBB|BB|B|C|D)[+-]?", p)), None)
        y = re.search(r"\|([\d.]+)\|%\|Yield", txt)
        c = re.search(r"Interest Rate\|([\d.]+)%", txt)
        a = card.find_parent("a")
        out.append(row(name.get_text(strip=True) if name else "", isin, None, kind="Bond", rating=rating,
                       yld=y.group(1) if y else None, coupon=c.group(1) if c else None,
                       url="https://www.mybond.in/" + a["href"].lstrip("/") if a and a.get("href") else "https://www.mybond.in/"))
    return out


def chola():
    """Chola Securities: the /bonds marketplace links each bond's detail page, which states the ISIN."""
    s = BeautifulSoup(get("https://www.cholasecurities.com/bonds", headers={"Accept": "text/html"}).text, "html.parser")
    links = sorted({a["href"] for a in s.find_all("a", href=True) if "/bond-details/" in a["href"]})
    out = []
    for h in links:
        u = h if h.startswith("http") else "https://www.cholasecurities.com" + h
        t = get(u, headers={"Accept": "text/html"}).text
        m = re.search(r"bd-identity-name'>([^<]+).*?ISIN\s*(IN[A-Z0-9]{10})", t, re.S) or \
            re.search(r'"identifier":\s*"(IN[A-Z0-9]{10})"', t)
        if not m:
            continue
        issuer, isin = (m.group(1).strip(), m.group(2)) if m.lastindex == 2 else (None, m.group(1))
        title = BeautifulSoup(t, "html.parser").title
        if not issuer:
            issuer = re.sub(r"\s+\d.*$", "", title.get_text(strip=True)) if title else h.split("/")[-2].replace("-", " ").title()
        y = re.search(r"Yield[^0-9]{0,80}?([\d.]+)\s*%", t)
        out.append(row(issuer, isin, title.get_text(strip=True)[:120] if title else None, kind="Bond",
                       yld=y.group(1) if y else None, url=u))
    return out


def aspero():
    pays = _browser_json("https://www.aspero.in/invest/explore", "bond-listing?page", scrolls=20)
    out, seen = [], set()
    for d in pays:
        for b in d.get("items") or []:
            if b.get("isin") in seen:
                continue
            seen.add(b.get("isin"))
            out.append(row(b.get("name"), b.get("isin"), b.get("name"), kind=b.get("category") or "Bond",
                           rating=" ".join(filter(None, [b.get("credit_rating_agency"), b.get("credit_rating")])),
                           yld=b.get("listed_yield"), coupon=b.get("coupon_rate"), maturity=b.get("maturity_date"),
                           min_inv=b.get("min_investment"), payout=b.get("interest_payment_frequency"),
                           url=f"https://www.aspero.in/invest/bond/{_slug(b.get('name'))}/{str(b.get('isin')).lower()}"))
    return out


def motilal_oswal():
    pays = _browser_json("https://bonds.motilaloswal.com/explore-bonds", "getDIYStocksheet", scrolls=4)
    out, seen = [], set()
    for d in pays:
        for b in d.get("Result") or []:
            if b.get("isin") in seen:
                continue
            seen.add(b.get("isin"))
            pick = lambda rx: next((v for k, v in b.items() if re.search(rx, k, re.I) and v not in (None, "", "N.A.", 0, 0.0)), None)  # noqa: E731
            out.append(row(b.get("securityName"), b.get("isin"), b.get("securityName"), kind=b.get("securityType") or "Bond",
                           rating=pick(r"rating"), yld=pick(r"yield|ytm"), coupon=b.get("couponRate"),
                           maturity=pick(r"maturity"), min_inv=b.get("faceValue"), payout=b.get("ipFrequency"),
                           url="https://bonds.motilaloswal.com/explore-bonds"))
    return out


def pb_money():
    pays = _browser_json("https://www.pbmoney.com/quotes", "discovery/quotes", scrolls=6)
    out, seen = [], set()
    for d in pays:
        for b in ((d.get("response") or {}).get("data") or {}).get("list") or []:
            if b.get("item_type") != "asset" or b.get("isin") in seen:
                continue
            seen.add(b.get("isin"))
            out.append(row(b.get("partner_name") or b.get("asset_name") or b.get("header"), b.get("isin"), b.get("asset_name"),
                           kind=b.get("category") or "Bond", rating=b.get("rating"), yld=b.get("pre_tax_yield") or b.get("yield_diff"),
                           maturity=b.get("maturity_date"), tenure=f"{b.get('tenure')}M" if b.get("tenure") else None,
                           url="https://www.pbmoney.com/quotes"))
    return out


def bonds_partners():
    pays = _browser_json("https://www.bondspartners.com/AvailableOffers.aspx", "pagename=availableoffers", scrolls=2,
                         js="() => { try { jQuery('table.dataTable').DataTable().page.len(500).draw(); } catch (e) {} }")
    out, seen = [], set()
    for d in pays:
        for b in d.get("data") or []:
            if b.get("ISIN") in seen:
                continue
            seen.add(b.get("ISIN"))
            name = b.get("SecurityName") or ""
            issuer = re.sub(r"^[\d.]+%\s*", "", re.split(r"\s+\d{1,2}-[A-Z]{3}-\d{4}|\(", name)[0]).strip()
            out.append(row(issuer, b.get("ISIN"), name, kind="Bond", rating=b.get("Rating"), yld=b.get("Yield"),
                           coupon=b.get("CouponRate"), maturity=b.get("MaturityDate"), payout=b.get("FrequencyOfInterestText"),
                           url="https://www.bondspartners.com/AvailableOffers.aspx"))
    return out


class NeedsLogin(Exception):
    pass


class NoPublicListing(Exception):
    pass


def page_watch(name, url, note):
    """For platforms with no machine-readable bond shelf: alert when the page text changes."""
    def _run():
        r = get(url, headers={"Accept": "text/html"})
        text = BeautifulSoup(r.text, "html.parser").get_text(" ", strip=True)
        text = re.sub(r"\s+", " ", text)
        digest = hashlib.sha256(text.encode()).hexdigest()
        state = json.loads(PAGEWATCH_FILE.read_text("utf-8")) if PAGEWATCH_FILE.exists() else {}
        prev = state.get(name, {})
        changed = bool(prev) and prev.get("hash") != digest
        state[name] = {"hash": digest, "checked": TODAY, "url": url,
                       "last_changed": TODAY if changed or not prev else prev.get("last_changed")}
        PAGEWATCH_FILE.write_text(json.dumps(state, indent=1), "utf-8")
        msg = (f"{note} PAGE CHANGED since last run – check {url}" if changed
               else f"{note} (watching {url} for changes)")
        raise NoPublicListing(msg)
    return _run


TODAY = os.environ.get("NCD_DATE") or dt.date.today().isoformat()  # NCD_DATE only for testing

# name -> (adapter, website)
PLATFORMS = {
    "Jiraaf": (jiraaf, "https://www.jiraaf.com/active/opportunities"),
    "Tippsons (TheFixedIncome)": (tipsons, "https://www.thefixedincome.com/bonds"),
    "Stable Money": (stable_money, "https://stablebonds.in/"),
    "BondsIndia (Digifinn)": (bondsindia, "https://digifinn.com/bonds"),
    "GRIP": (grip, "https://www.gripinvest.in/bonds/explore"),
    "IDBI Capital": (page_watch("IDBI Capital", "https://idbicapital.com/ipo-distribution.html",
                                "No public live-bond list on IDBI Capital's site."),
                     "https://idbicapital.com/ipo-distribution.html"),
    "Phillip Capital": (phillip_capital, "https://classplus.phillipcapital.in/FixedIncome/IPO"),
    "Wint Wealth": (wint_wealth, "https://www.wintwealth.com/bonds/listing/"),
    "Liquid Loans": (page_watch("Liquid Loans", "https://www.liquiloans.com/",
                                "LiquiLoans (P2P) has paused new transactions since 16-Aug-2024."),
                     "https://www.liquiloans.com/"),
    "Golden Pi": (golden_pi, "https://goldenpi.com/corporate-bonds"),
    "SMEST": (smest, "https://smest.in/explore-bonds"),
    # added 11-Dec-2026
    "IndiaBonds": (indiabonds, "https://www.indiabonds.com/explore/"),
    "Upstox": (upstox, "https://upstox.com/ncd/explore/"),
    "BondScanner": (bondscanner, "https://bondscanner.com/"),
    "Groww": (groww, "https://groww.in/bonds/corporate-bonds"),
    "Altifi": (altifi, "https://altifi.ai/bonds/corporate-bonds"),
    # added 22-Dec-2026 – from SEBI's official list of registered bond platforms (platform_watch.py)
    "BondsKart (JM Financial)": (bondskart, "https://bondskart.com/browse"),
    "Aspero": (aspero, "https://www.aspero.in/invest/explore"),
    "Equirize": (equirize, "https://www.equirize.com/products/explore"),
    "PB Money": (pb_money, "https://www.pbmoney.com/quotes"),
    "MeraDhan (Bondnest)": (meradhan, "https://www.meradhan.co/bonds"),
    "Motilal Oswal": (motilal_oswal, "https://bonds.motilaloswal.com/explore-bonds"),
    "MyBond": (mybond, "https://www.mybond.in/"),
    "Bonds Partners": (bonds_partners, "https://www.bondspartners.com/AvailableOffers.aspx"),
    "Chola Securities": (chola, "https://www.cholasecurities.com/bonds"),
    "BondSmart": (bondsmart, "https://www.bondsmart.com/"),
    "BondVue": (bondvue, "https://bondvue.com/explore_new_ind"),
    "InCred Money (Biddeasy)": (incred_money, "https://www.incredmoney.com/"),
    "Allvest": (allvest, "https://www.allvest.co/bonds/explore"),
    # added 24-Dec-2026
    "Bondbazaar (public list)": (bondbazaar, "https://www.bondbazaar.com/"),
    # added 12-Dec-2026 – market-data reference (NSE RFQ trades), not a place to sell bonds
    "EZBond (NSE trades)": (ezbond, "https://ezbond.in/bonds"),
    "Capri Global": (page_watch("Capri Global", "https://www.capriloans.in/investors/",
                                "Capri Global is a lender/NCD issuer, not a bond platform – also tracked as a watched issuer."),
                     "https://www.capriloans.in/investors/"),
    "FinStars": (lambda: (_ for _ in ()).throw(NoPublicListing(
        "FinStars Capital is an NCD issuer, not a bond platform – tracked as a watched issuer across all platforms.")),
        "https://www.wintwealth.com/bonds/issuer/finstars-capital-limited/"),
}


# --------------------------------------------------------------------------- #
# Issuer identity
# --------------------------------------------------------------------------- #
STOP = {"limited", "ltd", "private", "pvt", "the", "co", "company", "corp", "corporation", "inc", "bonds", "bond",
        "ncd", "plc", "llp"}


def norm_name(name):
    s = html.unescape(str(name or "")).lower().replace("&", " and ")
    s = re.sub(r"[^a-z0-9 ]+", " ", s)
    toks = [t for t in s.split() if t not in STOP]
    return " ".join(toks)


MONTHS = r"(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*"


def clean_name(name):
    s = html.unescape(str(name or "")).strip()
    s = re.sub(r"^GPID\d+\.", "", s, flags=re.I)                        # GoldenPi file-name prefix
    s = re.sub(r"_\d+$", "", s)                                          # "Limited_1"
    s = re.sub(r"(\s*\(\d+\))+$", "", s)                                 # "(3) (1) (1)"
    s = re.sub(r"\s*\(P\).*$", "", s)                                    # "(P) Call :"
    s = re.sub(r"\s+Call\s*:?.*$", "", s, flags=re.I)
    s = re.sub(rf"\s+\d{{1,2}}[\s/-]*{MONTHS}[\s/-]*\d{{2,4}}.*$", "", s, flags=re.I)  # trailing dates
    s = re.sub(rf"\s+{MONTHS}\.?\s*['’`]?\s?\d{{2,4}}$", "", s, flags=re.I)              # "Sep '29", "Aug ’29"
    return re.sub(r"\s+", " ", s).strip(" .")


def _display_score(n):
    legal = bool(re.search(r"(?i)\b(limited|ltd|bank|corporation|board|authority|government|fund)\b", n))
    junk = bool(re.search(r"\d|_|:", n))
    return (legal, not junk, len(n))


def assign_issuer_keys(df, history):
    """Group rows that belong to the same issuer.

    Two rows are the same issuer if they share the ISIN issuer code (first 7 chars of an Indian ISIN:
    IN + E + 4-char company code) OR the same normalised name.  Rows without an ISIN (NCD IPOs) are
    attached by name, or by a unique name-prefix match ("akme fintrade" ~ "akme fintrade india").
    The key is kept stable across days by reusing the key already stored in history."""
    df["issuer"] = df["issuer"].map(clean_name)
    df["issuer_norm"] = df["issuer"].map(norm_name)
    parent = {}

    def find(x):
        parent.setdefault(x, x)
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    def has_isin(v):
        return isinstance(v, str) and bool(ISIN_RE.match(v))

    for k, h in history.items():
        find("H:" + k)
        if not k.startswith("NAME:"):
            union("H:" + k, "P:" + k)
        for n in h.get("aliases", []):
            if norm_name(n):
                union("H:" + k, "N:" + norm_name(n))
    for isin, n in zip(df["isin"], df["issuer_norm"]):
        if n:
            find("N:" + n)
        if has_isin(isin):
            union("P:" + isin[:7], "N:" + n) if n else find("P:" + isin[:7])

    # names that are still on their own (no ISIN anywhere): try a unique prefix match
    grouped_names = {x[2:] for x in list(parent) if x.startswith("N:")}
    for n in grouped_names:
        members = [x for x in parent if find(x) == find("N:" + n)]
        if any(m.startswith(("P:", "H:")) for m in members):
            continue
        cands = {find("N:" + o) for o in grouped_names
                 if o != n and len(min(o, n, key=len).split()) >= 2 and (o.startswith(n) or n.startswith(o))}
        if len(cands) == 1:
            union(cands.pop(), "N:" + n)

    groups = {}
    for x in list(parent):
        groups.setdefault(find(x), []).append(x)

    def canonical(root):
        members = groups[root]
        hist = sorted((history[m[2:]].get("first_seen", "9999"), m[2:]) for m in members if m.startswith("H:"))
        if hist:
            return hist[0][1], [k for _, k in hist[1:]]
        pref = sorted(m[2:] for m in members if m.startswith("P:"))
        if pref:
            return pref[0], []
        return "NAME:" + sorted(m[2:] for m in members if m.startswith("N:"))[0], []

    root_key, merges = {}, {}
    for root in groups:
        key, extra = canonical(root)
        root_key[root] = key
        for e in extra:
            merges[e] = key
    # fold history entries that turned out to be the same issuer into one
    for old, new in merges.items():
        if old in history and new in history and old != new:
            h_old, h_new = history.pop(old), history[new]
            h_new["aliases"] = sorted(set(h_new.get("aliases", [])) | set(h_old.get("aliases", [])))
            h_new["first_seen"] = min(h_new.get("first_seen", TODAY), h_old.get("first_seen", TODAY))
            for p, ph in h_old.get("platforms", {}).items():
                cur = h_new["platforms"].get(p)
                if not cur:
                    h_new["platforms"][p] = ph
                else:
                    cur["first_seen"] = min(cur.get("first_seen", TODAY), ph.get("first_seen", TODAY))
                    cur["last_seen"] = max(cur.get("last_seen", ""), ph.get("last_seen", ""))
                    cur["active"] = cur.get("active") or ph.get("active")

    def key_for(isin, n):
        node = ("P:" + isin[:7]) if has_isin(isin) else ("N:" + n)
        return root_key[find(node)]

    df["issuer_key"] = [key_for(i, n) for i, n in zip(df["isin"], df["issuer_norm"])]
    # display name: keep the one already in history (stable reports); otherwise the spelling used by
    # the most platforms, preferring full legal names ("... Limited") without stray digits.
    best = {}
    for k, sub in df.groupby("issuer_key"):
        if history.get(k, {}).get("name"):
            best[k] = history[k]["name"]
            continue
        votes = sub.groupby("issuer_norm")["platform"].nunique().to_dict()
        best[k] = max(sub["issuer"].unique(),
                      key=lambda n: (_display_score(n)[:2], votes.get(norm_name(n), 0), not n.isupper(), len(n)))
    df["issuer_name"] = df["issuer_key"].map(best)
    return df


# --------------------------------------------------------------------------- #
# Main run
# --------------------------------------------------------------------------- #
def run(only=None):
    for d in (DATA, SNAP, REPORTS):
        d.mkdir(parents=True, exist_ok=True)

    history = json.loads(HISTORY_FILE.read_text("utf-8")) if HISTORY_FILE.exists() else {}
    first_run = not history

    rows, status = [], []
    for pname, (fn, site) in PLATFORMS.items():
        if only and only.lower() not in pname.lower():
            continue
        t0 = time.time()
        try:
            got = fn()
            for r in got:
                r["platform"] = pname
            rows.extend(got)
            status.append({"platform": pname, "status": "OK", "bonds": len(got),
                           "issuers": len({norm_name(r["issuer"]) for r in got}), "note": "",
                           "website": site, "secs": round(time.time() - t0, 1)})
            print(f"  ✓ {pname:28s} {len(got):4d} bonds")
        except NoPublicListing as e:
            status.append({"platform": pname, "status": "NO PUBLIC LISTING", "bonds": 0, "issuers": 0,
                           "note": str(e), "website": site, "secs": round(time.time() - t0, 1)})
            print(f"  – {pname:28s} {e}")
        except NeedsLogin as e:
            status.append({"platform": pname, "status": "LOGIN NEEDED", "bonds": 0, "issuers": 0,
                           "note": str(e), "website": site, "secs": round(time.time() - t0, 1)})
            print(f"  ! {pname:28s} {e}")
        except Exception as e:  # noqa: BLE001
            status.append({"platform": pname, "status": "ERROR", "bonds": 0, "issuers": 0,
                           "note": f"{type(e).__name__}: {e}"[:300], "website": site,
                           "secs": round(time.time() - t0, 1)})
            print(f"  ✗ {pname:28s} ERROR {e}")
            traceback.print_exc(limit=2)

    ok_platforms = {s["platform"] for s in status if s["status"] == "OK"}
    df = pd.DataFrame(rows)
    if df.empty:
        print("No data collected from any platform.")
        return 1
    df = df[df["issuer"].astype(str).str.strip() != ""].copy()
    df = assign_issuer_keys(df, history)
    df.insert(0, "date", TODAY)
    df.to_csv(SNAP / f"{TODAY}.csv", index=False, encoding="utf-8-sig")

    # ---------------- diff against history ----------------
    today_pairs = df.groupby(["issuer_key", "platform"]).size().to_dict()
    # A platform scanned for the very first time is a baseline: its whole shelf is not "news".
    known_platforms = {p for h in history.values() for p in h.get("platforms", {})}
    new_platforms = (ok_platforms - known_platforms) if history else set()
    if new_platforms:
        print(f"  first scan (baseline) of: {', '.join(sorted(new_platforms))}")
    new_overall, new_on_platform, baseline_new = [], [], []
    for (k, p), n in today_pairs.items():
        h = history.get(k)
        if h is None:
            k_plats = {pp for (kk, pp) in today_pairs if kk == k}
            target = baseline_new if k_plats <= new_platforms else new_overall
            if k not in target:
                target.append(k)
        elif p not in h.get("platforms", {}) and p not in new_platforms:
            new_on_platform.append((k, p))

    dropped = []
    for k, h in history.items():
        for p, ph in h.get("platforms", {}).items():
            if p in ok_platforms and ph.get("active") and (k, p) not in today_pairs:
                dropped.append((k, p, ph.get("first_seen"), ph.get("last_seen")))

    # update history
    for k, sub in df.groupby("issuer_key"):
        h = history.setdefault(k, {"name": sub["issuer_name"].iloc[0], "first_seen": TODAY,
                                   "aliases": [], "platforms": {}})
        h["aliases"] = sorted(set(h["aliases"]) | set(sub["issuer"]))
        h["last_seen"] = TODAY
        for p in sub["platform"].unique():
            ph = h["platforms"].setdefault(p, {"first_seen": TODAY})
            ph["last_seen"] = TODAY
            ph["active"] = True
    for k, p, *_ in dropped:
        history[k]["platforms"][p]["active"] = False
    HISTORY_FILE.write_text(json.dumps(history, indent=1, ensure_ascii=False), "utf-8")

    # ---------------- build report tables ----------------
    platforms_order = [p for p in PLATFORMS if p in ok_platforms]

    def platforms_of(k):
        return ", ".join(sorted(df.loc[df["issuer_key"] == k, "platform"].unique()))

    def best_yield(k):
        v = df.loc[df["issuer_key"] == k, "yield_pct"].dropna()
        return v.max() if len(v) else None

    def ratings_of(k):
        v = df.loc[df["issuer_key"] == k, "rating"].dropna().astype(str)
        v = [x for x in v if x.strip()]
        return v[0] if v else None

    new_rows = []
    for k in new_overall:
        new_rows.append({"Issuer": df.loc[df["issuer_key"] == k, "issuer_name"].iloc[0],
                         "Change": "NEW ISSUER – never seen before" if not first_run else "baseline (first run)",
                         "Listed on": platforms_of(k), "# platforms": df.loc[df["issuer_key"] == k, "platform"].nunique(),
                         "Best yield %": best_yield(k), "Rating": ratings_of(k),
                         "ISIN prefix": k if not k.startswith("NAME:") else ""})
    for k in baseline_new:
        new_rows.append({"Issuer": df.loc[df["issuer_key"] == k, "issuer_name"].iloc[0],
                         "Change": f"Only on newly added platform ({platforms_of(k)}) – first scan, baseline",
                         "Listed on": platforms_of(k), "# platforms": df.loc[df["issuer_key"] == k, "platform"].nunique(),
                         "Best yield %": best_yield(k), "Rating": ratings_of(k),
                         "ISIN prefix": k if not k.startswith("NAME:") else ""})
    for k, p in new_on_platform:
        new_rows.append({"Issuer": df.loc[df["issuer_key"] == k, "issuer_name"].iloc[0],
                         "Change": f"Newly listed on {p}", "Listed on": platforms_of(k),
                         "# platforms": df.loc[df["issuer_key"] == k, "platform"].nunique(),
                         "Best yield %": best_yield(k), "Rating": ratings_of(k),
                         "ISIN prefix": k if not k.startswith("NAME:") else ""})
    new_df = pd.DataFrame(new_rows, columns=["Issuer", "Change", "Listed on", "# platforms", "Best yield %",
                                             "Rating", "ISIN prefix"])
    if not new_df.empty:
        new_df = new_df.sort_values(["Change", "# platforms", "Issuer"], ascending=[False, True, True])

    drop_df = pd.DataFrame([{"Issuer": history[k]["name"], "No longer on": p, "First seen there": fs,
                             "Last seen there": ls} for k, p, fs, ls in dropped],
                           columns=["Issuer", "No longer on", "First seen there", "Last seen there"])

    # issuer x platform matrix
    piv = df.pivot_table(index="issuer_key", columns="platform", values="instrument",
                         aggfunc="size", fill_value=0)
    piv = piv.reindex(columns=platforms_order, fill_value=0)
    matrix = pd.DataFrame({
        "Issuer": [df.loc[df["issuer_key"] == k, "issuer_name"].iloc[0] for k in piv.index],
        "# platforms": (piv > 0).sum(axis=1).values,
        "Best yield %": [best_yield(k) for k in piv.index],
        "Rating (sample)": [ratings_of(k) for k in piv.index],
        "First seen": [history[k]["first_seen"] for k in piv.index],
    })
    for p in platforms_order:
        matrix[p] = ["✓" + (f" ({n})" if n > 1 else "") if n else "" for n in piv[p].values]
    matrix = matrix.sort_values(["# platforms", "Issuer"], ascending=[True, True])

    # watched issuers
    watch_lines = []
    for w in WATCH_ISSUERS:
        wn = norm_name(w)
        hit = df[df["issuer_norm"].str.contains(wn, regex=False)]
        watch_lines.append({"Watched name": w,
                            "Found on": ", ".join(sorted(hit["platform"].unique())) if len(hit) else "not listed anywhere today",
                            "# bonds": len(hit)})
    watch_df = pd.DataFrame(watch_lines)

    status_df = pd.DataFrame(status)[["platform", "status", "bonds", "issuers", "note", "website", "secs"]]

    bonds = df[["platform", "issuer_name", "issuer", "isin", "instrument", "type", "rating", "yield_pct",
                "coupon_pct", "maturity", "tenure", "min_investment", "payout", "status", "notes", "url"]]
    bonds = bonds.rename(columns={"issuer_name": "issuer (canonical)", "issuer": "issuer (as shown on platform)"})
    bonds = bonds.sort_values(["issuer (canonical)", "platform"])

    write_excel(new_df, drop_df, matrix, bonds, status_df, watch_df, first_run)
    write_summary(new_df, drop_df, status_df, watch_df, df, first_run)
    try:  # coverage analysis: reports/NCD_Analysis_<date>.html + NCD_Bonds_by_Platform_<date>.xlsx
        import analysis
        analysis.build(TODAY, status_df)
    except Exception as e:  # noqa: BLE001
        print(f"Analysis step failed: {e}")
        traceback.print_exc(limit=3)
        return 1
    return 0


def write_excel(new_df, drop_df, matrix, bonds, status_df, watch_df, first_run):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    from analysis import writable
    path = writable(REPORTS / f"NCD_Report_{TODAY}.xlsx")
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        sheets = [("New Issuers", new_df), ("Issuer x Platform", matrix), ("All Active Bonds", bonds),
                  ("Dropped", drop_df), ("Platform Status", status_df), ("Watched Issuers", watch_df)]
        for name, d in sheets:
            d.to_excel(xw, sheet_name=name, index=False)
        wb = xw.book
        hdr_fill = PatternFill("solid", fgColor="1F3864")
        new_fill = PatternFill("solid", fgColor="E2EFDA")
        warn_fill = PatternFill("solid", fgColor="FCE4D6")
        for name, d in sheets:
            ws = wb[name]
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = hdr_fill
                c.alignment = Alignment(wrap_text=True, vertical="center")
            ws.freeze_panes = "B2"
            if ws.max_row > 1:
                ws.auto_filter.ref = ws.dimensions
            for i, col in enumerate(d.columns, start=1):
                width = max([len(str(col))] + [len(str(v)) for v in d[col].head(300).tolist()]) + 2
                ws.column_dimensions[get_column_letter(i)].width = min(max(width, 8), 60)
        ws = wb["New Issuers"]
        for r in range(2, ws.max_row + 1):
            if "NEW ISSUER" in str(ws.cell(r, 2).value):
                for c in ws[r]:
                    c.fill = new_fill
        ws = wb["Platform Status"]
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, 2).value != "OK":
                for c in ws[r]:
                    c.fill = warn_fill
        if first_run:
            ws = wb["New Issuers"]
            ws.insert_rows(1)
            ws.cell(1, 1).value = ("First run = baseline. Every issuer is listed once; from tomorrow this sheet "
                                   "shows only genuinely new issuers / new listings.")
            ws.cell(1, 1).font = Font(italic=True, color="C00000")
    print(f"\nReport: {path}")


def write_summary(new_df, drop_df, status_df, watch_df, df, first_run):
    lines = [f"NCD platform scan – {TODAY}", "=" * 40]
    ok = status_df[status_df.status == "OK"]
    lines.append(f"Platforms scanned OK: {len(ok)}/{len(status_df)}   |   active bonds: {len(df)}   |   "
                 f"distinct issuers: {df['issuer_key'].nunique()}")
    lines.append("")
    if first_run:
        lines.append("First run – baseline recorded. New-issuer alerts start from the next run.")
    else:
        brand_new = new_df[new_df["Change"].str.startswith("NEW ISSUER")] if not new_df.empty else new_df
        lines.append(f"NEW ISSUERS (never seen before): {len(brand_new)}")
        for _, r in brand_new.iterrows():
            lines.append(f"  * {r['Issuer']}  —  on {r['Listed on']}  (best yield {r['Best yield %']}, {r['Rating']})")
        moved = new_df[new_df["Change"].str.startswith("Newly listed")] if not new_df.empty else new_df
        lines.append(f"\nExisting issuers newly listed on another platform: {len(moved)}")
        for _, r in moved.iterrows():
            lines.append(f"  * {r['Issuer']}  —  {r['Change']}")
        lines.append(f"\nIssuers that dropped off a platform: {len(drop_df)}")
        for _, r in drop_df.iterrows():
            lines.append(f"  * {r['Issuer']}  —  gone from {r['No longer on']}")
    lines.append("\nPlatform status:")
    for _, r in status_df.iterrows():
        lines.append(f"  {r['platform']:28s} {r['status']:18s} {r['bonds']:4d} bonds  {r['note']}")
    lines.append("\nWatched issuers:")
    for _, r in watch_df.iterrows():
        lines.append(f"  {r['Watched name']:20s} {r['Found on']}")
    text = "\n".join(lines)
    (REPORTS / f"summary_{TODAY}.txt").write_text(text, "utf-8")
    print("\n" + text)


def login(platform):
    if platform.lower() != "wint":
        sys.exit("Only 'wint' needs a login.")
    from playwright.sync_api import sync_playwright
    profile = PROFILES / "wint"
    profile.mkdir(parents=True, exist_ok=True)
    print("A browser window will open. Log in to Wint Wealth with your mobile number + OTP,\n"
          "wait until you can see the bond list, then CLOSE the browser window.")
    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(str(profile), headless=False, user_agent=UA,
                                                   viewport={"width": 1300, "height": 850})
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.goto("https://www.wintwealth.com/bonds/listing/")
        try:
            page.wait_for_event("close", timeout=0)
        except Exception:  # noqa: BLE001
            pass
        try:
            ctx.close()
        except Exception:  # noqa: BLE001
            pass
    print("Checking that the login was saved ...")
    try:
        n = len(wint_wealth())
        print(f"OK – login saved, {n} Wint bonds can be read. Daily runs will now include Wint Wealth.")
    except NeedsLogin:
        print("NOT saved – Wint still shows 'Get OTP'. Run the command again and close the window only\n"
              "AFTER you can see the bond list with your account logged in.")
    except Exception as e:  # noqa: BLE001
        print(f"Logged in, but reading bonds failed: {e}")


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument("--only", help="run only platforms whose name contains this text")
    ap.add_argument("--login", help="one-time interactive login (supported: wint)")
    a = ap.parse_args()
    if a.login:
        login(a.login)
    else:
        print(f"Scanning NCD platforms – {TODAY}")
        sys.exit(run(a.only) or 0)
