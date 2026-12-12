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
    """Tipsons Group's bond platform is TheFixedIncome.com"""
    s = requests.Session()
    s.headers.update({"User-Agent": UA, "X-Requested-With": "XMLHttpRequest"})
    s.get("https://www.thefixedincome.com/products", timeout=TIMEOUT)
    out, seen = [], set()
    for page in range(1, 60):
        r = s.get("https://www.thefixedincome.com/productlistajax", timeout=TIMEOUT,
                  params={"list_type": "grad", "product_type": 0, "page": page, "search": "", "yieldSort": "",
                          "url_filter": "", "maturityYearmax": 50})
        soup = BeautifulSoup(r.text, "html.parser")
        cards = soup.select("a.bond-select-item[data-isin]")
        new = 0
        for a in cards:
            isin = a.get("data-isin")
            if isin in seen:
                continue
            seen.add(isin)
            new += 1
            box = a.find_parent(class_="offer-grad-box") or a.parent
            text = box.get_text(" ", strip=True) if box else ""
            rating = None
            m = re.search(r"([A-Za-z() ]+)-\s*((?:AAA|AA|A|BBB|BB|B|C|D)[+-]?(?:\s*\(CE\))?)\b", text)
            if m:
                rating = f"{m.group(1).strip()} {m.group(2)}"
            ym = re.search(r"Yield[^0-9]{0,40}([\d.]+)\s*%", text, re.I)
            out.append(row(html.unescape(a.get("data-brand") or ""), isin, html.unescape(a.get("data-name") or ""),
                           kind=a.get("data-category") or "Bond", rating=rating,
                           yld=ym.group(1) if ym else None, url=a.get("href")))
        if not cards or new == 0:
            break
    # Public NCD issues
    r = s.get("https://www.thefixedincome.com/bond-ipo", timeout=TIMEOUT)
    for href in sorted(set(re.findall(r'https://www\.thefixedincome\.com/product/IPO-details/[^"\']+', r.text))):
        slug = href.rstrip("/").split("/")[-1]
        out.append(row(slug.replace("-", " ").title(), None, "Public issue", kind="Public Issue (NCD IPO)", url=href))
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
    if "Get OTP" in body and not payloads:
        raise NeedsLogin("Wint session expired – run:  python ncd_tracker.py --login wint")
    out = rows_from_any_json(payloads, "https://www.wintwealth.com/bonds/listing/")
    if not out:
        raise RuntimeError("Logged in page loaded but no bond data found (site layout may have changed)")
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


def ezbond():
    """EZBond: an NSE/BSE trade-data site (NOT a selling platform – it says so itself).
    Its public 'Issuers A-Z' page links every company with listed bonds; each company page has a
    plain table: Issue | ISIN | Coupon | Rating | Latest yield | Maturity."""
    from concurrent.futures import ThreadPoolExecutor
    idx = BeautifulSoup(get("https://ezbond.in/issuers", headers={"Accept": "text/html"}).text, "html.parser")
    slugs = sorted({a["href"].split("/issuer/")[1] for a in idx.select("a[href^='/issuer/']")})
    if not slugs:
        raise RuntimeError("EZBond issuer list is empty (layout may have changed)")

    def one(slug):
        url = f"https://ezbond.in/issuer/{slug}"
        try:
            soup = BeautifulSoup(get(url, headers={"Accept": "text/html"}).text, "html.parser")
        except Exception:  # noqa: BLE001
            return slug, None
        h1 = soup.find("h1")
        issuer = re.sub(r"\s+Bonds\s*&\s*NCDs\s*$", "", h1.get_text(" ", strip=True)) if h1 else slug.replace("-", " ")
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
                            rating=(rating.group(1) + (rating.group(2) or "")) if rating else rest[1], yld=rest[2], coupon=rest[0],
                            maturity=rest[3], url=f"https://ezbond.in/bond/{slug}-{isin}"))
        return slug, rows

    out, failed = [], []
    with ThreadPoolExecutor(max_workers=4) as ex:
        for slug, rows in ex.map(one, slugs):
            if rows is None:
                failed.append(slug)
            else:
                out.extend(rows)
    if not out:
        raise RuntimeError("No bonds read from EZBond issuer pages (layout may have changed)")
    if failed:
        out[0]["notes"] = f"{len(failed)} of {len(slugs)} EZBond issuer pages could not be read"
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
    "Tippsons (TheFixedIncome)": (tipsons, "https://www.thefixedincome.com/products"),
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
    print("Saved. Daily runs will now include Wint Wealth.")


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
