"""
Coverage analysis for the NCD tracker – everything is written to local files.

    python analysis.py              # analyse the latest snapshot in data/snapshots
    python analysis.py 2026-12-08   # analyse a given day

Writes (in reports/):
    NCD_Analysis_<date>.html            – open in any browser (works offline, no internet needed)
    NCD_Bonds_by_Platform_<date>.xlsx   – one sheet per platform + coverage / missing sheets

ncd_tracker.py calls build() automatically after every daily run.
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

import pandas as pd

BASE = Path(__file__).resolve().parent
SNAP = BASE / "data" / "snapshots"
REPORTS = BASE / "reports"

NOT_SCANNED_NOTES = {
    "Wint Wealth": "Needs a one-time OTP login: run  python ncd_tracker.py --login wint",
    "IDBI Capital": "No public list of live bonds on its website",
    "Liquid Loans": "Paused all new transactions since Aug 2024",
    "Capri Global": "An NCD issuer, not a bond platform (shown below if its bonds are listed anywhere)",
    "FinStars": "An NCD issuer, not a bond platform (shown below if its bonds are listed anywhere)",
}


def writable(path: Path) -> Path:
    """If the file is open in Excel/browser (locked), save next to it with a time suffix instead."""
    if not path.exists():
        return path
    try:
        with open(path, "a"):
            return path
    except PermissionError:
        import datetime as _dt
        alt = path.with_name(f"{path.stem}_{_dt.datetime.now():%H%M%S}{path.suffix}")
        print(f"  note: {path.name} is open in another program – saved as {alt.name} instead")
        return alt


def load(date=None):
    files = sorted(SNAP.glob("*.csv"))
    if not files:
        sys.exit("No snapshots yet – run ncd_tracker.py first.")
    f = SNAP / f"{date}.csv" if date else files[-1]
    df = pd.read_csv(f)
    df["isin"] = df["isin"].fillna("")
    for c in ("type", "rating", "maturity", "url", "tenure"):
        if c in df:
            df[c] = df[c].fillna("")
    return f.stem, df


def tables(df):
    platforms = (df.groupby("platform")["issuer_key"].nunique().sort_values(ascending=False).index.tolist())
    all_keys = df["issuer_key"].unique()

    names = df.groupby("issuer_key")["issuer_name"].first()
    on = df.groupby("issuer_key")["platform"].apply(lambda s: sorted(set(s)))
    nbonds = df.groupby(["issuer_key", "platform"]).size()
    best_y = df.groupby("issuer_key")["yield_pct"].max()
    rating = df[df["rating"].astype(str).str.strip() != ""].groupby("issuer_key")["rating"].first()

    issuers = []
    for k in all_keys:
        present = on[k]
        issuers.append({
            "key": k, "issuer": names[k], "n_platforms": len(present),
            "best_yield": None if pd.isna(best_y.get(k)) else round(float(best_y[k]), 2),
            "rating": rating.get(k, ""),
            "listed_on": present,
            "missing_on": [p for p in platforms if p not in present],
            "bonds": {p: int(nbonds.get((k, p), 0)) for p in platforms},
        })
    issuers.sort(key=lambda r: (-r["n_platforms"], r["issuer"].lower()))

    overview = []
    for p in platforms:
        here = set(df.loc[df["platform"] == p, "issuer_key"])
        overview.append({
            "platform": p,
            "bonds": int((df["platform"] == p).sum()),
            "issuers": len(here),
            "missing": len(all_keys) - len(here),
            "only_here": sum(1 for r in issuers if r["listed_on"] == [p]),
        })

    # bond level: same ISIN on several platforms
    isin_df = df[df["isin"].str.match(r"^IN[A-Z0-9]{10}$")]
    isins = []
    for isin, g in isin_df.groupby("isin"):
        present = sorted(set(g["platform"]))
        isins.append({"isin": isin, "issuer": g["issuer_name"].iloc[0], "n_platforms": len(present),
                      "listed_on": present, "missing_on": [p for p in platforms if p not in present],
                      "maturity": next((m for m in g["maturity"] if str(m).strip()), ""),
                      "best_yield": None if g["yield_pct"].isna().all() else round(float(g["yield_pct"].max()), 2)})
    isins.sort(key=lambda r: (-r["n_platforms"], r["issuer"].lower()))

    bonds = df[["platform", "issuer_name", "isin", "type", "rating", "yield_pct", "maturity",
                "min_investment", "url"]].copy()
    bonds = bonds.sort_values(["platform", "issuer_name"])
    return platforms, issuers, overview, isins, bonds


def write_excel(date, platforms, issuers, overview, isins, bonds, status_df=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    ov = pd.DataFrame(overview).rename(columns={
        "platform": "Platform", "bonds": "Active bonds", "issuers": "Issuers listed",
        "missing": "Issuers missing (listed elsewhere)", "only_here": "Issuers found only here"})
    missing_rows = []
    for p in platforms:
        for r in issuers:
            if p in r["missing_on"]:
                missing_rows.append({"Platform": p, "Missing issuer": r["issuer"],
                                     "Listed on (other platforms)": ", ".join(r["listed_on"]),
                                     "# other platforms": r["n_platforms"], "Best yield % elsewhere": r["best_yield"],
                                     "Rating": r["rating"]})
    miss = pd.DataFrame(missing_rows)
    if not miss.empty:
        miss = miss.sort_values(["Platform", "# other platforms", "Missing issuer"], ascending=[True, False, True])

    mat = pd.DataFrame([{"Issuer": r["issuer"], "# platforms": r["n_platforms"], "Best yield %": r["best_yield"],
                         "Rating": r["rating"],
                         **{p: (f"✓ ({r['bonds'][p]})" if r["bonds"][p] > 1 else "✓") if r["bonds"][p] else "✗"
                            for p in platforms},
                         "Missing on": ", ".join(r["missing_on"])} for r in issuers])
    imat = pd.DataFrame([{"ISIN": r["isin"], "Issuer": r["issuer"], "Maturity": r["maturity"],
                          "# platforms": r["n_platforms"], "Best yield %": r["best_yield"],
                          **{p: "✓" if p in r["listed_on"] else "✗" for p in platforms},
                          "Missing on": ", ".join(r["missing_on"])} for r in isins])

    path = writable(REPORTS / f"NCD_Bonds_by_Platform_{date}.xlsx")
    sheets = [("Overview", ov), ("Missing by Platform", miss), ("Issuer Coverage", mat), ("Bond (ISIN) Coverage", imat)]
    if status_df is not None:
        sheets.append(("Platform Status", status_df))
    used = {s for s, _ in sheets}
    for p in platforms:
        name = p.replace("(", "").replace(")", "")[:31]
        while name in used:
            name = name[:29] + "_2"
        used.add(name)
        b = bonds[bonds["platform"] == p].drop(columns=["platform"]).rename(columns={
            "issuer_name": "Issuer", "isin": "ISIN", "type": "Type", "rating": "Rating", "yield_pct": "Yield %",
            "maturity": "Maturity", "min_investment": "Min investment ₹", "url": "Link"})
        sheets.append((name, b))

    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for name, d in sheets:
            d.to_excel(xw, sheet_name=name, index=False)
        wb = xw.book
        hdr = PatternFill("solid", fgColor="1F3864")
        yes = PatternFill("solid", fgColor="E2EFDA")
        no = PatternFill("solid", fgColor="FCE4D6")
        for name, d in sheets:
            ws = wb[name]
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = hdr
                c.alignment = Alignment(wrap_text=True, vertical="center")
            ws.freeze_panes = "B2"
            if ws.max_row > 1:
                ws.auto_filter.ref = ws.dimensions
            for i, col in enumerate(d.columns, start=1):
                w = max([len(str(col))] + [len(str(v)) for v in d[col].head(300).tolist()]) + 2
                ws.column_dimensions[get_column_letter(i)].width = min(max(w, 6), 55)
            if name in ("Issuer Coverage", "Bond (ISIN) Coverage"):
                for row in ws.iter_rows(min_row=2):
                    for c in row:
                        if c.value == "✗":
                            c.fill = no
                            c.alignment = Alignment(horizontal="center")
                        elif isinstance(c.value, str) and c.value.startswith("✓"):
                            c.fill = yes
                            c.alignment = Alignment(horizontal="center")
    return path


HTML = r"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>NCD platform coverage – __DATE__</title>
<style>
:root{--fg:#1b1f24;--muted:#5d6670;--bg:#f6f7f9;--panel:#fff;--line:#e2e5e9;--ok:#2e7d4f;--okbg:#e3f2e8;--no:#b3471e;--nobg:#fbe9e2;--accent:#1f3864}
@media (prefers-color-scheme:dark){:root{--fg:#e7eaee;--muted:#9aa4ae;--bg:#14171b;--panel:#1c2026;--line:#2e343c;--ok:#6fcf97;--okbg:#1f3a2a;--no:#f29b78;--nobg:#3d2419;--accent:#8fb3ff}}
*{box-sizing:border-box}
body{margin:0;font:14px/1.45 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;color:var(--fg);background:var(--bg)}
.wrap{max-width:1250px;margin:0 auto;padding:24px 18px 60px}
h1{font-size:26px;margin:0 0 4px}h2{font-size:18px;margin:34px 0 6px}
.sub{color:var(--muted);margin:0 0 14px}
.take{font-size:16px;margin:10px 0 18px}
.tiles{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px}
.tile{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:14px 16px}
.tile .v{font-size:28px;font-variant-numeric:tabular-nums}.tile .l{color:var(--muted);font-size:12.5px}
.card{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:14px 16px;margin-top:10px}
.hint{color:var(--muted);font-size:12.5px;margin:0 0 8px}
table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}
th,td{padding:6px 8px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
th{position:sticky;top:0;background:var(--panel);font-size:12.5px;color:var(--muted);cursor:pointer;white-space:nowrap;z-index:1}
td.num,th.num{text-align:right}
.scroll{overflow:auto;max-height:620px;border:1px solid var(--line);border-radius:8px}
.bar{display:flex;height:16px;border-radius:4px;overflow:hidden;min-width:120px;background:var(--line)}
.bar .y{background:var(--ok)}.bar .n{background:var(--no);opacity:.55}
.yes{background:var(--okbg);color:var(--ok);text-align:center;font-weight:600}
.no{background:var(--nobg);color:var(--no);text-align:center}
.controls{display:flex;flex-wrap:wrap;gap:10px;align-items:center;margin:4px 0 10px}
select,input{font:inherit;padding:6px 8px;border:1px solid var(--line);border-radius:6px;background:var(--panel);color:var(--fg)}
input[type=search]{min-width:220px}
.pill{display:inline-block;padding:1px 7px;border-radius:10px;background:var(--line);font-size:12px;margin:1px 2px}
a{color:var(--accent)}
.sticky-col{position:sticky;left:0;background:var(--panel);z-index:2}
th.sticky-col{z-index:3}
details{margin-top:30px}summary{cursor:pointer;font-weight:600}
.count{color:var(--muted);font-size:12.5px}
@media print{.scroll{max-height:none;overflow:visible}.controls{display:none}}
</style></head><body><div class="wrap">
<h1>NCD platform coverage</h1>
<p class="sub">Live bonds on each platform, scanned <b>__DATE__</b> · source: local tracker snapshot <code>data/snapshots/__DATE__.csv</code></p>
<p class="take" id="takeaway"></p>
<div class="tiles" id="tiles"></div>

<h2 id="overview">Platforms at a glance</h2>
<p class="hint">"Missing" = issuers that are live on at least one other platform but not on this one. "Only here" = issuers no other platform lists.</p>
<div class="card"><div class="scroll" style="max-height:none"><table id="ovtable"><thead><tr>
<th>Platform</th><th class="num">Active bonds</th><th class="num">Issuers listed</th><th class="num">Issuers missing</th><th class="num">Only here</th><th>Listed vs missing</th></tr></thead><tbody></tbody></table></div></div>

<h2 id="missing">What's missing on each platform</h2>
<p class="hint">Pick a platform to see issuers that other platforms list but it doesn't. Sorted by how many other platforms carry them.</p>
<div class="card">
<div class="controls"><label>Platform <select id="missSel"></select></label><span class="count" id="missCount"></span></div>
<div class="scroll"><table id="misstable"><thead><tr><th>Missing issuer</th><th class="num"># other platforms</th><th>Listed on</th><th class="num">Best yield %</th><th>Rating</th></tr></thead><tbody></tbody></table></div>
</div>

<h2 id="matrix">Issuer × platform matrix</h2>
<p class="hint">✓ = listed (number of bonds in brackets if more than one), ✗ = not listed. Click a column header to sort.</p>
<div class="card">
<div class="controls"><input type="search" id="matSearch" placeholder="Search issuer…">
<label>Show <select id="matFilter"><option value="">all issuers</option></select></label>
<label><input type="checkbox" id="matMulti"> only issuers on 2+ platforms</label>
<span class="count" id="matCount"></span></div>
<div class="scroll"><table id="mattable"><thead></thead><tbody></tbody></table></div>
</div>

<h2 id="isins">Same bond (ISIN) on several platforms</h2>
<p class="hint">Bonds with the exact same ISIN on 2+ platforms, and where that bond is missing.</p>
<div class="card">
<div class="controls"><input type="search" id="isinSearch" placeholder="Search issuer or ISIN…"><span class="count" id="isinCount"></span></div>
<div class="scroll"><table id="isintable"><thead></thead><tbody></tbody></table></div>
</div>

<h2 id="bonds">Bonds on each platform</h2>
<div class="card">
<div class="controls"><label>Platform <select id="bondSel"></select></label><input type="search" id="bondSearch" placeholder="Search issuer or ISIN…"><span class="count" id="bondCount"></span></div>
<div class="scroll"><table id="bondtable"><thead><tr><th>Issuer</th><th>ISIN</th><th>Type</th><th>Rating</th><th class="num">Yield %</th><th>Maturity</th><th class="num">Min investment ₹</th><th>Link</th></tr></thead><tbody></tbody></table></div>
</div>

<details><summary>Platforms not in this comparison, and how issuers are matched</summary>
<ul id="notes"></ul>
<p>Bonds are grouped into one issuer when they share the issuer code inside the ISIN (first 7 characters) or the same company name after removing words like "Limited" / "Private". So "Akme Fintrade Ltd." and "AKME FINTRADE (INDIA) LIMITED" count as one issuer. NCD public issues (IPOs) have no ISIN yet and are matched by name.</p>
<p>Excel version of everything on this page: <code>reports/NCD_Bonds_by_Platform___DATE__.xlsx</code></p>
</details>
</div>

<script type="application/json" id="data">__DATA__</script>
<script>
(function(){
const D = JSON.parse(document.getElementById('data').textContent);
const P = D.platforms;
const $ = s => document.querySelector(s);
const el = (tag, txt, cls) => { const e = document.createElement(tag); if (txt !== undefined && txt !== null) e.textContent = txt; if (cls) e.className = cls; return e; };
const fmtY = v => (v === null || v === undefined || v === '' || isNaN(v)) ? '' : Number(v).toFixed(2);
const fmtINR = v => (v === null || v === undefined || v === '' || isNaN(v)) ? '' : Math.round(Number(v)).toLocaleString('en-IN');
const safeUrl = u => (typeof u === 'string' && /^https?:\/\//i.test(u)) ? u : null;

// ---- takeaway + tiles
const nI = D.issuers.length, onAll = D.issuers.filter(r => r.n_platforms === P.length).length,
      onOne = D.issuers.filter(r => r.n_platforms === 1).length, nB = D.bonds.length;
const top = D.overview[0];
$('#takeaway').textContent = `${nI} issuers have live bonds across ${P.length} platforms. ` +
  `${onOne} of them (${Math.round(100*onOne/nI)}%) are listed on just one platform, and ${onAll} ${onAll===1?'is':'are'} on all ${P.length}. ` +
  `${top.platform} carries the most issuers (${top.issuers}), yet still misses ${top.missing}.`;
[[nB,'active bonds'],[nI,'distinct issuers'],[P.length,'platforms compared'],[onOne,'issuers on only 1 platform'],[onAll,`issuers on all ${P.length} platforms`]]
  .forEach(([v,l]) => { const t = el('div',null,'tile'); t.append(el('div',String(v),'v'), el('div',l,'l')); $('#tiles').append(t); });

// ---- overview
const ovb = $('#ovtable tbody');
D.overview.forEach(o => {
  const tr = el('tr');
  tr.append(el('td',o.platform), el('td',String(o.bonds),'num'), el('td',String(o.issuers),'num'), el('td',String(o.missing),'num'), el('td',String(o.only_here),'num'));
  const td = el('td'), bar = el('div',null,'bar'), y = el('div',null,'y'), n = el('div',null,'n');
  y.style.width = (100*o.issuers/nI)+'%'; n.style.width = (100*o.missing/nI)+'%';
  bar.title = `${o.issuers} listed, ${o.missing} missing`; bar.append(y,n); td.append(bar); tr.append(td); ovb.append(tr);
});

// ---- selects
const fill = (sel, first) => { if (first) sel.append(new Option(first[0], first[1])); P.forEach(p => sel.append(new Option(p,p))); };
fill($('#missSel')); fill($('#bondSel'));
P.forEach(p => $('#matFilter').append(new Option('missing on ' + p, p)));

// ---- missing on platform
function drawMissing(){
  const p = $('#missSel').value, tb = $('#misstable tbody'); tb.replaceChildren();
  const rows = D.issuers.filter(r => r.missing_on.includes(p)).sort((a,b) => b.n_platforms - a.n_platforms || (b.best_yield||0) - (a.best_yield||0));
  rows.forEach(r => { const tr = el('tr'); const lo = el('td'); r.listed_on.forEach(x => lo.append(el('span',x,'pill')));
    tr.append(el('td',r.issuer), el('td',String(r.n_platforms),'num'), lo, el('td',fmtY(r.best_yield),'num'), el('td',r.rating)); tb.append(tr); });
  $('#missCount').textContent = `${rows.length} issuers listed elsewhere but not on ${p}`;
}
$('#missSel').addEventListener('change', drawMissing);

// ---- generic sortable table
function sortable(table, getRows, cols, draw){
  let key = null, dir = 1;
  const thead = table.querySelector('thead'); thead.replaceChildren(); const tr = el('tr');
  cols.forEach((c,i) => { const th = el('th', c.label, (c.num?'num ':'') + (i===0?'sticky-col':'')); th.addEventListener('click', () => { dir = key===i ? -dir : (c.num?-1:1); key = i; draw(); }); tr.append(th); });
  thead.append(tr);
  return rows => { if (key === null) return rows; const c = cols[key]; return rows.slice().sort((a,b) => { const x = c.sort(a), y = c.sort(b); return (x < y ? -1 : x > y ? 1 : 0) * dir; }); };
}

// ---- issuer matrix
const matCols = [{label:'Issuer', sort:r=>r.issuer.toLowerCase()}, {label:'# platforms', num:true, sort:r=>r.n_platforms},
  {label:'Best yield %', num:true, sort:r=>r.best_yield||0}]
  .concat(P.map(p => ({label:p, sort:r=>r.bonds[p]})));
let matSort;
function drawMatrix(){
  const q = $('#matSearch').value.trim().toLowerCase(), f = $('#matFilter').value, multi = $('#matMulti').checked;
  let rows = D.issuers.filter(r => (!q || r.issuer.toLowerCase().includes(q)) && (!f || r.missing_on.includes(f)) && (!multi || r.n_platforms > 1));
  rows = matSort(rows);
  const tb = $('#mattable tbody'); tb.replaceChildren();
  rows.forEach(r => { const tr = el('tr'); tr.append(el('td',r.issuer,'sticky-col'), el('td',String(r.n_platforms),'num'), el('td',fmtY(r.best_yield),'num'));
    P.forEach(p => { const n = r.bonds[p]; tr.append(n ? el('td', n>1?`✓ ${n}`:'✓','yes') : el('td','✗','no')); }); tb.append(tr); });
  $('#matCount').textContent = `${rows.length} of ${D.issuers.length} issuers`;
}
matSort = sortable($('#mattable'), null, matCols, drawMatrix);
['#matSearch','#matFilter','#matMulti'].forEach(s => $(s).addEventListener('input', drawMatrix));

// ---- ISIN matrix
const multiIsin = D.isins.filter(r => r.n_platforms > 1);
const isinCols = [{label:'Issuer', sort:r=>r.issuer.toLowerCase()}, {label:'ISIN', sort:r=>r.isin}, {label:'Maturity', sort:r=>r.maturity},
  {label:'# platforms', num:true, sort:r=>r.n_platforms}, {label:'Best yield %', num:true, sort:r=>r.best_yield||0}]
  .concat(P.map(p => ({label:p, sort:r=>r.listed_on.includes(p)?1:0})));
let isinSort;
function drawIsin(){
  const q = $('#isinSearch').value.trim().toLowerCase();
  let rows = multiIsin.filter(r => !q || r.issuer.toLowerCase().includes(q) || r.isin.toLowerCase().includes(q));
  rows = isinSort(rows);
  const tb = $('#isintable tbody'); tb.replaceChildren();
  rows.forEach(r => { const tr = el('tr'); tr.append(el('td',r.issuer,'sticky-col'), el('td',r.isin), el('td',r.maturity), el('td',String(r.n_platforms),'num'), el('td',fmtY(r.best_yield),'num'));
    P.forEach(p => tr.append(r.listed_on.includes(p) ? el('td','✓','yes') : el('td','✗','no'))); tb.append(tr); });
  $('#isinCount').textContent = `${rows.length} bonds listed on 2+ platforms (of ${D.isins.length} distinct ISINs)`;
}
isinSort = sortable($('#isintable'), null, isinCols, drawIsin);
$('#isinSearch').addEventListener('input', drawIsin);

// ---- bonds per platform
function drawBonds(){
  const p = $('#bondSel').value, q = $('#bondSearch').value.trim().toLowerCase();
  const rows = D.bonds.filter(b => b.platform === p && (!q || b.issuer_name.toLowerCase().includes(q) || (b.isin||'').toLowerCase().includes(q)));
  const tb = $('#bondtable tbody'); tb.replaceChildren();
  rows.forEach(b => { const tr = el('tr'); const lk = el('td'); const u = safeUrl(b.url);
    if (u) { const a = el('a','open'); a.href = u; a.target = '_blank'; a.rel = 'noopener noreferrer'; lk.append(a); }
    tr.append(el('td',b.issuer_name), el('td',b.isin), el('td',b.type), el('td',b.rating), el('td',fmtY(b.yield_pct),'num'), el('td',b.maturity), el('td',fmtINR(b.min_investment),'num'), lk); tb.append(tr); });
  $('#bondCount').textContent = `${rows.length} bonds`;
}
$('#bondSel').addEventListener('change', drawBonds); $('#bondSearch').addEventListener('input', drawBonds);

// ---- notes
Object.entries(D.not_scanned).forEach(([k,v]) => { const li = el('li'); li.append(el('b',k), document.createTextNode(' – ' + v)); $('#notes').append(li); });
D.watch.forEach(w => { const li = el('li'); li.append(el('b',w.name), document.createTextNode(' bonds are listed on: ' + (w.on.length ? w.on.join(', ') : 'no platform today'))); $('#notes').append(li); });

drawMissing(); drawMatrix(); drawIsin(); drawBonds();
})();
</script></body></html>
"""


def write_html(date, platforms, issuers, overview, isins, bonds, not_scanned, watch):
    b = bonds.copy()
    b["yield_pct"] = b["yield_pct"].astype(object).where(b["yield_pct"].notna(), None)
    b["min_investment"] = b["min_investment"].astype(object).where(b["min_investment"].notna(), None)
    data = {"date": date, "platforms": platforms, "issuers": issuers, "overview": overview, "isins": isins,
            "bonds": b.to_dict(orient="records"), "not_scanned": not_scanned, "watch": watch}
    js = json.dumps(data, ensure_ascii=False, default=lambda o: None)
    js = js.replace("</", "<\\/").replace("<!--", "<\\!--")   # keep the JSON from closing its <script> tag
    page = HTML.replace("__DATA__", js).replace("__DATE__", date)
    path = writable(REPORTS / f"NCD_Analysis_{date}.html")
    path.write_text(page, "utf-8")
    return path


MIN_WIDE = 4                                # "present on most sites" = sold on at least this many platforms
IPO_ONLY_PLATFORMS = {"Phillip Capital"}   # only distributes public NCD issues – compared on those alone
# Sources that are NOT places to sell bonds (market/trade data). Kept out of every platform comparison;
# used only to find companies with listed bonds that no selling platform carries ("Untapped Companies").
REFERENCE_PLATFORMS = {"EZBond (NSE trades)"}


def split_reference(df):
    """(selling-platform rows, reference-source rows)."""
    ref = df["platform"].isin(REFERENCE_PLATFORMS)
    return df[~ref].copy(), df[ref].copy()


def missing_bonds(df, platforms):
    """One row per (platform, bond) where the bond is sold on another platform but not on this one.
    A bond = a corporate ISIN (INE…); a public NCD issue without an ISIN yet = 'Public issue – <issuer>'.
    Government securities (G-Sec / SDL / T-bill ISINs IN0…–IN3…) are left out: they are not NCDs."""
    d = df.copy()
    d["is_ipo"] = d["type"].astype(str).str.contains("Public Issue", case=False) & (d["isin"] == "")
    d = d[(d["isin"].str.startswith("INE")) | d["is_ipo"]].copy()
    d["bond_key"] = d.apply(lambda r: r["isin"] if r["isin"] else "IPO:" + r["issuer_key"], axis=1)

    def first(vals):
        return next((v for v in vals if str(v).strip() and str(v) != "nan"), "")

    bonds = []
    for key, g in d.groupby("bond_key"):
        carriers = sorted(set(g["platform"]))
        link = first([u for u in g["url"] if str(u).startswith("http")])
        bonds.append({
            "key": key, "issuer_key": g["issuer_key"].iloc[0], "Issuer": g["issuer_name"].iloc[0],
            "ISIN": "" if key.startswith("IPO:") else key,
            "Bond type": "Public issue (NCD IPO)" if key.startswith("IPO:") else first(g["type"]),
            "Maturity": first(g["maturity"]),
            "Best yield %": None if g["yield_pct"].isna().all() else round(float(g["yield_pct"].max()), 2),
            "Coupon %": None if ("coupon_pct" not in g or g["coupon_pct"].isna().all()) else round(float(g["coupon_pct"].max()), 2),
            "Rating": first(g["rating"]),
            "Min investment ₹": None if g["min_investment"].isna().all() else round(float(g["min_investment"].min())),
            "Available on": ", ".join(carriers), "# platforms": len(carriers), "carriers": carriers,
            "is_ipo": key.startswith("IPO:"), "Link": link,
        })

    issuers_on = {p: set(df.loc[df["platform"] == p, "issuer_key"]) for p in platforms}
    rows, summary = [], []
    for p in platforms:
        cand = [b for b in bonds if p not in b["carriers"] and (b["is_ipo"] or p not in IPO_ONLY_PLATFORMS)]
        for b in cand:
            rows.append({"Not listed on": p, **{k: v for k, v in b.items() if k not in ("key", "issuer_key", "carriers", "is_ipo")},
                         f"Issuer already on this platform?": "Yes (other bonds)" if b["issuer_key"] in issuers_on[p] else "No"})
        summary.append({
            "Platform": p,
            "Bonds listed here": sum(1 for b in bonds if p in b["carriers"]),
            "Bonds NOT listed here (sold elsewhere)": len(cand),
            "…issuer already on this platform": sum(1 for b in cand if b["issuer_key"] in issuers_on[p]),
            "…issuer not on this platform at all": sum(1 for b in cand if b["issuer_key"] not in issuers_on[p]),
            "Missing bonds sold on 3+ platforms": sum(1 for b in cand if b["# platforms"] >= 3),
            "Missing public issues (NCD IPOs)": sum(1 for b in cand if b["is_ipo"]),
        })
    out = pd.DataFrame(rows)
    if not out.empty:
        out = out.sort_values(["Not listed on", "# platforms", "Best yield %"], ascending=[True, False, False],
                              na_position="last")
    return pd.DataFrame(summary), out, bonds


def _to_date(v):
    """Platforms write dates differently (2029-09-24, 24/09/2029, 12-Oct-2028 …) – make them real dates."""
    import datetime as _dt
    s = str(v or "").strip()
    if not s or s.lower() == "nan":
        return None
    if len(s) > 10 and s[4] == "-" and s[10] in "T ":
        s = s[:10]                                    # 2028-06-12T00:00:00 -> 2028-06-12
    s = s.replace("Sept ", "Sep ")                    # 30 Sept 2029
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%b-%Y", "%d %b %Y", "%d-%m-%Y", "%d %B %Y", "%d-%B-%Y"):
        try:
            return _dt.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


NOT_COMPARED_TEXT = ("Wint Wealth (needs a one-time login: run_tracker.bat --login wint); IDBI Capital, Liquid Loans, "
                     "Capri Global, FinStars (no public bond list); Bondbazaar, Aspero, InCred Money, Finzace and the "
                     "stock brokers (Zerodha, Angel One, ICICI Direct, HDFC Sky, Kotak, Nuvama …) show bonds only after login. "
                     "Groww's bonds come from Aspero/Yubi and Upstox's from IndiaBonds, so those two partly mirror them. "
                     "EZBond is exchange trade data, not a place to sell bonds – used only for the 'Untapped Companies' list.")


def write_missing_bonds(date, df, platforms, status_df=None):
    """Easy-to-use workbook: START HERE sheet + one sheet per platform listing the bonds it does NOT have."""
    import shutil
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.page import PageMargins

    summary, miss, bond_list = missing_bonds(df, platforms)
    scan_day = _to_date(date)
    scan_txt = scan_day.strftime("%d %b %Y") if scan_day else date

    NAVY, WHITE = "1F3864", "FFFFFF"
    RED_BG, YEL_BG, GREY = "FCE4D6", "FFF2CC", "F2F2F2"
    title_font = Font(size=18, bold=True, color=NAVY)
    h2 = Font(size=13, bold=True, color=NAVY)
    hdr_font = Font(bold=True, color=WHITE)
    hdr_fill = PatternFill("solid", fgColor=NAVY)
    red = PatternFill("solid", fgColor=RED_BG)
    yel = PatternFill("solid", fgColor=YEL_BG)
    grey = PatternFill("solid", fgColor=GREY)
    link_font = Font(color="0563C1", underline="single", bold=True)
    thin = Side(style="thin", color="D9D9D9")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    wrap = Alignment(wrap_text=True, vertical="top")
    INR = '[>=10000000]##\\,##\\,##\\,##0;[>=100000]##\\,##\\,##0;##,##0'
    PCT = '0.00"%"'

    from openpyxl.worksheet.hyperlink import Hyperlink

    def _jump(cell, sheet):            # a link to another sheet of this workbook
        cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!A1", display=str(cell.value))

    def sheet_name(p, used):
        n = p.replace("(", "").replace(")", "").replace("TheFixedIncome", "").strip()
        n = ("Not on " + n)[:31]
        while n in used:
            n = n[:28] + "_2"
        used.add(n)
        return n

    wb = Workbook()
    start = wb.active
    start.title = "START HERE"
    used = {"START HERE"}
    names = {p: sheet_name(p, used) for p in platforms}

    # ------------------------------------------------------------------ START HERE
    ws = start
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    for col, w in zip("BCDEFGH", (30, 16, 20, 24, 22, 22, 16)):
        ws.column_dimensions[col].width = w
    r = 2
    ws.cell(r, 2, "Bonds NOT listed on each platform").font = title_font
    r += 1
    ws.cell(r, 2, f"Data from the scan on {scan_txt}.  This file is re-made every morning – "
                  "save a copy (File > Save As) if you want to write notes in it.").font = Font(italic=True, color="595959")
    r += 2
    ws.cell(r, 2, "What this file answers").font = h2
    r += 1
    ws.cell(r, 2, "For each platform: which bonds (NCDs) are sold on OTHER platforms but are NOT available on it.")
    r += 2
    ws.cell(r, 2, "How to use it – 3 steps").font = h2
    for line in ("1.  In the table below, click the blue  'Open list →'  next to a platform.",
                 "2.  You get its list of missing bonds. Bonds sold on the most platforms are at the top.",
                 "3.  Row colours:  RED = the company is not on that platform at all (best lead).  "
                 "YELLOW = the company is there, but not this bond.",
                 "     To go back, click  '← Back to START HERE'  at the top of any list."):
        r += 1
        ws.cell(r, 2, line)
    wide = sorted([b for b in bond_list if b["# platforms"] >= MIN_WIDE],
                  key=lambda b: (-b["# platforms"], -(b["Best yield %"] or 0), b["Issuer"]))
    star = PatternFill("solid", fgColor="E2EFDA")
    r += 2
    ws.cell(r, 2, "QUICK ANSWER – bonds on MOST platforms that some platforms are missing").font = h2
    r += 1
    c = ws.cell(r, 2, f"{len(wide)} bonds are sold on {MIN_WIDE} or more of the {len(platforms)} platforms. "
                      "See which platforms don't have them:")
    r += 1
    for txt, target in (("Open grid (✓ / ✗ for every platform) →", "Most-listed bonds"),
                        ("Open list grouped by platform →", "Most-listed by platform")):
        c = ws.cell(r, 2, txt)
        _jump(c, target)
        c.font, c.fill = link_font, star
        for i in range(3, 6):
            ws.cell(r, i).fill = star
        r += 1
    r += 1
    ws.cell(r, 2, "Platforms").font = h2
    r += 1
    heads = ["Platform", "Bonds it sells", "Bonds it is MISSING", "…company not there at all (red)",
             "…company there, other bonds (yellow)", f"…of the most-listed bonds ({MIN_WIDE}+ platforms)", ""]
    for i, h in enumerate(heads):
        c = ws.cell(r, 2 + i, h)
        c.font, c.fill, c.alignment, c.border = hdr_font, hdr_fill, Alignment(wrap_text=True, vertical="center"), box
    ws.row_dimensions[r].height = 32
    for _, s in summary.iterrows():
        r += 1
        vals = [s["Platform"], s["Bonds listed here"], s["Bonds NOT listed here (sold elsewhere)"],
                s["…issuer not on this platform at all"], s["…issuer already on this platform"],
                sum(1 for b in wide if s["Platform"] not in b["carriers"]
                    and (b["is_ipo"] or s["Platform"] not in IPO_ONLY_PLATFORMS))]
        for i, v in enumerate(vals):
            c = ws.cell(r, 2 + i, v)
            c.border = box
            if i == 3:
                c.fill = red
            if i == 4:
                c.fill = yel
            if i == 5:
                c.fill = star
        c = ws.cell(r, 8, "Open list →")
        _jump(c, names[s['Platform']])
        c.font, c.border = link_font, box
    r += 1
    c = ws.cell(r, 2, "All platforms in one list")
    c.border = box
    for i in range(3, 8):
        ws.cell(r, i).border = box
    c = ws.cell(r, 8, "Open list →")
    _jump(c, "All platforms together")
    c.font, c.border = link_font, box

    r += 2
    ws.cell(r, 2, "Words used in the lists").font = h2
    for term, meaning in (
            ("Company (issuer)", "The company borrowing the money, e.g. Muthoot Fincorp."),
            ("Bond ID (ISIN)", "The unique 12-character code of one bond. One company can have many bonds."),
            ("Public issue (NCD IPO)", "A new bond issue open for applications; it gets its ISIN after allotment."),
            ("Return per year (yield %)", "Highest yield shown for this bond on any platform."),
            ("Interest rate (coupon %)", "The interest the bond pays on its face value."),
            ("Repays on (maturity)", "The date the bond pays back the money."),
            ("Credit rating", "Agency opinion of safety: AAA safest, then AA, A, BBB … lower = riskier."),
            ("Minimum investment (₹)", "Smallest amount you can buy on the platform that sells it."),
    ):
        r += 1
        ws.cell(r, 2, term).font = Font(bold=True)
        ws.cell(r, 3, meaning)
    r += 2
    ws.cell(r, 2, "Good to know").font = h2
    for line in ("Government securities (G-Secs, state loans, T-bills) are left out – they are not NCDs.",
                 "Phillip Capital only sells public NCD issues, so it is only checked for those.",
                 "Not compared: " + NOT_COMPARED_TEXT,
                 "Platforms add and sell out bonds during the day; this is a snapshot taken at the time of the scan."):
        r += 1
        ws.cell(r, 2, "•  " + line)

    # ------------------------------------------------------------------ most-listed bonds
    green_ok = PatternFill("solid", fgColor="C6EFCE")
    red_x = PatternFill("solid", fgColor="FFC7CE")
    band = PatternFill("solid", fgColor="D9E1F2")

    def bond_id(b):
        return b["ISIN"] or "Public issue (no ISIN yet)"

    def applies(b, p):          # Phillip Capital is only checked for public issues
        return b["is_ipo"] or p not in IPO_ONLY_PLATFORMS

    # grid: one row per bond, one column per platform
    ws = wb.create_sheet("Most-listed bonds")
    used.add("Most-listed bonds")
    ws.sheet_view.showGridLines = False
    ws.cell(1, 1, f"Bonds sold on {MIN_WIDE}+ platforms – and which platforms DON'T have them   (scan {scan_txt})"
            ).font = Font(size=14, bold=True, color=NAVY)
    back = ws.cell(2, 1, "← Back to START HERE")
    _jump(back, "START HERE")
    back.font = link_font
    ws.cell(2, 4, "✓ = platform sells it").fill = green_ok
    ws.cell(2, 6, "✗ MISSING = platform does not sell it").fill = red_x
    ws.cell(2, 9, "n/a = platform only sells public issues").fill = grey
    fixed = [("#", 5), ("Company (issuer)", 30), ("Bond ID (ISIN)", 16), ("Repays on", 12),
             ("Yield %", 8), ("Credit rating", 16), ("Sold on how many platforms", 10)]
    H = 4
    for i, (h, w) in enumerate(fixed, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for j, p in enumerate(platforms):
        ws.column_dimensions[get_column_letter(len(fixed) + 1 + j)].width = 10
    ws.column_dimensions[get_column_letter(len(fixed) + len(platforms) + 1)].width = 45
    heads = [h for h, _ in fixed] + list(platforms) + ["MISSING ON"]
    for i, h in enumerate(heads, start=1):
        c = ws.cell(H, i, h)
        c.font, c.fill, c.border = hdr_font, hdr_fill, box
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[H].height = 60
    for n, b in enumerate(wide, start=1):
        rr = H + n
        mat = _to_date(b["Maturity"])
        vals = [n, b["Issuer"], bond_id(b), mat or (b["Maturity"] or ""), b["Best yield %"] if b["Best yield %"] is not None else "",
                b["Rating"], f"{b['# platforms']} of {len(platforms)}"]
        for i, v in enumerate(vals, start=1):
            c = ws.cell(rr, i, v)
            c.border = box
            c.alignment = Alignment(vertical="center", wrap_text=(i == 2))
        if mat:
            ws.cell(rr, 4).number_format = "dd-mmm-yyyy"
        if b["Best yield %"] is not None:
            ws.cell(rr, 5).number_format = PCT
        missing_on = []
        for j, p in enumerate(platforms):
            c = ws.cell(rr, len(fixed) + 1 + j)
            c.border, c.alignment = box, Alignment(horizontal="center", vertical="center")
            if p in b["carriers"]:
                c.value, c.fill = "✓", green_ok
            elif not applies(b, p):
                c.value, c.fill = "n/a", grey
            else:
                c.value, c.fill, c.font = "✗ MISSING", red_x, Font(bold=True, color="9C0006")
                missing_on.append(p)
        c = ws.cell(rr, len(heads), ", ".join(missing_on))
        c.border, c.alignment, c.font = box, Alignment(wrap_text=True, vertical="center"), Font(bold=True, color="9C0006")
    ws.auto_filter.ref = f"A{H}:{get_column_letter(len(heads))}{H + max(len(wide), 1)}"
    ws.freeze_panes = ws.cell(H + 1, 4)
    ws.print_title_rows = f"{H}:{H}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    # list grouped by platform
    ws = wb.create_sheet("Most-listed by platform")
    used.add("Most-listed by platform")
    ws.sheet_view.showGridLines = False
    ws.cell(1, 1, f"For each platform: bonds sold on {MIN_WIDE}+ other platforms that it does NOT have   (scan {scan_txt})"
            ).font = Font(size=14, bold=True, color=NAVY)
    back = ws.cell(2, 1, "← Back to START HERE")
    _jump(back, "START HERE")
    back.font = link_font
    ws.cell(2, 4, "RED row = company not on this platform at all").fill = red
    ws.cell(2, 7, "YELLOW row = company is there, but not this bond").fill = yel
    gcols = [("#", 5), ("Company (issuer)", 34), ("Bond ID (ISIN)", 18), ("Repays on", 12), ("Yield %", 8),
             ("Credit rating", 18), ("Sold on how many platforms", 10), ("Sold on these platforms", 50),
             ("Is the company on this platform?", 16), ("Bond page", 9)]
    for i, (h, w) in enumerate(gcols, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    issuers_on = {p: set(df.loc[df["platform"] == p, "issuer_key"]) for p in platforms}
    per = sorted(platforms, key=lambda p: -sum(1 for b in wide if p not in b["carriers"] and applies(b, p)))
    rr = 3
    for p in per:
        gap = [b for b in wide if p not in b["carriers"] and applies(b, p)]
        rr += 2
        c = ws.cell(rr, 1, f"{p}  –  missing {len(gap)} of the {len(wide)} most-listed bonds")
        c.font = Font(size=12, bold=True, color=NAVY)
        for i in range(1, len(gcols) + 1):
            ws.cell(rr, i).fill = band
        if not gap:
            rr += 1
            ws.cell(rr, 2, "Has all of them ✓").font = Font(color="006100", bold=True)
            continue
        rr += 1
        for i, (h, _) in enumerate(gcols, start=1):
            c = ws.cell(rr, i, h)
            c.font, c.fill, c.border = hdr_font, hdr_fill, box
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.row_dimensions[rr].height = 32
        for n, b in enumerate(gap, start=1):
            rr += 1
            absent = b["issuer_key"] not in issuers_on[p]
            fill = red if absent else yel
            mat = _to_date(b["Maturity"])
            vals = [n, b["Issuer"], bond_id(b), mat or (b["Maturity"] or ""),
                    b["Best yield %"] if b["Best yield %"] is not None else "", b["Rating"],
                    b["# platforms"], b["Available on"], "No" if absent else "Yes – other bonds", ""]
            for i, v in enumerate(vals, start=1):
                c = ws.cell(rr, i, v)
                c.border, c.fill = box, fill
                c.alignment = Alignment(vertical="top", wrap_text=i in (2, 8))
            if mat:
                ws.cell(rr, 4).number_format = "dd-mmm-yyyy"
            if b["Best yield %"] is not None:
                ws.cell(rr, 5).number_format = PCT
            if str(b["Link"]).startswith("http"):
                c = ws.cell(rr, 10, "open")
                c.hyperlink, c.font = b["Link"], Font(color="0563C1", underline="single")
    ws.freeze_panes = "A3"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    # ------------------------------------------------------------------ list sheets
    cols = [  # (header, source column, width, number format)
        ("#", None, 5, None),
        ("Company (issuer)", "Issuer", 34, None),
        ("Bond ID (ISIN)", "ISIN", 15, None),
        ("Kind of bond", "Bond type", 18, None),
        ("Repays on (maturity)", "Maturity", 13, "dd-mmm-yyyy"),
        ("Return per year (yield %)", "Best yield %", 11, PCT),
        ("Interest rate (coupon %)", "Coupon %", 11, PCT),
        ("Credit rating", "Rating", 20, None),
        ("Minimum investment (₹)", "Min investment ₹", 13, INR),
        ("Sold on these platforms", "Available on", 38, None),
        ("No. of platforms selling it", "# platforms", 10, "0"),
        ("Is the company on this platform?", "Issuer already on this platform?", 16, None),
        ("Bond page", "Link", 9, None),
    ]

    def list_sheet(title, heading, rows, extra_first=None):
        ws = wb.create_sheet(title)
        ws.sheet_view.showGridLines = False
        allcols = ([extra_first] if extra_first else []) + cols
        ws.cell(1, 1, heading).font = Font(size=14, bold=True, color=NAVY)
        back = ws.cell(2, 1, "← Back to START HERE")
        _jump(back, "START HERE")
        back.font = link_font
        ws.cell(2, 4, "RED row = company not on this platform at all").fill = red
        ws.cell(2, 7, "YELLOW row = company is there, but not this bond").fill = yel
        ws.cell(3, 1, "Tip: use the ▼ arrows in the blue header row to filter or sort.  "
                      "Bonds sold on the most platforms are at the top.").font = Font(italic=True, color="595959")
        H = 4
        for i, (h, _, w, _) in enumerate(allcols, start=1):
            c = ws.cell(H, i, h)
            c.font, c.fill, c.border = hdr_font, hdr_fill, box
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.row_dimensions[H].height = 45
        for n, (_, rec) in enumerate(rows.iterrows(), start=1):
            rr = H + n
            absent = str(rec.get("Issuer already on this platform?", "")).startswith("No")
            fill = red if absent else yel
            for i, (h, src, _, fmt) in enumerate(allcols, start=1):
                if src is None:
                    v = n
                elif src == "Maturity":
                    v = _to_date(rec.get(src)) or (rec.get(src) or "")
                elif src == "Issuer already on this platform?":
                    v = "No" if absent else "Yes – other bonds"
                else:
                    v = rec.get(src)
                    if v is None or (isinstance(v, float) and pd.isna(v)):
                        v = ""
                c = ws.cell(rr, i, v)
                c.border, c.fill = box, fill
                c.alignment = wrap if src in ("Available on", "Issuer", "Rating") else Alignment(vertical="top")
                if fmt and v != "":
                    c.number_format = fmt
                if src == "Link":
                    url = str(rec.get("Link") or "")
                    if url.startswith("http"):
                        c.value, c.hyperlink, c.font = "open", url, Font(color="0563C1", underline="single")
                    else:
                        c.value = ""
        last = H + max(len(rows), 1)
        if len(rows) == 0:
            ws.cell(H + 1, 1, "Nothing missing – this platform has every bond the others sell.").fill = grey
        ws.auto_filter.ref = f"A{H}:{get_column_letter(len(allcols))}{last}"
        ws.freeze_panes = ws.cell(H + 1, 3 if not extra_first else 4)
        ws.print_title_rows = f"{H}:{H}"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_margins = PageMargins(left=0.3, right=0.3, top=0.4, bottom=0.4)
        return ws

    for p in platforms:
        part = miss[miss["Not listed on"] == p] if not miss.empty else miss
        extra = " (it only sells public NCD issues, so only those are checked)" if p in IPO_ONLY_PLATFORMS else ""
        list_sheet(names[p], f"Bonds NOT on {p} – {len(part)} bonds sold elsewhere{extra}   (scan {scan_txt})", part)
    list_sheet("All platforms together", f"All missing bonds, every platform – {len(miss)} rows   (scan {scan_txt})",
               miss, extra_first=("Missing on", "Not listed on", 22, None))

    wb.active = 0
    path = writable(REPORTS / f"NCD_Missing_Bonds_{date}.xlsx")
    wb.save(path)
    latest = REPORTS / "NCD_Missing_Bonds_LATEST.xlsx"
    try:
        shutil.copyfile(path, latest)
    except PermissionError:
        print(f"  note: {latest.name} is open in Excel – close it to get today's copy next time")
    return path


def build(date=None, status_df=None):
    REPORTS.mkdir(exist_ok=True)
    date, df = load(date)
    df, ref = split_reference(df)
    platforms, issuers, overview, isins, bonds = tables(df)
    not_scanned = {}
    if status_df is not None:
        for _, r in status_df.iterrows():
            if r["status"] != "OK" and r["platform"] not in REFERENCE_PLATFORMS:
                not_scanned[r["platform"]] = NOT_SCANNED_NOTES.get(r["platform"], r["note"])
    else:
        not_scanned = {k: v for k, v in NOT_SCANNED_NOTES.items() if k not in platforms}
    watch = []
    for name, needle in (("Capri Global", "capri global"), ("FinStars Capital", "finstars")):
        hit = df[df["issuer_name"].str.lower().str.contains(needle, regex=False)]
        watch.append({"name": name, "on": sorted(set(hit["platform"]))})
    x = write_excel(date, platforms, issuers, overview, isins, bonds, status_df)
    h = write_html(date, platforms, issuers, overview, isins, bonds, not_scanned, watch)
    m = write_missing_bonds(date, df, platforms, status_df)
    print(f"Analysis page: {h}\nAnalysis workbook: {x}\nMissing bonds workbook: {m}")
    import leads                      # lead workbook for the consultancy: reports/NCD_Leads.xlsx
    lp, st = leads.write(date, df, platforms, ref)
    print(f"LEAD WORKBOOK: {lp}  ({st['bonds']} bonds, {st['issuers']} companies, {st['leads']} open leads, "
          f"{st['high']} HIGH priority, {st['untapped']} untapped companies)")
    try:                              # master database + daily "only what's new" file
        import master
        master.run(date, pd.read_csv(SNAP / f"{date}.csv", dtype={"isin": str}), status_df)
    except Exception as e:  # noqa: BLE001
        import traceback
        print(f"Master database step failed: {e}")
        traceback.print_exc(limit=4)
    return h, x


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass
    build(sys.argv[1] if len(sys.argv) > 1 else None)
