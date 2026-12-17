#!/usr/bin/env python3
"""Excel -> data.js (+ optional single-file dist/store-map.html).

Usage:
    python build.py stores.xlsx [--stations stations.csv] [--no-inline]

Sheets expected in the workbook:
    stores    one row per store (lat/lng columns, flags, ...)
    Campains  one row per campaign record, joined to stores by "شناسه فروشگاه"
    Actions   one row per store, joined to stores by "کد نوین" (not unique in
              `stores`, so GTM code / brand are used to disambiguate)

Phone numbers, mobile numbers, customer personal names and the "created by /
edited by" columns are deliberately NOT exported.
"""
import argparse
import csv
import json
import math
import re
import statistics
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent
APP = ROOT / "app"          # web app sources (index.html, vendor/)
OUT_ROOT = ROOT             # where out/ and dist/ are written (launcher.py overrides both)

# ---------------------------------------------------------------- columns
C_ID = "شناسه فروشگاه"
C_NV = "کد نوین"
C_GTM = "کد GTM فروشگاه"
C_LAT = "عرض جغرافیایی فروشگاه"
C_LNG = "طول جغرافیایی فروشگاه"

STORE_MAP = {  # output key -> source column
    "n": "نام فروشگاه",
    "b": "برند فروشگاه",
    "p": "استان",
    "c": "شهر",
    "a": "آدرس",
    "pos": "موقعیت استراتژیک",
    "biz": "موقعیت تجاری",
    "rg": "منطقه شهرداری",
    "cp": "شرکت",
    "cb": "برند رقیب",
}
NUM_MAP = {
    "ar": "مساحت (متر مربع)",
    "wh": "مساحت انبار (متر مربع)",
    "cd": "مسافت تا فروشگاه رقیب(متر)",
}
FLAG_MAP = {  # tri-state flags: 1 / 0 / None
    "d": "منطقه پرتراکم جمعیتی؟",
    "w": "منطقه مرفه نشین؟",
    "m": "نزدیک مترو است؟",
    "t": "نزدیک حمل و نقل عمومی؟",
    "bus": "نزدیک ایستگاه اتوبوس؟",
}
ACTION_SKIP = {"ردیف", "کد نوین", "کد GTM", "نام فروشگاه", "شهر"}

# Iran bounding box (generous)
LAT_MIN, LAT_MAX, LNG_MIN, LNG_MAX = 24.5, 40.5, 43.5, 63.8
SUSPICIOUS_KM = 100  # distance from the median of the same city


# ---------------------------------------------------------------- helpers
_DIG = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")


def fa(s):
    """Normalize Arabic letter forms to Persian ones."""
    return s.replace("ي", "ی").replace("ك", "ک").replace("ۀ", "ه").strip()


def txt(v):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return None
    if isinstance(v, str):
        v = fa(v)
        return v or None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return fa(str(v))


def num(v):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return None
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return int(f) if f.is_integer() else round(f, 2)


def coord(v):
    """Latitude / longitude: keep full precision (num() would round to 2 decimals)."""
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return None if math.isnan(f) else round(f, 6)


def tri(v):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return None
    if isinstance(v, bool):
        return int(v)
    s = str(v).strip().lower()
    if s in ("true", "1", "بله", "دارد"):
        return 1
    if s in ("false", "0", "خیر", "ندارد"):
        return 0
    return None


def jdate(v):
    """'1405-09-01' / '1405/09/08' / '14,050,910' -> '1405/09/10'."""
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return None
    d = re.sub(r"\D", "", str(v).translate(_DIG))
    if len(d) == 8:
        return f"{d[:4]}/{d[4:6]}/{d[6:]}"
    return str(v)


def hav(la1, lo1, la2, lo2):
    r = 6371008.8
    p1, p2 = math.radians(la1), math.radians(la2)
    dp, dl = p2 - p1, math.radians(lo2 - lo1)
    h = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(h))


def qty_of(typ, desc):
    """'تراکت (عدد) - 500' -> 500; anything else -> None."""
    if not desc or not typ:
        return None
    pre = typ + " - "
    if desc.startswith(pre):
        rest = desc[len(pre):].strip().replace(",", "")
        if rest.isdigit():
            return int(rest)
    return None


# ---------------------------------------------------------------- build
def build(xlsx, stations_csv=None):
    sheets = pd.read_excel(xlsx, sheet_name=None)
    for need in ("stores", "Campains"):
        if need not in sheets:
            sys.exit(f"sheet '{need}' not found in {xlsx} (found: {list(sheets)})")
    st, cp = sheets["stores"], sheets["Campains"]
    ac = sheets.get("Actions")

    stores, report = [], defaultdict(list)
    for _, r in st.iterrows():
        la, lo = coord(r[C_LAT]), coord(r[C_LNG])
        s = {"id": int(r[C_ID]), "nv": num(r[C_NV]), "gtm": num(r[C_GTM]) or None}
        for k, col in STORE_MAP.items():
            s[k] = txt(r.get(col))
        for k, col in NUM_MAP.items():
            s[k] = num(r.get(col))
        for k, col in FLAG_MAP.items():
            s[k] = tri(r.get(col))
        ok = la is not None and lo is not None and LAT_MIN <= la <= LAT_MAX and LNG_MIN <= lo <= LNG_MAX
        s["la"], s["lo"] = (la, lo) if la is not None and lo is not None else (None, None)
        s["sus"] = 0 if ok else 1
        stores.append(s)

    # suspicious: far from the median of its own city (cities with >= 3 good rows)
    by_city = defaultdict(list)
    for s in stores:
        if s["sus"] == 0:
            by_city[(s["p"], s["c"])].append(s)
    for key, rows in by_city.items():
        if len(rows) < 3:
            continue
        mla = statistics.median(x["la"] for x in rows)
        mlo = statistics.median(x["lo"] for x in rows)
        for x in rows:
            if hav(x["la"], x["lo"], mla, mlo) > SUSPICIOUS_KM * 1000:
                x["sus"] = 2

    ids = {s["id"] for s in stores}
    by_nv = defaultdict(list)
    for s in stores:
        by_nv[s["nv"]].append(s)

    # ------------------------------------------------ campaigns
    types, teams = [], []
    ti, mi = {}, {}
    camps, orphans = [], 0
    for _, r in cp.iterrows():
        sid = int(r[C_ID])
        if sid not in ids:
            orphans += 1
            continue
        typ, team = txt(r["نوع اقدام"]) or "نامشخص", txt(r["تیم"]) or "نامشخص"
        if typ not in ti:
            ti[typ] = len(types)
            types.append(typ)
        if team not in mi:
            mi[team] = len(teams)
            teams.append(team)
        desc = txt(r["شرح اقدام"])
        status = txt(r["آخرین وضعیت اقدام"])
        if status == "0":
            status = None
        camps.append([sid, ti[typ], desc, jdate(r["تاریخ شروع"]), jdate(r["تاریخ پایان"]),
                      status, mi[team], qty_of(typ, desc)])

    # ------------------------------------------------ actions
    actions, unmatched = [], []
    if ac is not None:
        for _, r in ac.iterrows():
            code = num(r["کد نوین"])
            data = {}
            for col in ac.columns:
                if col in ACTION_SKIP:
                    continue
                v = txt(r[col])
                if v:
                    data[col] = v
            cands = by_nv.get(code, [])
            if len(cands) > 1:
                g = num(r.get("کد GTM"))
                narrowed = [c for c in cands if g and c["gtm"] == g]
                if not narrowed:
                    br = txt(r.get("برند"))
                    narrowed = [c for c in cands if br and c["b"] and br in c["b"]]
                cands = narrowed or cands
            if not cands:
                unmatched.append(code)
                continue
            if not data:
                continue
            actions.append({"nv": code, "sids": [c["id"] for c in cands],
                            "amb": len(cands) > 1, "d": data})

    # ------------------------------------------------ stations (optional)
    stations = []
    if stations_csv:
        with open(stations_csv, encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
        def pick(row, names):
            for k, v in row.items():
                if k and k.strip().lower() in names:
                    return v
        for row in rows:
            try:
                la = float(str(pick(row, {"lat", "latitude", "عرض", "عرض جغرافیایی"})).translate(_DIG))
                lo = float(str(pick(row, {"lng", "lon", "long", "longitude", "طول", "طول جغرافیایی"})).translate(_DIG))
            except (TypeError, ValueError):
                continue
            stations.append([fa(pick(row, {"name", "station", "نام", "ایستگاه", "نام ایستگاه"}) or ""),
                             la, lo,
                             fa(pick(row, {"line", "خط"}) or ""),
                             fa(pick(row, {"city", "شهر"}) or "")])

    data = {
        "meta": {"built": datetime.now().strftime("%Y-%m-%d %H:%M"),
                 "stores": len(stores), "camps": len(camps)},
        "stores": stores, "types": types, "teams": teams,
        "camps": camps, "actions": actions, "stations": stations,
    }

    # ------------------------------------------------ report
    print(f"stores            : {len(stores)}")
    print(f"campaign records  : {len(camps)} (orphans skipped: {orphans})")
    print(f"campaign types    : {len(types)}   teams: {len(teams)}")
    print(f"invalid coords    : {sum(s['sus'] == 1 for s in stores)}")
    print(f"suspicious coords : {sum(s['sus'] == 2 for s in stores)} (> {SUSPICIOUS_KM} km from city median)")
    print(f"actions rows used : {len(actions)}  unmatched codes: {unmatched}")
    print(f"stations          : {len(stations)}")

    out = OUT_ROOT / "out"
    out.mkdir(exist_ok=True)
    with open(out / "coord_issues.csv", "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["id", "name", "province", "city", "lat", "lng", "issue"])
        for s in stores:
            if s["sus"]:
                w.writerow([s["id"], s["n"], s["p"], s["c"], s["la"], s["lo"],
                            "invalid" if s["sus"] == 1 else f"far from city median (>{SUSPICIOUS_KM}km)"])
    return data


def write_outputs(data, inline=True):
    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    js = "window.STORE_DATA=" + payload + ";\n"
    (APP / "data.js").write_text(js, encoding="utf-8")
    print(f"wrote app/data.js ({len(js) / 1024:.0f} KB)")
    if not inline:
        return
    html = (APP / "index.html").read_text(encoding="utf-8")

    def css(m):
        return "<style>" + (APP / m.group(1)).read_text(encoding="utf-8") + "</style>"

    def script(m):
        body = (APP / m.group(1)).read_text(encoding="utf-8").replace("</script", "<\\/script")
        return "<script>" + body + "</script>"

    html = re.sub(r'<link rel="stylesheet" href="([^"]+)">', css, html)
    html = re.sub(r'<script src="([^"]+)"></script>', script, html)
    dist = OUT_ROOT / "dist"
    dist.mkdir(exist_ok=True)
    (dist / "store-map.html").write_text(html, encoding="utf-8")
    print(f"wrote dist/store-map.html ({len(html) / 1024:.0f} KB) - single file, open it in a browser")
    return dist / "store-map.html"


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--stations", help="CSV with columns name,lat,lng[,line,city]")
    ap.add_argument("--no-inline", action="store_true", help="skip dist/store-map.html")
    a = ap.parse_args()
    write_outputs(build(a.xlsx, a.stations), inline=not a.no_inline)
