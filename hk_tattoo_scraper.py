#!/usr/bin/env python3
"""Collect Hong Kong tattoo shops / studios / artists / suppliers from free public
sources and export to .xlsx (one sheet for everything, one sheet per source).

Usage (from a normal terminal, NOT the >>> prompt):
    python hk_tattoo_scraper.py                 # run all sources
    python hk_tattoo_scraper.py --only osm      # one source

Deps: pip install -r requirements.txt
"""
from __future__ import annotations

import argparse
import logging
import re
import sys
import time
import urllib.parse
import urllib.robotparser
from functools import lru_cache

import requests

# ---------------------------------------------------------------- config ----

OUTPUT_XLSX = "hk_tattoo_directory.xlsx"
USER_AGENT = "hk-tattoo-research/1.0 (personal non-commercial research)"
REQUEST_DELAY = 0.7          # seconds between requests to the same host (429/5xx back off automatically)
RESPECT_ROBOTS = False       # user decision: ignore robots.txt (login walls / 403s are still skipped, not bypassed)
RETRIES = 3
TIMEOUT = 45
OVERPASS_TIMEOUT = 200

# Coordinate sanity box for non-OSM records (OSM is already limited to the HK
# area by Overpass). ponytail: a box, not the real border -- it clips Shenzhen
# only north of 22.58; use a polygon (shapely) if that matters.
HK_BBOX = (22.13, 113.80, 22.58, 114.45)   # min_lat, min_lon, max_lat, max_lon

OVERPASS_ENDPOINTS = [
    "https://overpass-api.de/api/interpreter",
    "https://overpass.kumi.systems/api/interpreter",
]

# 18 districts: english, traditional chinese, centroid (used to infer district)
DISTRICTS = [
    ("Central and Western", "中西區", 22.2847, 114.1548),
    ("Wan Chai", "灣仔區", 22.2783, 114.1747),
    ("Eastern", "東區", 22.2833, 114.2250),
    ("Southern", "南區", 22.2470, 114.1590),
    ("Yau Tsim Mong", "油尖旺區", 22.3120, 114.1700),
    ("Sham Shui Po", "深水埗區", 22.3300, 114.1600),
    ("Kowloon City", "九龍城區", 22.3280, 114.1920),
    ("Wong Tai Sin", "黃大仙區", 22.3420, 114.1950),
    ("Kwun Tong", "觀塘區", 22.3150, 114.2260),
    ("Tsuen Wan", "荃灣區", 22.3710, 114.1140),
    ("Tuen Mun", "屯門區", 22.3910, 113.9770),
    ("Yuen Long", "元朗區", 22.4450, 114.0220),
    ("North", "北區", 22.4940, 114.1380),
    ("Tai Po", "大埔區", 22.4500, 114.1700),
    ("Sha Tin", "沙田區", 22.3860, 114.1930),
    ("Sai Kung", "西貢區", 22.3810, 114.2710),
    ("Islands", "離島區", 22.2610, 113.9440),
    ("Kwai Tsing", "葵青區", 22.3550, 114.1300),
]

# Neighbourhood keywords used for search queries and address-based HK checks.
AREAS_ZH = ["旺角", "尖沙咀", "銅鑼灣", "中環",
            "觀塘", "灣仔", "深水埗", "荃灣",
            "沙田", "元朗", "屯門", "西環",
            "北角", "九龍灣", "將軍澳",
            "上環", "太子"]
AREAS_EN = ["Mong Kok", "Tsim Sha Tsui", "Causeway Bay", "Central", "Kwun Tong",
            "Wan Chai", "Sham Shui Po", "Tsuen Wan", "Sha Tin", "Yuen Long",
            "Tuen Mun", "North Point", "Kowloon Bay", "Tseung Kwan O", "Sheung Wan"]

KEYWORDS_ZH = ["紋身", "紋身店", "紋身工作室",
               "香港紋身", "刺青", "紋身用品"]
STYLES_ZH = ["日式", "幼線", "寫實", "黑灰",
             "遮紋身"]
KEYWORDS_EN = ["tattoo shop Hong Kong", "tattoo studio Hong Kong",
               "tattoo artist Hong Kong", "tattoo parlour Hong Kong",
               "best tattoo Hong Kong", "tattoo price Hong Kong",
               "tattoo supply Hong Kong"]

TATTOO_RE = re.compile(r"紋身|刺青|纹身|tattoo", re.I)

# --- art-tattoo-only classification (see classify()). Tune these if the drop log looks wrong.
# Eyebrow / lip / semi-permanent makeup and other beauty-only services.
EXCLUDE_RE = re.compile(
    r"紋眉|繡眉|绣眉|纹眉|飄眉|飘眉|霧眉|雾眉|眉毛|繡唇|绣唇|紋唇|纹唇|唇部|眼線|眼线|"
    r"半永久|微針|微针|美甲|美睫|植髮|植发|microblading|eyebrow|\bbrows?\b|\bpmu\b|"
    r"permanent[ _-]?make-?up|lip blush|areola|\blash", re.I)
BEAUTY_RE = re.compile(
    r"beauty|美容|\bspa\b|skin|護膚|护肤|纖體|纤体|salon|髮型|发型|clinic|診所|醫學|医学|"
    r"dermatolog|cosmetic|facial|wellness", re.I)
# Evidence of real (artistic) tattooing: lets a beauty salon through.
ART_RE = re.compile(
    r"刺青|日式|幼線|幼线|寫實|写实|黑灰|傳統|传统|彩色|圖騰|图腾|花臂|blackwork|realism|"
    r"fine.?line|traditional|neo.?trad|custom tattoo|tattoo art|tattoo artist|irezumi|"
    r"watercolou?r|\bink\b", re.I)
SUPPLIER_RE = re.compile(
    r"suppl(?:y|ies|ier)|equipment|wholesale|distribut|紋身用品|紋身器材|紋身材料|紋身機|"
    r"器材|用品|machines?\b|cartridges?|needles?", re.I)
ARTIST_RE = re.compile(r"artist|紋身師|刺青師|纹身师", re.I)
# Shop/company wording: a name with this is a business, not a solo artist, even if it
# also says "artist" (e.g. "XYZ Tattoo Studio - resident artists").
SHOP_RE = re.compile(
    r"studio|工作室|工作坊|parlour|parlor|company|\bco\.?\b|有限公司|集團|集团|group\b|"
    r"gallery|collective|團隊|团队|chain|branch|分店|分行", re.I)
ONLY_ARTISTS = True     # user decision: keep individual artists only, drop shops/studios/suppliers

# Instagram leads supplied by the user. A public-page fetch is attempted (og: meta only);
# login wall / 403 -> skipped. Always recorded as social links and merged into other records.
# (handle, category) -- None means "studio".
SEEDS = [
    ("storytattoohk.equipment", "supplier"),
    ("hktattoosupply.tsg", "supplier"),
    ("meaniquetattoo", None),
    ("onehongkongsupply", "supplier"),
    ("aficionadotattoosupply", "supplier"),
]

# Website enrichment: homepages we fetch for phone/address/social links (via fetch(): robots + rate limit).
ENRICH_MAX = 300
SKIP_HOSTS = ("instagram.com", "facebook.com", "fb.com", "fb.me")
SOCIAL_HREF_RE = re.compile(r"instagram\.com|facebook\.com|wa\.me|whatsapp|linktr\.ee|line\.me|t\.me", re.I)


def zh_queries() -> list[str]:
    q = list(KEYWORDS_ZH)
    q += ["紋身" + a for a in AREAS_ZH]
    q += [s + "紋身" for s in STYLES_ZH]
    return q


def en_queries() -> list[str]:
    return KEYWORDS_EN + ["tattoo near " + a for a in AREAS_EN]


FIELDS = ["name_zh", "name_en", "category", "address", "district", "phone", "website",
          "social_links", "latitude", "longitude", "source", "source_url"]

log = logging.getLogger("hktattoo")

# ------------------------------------------------------------ http layer ----

_session = requests.Session()
_session.headers["User-Agent"] = USER_AGENT
_session.headers["Accept"] = "*/*"
_session.headers["Accept-Language"] = "zh-HK,zh;q=0.9,en;q=0.8"
_last_hit: dict[str, float] = {}


@lru_cache(maxsize=None)
def _robots(host_root: str):
    rp = urllib.robotparser.RobotFileParser()
    try:   # urllib's own UA gets 403 from some hosts -> treated as disallow-all
        r = _session.get(host_root + "/robots.txt", timeout=TIMEOUT)
        rp.parse(r.text.splitlines() if r.ok else [])
    except Exception as e:        # unreachable robots.txt -> assume allowed, log it
        log.warning("robots.txt unreadable for %s (%s); proceeding", host_root, e)
        rp.parse([])
    return rp


def _robots_delay(url: str) -> float:
    p = urllib.parse.urlsplit(url)
    return float(_robots(p.scheme + "://" + p.netloc).crawl_delay(USER_AGENT) or 0)


def allowed(url: str) -> bool:
    p = urllib.parse.urlsplit(url)
    return _robots(p.scheme + "://" + p.netloc).can_fetch(USER_AGENT, url)


def fetch(url: str, *, method="GET", data=None, check_robots=True, timeout=TIMEOUT,
          json=None, headers=None):
    """Rate-limited, retrying fetch. Returns Response or None (blocked/failed)."""
    check_robots = check_robots and RESPECT_ROBOTS
    if check_robots and not allowed(url):
        log.info("robots.txt disallows %s -- skipping", url)
        return None
    host = urllib.parse.urlsplit(url).netloc
    delay = max(REQUEST_DELAY, _robots_delay(url) if check_robots else 0)
    for attempt in range(1, RETRIES + 1):
        wait = delay -(time.time() - _last_hit.get(host, 0))
        if wait > 0:
            time.sleep(wait)
        _last_hit[host] = time.time()
        try:
            r = _session.request(method, url, data=data, json=json, headers=headers,
                                 timeout=timeout)
        except requests.RequestException as e:
            log.warning("%s attempt %d failed: %s", url, attempt, e)
            time.sleep(2 ** attempt)
            continue
        if r.status_code in (401, 403, 404):
            log.info("%s returned %d -- skipping (%s)", url, r.status_code, r.text[:200])
            return None
        if r.status_code in (429, 502, 503, 504):
            log.warning("%s returned %d, backing off", url, r.status_code)
            time.sleep(5 * attempt)
            continue
        if r.ok:
            return r
        log.warning("%s returned %d", url, r.status_code)
        return None
    log.error("giving up on %s after %d attempts", url, RETRIES)
    return None

# ------------------------------------------------------ hong kong filter ----

PHONE_RE = re.compile(r"(?:\+?852[\s-]?)?([2356]\d{3}[\s-]?\d{4})\b")
HK_HINTS = ("hong kong", "hongkong", "香港", "kowloon", "九龍",
            "new territories", "新界")
NOT_HK = ("taiwan", "台灣", "台北", "shenzhen", "深圳",
          "廣州", "guangzhou", "中国", "中國", "shanghai")


def in_hong_kong(rec: dict) -> bool:
    lat, lon = rec.get("latitude"), rec.get("longitude")
    if lat is not None and lon is not None:
        if not (HK_BBOX[0] <= float(lat) <= HK_BBOX[2]
                and HK_BBOX[1] <= float(lon) <= HK_BBOX[3]):
            return False
        # the box also covers a strip of Shenzhen: if there is an address, it must say HK
        addr = str(rec.get("address") or "").lower()
        return not addr or rec.get("source") in ("openstreetmap", "overture") or (any(h in addr for h in HK_HINTS) and not any(x in addr for x in NOT_HK))
    blob = " ".join(str(rec.get(f) or "") for f in
                    ("address", "district", "name_zh", "name_en")).lower()
    if any(x in blob for x in NOT_HK):
        return False
    return (any(h in blob for h in HK_HINTS)
            or any(a in blob for a in AREAS_ZH)
            or any(a.lower() in blob for a in AREAS_EN))


def classify(rec: dict) -> tuple[str | None, str]:
    """(category, reason). category None = drop. Sources pass extra context in rec['_text']
    (category labels / listing text) which is used as weaker evidence than the name."""
    name = " %s %s " % (rec.get("name_zh") or "", rec.get("name_en") or "")
    extra = str(rec.get("_text") or "")
    site = str(rec.get("website") or "")
    if not TATTOO_RE.search(name + extra + site):
        return None, "no tattoo signal"
    art = ART_RE.search(name + extra)
    if SUPPLIER_RE.search(name + site + extra) and TATTOO_RE.search(name + site):
        return "supplier", ""
    # Eyebrow/PMU wording in the name always counts; in the listing text only when the
    # name itself doesn't say tattoo (a real studio may list PMU as a side service).
    if (EXCLUDE_RE.search(name)
            or (EXCLUDE_RE.search(extra) and not TATTOO_RE.search(name))) and not art:
        return None, "eyebrow/PMU"
    if BEAUTY_RE.search(name) and not art:
        return None, "beauty/spa without art tattoo"
    is_craft = "craft=tattoo" in extra          # OSM: individual/workshop tag, not shop=tattoo
    is_artist = (is_craft or ARTIST_RE.search(name)) and not SHOP_RE.search(name)
    return ("artist" if is_artist else "studio"), ""


def infer_district(rec: dict) -> str:
    addr = str(rec.get("address") or "") + " " + str(rec.get("name_zh") or "")
    for en, zh, _, _ in DISTRICTS:
        if zh in addr or zh[:-1] in addr or en.lower() in addr.lower():
            return zh + " / " + en
    lat, lon = rec.get("latitude"), rec.get("longitude")
    if lat is not None and lon is not None:
        en, zh, _, _ = min(DISTRICTS, key=lambda d:
                           (d[2] - float(lat)) ** 2 + (d[3] - float(lon)) ** 2)
        return zh + " / " + en
    return ""

# ------------------------------------------------------------- sources ------

# Hong Kong is admin_level=3 in OSM (not 2), so do NOT filter on admin_level.
# Relation 913110 = Hong Kong; area id = 3600000000 + relation id.
OVERPASS_QL = """
[out:json][timeout:180];
area(id:3600913110)->.hk;
(
  nwr["shop"="tattoo"](area.hk);
  nwr["craft"="tattoo"](area.hk);
  nwr["shop"="beauty"]["beauty"~"tattoo"](area.hk);
);
out center tags;
"""

SOCIAL_TAGS = ["contact:instagram", "contact:facebook", "contact:whatsapp",
               "instagram", "facebook", "contact:line", "contact:youtube"]


def _overpass(ql: str) -> list[dict]:
    for ep in OVERPASS_ENDPOINTS:
        r = fetch(ep, method="POST", data={"data": ql},
                  check_robots=False, timeout=OVERPASS_TIMEOUT)
        if not r:
            continue
        try:
            elements = r.json().get("elements", [])
        except ValueError:
            log.warning("overpass returned non-JSON from %s", ep)
            continue
        if not elements:
            log.warning("overpass %s returned 0 elements -- trying next endpoint", ep)
            continue
        out = []
        for el in elements:
            t = el.get("tags", {})
            name = t.get("name", "")
            lat = el.get("lat") or (el.get("center") or {}).get("lat")
            lon = el.get("lon") or (el.get("center") or {}).get("lon")
            addr = " ".join(filter(None, [
                t.get("addr:housenumber"), t.get("addr:street"), t.get("addr:suburb"),
                t.get("addr:district"), t.get("addr:city"), t.get("addr:full")]))
            socials = [k + "=" + t[k] for k in SOCIAL_TAGS if t.get(k)]
            has_han = bool(re.search(r"[一-鿿]", name))
            out.append({
                "name_zh": t.get("name:zh") or t.get("name:zh-Hant") or (name if has_han else ""),
                "name_en": t.get("name:en") or t.get("int_name") or ("" if has_han else name),
                "address": addr or t.get("address", ""),
                "district": t.get("addr:district", ""),
                "phone": t.get("phone") or t.get("contact:phone", ""),
                "website": t.get("website") or t.get("contact:website", ""),
                "social_links": "; ".join(socials),
                "latitude": lat, "longitude": lon,
                "_text": " ".join("%s=%s" % kv for kv in t.items()),   # e.g. shop=tattoo
                "source": "openstreetmap",
                "source_url": "https://www.openstreetmap.org/%s/%s" % (el["type"], el["id"]),
            })
        log.info("openstreetmap: %d raw elements", len(out))
        return out
    log.error("all Overpass endpoints failed or returned nothing")
    return []


# Second pass: anything with a tattoo-ish NAME, even if not tagged shop=tattoo.
# Slower (unindexed regex), so it is its own query and failure is non-fatal.
OVERPASS_NAME_QL = """
[out:json][timeout:180];
area(id:3600913110)->.hk;
nwr["name"~"紋身|刺青|tattoo|tatoo",i](area.hk);
out center tags;
"""


def source_osm() -> list[dict]:
    seen, out = set(), []
    for ql in (OVERPASS_QL, OVERPASS_NAME_QL):
        for rec in _overpass(ql):
            if rec["source_url"] not in seen:
                seen.add(rec["source_url"])
                out.append(rec)
    log.info("openstreetmap: %d unique elements total", len(out))
    return out


YP_BASE = "https://www.yp.com.hk/Keyword/s-{q}/p{page}/zh"
YP_QUERIES = ["紋身", "紋身店", "刺青", "紋身用品", "紋身器材",
              "tattoo", "tattoo studio", "tattoo supplies", "tattoo equipment"]
YP_MAX_PAGES = 8


def source_yp() -> list[dict]:
    """yp.com.hk keyword results (robots.txt allows it; Crawl-delay 10s honoured).
    Its 'tattoo' keyword also returns beauty/skin clinics, so keep only blocks
    that actually mention tattoo/紋身/刺青."""
    if _soup("") is None:
        return []
    out, seen, dropped = [], set(), 0
    for q in YP_QUERIES:
        for page in range(1, YP_MAX_PAGES + 1):
            r = fetch(YP_BASE.format(q=urllib.parse.quote(q), page=page))
            if not r:
                break
            blocks = _soup(r.text).select("div.companyInfo.responsiveDesktop")
            if not blocks:
                break
            for b in blocks:
                a = b.select_one(".companyTitle a")
                if not a:
                    continue
                title = a.get_text(" ", strip=True)
                url = urllib.parse.urljoin("https://www.yp.com.hk", a.get("href", ""))
                if url in seen:
                    continue
                seen.add(url)
                if not TATTOO_RE.search(b.get_text(" ", strip=True)):
                    dropped += 1
                    continue
                phone = addr = ""
                for cell in b.select(".companyDataCellContainer"):
                    icon = cell.select_one(".companyDataIcon")
                    val = cell.select_one(".companyDataValue")
                    style = (icon.get("style", "") if icon else "")
                    if not val:
                        continue
                    txt = val.get("title") or val.get_text(" ", strip=True)
                    if "phone.svg" in style:
                        phone = phone or txt
                    elif "map.svg" in style:
                        addr = addr or txt
                has_han = bool(re.search(r"[一-鿿]", title))
                out.append({
                    "name_zh": title if has_han else "", "name_en": "" if has_han else title,
                    "address": addr, "district": "", "phone": phone, "website": "",
                    "social_links": "", "latitude": None, "longitude": None,
                    "_text": " ".join(b.get_text(" ", strip=True).split())[:600],
                    "source": "yp.com.hk", "source_url": url,
                })
            log.info("yp.com.hk %r page %d: %d kept so far, %d irrelevant dropped",
                     q, page, len(out), dropped)
    return out


# --- Overture Maps Places: open Parquet on public S3, read remotely via DuckDB.
# No key, no scraping. Only the Hong Kong bbox rows/columns are downloaded.
OVERTURE_RELEASE = "latest"     # or pin e.g. "2026-08-20.0" (see docs.overturemaps.org)
OVERTURE_STAC = "https://stac.overturemaps.org/catalog.json"
OVERTURE_PATH = "s3://overturemaps-us-west-2/release/{rel}/theme=places/type=place/*"
OVERTURE_NAME_RE = "紋身|刺青|纹身|tattoo|tatoo"   # matched on names.primary


def _overture_release() -> str:
    if OVERTURE_RELEASE != "latest":
        return OVERTURE_RELEASE
    r = fetch(OVERTURE_STAC, check_robots=False)
    rel = r.json().get("latest") if r else None
    if not rel:
        raise RuntimeError("could not resolve latest Overture release; set OVERTURE_RELEASE")
    return rel


def _first(v):
    """First element of a list-ish DuckDB value, else the value itself."""
    if v is None:
        return None
    try:
        return v[0] if len(v) else None
    except TypeError:
        return v


def _common_name(common, langs) -> str:
    """names.common is a map lang->name; pandas may hand it back as dict or [(k, v)]."""
    if common is None:
        return ""
    if isinstance(common, dict) and set(common) == {"key", "value"}:   # DuckDB MAP -> pandas
        common = dict(zip(common["key"], common["value"]))
    try:
        d = dict(common)
    except (TypeError, ValueError):
        return ""
    return next((d[l] for l in langs if d.get(l)), "")


def source_overture() -> list[dict]:
    try:
        import duckdb
    except ImportError:
        log.error("duckdb not installed (pip install -r requirements.txt) -- skipping Overture")
        return []
    rel = _overture_release()
    src = "read_parquet('%s', hive_partitioning=1)" % OVERTURE_PATH.format(rel=rel)
    log.info("overture: querying release %s (this downloads only the HK slice)", rel)
    con = duckdb.connect()
    con.execute("INSTALL httpfs; LOAD httpfs; SET s3_region='us-west-2';")
    # Category column was renamed across releases (categories -> taxonomy): use whichever exists.
    cols = {row[0] for row in con.execute("DESCRIBE SELECT * FROM " + src).fetchall()}
    conds = ["regexp_matches(coalesce(names.primary, ''), ?, 'i')"]
    conds += ["lower(cast(%s as varchar)) LIKE '%%tattoo%%'" % c
              for c in ("taxonomy", "categories") if c in cols]
    cat_cols = [c for c in ("taxonomy", "categories") if c in cols]
    cat_expr = ("concat_ws(' ', " + ", ".join("cast(%s as varchar)" % c for c in cat_cols) + ")"
                if cat_cols else "''")
    sql = ("SELECT id, names.primary AS name, names.common AS common, " + cat_expr + " AS cat_text, "
           "addresses, phones, websites, socials, bbox.xmin AS lon, bbox.ymin AS lat "
           "FROM " + src + " WHERE bbox.xmin BETWEEN ? AND ? AND bbox.ymin BETWEEN ? AND ? "
           "AND (" + " OR ".join(conds) + ")")
    df = con.execute(sql, [HK_BBOX[1], HK_BBOX[3], HK_BBOX[0], HK_BBOX[2],
                           OVERTURE_NAME_RE]).df()
    df = df.astype(object).where(df.notna(), None)   # pandas NA -> None (NA has no truth value)
    out = []
    for row in df.itertuples():
        addr = _first(row.addresses) or {}
        if addr.get("country") and addr["country"] != "HK":
            continue                      # bbox also covers a strip of Shenzhen
        name = row.name or ""
        zh = _common_name(row.common, ("zh-Hant", "zh-HK", "zh"))
        en = _common_name(row.common, ("en",))
        if not zh and re.search(r"[一-鿿]", name):
            zh = name
        if not en and not re.search(r"[一-鿿]", name):
            en = name
        out.append({
            "name_zh": zh, "name_en": en,
            "address": ", ".join(filter(None, [addr.get("freeform"), addr.get("locality"),
                                               addr.get("region")])),
            "district": "", "phone": _first(row.phones) or "",
            "website": _first(row.websites) or "",
            "social_links": "; ".join(list(row.socials) if row.socials is not None else []),
            "latitude": row.lat, "longitude": row.lon,
            "_text": row.cat_text or "",
            "source": "overture", "source_url": "overture:place:" + row.id,
        })
    log.info("overture: %d places", len(out))
    return out


def _soup(html: str):
    try:
        from bs4 import BeautifulSoup
    except ImportError:
        log.info("beautifulsoup4 not installed -- HTML sources skipped")
        return None
    return BeautifulSoup(html, "html.parser")


# ------------------------------------------------------------- pipeline -----

def _norm(s) -> str:
    return re.sub(r"[\s\-_.,·・'\"()（）]+", "", str(s or "")).lower()


CAT_RANK = {"studio": 0, "artist": 1, "supplier": 2}


def _add_social(rec: dict, *links: str) -> None:
    have = [s.strip() for s in str(rec.get("social_links") or "").split(";") if s.strip()]
    rec["social_links"] = "; ".join(have + [l for l in links if l and l not in have])


def _ig_bio(rec: dict, handle: str) -> None:
    """Best-effort read of a public Instagram page's og: meta (real name, bio phone).
    Instagram serves a login wall to most bots -- then nothing is filled, no bypass attempted."""
    r = fetch(rec["source_url"])
    soup = _soup(r.text) if r and _soup("") else None
    title = soup.find("meta", property="og:title") if soup else None
    if not title or ("@" + handle).lower() not in title.get("content", "").lower():
        log.info("instagram %s: login wall / no public data", handle)
        return
    name = title["content"].split(" (@")[0].strip()
    if name and name.lower() != handle.lower():
        rec["name_en"] = name
    desc = soup.find("meta", property="og:description")
    m = PHONE_RE.search(desc.get("content", "")) if desc else None
    if m:
        rec["phone"] = m.group(1)
    log.info("instagram %s: got public meta (%r)", handle, name)


def source_seeds() -> list[dict]:
    """Instagram leads as records, enriched from the public page when Instagram allows it."""
    out = []
    for handle, cat in SEEDS:
        url = "https://www.instagram.com/" + handle
        rec = {**dict.fromkeys(FIELDS, ""), "name_en": handle, "category": cat or "studio",
               "social_links": url, "source": "seed", "source_url": url}
        try:
            _ig_bio(rec, handle)
        except Exception:
            log.exception("instagram %s failed -- keeping bare seed", handle)
        out.append(rec)
    return out


def merge_seeds(records: list[dict], seeds: list[dict]) -> None:
    """Attach a seed's IG link to an already-found record with a similar name, else add it."""
    for s in seeds:
        key = _norm(s["name_en"])
        hit = None
        for r in records:
            for f in ("name_en", "name_zh"):
                n = _norm(r.get(f))
                if len(n) >= 8 and (n in key or key in n):
                    hit = r
        if hit is None:
            records.append(s)
            continue
        _add_social(hit, s["social_links"])
        if CAT_RANK.get(s["category"], -1) > CAT_RANK.get(hit.get("category"), -1):
            hit["category"] = s["category"]
        hit["source"] += "; seed"
        log.info("seed %s merged into %r", s["name_en"], hit.get("name_zh") or hit.get("name_en"))


def enrich(records: list[dict]) -> None:
    """Fill missing phone/address/social links from each record's own homepage.
    Goes through fetch(): robots.txt + rate limit. IG/FB pages are never fetched."""
    if _soup("") is None:
        return
    done = 0
    for rec in records:
        site = str(rec.get("website") or "").strip()
        if not site:
            continue
        url = site if "//" in site else "https://" + site
        if any(h in urllib.parse.urlsplit(url).netloc.lower() for h in SKIP_HOSTS):
            _add_social(rec, url)          # a FB/IG "website" is really a social link
            continue
        if rec.get("phone") and rec.get("address") and rec.get("social_links"):
            continue
        if done >= ENRICH_MAX:
            log.info("enrich: reached ENRICH_MAX=%d", ENRICH_MAX)
            break
        done += 1
        r = fetch(url)
        if not r:
            continue
        soup = _soup(r.text)
        text = " ".join(soup.get_text(" ", strip=True).split())
        hrefs = [a["href"] for a in soup.find_all("a", href=True)]
        _add_social(rec, *dict.fromkeys(h for h in hrefs if SOCIAL_HREF_RE.search(h)))
        if not rec.get("phone"):
            tel = next((h[4:] for h in hrefs if h.startswith("tel:")), "")
            m = PHONE_RE.search(tel) or PHONE_RE.search(text)
            rec["phone"] = m.group(1) if m else ""
        if not rec.get("address"):
            m = re.search(r"[^,。|]{4,60}?(?:香港|九龍|新界|Hong Kong|Kowloon)[^,。|]{0,60}", text)
            rec["address"] = m.group(0).strip() if m else ""
    log.info("enrich: fetched %d homepages", done)


def dedupe(records: list[dict]) -> list[dict]:
    """Same name + (same phone OR same address) -> one record, fields merged."""
    index: dict[tuple, dict] = {}
    out: list[dict] = []
    for rec in records:
        name = _norm(rec.get("name_zh")) or _norm(rec.get("name_en"))
        phone = re.sub(r"\D", "", str(rec.get("phone") or ""))[-8:]
        addr = _norm(rec.get("address"))[:40]
        keys = [(name, k) for k in (phone, addr) if k] if name else []
        hit = next((index[k] for k in keys if k in index), None)
        if hit is None:
            hit = dict(rec)
            out.append(hit)
        else:
            for f in FIELDS:
                if not hit.get(f) and rec.get(f):
                    hit[f] = rec[f]
            if CAT_RANK.get(rec.get("category"), -1) > CAT_RANK.get(hit.get("category"), -1):
                hit["category"] = rec["category"]
            if rec["source"] not in hit["source"]:
                hit["source"] += "; " + rec["source"]
        for k in keys:
            index.setdefault(k, hit)
    log.info("deduplicated %d -> %d records", len(records), len(out))
    return out


def export(records: list[dict], path: str) -> None:
    import pandas as pd
    df = pd.DataFrame(records, columns=FIELDS)
    sources = sorted({s.strip() for row in df["source"] for s in str(row).split(";")})
    with pd.ExcelWriter(path, engine="openpyxl") as xl:
        df.to_excel(xl, sheet_name="All", index=False)
        for src in sources:
            df[df["source"].str.contains(re.escape(src))].to_excel(
                xl, sheet_name=src[:31], index=False)
        if not ONLY_ARTISTS:
            df[df["category"] == "supplier"].to_excel(xl, sheet_name="Suppliers", index=False)
    log.info("wrote %d rows to %s", len(df), path)


def run(only: str | None = None) -> list[dict]:
    raw: list[dict] = []
    if only in (None, "overture"):
        try:
            raw += source_overture()
        except Exception:
            log.exception("overture failed -- continuing")
    if only in (None, "osm", "openstreetmap"):
        try:
            raw += source_osm()
        except Exception:
            log.exception("openstreetmap failed -- continuing")
    if only in (None, "yp", "yp.com.hk"):
        try:
            raw += source_yp()
        except Exception:
            log.exception("yp.com.hk failed -- continuing")

    hk = [r for r in raw if in_hong_kong(r)]
    log.info("kept %d/%d records inside Hong Kong", len(hk), len(raw))
    kept = []
    for r in hk:
        cat, why = classify(r)
        if cat is None:
            log.info("dropped %r: %s", r.get("name_zh") or r.get("name_en"), why)
            continue
        if ONLY_ARTISTS and cat != "artist":
            log.info("dropped %r: %s (not an individual artist)",
                     r.get("name_zh") or r.get("name_en"), cat)
            continue
        r["category"] = cat
        r["district"] = r.get("district") or infer_district(r)
        kept.append(r)
    log.info("kept %d/%d after tattoo/supplier classification", len(kept), len(hk))
    out = dedupe(kept)
    # Seed accounts are all shops/suppliers, so they add nothing in artist-only mode.
    if only in (None, "seed") and not ONLY_ARTISTS:
        merge_seeds(out, source_seeds())
    enrich(out)
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description="Hong Kong tattoo directory collector")
    ap.add_argument("--only", help="run a single source (overture, osm, yp, seed)")
    ap.add_argument("--out", default=OUTPUT_XLSX)
    a = ap.parse_args()
    logging.basicConfig(
        level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
        handlers=[logging.StreamHandler(sys.stderr),
                  logging.FileHandler("hk_tattoo_scraper.log", encoding="utf-8")])
    records = run(a.only)
    if not records:
        log.error("no records collected")
        return 1
    export(records, a.out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
