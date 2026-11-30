"""Scraper health checks: notice when a competitor changes its website so the scraper needs updating.

Three layers:
  1. Matcher self-test   - known product pairs that must (or must not) match. Catches our own bugs.
  2. Site checks         - each site still answers in the format we read (search data, sitemap,
                           product page data), and its product list did not suddenly shrink.
  3. Canary products     - a few products that matched in the last good run are looked up again.
                           If the site works but none of them match any more, matching broke.
After every run, review_run() compares match rates with the previous run.

Each check is a dict: {site, check, status: "ok"|"warn"|"fail", detail, fix}.
"""
import json
import random
import time
from datetime import datetime
from pathlib import Path

import requests

import compare_prices as cp

# (our title, our brand, their listing, should match?)
MATCH_CASES = [
    ("Apple iPhone 17 Pro Max (12/256GB)", "Apple", "Apple iPhone 17 Pro Max - 12GB + 256GB", True),
    ("Apple iPhone 17 Pro Max (12/256GB)", "Apple", "Apple iPhone 17 Pro - 12GB + 256GB", False),
    ("Apple iPhone 17 Pro Max (12/256GB)", "Apple", "Apple iPhone 17 Pro Max – 12/512GB, Silver", False),
    ("Samsung Galaxy S25 Ultra (12/256GB)", "Samsung", "Samsung Galaxy S25 – 12/256GB, Icy Blue", False),
    ("Samsung Galaxy S25 Ultra (12/256GB)", "Samsung", "Samsung Galaxy S25 Ultra - 12GB + 256GB", True),
    ("Redmi Note 15 Pro 5G (8/256GB)", "Redmi", "Redmi Note 15 Pro – Black, 8/256GB", True),
    ("Redmi Note 15 Pro 5G (8/256GB)", "Redmi", "Redmi Note 15 Pro 4G 8/256GB", False),
    ("Redmi Note 15 Pro 5G (8/256GB)", "Redmi", "Redmi Note 15 5G – 8/256GB, Black", False),
    ("Asus Zenbook 14 (Core Ultra 7 155H, 16GB, 1TB)", "Asus", "Asus Zenbook 14 OLED Core Ultra 7 155H 16GB 1TB", True),
    ("Asus Zenbook 14 (Core Ultra 7 155H, 16GB, 1TB)", "Asus", "Asus Zenbook 14 Ultra 5 125H 16GB 1TB", False),
    ("Apple MacBook Air M3 (8/256GB)", "Apple", "Apple MacBook Air 13 M3 8GB 256GB", True),
    ("Samsung Galaxy A56 5G (8/256GB)", "Samsung", "Samsung Galaxy A56 5G Case Cover", False),
    ("Samsung Galaxy Watch 7 44mm", "Samsung", "Samsung Galaxy Watch 7 Silicone Strap 44mm", False),
    ("Dell Pro 15 PV15255 (Ryzen 5 7520U, 8GB, 512GB)", "Dell",
     "Dell Pro 15 PV15255 2025 (AMD Ryzen 5 7520U, 8GB, 512GB, 15.6″ FHD) - 8GB + 512GB", True),
    ("Lenovo IdeaPad Slim 3 (i5-13420H, 16GB, 512GB)", "Lenovo", "Lenovo IdeaPad Slim 3 i5-12450H 16GB 512GB", False),
    ("Redmi Note 17 Pro Max (12/256GB)", "Redmi",
     "Redmi Note 17 Pro Max 5G (8/256) | 6.83″ 1.5K AMOLED | 10000mAh Battery | 100W HyperCharge", False),
    ("Redmi Note 17 Pro Max (8/256GB)", "Redmi",
     "Redmi Note 17 Pro Max 5G (8/256) | 6.83″ 1.5K AMOLED | 10000mAh Battery | 100W HyperCharge", True),
    ("iPhone 18 Pro Max 12GB+256GB", "Apple", "Apple iPhone 18 Pro Max - 12GB + 256GB", True),
    ("iPhone 18 Pro Max 12GB+256GB", "Apple", "Apple iPhone 18 Pro Max - 12GB + 512GB", False),
    ("Samsung Galaxy A26 5G (8GB RAM, 256GB)", "Samsung", "Samsung Galaxy A26 5G 6GB RAM 128GB", False),
    ("OnePlus 13s 5G (16GB RAM + 512GB)", "OnePlus", "OnePlus 13s – Green Silk, 16/512GB", True),
    ("OnePlus 13s 5G (16GB RAM + 512GB)", "OnePlus", "OnePlus 13s – 12/256GB, Black Velvet", False),
    ("Apple iPhone 17 (8/1TB)", "Apple", "Apple iPhone 17 – 8/1TB, Black", True),
    ("Nothing Phone (4b) ( 8GB + 128GB)", "Nothing", "Nothing Phone (3a) – Black, 8/128GB", False),
    ("Nothing Phone (4b) ( 8GB + 128GB)", "Nothing", "Nothing Phone 4b - 8GB + 128GB", True),
    ("OnePlus 13s 5G (16GB RAM + 512GB)", "One plus", "OnePlus 13s – 16/512GB, Black Velvet", True),
    ("Samsung  A07 6/128GB", "Samsung", "Samsung Galaxy A07 – 6/128GB, Black", True),
    ("Samsung  A07 6/128GB", "Samsung", "Samsung Galaxy A17 – 6/128GB, Black", False),
    ("Galaxy Z Fold8 (12/512GB)", "Samsung", "Samsung Galaxy Z Fold 8 - 12GB + 512GB", True),
    ("Galaxy Z Fold8 (12/512GB)", "Samsung", "Samsung Galaxy Z Flip 8 - 12GB + 512GB", False),
    ("Redmi 15C (4/128GB)", "xiaomi", "Redmi 15C – 4/128GB, Midnight Black", True),
    ("Samsung Galaxy A5 (4/64GB)", "Samsung", "Samsung Galaxy A56 5G - 8GB + 256GB", False),
    ("Oneplus Nord 5(8GB+256)", "One plus", "OnePlus Nord CE 5 – Marble Mist, 8/256GB", False),
    ("Oneplus Nord 5(8GB+256)", "One plus", "OnePlus Nord 5 5G | 8GB RAM, 256GB Storage | Snapdragon 8s Gen 3", True),
    ("Samsung Galaxy Watch 6 44mm", "Samsung", "Samsung Galaxy Watch 6 Classic 44mm", False),
    ("Redmi 15C (4/128GB)", "Redmi", "Redmi Note 15C 4/128GB", False),
    ("CMF Buds 2a", "Nothing", "CMF by Nothing Buds 2a Wireless Earbuds 2025 New Active Noise Cancelling 42dB Hybrid", True),
    ("Samsung Watch 8 44mm (BSM-L320/3R2)", "Samsung", "Samsung Galaxy Watch 8 – 44mm, Silver", True),
    ("Samsung Watch 8 44mm (BSM-L320/3R2)", "Samsung", "Samsung Galaxy Watch 8 – 40mm, Silver", False),
    ("Samsung Watch 8 44mm (BSM-L320/3R2)", "Samsung", "Samsung Galaxy Watch 8 Classic – 46mm", False),
    ("Hisense 43 Inch 4K Google TV - 43A6N", "Hisense", "Hisense 55 Inch 4K Google TV 55A6N", False),
    ("Soundcore P30i", "Anker", "Soundcore P30i Wireless Earbuds – Blue", True),
    ("CMF Watch 3 Pro", "Nothing", "CMF by Nothing Watch 3 Pro – Dark Grey", True),
    ("(16-3) iPhone 16 Pro Max – Transparent Black", "Cover and cases", "Apple iPhone 16 Pro Max – Desert Titanium, 256GB", False,
     {"category": "Cover/ Case", "price_ratio": 103.5}),
    ("BALTRA BTS 700 Regular Rice Cooker Star – 1.8 Ltr", "BALTRA", "Baltraa Regular Rice Cooker BTD 700 DREAM 1.8 L", False),
    ("BALTRA BTS 700 Regular Rice Cooker Star – 1.8 Ltr", "BALTRA", "Baltra BTS 700 Rice Cooker Star 1.8 Ltr", True),
    ("Infinix Note Edge (8/128GB)", "Infinix", "Infinix Note 30 – Obsidian Black", False),
    ("MWC Headphone MHG29 (Gaming headset with mic)", "MWC", "MWC MHG29 | GAMING HEADPHONE | 3.5mm Audio", True),
    ("Redmi Note 17 Pro Max (12/256GB)", "Redmi", "Biruiqu For Redmi Note 17 Pro Max Soft TPU+Hard PC Clear", False),
    ("10 Kg Fully Automatic Top Load Washing Machine T2310VSAB", "LG",
     "LG Brand 10 Kg Fully Automatic Top Load Washing Machine, Model-T2310VSAB, 10 Years Warranty", True),
    ("Samsung 43 Inch Crystal UHD Smart TV UA43DU7700", "Samsung",
     "Samsung 43 Inch Crystal UHD Smart TV UA43DU7700 with Wall Mount Stand", True, {"category": "TV"}),
    ("Laptop Stand Aluminium Foldable", "Generic", "MacBook Air M3 13 inch Laptop", False, {"category": "Stand"}),
    ("1 Ltr Vacuum Flask Steel", "Milton", "Milton Vacuum Cleaner 1 Ltr", False, {"category": "Vacuum Flask"}),
    ("CG 2000 Watt PTC Fan Heater", "CG", "CG 48 Inch Ceiling Fan 2000", False, {"category": "Heater"}),
    ("Redmi Note 17 Pro (8/256GB)", "Redmi",
     "Redmi Note 17 4G/5G (16.9cm Tall) , Note 17 Pro 5G (16.35cm) & Note 17 Pro Max (16.34cm) Cover HD Clear", False),
]

WHERE = {   # where to look when a site breaks
    "Daraz": "search_daraz() and _daraz_json() in compare_prices.py",
    "Hukut": "HUKUT (sitemap address) and products_from_ldjson() in compare_prices.py",
    "GBN Store": "GBN (sitemap address) and products_from_gbn() in compare_prices.py",
    "Mobilemandu": "mobilemandu_source.py (API address and field names)",
    "Matching": "match_score() / model_tokens() in compare_prices.py",
}


def _c(site, check, status, detail, fix=""):
    return {"site": site, "check": check, "status": status, "detail": detail,
            "fix": fix or (f"Look at {WHERE[site]}. dev/diagnose_site.py shows what a page contains."
                           if status != "ok" and site in WHERE else "")}


def load_history(path):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def save_history(path, hist):
    try:
        Path(path).write_text(json.dumps(hist, indent=1), encoding="utf-8")
    except OSError:
        pass


# --------------------------------------------------------------------------- 1. our own matcher
def case_matches(case):
    """Run one MATCH_CASES entry: (ours, brand, theirs, expected[, {category, price_ratio}])."""
    o, b, c, exp = case[:4]
    extra = case[4] if len(case) > 4 else {}
    sc, reason, _ = cp.match_explain(o, b, c, category=extra.get("category", ""), price_ratio=extra.get("price_ratio"))
    return reason is None and sc >= cp.MIN_SCORE


# Checklist (auto-match) cases: (ours, brand, category, our price, their listing, their price, how expected)
#   how expected: None = sure match, "auto" = auto-matched, "none" = no match
AUTO_CASES = [
    ("2000 Watt PTC Fan Heater", "CG", "Heater", 4890, "CG 2000 Watt PTC Fan Heater _ CGPTC20C", 4140, "auto"),
    ("2000 Watt PTC Fan Heater", "CG", "Heater", 4890, "CG 2000 Watt PTC Fan Heater _ CGPTC20C", 2100, "none"),  # 43%
    ("2000 Watt PTC Fan Heater", "CG", "Heater", 4890, "CG 48 Inch Ceiling Fan CGCF48", 4100, "none"),           # a fan
    ("Redmi 17 4G (4/128GB)", "Redmi", "Mobile Phones", 32499, "Redmi 17 4G Silicone Case", 900, "none"),
    ("Redmi 17 4G (4/128GB)", "Redmi", "Mobile Phones", 32499, "Redmi 17 4G – 4/128GB, Black", 30999, None),
    ("Soundcore P30i", "Anker", "Earbuds", 7499, "Soundcore P30i Wireless Earbuds – Blue", 4499, None),
    # our charger filed under 'Data cable' on our own site
    ("Xiaomi 45W Turbo Charging Power Adapter Type A", "Xiaomi", "Data cable", 2999,
     "Xiaomi 45W Turbo Charging Power Adapter (Type-A) - Default", 2499, None),
    ("(16-3) iPhone 16 Pro Max – Transparent Black", "Cover and cases", "Cover/ Case", 1500,
     "Apple iPhone 16 Pro Max – Desert Titanium, 256GB", 207000, "none"),
]


def auto_cases_ok():
    bad = []
    for o, b, cat, price, theirs, tprice, exp in AUTO_CASES:
        kind_hint = cp.kind_of(cat)
        c = cp.Candidate(theirs, tprice, "https://x/" + str(abs(hash(theirs))),
                         category=None)
        m, _ = cp.pick_match(o, b, [c], price, cat)
        got = "none" if m is None else m.how
        if got != exp:
            bad.append((o, theirs, exp, got))
    return bad


def matcher_selftest():
    wrong = [(c[0], c[2], c[3]) for c in MATCH_CASES if case_matches(c) != c[3]]
    for o, theirs, exp, got in auto_cases_ok():
        wrong.append((o, theirs, f"checklist: {exp}, got {got}"))
    if not wrong:
        return _c("Matching", "Matching rules self-test", "ok",
                  f"All {len(MATCH_CASES) + len(AUTO_CASES)} known cases behave correctly")
    o, c, exp = wrong[0]
    should = exp if isinstance(exp, str) else ("match" if exp else "NOT match")
    return _c("Matching", "Matching rules self-test", "fail",
              f"{len(wrong)} of {len(MATCH_CASES) + len(AUTO_CASES)} known cases wrong, e.g. '{o}' vs '{c}' should "
              f"{should}. A recent code change broke matching.")


# --------------------------------------------------------------------------- 2. site checks
def check_daraz(session):
    out = []
    try:
        data = cp._daraz_json(cp.SITES["Daraz"].format(q="samsung galaxy"), session)
    except cp.SiteError as e:
        st = "warn" if e.kind == "blocked" else "fail"
        fix = ("Daraz is blocking for now: wait 30-60 minutes or use another network."
               if e.kind == "blocked" else "")
        return [_c("Daraz", "Search answers", st, str(e), fix)]
    items = data["mods"].get("listItems") or []
    if not items:
        return [_c("Daraz", "Search answers", "fail", "Search for 'samsung galaxy' returned no products")]
    out.append(_c("Daraz", "Search answers", "ok", f"{len(items)} products for a test search"))
    need = {"name": "product name", "price": "price", "itemUrl": "product link", "sellerName": "seller name",
            "originalPrice": "original price"}
    missing = [label for k, label in need.items() if not sum(1 for it in items if it.get(k)) >= len(items) * 0.5]
    priced = sum(1 for it in items if cp.parse_price(it.get("price")))
    if priced < len(items) * 0.8:
        out.append(_c("Daraz", "Prices readable", "fail", f"Only {priced} of {len(items)} prices could be read"))
    else:
        out.append(_c("Daraz", "Prices readable", "ok", f"{priced} of {len(items)} prices read"))
    crit = [m for m in missing if m in ("product name", "price", "product link")]
    if crit:
        out.append(_c("Daraz", "Data fields", "fail", "Missing in Daraz's data: " + ", ".join(crit)))
    elif missing:
        # original price is often absent simply because nothing is discounted; only warn for seller name
        soft = [m for m in missing if m != "original price"]
        out.append(_c("Daraz", "Data fields", "warn" if soft else "ok",
                      ("Missing: " + ", ".join(soft)) if soft else "All fields present"))
    else:
        out.append(_c("Daraz", "Data fields", "ok", "Name, price, link, seller and original price present"))
    return out


def check_shop(name, session, hist):
    shop = cp.SHOPS[name]
    out = []
    try:
        urls = shop.load_urls(session, fresh=True)
    except cp.SiteError as e:
        return [_c(name, "Product list (sitemap)", "warn" if e.kind == "blocked" else "fail", str(e))]
    n = len(urls)
    prev = (hist.get("sites", {}).get(name) or {}).get("url_count")
    if prev and n < prev * 0.6:
        out.append(_c(name, "Product list (sitemap)", "warn",
                      f"{n} product pages listed, down from {prev} last time. The sitemap may have moved or split."))
    else:
        out.append(_c(name, "Product list (sitemap)", "ok", f"{n} product pages listed" + (f" (last time {prev})" if prev else "")))
    hist.setdefault("sites", {}).setdefault(name, {})["url_count"] = n
    # sample a few likely product pages and read them
    pool = [u for u, toks in urls if {"samsung", "iphone", "redmi", "galaxy", "realme", "vivo", "oppo"} & set(toks)]
    sample = random.sample(pool or [u for u, _ in urls], min(3, len(pool or urls)))
    read = 0
    originals_supported = None
    for u in sample:
        try:
            r = cp.get_or_raise(u, session, name)
        except cp.SiteError as e:
            out.append(_c(name, "Product pages readable", "warn" if e.kind == "blocked" else "fail", str(e)))
            return out
        cands = shop.page_parser(r.text, u)
        read += bool(cands)
        if name == "GBN Store":
            flight = cp._next_flight(r.text)
            originals_supported = (originals_supported or False) or ('"variants":[' in flight and '"fakePrice"' in flight)
        time.sleep(0.7)
    if read == 0:
        out.append(_c(name, "Product pages readable", "fail",
                      f"None of {len(sample)} sample product pages had a readable price. The page format changed."))
    elif read < len(sample):
        out.append(_c(name, "Product pages readable", "warn", f"{read} of {len(sample)} sample pages had a readable price"))
    else:
        out.append(_c(name, "Product pages readable", "ok", f"{read} of {len(sample)} sample pages read with prices"))
    if name == "GBN Store" and read:
        out.append(_c(name, "Original (crossed-out) prices", "ok" if originals_supported else "warn",
                      "Variant data with crossed-out prices found" if originals_supported else
                      "Variant data not found: prices still work, but crossed-out prices and flash sales will be missing"))
    return out


def check_mobilemandu(session):
    import mobilemandu_source as mm
    try:
        cats = mm._get(session, "/categories")
        if not cats:
            return [_c("Mobilemandu", "Product list from mobilemandu.com", "fail", "No categories returned")]
        slug = cats[0]["slug"]
        d = mm._get(session, f"/products/categories/{slug}/5?page=1{mm.FILTERS}")
    except Exception as e:  # noqa: BLE001
        return [_c("Mobilemandu", "Product list from mobilemandu.com", "fail", str(e))]
    items = (d or {}).get("data") or []
    need = ["id", "name", "slug", "discounted_amount", "original_amount", "in_stock", "status"]
    missing = [k for k in need if items and k not in items[0]]
    if not items:
        return [_c("Mobilemandu", "Product list from mobilemandu.com", "fail", f"Category '{slug}' returned no products")]
    if missing:
        return [_c("Mobilemandu", "Product list from mobilemandu.com", "fail", "Fields missing: " + ", ".join(missing))]
    return [_c("Mobilemandu", "Product list from mobilemandu.com", "ok",
               f"{len(cats)} categories; product data has price, original price and stock")]


# --------------------------------------------------------------------------- 3. canary products
def update_canaries(path, rows, per_site=4):
    """Remember a few products that matched well in this run, per site."""
    try:
        old = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        old = {}
    new = dict(old)
    for site in {s for r in rows for s in r.get("matches", {})}:
        picks = [r for r in rows if site in r["matches"] and r["Category"] in ("Mobile Phones", "Laptops", "SmartWatch",
                                                                                 "Earbuds", "TV", "Tablets")]
        picks = picks or [r for r in rows if site in r["matches"]]
        random.shuffle(picks)
        new[site] = [{"Title": r["Title"], "Brand": r["Brand"], "Price": r["Price"],
                      "url": r["matches"][site]["url"]} for r in picks[:per_site]]
    try:
        Path(path).write_text(json.dumps(new, indent=1), encoding="utf-8")
    except OSError:
        pass
    return new


def check_canaries(path, sites, session):
    try:
        canaries = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        canaries = {}
    out = []
    for site in sites:
        lst = (canaries.get(site) or [])[:3]
        if not lst:
            out.append(_c(site, "Known products still match", "ok",
                          "No saved products yet; they are picked automatically after the first full run"))
            continue
        ok = 0
        err = None
        for p in lst:
            try:
                cands = cp.search_site(site, cp.strip_spec(p["Title"]), session, brand=p["Brand"])
            except cp.SiteError as e:
                err = e
                break
            m, _ = cp.pick_match(p["Title"], p["Brand"], cands, float(p["Price"]))
            ok += bool(m)
            time.sleep(cp.SITE_PACE.get(site, 1.0))
        if err:
            out.append(_c(site, "Known products still match", "warn" if err.kind == "blocked" else "fail", str(err)))
        elif ok == 0:
            out.append(_c(site, "Known products still match", "fail",
                          f"0 of {len(lst)} products that matched last time match now (e.g. '{lst[0]['Title']}'). "
                          "The site answers, so the listing names or page format probably changed.",
                          f"Look at {WHERE.get(site, 'the site adapter')}; if the products were delisted this can be ignored."))
        else:
            out.append(_c(site, "Known products still match", "ok" if ok == len(lst) else "warn",
                          f"{ok} of {len(lst)} products from the last run still match"))
    return out


# --------------------------------------------------------------------------- run everything
def run_health(sites, data_dir, include_mobilemandu=True):
    data_dir = Path(data_dir)
    hist_path = data_dir / "health_history.json"
    hist = load_history(hist_path)
    session = requests.Session()
    checks = [matcher_selftest()]
    if include_mobilemandu:
        checks += check_mobilemandu(session)
    for s in sites:
        if s == "Daraz":
            checks += check_daraz(session)
        elif s in cp.SHOPS:
            checks += check_shop(s, session, hist)
    healthy = [s for s in sites if not any(c["site"] == s and c["status"] == "fail" for c in checks)]
    checks += check_canaries(data_dir / "canaries.json", healthy, session)
    hist["last_check"] = datetime.now().strftime("%d %b %Y, %H:%M")
    save_history(hist_path, hist)
    return {"when": hist["last_check"], "checks": checks}


def review_run(stats, data_dir, total):
    """After a run: compare each site's match rate with the previous run and flag sudden drops."""
    hist_path = Path(data_dir) / "health_history.json"
    hist = load_history(hist_path)
    out = []
    for site, st in stats.items():
        looked = st.get("searches", 0) + st.get("cached", 0)
        prev = (hist.get("sites", {}).get(site) or {})
        if st.get("changed"):
            out.append(_c(site, "Site format during the run", "fail",
                          f"{st['changed']} lookups failed because {site} answered in an unexpected format. "
                          f"Last error: {st.get('last_error')}"))
        if st.get("cooldowns"):
            out.append(_c(site, "Blocking during the run", "warn",
                          f"{site} blocked us {st['cooldowns']} time(s); the run paused it and retried. "
                          f"Last reason: {st.get('last_error')}",
                          "If this happens every run, slow this site down (Daraz pace in the settings)."))
        if st.get("searches", 0) >= 20 and st.get("empty", 0) >= st["searches"] * 0.9:
            out.append(_c(site, "Searches return results", "fail",
                          f"{st['empty']} of {st['searches']} searches found nothing at all. "
                          f"{site} probably changed how search or its product list works."))
        if looked >= 30:
            rate = st.get("matched", 0) / looked
            pr = prev.get("match_rate")
            if pr and pr >= 0.1 and rate < pr * 0.5:
                out.append(_c(site, "Match rate vs last run", "fail",
                              f"Matched {rate:.0%} of products, down from {pr:.0%} last run. "
                              f"Listing names or page format probably changed."))
            else:
                out.append(_c(site, "Match rate vs last run", "ok",
                              f"Matched {rate:.0%} of {looked} products" + (f" (last run {pr:.0%})" if pr else "")))
            if not any(c["status"] == "fail" for c in out if c["site"] == site):
                hist.setdefault("sites", {}).setdefault(site, {})["match_rate"] = round(rate, 3)
    save_history(hist_path, hist)
    return out
