"""Read Mobilemandu's own product list straight from mobilemandu.com (no CSV export needed).

Uses the same public endpoints the website itself uses to show category and brand pages,
100 products per request, so the whole catalogue loads in about a minute.
"""
import time

import pandas as pd
import requests

API = "https://admin.mobilemandu.com/api/v1"
SITE = "https://mobilemandu.com"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) MobilemanduDataScraper",
           "Accept": "application/json"}
PAGE_SIZE = 100
FILTERS = "&min_price=0&max_price=1000000000&min_rating=0&max_rating=5"


def _get(session, path, tries=3):
    last = None
    for attempt in range(tries):
        try:
            r = session.get(API + path, headers=HEADERS, timeout=40)
            if r.status_code == 200:
                d = r.json()
                if d.get("success") is False:
                    raise RuntimeError(d.get("message") or "the site said no")
                return d.get("data")
            last = f"HTTP {r.status_code}"
        except (requests.RequestException, ValueError) as e:
            last = str(e)
        time.sleep(2 * (attempt + 1))
    raise RuntimeError(f"mobilemandu.com did not answer ({last})")


def _leaf_categories(tree, parent=None):
    """[(slug, name, top-level name)] for the most specific categories."""
    out = []
    for c in tree or []:
        subs = c.get("subcategories") or []
        top = parent or c["name"]
        if subs:
            out += _leaf_categories(subs, top)
        out.append((c["slug"], c["name"].strip(), top))   # parents too: catches products filed only there
    return out


def _all_pages(session, kind, slug, delay, progress=None):
    items, page = [], 1
    while True:
        d = _get(session, f"/products/{kind}/{slug}/{PAGE_SIZE}?page={page}{FILTERS}")
        if not d:
            break
        items += d.get("data") or []
        if progress:
            progress()
        last = d.get("last_page") or 1
        if page >= last:
            break
        page += 1
        time.sleep(delay)
    return items


def load_products(delay=0.2, on_progress=None, workers=4):
    """Return a DataFrame with the same columns the CSV export has:
    ID, Title, Price, Original Price, Category, Top Category, Brand, Link, Availability, Status."""
    from concurrent.futures import ThreadPoolExecutor
    s = requests.Session()
    cats = _leaf_categories(_get(s, "/categories"))
    brands = _get(s, "/brands") or []
    if not cats or not brands:
        raise RuntimeError("mobilemandu.com listed no categories or brands (the site may have changed)")
    jobs = [("categories", c[0], c) for c in cats] + [("brands", b["slug"], b) for b in brands]
    done = [0]

    def fetch_one(job):
        kind, slug, info = job
        sess = requests.Session()
        items = _all_pages(sess, kind, slug, delay)
        time.sleep(delay)
        return job, items

    products, leafy, brand_of = {}, {}, {}
    with ThreadPoolExecutor(max_workers=workers) as ex:
        for (kind, slug, info), items in ex.map(fetch_one, jobs):
            done[0] += 1
            if on_progress:
                on_progress(done[0], len(jobs), f"{kind[:-1] if kind == 'brands' else 'category'} "
                                                f"{info['name'] if kind == 'brands' else info[1]}")
            for it in items:
                pid = it["id"]
                if kind == "categories":
                    _, name, top = info
                    is_leaf = name != top
                    if pid not in products or (is_leaf and not leafy.get(pid)):
                        products[pid] = dict(it, _cat=name, _top=top)
                        leafy[pid] = is_leaf
                else:
                    brand_of[pid] = info["name"].strip()
                    products.setdefault(pid, dict(it, _cat="", _top=""))

    rows = []
    for pid, it in products.items():
        sale = float(it.get("discounted_amount") or 0)
        orig = float(it.get("original_amount") or 0)
        price = sale or orig
        rows.append({
            "ID": int(pid), "Title": (it.get("name") or "").strip(),
            "Price": price, "Original Price": orig if orig > price else None,
            "Listed Original": orig or None,
            "Category": it.get("_cat") or "", "Top Category": it.get("_top") or "",
            "Brand": brand_of.get(pid, ""), "Link": f"{SITE}/products/{it.get('slug')}",
            "Image": it.get("image_link") or "",
            "Availability": "in stock" if it.get("in_stock") else "out of stock",
            "Status": "Published" if it.get("status") == "publish" else str(it.get("status") or ""),
        })
    df = pd.DataFrame(rows)
    if df.empty:
        raise RuntimeError("mobilemandu.com returned no products (the site may have changed)")
    return df.sort_values("ID", ascending=False).reset_index(drop=True)


def own_price_problems(df):
    """Our own listings that look wrong: sale price above the original, zero price, missing brand/category."""
    out = []
    for _, r in df.iterrows():
        if r.get("Status") != "Published":
            continue
        lo = r.get("Listed Original")
        if lo and r["Price"] > lo * 1.01:
            out.append({"ID": int(r["ID"]), "Title": r["Title"], "Link": r["Link"],
                        "problem": f"Sale price Rs {r['Price']:,.0f} is higher than the original Rs {lo:,.0f}"})
        elif not r["Price"]:
            out.append({"ID": int(r["ID"]), "Title": r["Title"], "Link": r["Link"], "problem": "Price is 0"})
        elif r.get("Availability") == "in stock" and (not r.get("Brand") or not r.get("Category")):
            out.append({"ID": int(r["ID"]), "Title": r["Title"], "Link": r["Link"],
                        "problem": "No " + ("brand" if not r.get("Brand") else "category") + " on the website"})
    return out


if __name__ == "__main__":
    t = time.time()
    df = load_products(on_progress=lambda n, tot, lbl: print(f"\r{n}/{tot} {lbl[:40]:40}", end=""))
    print(f"\n{len(df)} products in {time.time() - t:.0f}s")
    print(df.head().to_string())
