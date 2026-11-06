#!/usr/bin/env python3
"""Diagnose why a shop site returns no products.
Usage:  python diagnose_site.py "https://hukut.com/search?q=realme%20p4"
Saves the page to diagnose_<host>.html and prints a short report. Paste the report back to Claude.
"""
import re
import sys
from urllib.parse import urlparse

import requests

url = sys.argv[1] if len(sys.argv) > 1 else input("Search URL: ").strip()
headers = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"),
    "Accept-Language": "en-US,en;q=0.9",
}
print("URL:", url)
try:
    r = requests.get(url, headers=headers, timeout=25, allow_redirects=True)
except Exception as e:
    print("REQUEST FAILED:", repr(e))
    sys.exit()

html = r.text
host = urlparse(url).netloc.replace(".", "_")
open(f"diagnose_{host}.html", "w", encoding="utf-8").write(html)
print("Status:", r.status_code, "| final URL:", r.url)
print("Content-Type:", r.headers.get("Content-Type"), "| size:", len(html), "chars")
print("Server header:", r.headers.get("Server"), "| cf-ray:", r.headers.get("cf-ray"))
low = html.lower()
print("Looks like bot-block page:", any(k in low for k in
      ["captcha", "cloudflare", "access denied", "just a moment", "verify you are human"]))
print("Has __NEXT_DATA__:", "__next_data__" in low)
print("Has ld+json:", "application/ld+json" in low)
print("Has 'Rs' / 'NPR' / 'रू' price text:", bool(re.search(r"(Rs\.?|NPR|रू)\s*[\d,]{3,}", html)))
print("Number of <a href> links:", len(re.findall(r"<a\s[^>]*href=", low)))
print("Title:", (re.search(r"<title>(.*?)</title>", html, re.S | re.I) or [None, "?"])[1].strip()[:120])
apis = sorted(set(re.findall(r"https?://[^\"'\s]*(?:api|graphql|search|products)[^\"'\s]*", html)))[:15]
print("API-looking URLs inside the page:")
for a in apis:
    print("   ", a)
print("\nld+json blocks (structured data, usually holds name + price):")
for i, blk in enumerate(re.findall(r'<script[^>]*application/ld\+json[^>]*>(.*?)</script>', html, re.S | re.I)[:4]):
    print(f"  [{i}]", re.sub(r"\s+", " ", blk)[:700])
if "sitemap" in url.lower() or "xml" in (r.headers.get("Content-Type") or ""):
    locs = re.findall(r"<loc>(.*?)</loc>", html)
    print(f"\nSitemap entries: {len(locs)}; first 10:")
    for l in locs[:10]:
        print("   ", l)
print("\nFirst 400 chars of body:\n", re.sub(r"\s+", " ", html[:400]))
