#!/usr/bin/env python3
"""
Mobilemandu competitor price comparison.

Reads your Shopify-style product export, looks each product up on Hukut, Daraz and
Jeeven, matches by brand + model + storage, and writes an Excel report:
  GREEN row = we sell cheaper than the lowest competitor
  RED row   = we are more than THRESHOLD % above the lowest competitor

Usage:
  pip install requests beautifulsoup4 openpyxl pandas
  python compare_prices.py --csv products_export.csv --out report.xlsx
  python compare_prices.py --csv products_export.csv --categories "Mobile Phones" --limit 20 --debug
  python compare_prices.py --csv products_export.csv --demo --limit 40     # fake prices, tests the Excel only

Results are cached in price_cache.json, so you can stop (Ctrl+C) and re-run to resume.
"""
import argparse
import json
import random
import re
import sys
import time
from dataclasses import dataclass, asdict
from pathlib import Path
from urllib.parse import quote

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------- config
DEFAULT_CATEGORIES = [
    "Mobile Phones", "Laptops", "TV", "Tablets", "SmartWatch", "Earbuds",
    "Refrigerator", "Washing Machine", "Air conditioner", "Speaker", "PowerBank",
]
GENERIC_BRANDS = {"other accessories", "cover and cases", "", "nan", "no brand", "nobrand", "generic"}
# Our brand field vs how shops write it (compared without spaces): Redmi/POCO phones are sold as Xiaomi too
BRAND_ALIASES = {"xiaomi": {"redmi", "poco", "mi"}, "redmi": {"xiaomi"}, "poco": {"xiaomi"},
                 "aiplus": {"ai+"}, "blackdecker": {"black+decker"},
                 # sub-brands that shops often write instead of the maker's name
                 "anker": {"soundcore", "eufy", "nebula"}, "nothing": {"cmf"}, "cmf": {"nothing"},
                 "apple": {"iphone", "ipad", "macbook", "airpods", "imac"}, "samsung": {"galaxy"},
                 "realme": {"narzo"}, "vivo": {"iqoo"}, "iqoo": {"vivo"}}
LEARNED_ALIASES = {}   # filled from our own catalogue by learn_brand_aliases()
KNOWN_BRANDS = set()   # every brand in our catalogue (compact), also filled by learn_brand_aliases()
# Our categories whose products are accessories (a case is never the phone it fits)
ACCESSORY_CATEGORIES = {"cover/ case", "cover/case", "charger", "data cable", "stand", "screen protector",
                        "strap", "watch strap", "adapter", "cable"}
_NOT_ALIAS = {"the", "new", "for", "with", "and", "smart", "mini", "pro", "max", "ultra", "wireless", "bluetooth",
              "portable", "electric", "digital", "automatic", "single", "double", "front", "top", "inch", "liter",
              "litre", "ltr", "watt", "ton", "kg", "led", "qled", "oled", "fan", "tv", "type", "usb", "fast", "magnetic",
              "stainless", "steel", "gaming", "true", "kids", "air", "power", "dual", "multi", "home",
              # product words are never a brand
              "desk", "table", "wall", "ceiling", "stand", "show", "showcase", "tube", "tubes", "fin", "fold", "flip",
              "web", "motion", "extreme", "eva", "cable", "charger", "speaker", "watch", "phone", "laptop", "tablet",
              "earbuds", "buds", "headphone", "headphones", "heater", "cooler", "kettle", "iron", "mixer", "grinder",
              "cooker", "oven", "fridge", "refrigerator", "freezer", "washing", "machine", "chimney", "hood", "solar",
              "water", "oil", "room", "extension", "cord", "plate", "glass", "bottle", "flask", "bag", "backpack",
              "combo", "offer", "set", "kit", "pack", "camera", "light", "lamp", "bulb", "mouse", "keyboard"}


def learn_brand_aliases(df, min_count=2):
    """Learn sub-brand names from OUR catalogue: a word that starts several titles of one brand and never
    appears in any other brand's titles (our Anker products start with 'Soundcore', Acer ones with 'Nitro').
    Stored in LEARNED_ALIASES and used for brand checks and searches. Returns the learned map."""
    from collections import Counter, defaultdict
    generic = {_compact(g) for g in GENERIC_BRANDS} | {"otheraccessories", "coverandcases"}
    first_by_brand = defaultdict(Counter)
    words_by_brand = defaultdict(set)
    for _, r in df.iterrows():
        b = _compact(r.get("Brand", ""))
        if not b or b in generic:
            continue
        toks = norm_tokens(strip_spec(r.get("Title", "")))
        words_by_brand[b] |= {_compact(t) for t in toks}
        toks = [t for t in toks if not any(ch.isdigit() for ch in t)]
        if toks:
            first_by_brand[b][_compact(toks[0])] += 1
    learned = {}
    for b, cnt in first_by_brand.items():
        for w, n in cnt.items():
            if (n < min_count or len(w) < 3 or w == b or w in b or b in w or w in _NOT_ALIAS
                    or any(w in other_words for ob, other_words in words_by_brand.items() if ob != b)):
                continue
            learned.setdefault(b, set()).add(w)
    LEARNED_ALIASES.clear()
    LEARNED_ALIASES.update(learned)
    KNOWN_BRANDS.clear()
    KNOWN_BRANDS.update(b for b in words_by_brand if len(b) >= 3)
    return learned


def brand_names(brand, learned=True):
    """Every way a shop may write our brand: itself, known sub-brands, learned ones."""
    b = _compact(brand)
    return {b} | BRAND_ALIASES.get(b, set()) | (LEARNED_ALIASES.get(b, set()) if learned else set())


def is_accessory(title, category=""):
    return (str(category).strip().lower() in ACCESSORY_CATEGORIES
            or any(t in ACCESSORY_WORDS for t in norm_tokens(title)))

# Search URL templates. Daraz uses its JSON catalog endpoint. The Hukut and Jeeven
# URLs are best guesses: open each site, search for a phone, and if the address bar
# looks different, change the template here ({q} is the search text).
SITES = {
    "Daraz":  "https://www.daraz.com.np/catalog/?ajax=true&q={q}",
    "Hukut":  "https://hukut.com/search/{q}",   # not used: Hukut is read via its sitemap + product pages
    "GBN Store": "https://gbn.store/search?q={q}",  # not used: GBN is read via its sitemap + product pages
    "Jeeven": "https://jeeven.com/search?q={q}",
}
HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"),
    "Accept-Language": "en-US,en;q=0.9",
}
VARIANT_WORDS = {"pro", "plus", "ultra", "lite", "max", "fe", "mini", "power", "5g", "4g", "neo", "se", "air",
                 "ce", "note", "classic", "turbo", "prime", "gt"}
# Listings for these are accessories, not the product itself (unless our own title has the word)
ACCESSORY_WORDS = {"strap", "straps", "band", "bands", "watchband", "case", "cover", "protector", "tempered",
                   "glass", "film", "skin", "holder", "stand", "sleeve", "pouch", "bracket", "mount", "charger",
                   "cable", "adapter", "refill", "replacement", "spare", "sticker", "stickers", "guard",
                   "hydrogel", "lanyard", "tripod", "pads", "cushion", "cushions", "pouch", "bag", "wrap"}
MIN_SCORE = 0.7
# A listing priced outside this band around OUR price is not the same product (e.g. Rs 30 for a Rs 60,000 phone).
# The dashboard applies a narrower, adjustable range on top of this.
HARD_MIN_RATIO, HARD_MAX_RATIO = 0.25, 4.0


@dataclass
class Candidate:
    name: str
    price: float          # current selling price
    url: str
    original: float = None  # price before discount, when the site shows one
    seller: str = None      # who sells it (Daraz marketplace sellers)
    in_stock: bool = None   # None = the site does not say
    image: str = None       # picture of the listing, when the site gives one
    brand: str = None       # brand the shop files it under (Daraz), when known
    category: str = None    # the shop's category for it ("Mobile Phones"; Daraz: "daraz:<category number>")
    how: str = None         # None = sure match; "auto" = matched by the checklist; "approved" = confirmed by staff
    note: str = None        # extra explanation shown with the price


# --------------------------------------------------------------------------- parsing helpers
def parse_price(text):
    """'Rs. 45,999' -> 45999.0 ; returns None if no usable number."""
    if text is None:
        return None
    m = re.search(r"(\d[\d,]*(?:\.\d+)?)", str(text).replace(" ", " "))
    if not m:
        return None
    try:
        val = float(m.group(1).replace(",", ""))
    except ValueError:
        return None
    return val if val > 0 else None


def norm_tokens(s):
    s = re.sub(r"[^a-z0-9+/ ]", " ", str(s).lower())
    s = re.sub(r"\s*\+\s*", "+", s)
    return [t for t in s.split() if t]


RAM_SIZES = {1, 2, 3, 4, 6, 8, 10, 12, 16, 18, 24, 32}
ROM_SIZES = {16, 32, 64, 128, 256, 512, 1024, 2048}
_STO_PATTERNS = [
    # 8/256, 8/256GB, 8GB/256GB, 8GB+256GB, 8 + 256 GB, 12GB RAM + 256GB ROM, 12/1TB
    r"(?<![\d.])(\d{1,2})\s*(?:gb)?\s*(?:ram)?\s*[+/]\s*(\d{2,4}|[12])\s*(gb|tb)?(?![\d.]|\s*cm|\s*mm)",
    # 8GB RAM 256GB, 8GB 256GB, 12GB RAM, 256GB Storage
    r"(?<![\d.])(\d{1,2})\s*gb\s*(?:ram)?\s*[,&]?\s*(\d{2,4}|[12])\s*(gb|tb)\b(?!\s*(?:gddr|vram|graphics))",
]


def storage_of(s):
    """(ram, storage) in GB when the text states a phone-style spec: 8/256, 8GB+256GB, 8GB RAM 256GB, 12/1TB."""
    s = str(s).lower()
    for pat in _STO_PATTERNS:
        for m in re.finditer(pat, s):
            ram, rom, unit = int(m.group(1)), int(m.group(2)), m.group(3)
            if unit == "tb":
                rom *= 1024
            elif rom in (1, 2):
                continue   # "1/2" alone is not a phone spec
            if ram in RAM_SIZES and rom in ROM_SIZES and rom > ram:
                return ram, rom
    return None


_MEM_RE = re.compile(r"(?<![\w.])\d{1,2}\s*(?:gb)?\s*(?:ram)?\s*[+/]\s*\d{1,4}\s*(?:gb|tb)?(?:\s*(?:rom|storage))?(?![\w.])"
                     r"|(?<![\w.])\d{1,4}\s*(?:gb|tb)(?:\s*(?:ram|rom|storage|ssd))?(?![\w.])", re.I)


def strip_spec(title):
    """Search text: the model name only. Storage specs and long spec dumps are cut off,
    short model codes in brackets are kept: 'Nothing Phone (4b) (8GB + 128GB)' -> 'Nothing Phone 4b'."""
    t = str(title)
    t = _MEM_RE.sub(" ", t)
    t = re.sub(r"\(\s*([A-Za-z]{0,3}\d{1,3}[A-Za-z]{0,3})\s*\)", r" \1 ", t)   # (4b), (3a), (5)
    t = re.sub(r"\(\s*[+/,&\s]*\)", " ", t)                                       # brackets left empty
    for cut in ("(", " | ", "|", " – ", " — "):
        head = t.split(cut, 1)[0]
        if cut in t and len(re.findall(r"[A-Za-z0-9]+", head)) >= 2:
            t = head
    t = re.sub(r"\(.*?\)", " ", t)
    t = re.sub(r"[^A-Za-z0-9 +]", " ", t)
    t = re.sub(r"\s\+\s|\s\+$|^\+\s", " ", f" {t} ")
    return " ".join(t.split())


CPU_PATTERNS = [
    r"\b(i[3579])[- ]?(\d{4,5}[a-z]{0,2})\b",          # i7-11800H
    r"ryzen\s*[3579]\s*(\d{4}[a-z]{0,2})\b",            # Ryzen 7 7320U
    r"ultra\s*[3579]\s*(\d{3}[a-z]{0,2})\b",            # Core Ultra 5 135U
    r"\b(n\d{3,4})\b",                                  # Celeron N4500, Core 3 N355
]


def spec_keys(title):
    """(cpu_keys, memory_keys) found anywhere in a title, e.g. ({'i711800h'}, {'16gb','512gb'})."""
    low = str(title).lower()
    cpu = set()
    for pat in CPU_PATTERNS:
        for m in re.finditer(pat, low):
            cpu.add("".join(m.groups()))
    # GPU memory (e.g. "RTX 2050 4GB Laptop GPU", "8GB GDDR6") is not system RAM
    low_mem = re.sub(r"\d+\s*gb\s*(?:gddr\d?x?\s*)?(?:laptop\s*)?(?:gpu|graphics|vram)\b|\d+\s*gb\s*gddr\d?x?",
                     " ", low)
    mem ={f"{n}{u}" for n, u in re.findall(r"\b(\d{1,4})\s*(gb|tb)\b", low_mem)}
    return cpu, mem


# --------------------------------------------------------------------------- matching
CPU_NOISE = {"intel", "core", "gen", "amd", "ryzen", "processor"}


def model_tokens(title):
    """Model-name tokens only: no CPU description (Intel Core i7-13620H), ordinals or years."""
    toks = norm_tokens(strip_spec(title))
    out = []
    for i, t in enumerate(toks):
        nxt = toks[i + 1] if i + 1 < len(toks) else ""
        prev = toks[i - 1] if i else ""
        if t == "ultra":   # "Core Ultra 7" is a CPU; "Galaxy S25 Ultra" is a model name
            if nxt in {"3", "5", "7", "9"} or prev == "core":
                continue
            out.append(t)
            continue
        if t == "apple" and re.fullmatch(r"m\d", nxt):  # "Apple M3" chip in a MacBook title
            continue
        if t in CPU_NOISE or re.fullmatch(r"i[3579]|\d+(st|nd|rd|th)|20\d\d|\d+hz", t):
            continue
        if re.fullmatch(r"\d{4,5}[a-z]{1,2}|n\d{3,4}", t):   # CPU model codes (13620h, n4500)
            continue
        if re.fullmatch(r"(\d+(gb|tb)?[+/])?\d+(gb|tb)", t):   # memory (12gb+256gb, 256gb): checked separately
            continue
        out.append(t)
    return out


def _compact(x):
    return re.sub(r"[^a-z0-9+]", "", str(x).lower())


def brand_ok(ours_brand, cand_name, cand_brand=None):
    brand = str(ours_brand).lower().strip()
    if brand in GENERIC_BRANDS or _compact(brand) in GENERIC_BRANDS:
        return True
    b = _compact(brand)
    names = brand_names(brand)
    cb = _compact(cand_brand) if cand_brand else ""
    if cb and cb not in {_compact(g) for g in GENERIC_BRANDS} | {"nobrand", "generic", "oem"}:
        # the shop says which brand it is: trust that over words in the title
        return cb in names or b in brand_names(cb, learned=False) or cb in b or b in cb
    toks, comp = set(norm_tokens(cand_name)), _compact(cand_name)
    hit = lambda ns: any(n in toks or (len(n) >= 3 and n in comp) for n in ns)
    if hit(brand_names(brand, learned=False)):
        return True
    # a learned alias only counts when the listing STARTS with it and names no other brand we know
    # ("Meridia 48 Inch Ceiling Fan" is CG; "Hitech Desk Fan" is not)
    first = _compact((norm_tokens(cand_name) or [""])[0])
    if first in LEARNED_ALIASES.get(b, set()):
        others = {k for k in KNOWN_BRANDS if k != b and k not in names and len(k) >= 4}
        return not any(k in toks or k in comp for k in others)
    return False


def has_code(code, cand_tokens, cand_compact):
    """Model code present: as a word, or joined differently ('fold8' vs 'Fold 8'), never as part of a longer number."""
    if code in cand_tokens:
        return True
    return bool(re.search(rf"(?<![0-9]){re.escape(code)}(?![0-9])", cand_compact)) and not code.isdigit()


# ---- kind of item: a phone is never compared with a case, a fan heater never with a fan
ITEM_KINDS = [   # checked in order: accessories first, specific before general
    ("induction", r"induction|cooktop|gas stove|cooking range"),
    ("showcase", r"show ?cases?|display (?:fridge|cooler)|visi ?cooler"),
    ("flask", r"\bflasks?\b|\bbottles?\b|tumblers?"),
    ("phone cooler", r"phone cooler|cooling fan for (?:mobile|phone)|fan cooling"),
    ("writing pad", r"writing (?:tablet|pad|board)|lcd writing"),
    ("stand", r"\bstands?\b|\bholders?\b|tripods?|selfie stick"),
    ("mouse pad", r"mouse ?pads?"),
    ("dishwasher", r"dish ?washers?"),
    ("pressure cooker", r"pressure ?cookers?"),
    ("air cooler", r"air ?coolers?"),
    ("purifier", r"purifiers?"),
    ("water dispenser", r"water dispensers?|\bdispensers?\b"),
    ("air fryer", r"air ?fryers?"),
    ("screen protector", r"screen ?protector|tempered ?glass|\bprotectors?\b|hydrogel|lens protector"),
    ("case", r"\b(?:cases?|covers?|pouch|sleeve|back ?cover)\b"),
    ("strap", r"\bstraps?\b"),
    ("power bank", r"power ?banks?"),
    ("charger", r"\b(?:chargers?|adapters?|adaptors?|charging (?:dock|station))\b"),
    ("cable", r"\b(?:cables?|cords?|converters?|connectors?)\b"),
    ("water heater", r"geyser|water heater"),
    ("heater", r"\bheaters?\b|\bradiator\b"),
    ("fan", r"\bfans?\b"),
    ("air conditioner", r"air ?conditioners?|\bac\b"),
    ("freezer", r"\bfreezers?\b"),
    ("refrigerator", r"refrigerators?|\bfridges?\b"),
    ("washing machine", r"washing ?machines?|\bwashers?\b"),
    ("rice cooker", r"rice ?cookers?"),
    ("kettle", r"\bkettles?\b"),
    ("iron", r"\b(?:steam |dry )?irons?\b"),
    ("microwave", r"microwaves?|\bovens?\b|\botg\b"),
    ("mixer", r"\b(?:mixers?|grinders?|blenders?|juicers?)\b"),
    ("chimney", r"chimney|\bhoods?\b"),
    ("vacuum", r"vacuum"),
    ("grooming", r"trimmers?|shavers?|hair ?dryers?|straighteners?|epilator"),
    ("camera", r"\bcctv\b|security camera|webcam|dash ?cam|action camera|bullet camera|dome camera|\bcameras?\b"),
    ("speaker", r"\bspeakers?\b|sound ?bars?|home theat|party box"),
    ("audio", r"ear ?buds?|ear ?phones?|head ?phones?|head ?sets?|neckband|\btws\b|airpods|\bbuds\b|audio"),
    ("smartwatch", r"smart ?watch(?:es)?|\bwatch(?:es)?\b|wearables?|fitness band"),
    ("tv", r"\btvs?\b|televisions?|google tv|smart tv|led tv"),
    ("monitor", r"\bmonitors?\b"),
    ("laptop", r"laptops?|notebooks?|macbook|chromebook"),
    ("tablet", r"tablets?|\bipad\b|\btabs?\b"),
    ("phone", r"smart ?phones?|mobile ?phones?|\bmobiles\b|feature phones?|\bphones?\b|\biphone\b"),
    ("microphone", r"microphones?|\bmic\b"), ("light", r"\bbulbs?\b|\bled lights?\b|\blamps?\b"),
    ("mouse", r"\bmouse\b|\bmice\b"), ("keyboard", r"keyboards?"), ("router", r"routers?|\bwi-?fi\b mesh"),
    ("printer", r"printers?"), ("projector", r"projectors?"), ("gaming", r"\bconsoles?\b|playstation|xbox|controllers?"),
]
DARAZ_KINDS = {}   # Daraz category number -> kind, learned from sure matches (saved as daraz_kinds.json)


def kind_of(text):
    t = str(text or "").lower()
    for kind, rx in ITEM_KINDS:
        if re.search(rx, t):
            return kind
    return None


def _main_part(name):
    """The item itself, without bundled extras: 'Smart TV with Wall Mount Stand' -> 'Smart TV'."""
    return re.split(r"\bwith\b|\+|\bfree\b|\bincl|\bplus gift", strip_spec(name), maxsplit=1, flags=re.I)[0]


def our_kind(title, category=""):
    """Kind of OUR product: from our category name, else from the title."""
    return kind_of(category) or kind_of(_main_part(title))


def our_kinds(title, category=""):
    """Every kind our product could be. Our category and title can disagree (a charger filed under 'Data cable',
    a case titled 'iPhone 16 Pro Max - Transparent'), so both count."""
    return {k for k in (kind_of(category), kind_of(_main_part(title))) if k}


def listing_kind(name, category=None):
    """Kind of THEIR listing: the shop's category if it has one, else the model-name part of the title."""
    if category and str(category).startswith("daraz:"):
        k = DARAZ_KINDS.get(str(category)[6:])
        if k:
            return k
    elif category:
        k = kind_of(category)
        if k:
            return k
    return kind_of(_main_part(name))


_SERIES_SKIP = {"tv", "ac", "hd", "mp", "kg", "ltr", "usb", "led", "lcd", "pd", "gb", "tb", "mm", "cm", "ram", "rom",
                "ssd", "otg", "fm", "ip", "no", "uhd", "fhd", "qled", "oled", "ddr", "rtx", "gtx", "hz", "inch", "in",
                "watt", "ton", "liter", "litre", "mah", "with", "and", "for", "gen", "core", "rx", "cpu", "gpu", "ah",
                "pcs", "size", "dual", "sim", "type", "upto", "up", "to", "of", "by", "pro", "max", "plus", "note",
                "watch", "buds", "pad", "tab", "fold", "flip", "nord", "edge", "hot", "smart", "spark", "camon", "pova"}


def match_explain(ours_title, ours_brand, cand_name, cand_brand=None, category="", price_ratio=None, cand_category=None):
    """(score 0..1, reason, hard). reason is None for a clean match. hard=True means definitely another product;
    hard=False means 'maybe the same product' (shown under Possible matches, never used for prices)."""
    o_tok = model_tokens(ours_title)
    c_tok = model_tokens(cand_name)
    if not o_tok or not c_tok:
        return 0.0, "no model name to compare", True
    if not brand_ok(ours_brand, cand_name, cand_brand):
        return 0.0, "different brand", True
    oks, tk = our_kinds(ours_title, category), listing_kind(cand_name, cand_category)
    if oks and tk and tk not in oks:
        return 0.0, f"a different kind of item ({tk}, ours is a {' / '.join(sorted(oks))})", True
    # our accessory (a case, a charger) against a device costing several times more: the device itself
    if (price_ratio and price_ratio > 3 and is_accessory(ours_title, category)
            and not any(t in ACCESSORY_WORDS for t in norm_tokens(cand_name))):
        return 0.0, "the device itself (ours is an accessory for it)", True
    # storage must agree when both sides state it
    so, sc = storage_of(ours_title), storage_of(cand_name)
    if so and sc and so != sc:
        return 0.0, f"different memory ({sc[0]}/{sc[1]}GB vs our {so[0]}/{so[1]}GB)", True
    # accessory listings (straps, cases, chargers...) are not the product
    c_main = set(norm_tokens(_main_part(cand_name)))   # "TV with wall mount stand": the stand is an extra
    acc = [t for t in c_tok if t in ACCESSORY_WORDS and t not in o_tok and t in c_main]
    if acc:
        return 0.0, f"an accessory ({acc[0]})", True
    # "Case For Redmi Note 17 ..." / "Glass for iPhone 16": made FOR our product, so not our product
    if not is_accessory(ours_title, category) and re.search(
            r"\bfor\s+(?:the\s+)?(?:" + "|".join(re.escape(n) for n in (brand_names(ours_brand, learned=False)
                                                                        | {o_tok[0]}) if n) + r")\b",
            str(cand_name).lower()):
        return 0.0, "an accessory made for it", True
    # model series letters in front of the same number must agree: Baltra "BTS 700" is not "BTD 700"
    for letters, num in re.findall(r"\b([A-Za-z]{2,4})[\s-]?(\d{2,5})\b", str(ours_title)):
        lw = letters.lower()
        if lw in _SERIES_SKIP or lw in brand_names(ours_brand) or lw in VARIANT_WORDS:
            continue
        theirs = {a.lower() for a in re.findall(rf"\b([A-Za-z]{{2,4}})[\s-]?{num}\b", str(cand_name))}
        theirs -= _SERIES_SKIP | brand_names(ours_brand)
        if theirs and lw not in theirs:
            return 0.0, f"different model ({sorted(theirs)[0].upper()} {num} vs our {letters.upper()} {num})", True
    # variant words (pro/plus/lite/5g...) must agree exactly
    # (4G/5G only counts when both titles say it: shops often leave it out)
    o_var = {t for t in o_tok if t in VARIANT_WORDS}
    c_var = {t for t in c_tok if t in VARIANT_WORDS}
    if not (o_var & NETWORK_WORDS and c_var & NETWORK_WORDS):
        o_var, c_var = o_var - NETWORK_WORDS, c_var - NETWORK_WORDS
    if o_var != c_var:
        diff = sorted((o_var - c_var) | (c_var - o_var))
        return 0.0, "different variant (" + ", ".join(x.upper() if len(x) <= 2 else x.title() for x in diff) + ")", True
    # every token containing a digit (model code) in our title must appear in theirs
    o_codes = [t for t in o_tok if any(ch.isdigit() for ch in t) and t not in NETWORK_WORDS
               and not SIZE_RE.fullmatch(t)]
    # sizes (watch 40mm vs 44mm, TV 43 vs 55 inch) must agree when both state them
    o_sz, c_sz = sizes_of(ours_title), sizes_of(cand_name)
    if o_sz and c_sz and not (o_sz & c_sz):
        return 0.0, f"different size ({', '.join(sorted(c_sz))} vs our {', '.join(sorted(o_sz))})", True
    c_set = set(c_tok)
    c_comp = _compact(strip_spec(cand_name))
    missing = [t for t in o_codes if not has_code(t, c_set, c_comp)]
    if missing:
        return 0.0, f"different model ({missing[0].upper()} not in their name)", True
    # CPU / RAM / SSD must agree when the candidate states them (laptops, PCs)
    o_cpu, o_mem = spec_keys(ours_title)
    c_cpu, c_mem = spec_keys(cand_name)
    for sto, mem in ((so, o_mem), (sc, c_mem)):   # "16/512GB" states 16GB RAM too
        if sto:
            mem |= {f"{sto[0]}gb", f"{sto[1]}gb" if sto[1] < 1024 else f"{sto[1] // 1024}tb"}
    compact = re.sub(r"[^a-z0-9]", "", str(cand_name).lower())
    if o_cpu and any(k not in compact for k in o_cpu):
        return 0.0, "different processor", True
    if o_mem and c_mem and not o_mem <= c_mem:
        return 0.0, "different RAM/storage", True
    # a model NUMBER in their model name that is nowhere in our title: another model ("Note 30" vs our "Note Edge")
    o_full_words = set(norm_tokens(ours_title))
    for t in c_tok:
        if (t.isdigit() and not re.fullmatch(r"20\d\d|19\d\d", t) and t not in o_full_words
                and t not in _compact(ours_title) and o_codes == [] and len(o_tok) >= 2):
            return 0.0, f"their name has model number {t}, ours doesn't", True
    o_core = [t for t in o_tok if t not in NETWORK_WORDS and not SIZE_RE.fullmatch(t)] or o_tok
    c_full = set(norm_tokens(cand_name)) | c_set     # words after a "|" in their title count too
    c_comp_full = _compact(cand_name)
    score = sum(1 for t in o_core
                if t in c_full or has_code(t, c_full, c_comp) or has_code(t, c_full, c_comp_full)) / len(o_core)
    # a letter+digit model code in THEIR model name that is nowhere in our title: maybe another model, maybe our
    # title is just vague ("Lenovo LOQ 15IRX9" vs our "Lenovo LOQ Gaming Laptop"). Sizes like 4k / 44mm don't count.
    o_full, o_words = _compact(ours_title), set(norm_tokens(ours_title)) | set(o_tok)
    for t in c_tok:
        if (re.fullmatch(r"[a-z]+\d+[a-z0-9]*|\d+[a-z]+[a-z0-9]*", t) and t not in NETWORK_WORDS
                and not re.fullmatch(r"\d+(k|mm|cm|inch|in|hz|w|mah|ah|gb|tb|st|nd|rd|th|p|mp|x|db|h|hr|hrs|m|v|kg|l|ltr|"
                                     r"g|ml|fps|bit|nits|gen)", t)
                and not has_code(t, o_words, o_full)):
            return 0.0, f"their name has model code {t.upper()}, ours doesn't", False
    if score < MIN_SCORE:
        return score, f"names only partly match ({score:.0%} of our words)", False
    return score, None, False


def match_score(ours_title, ours_brand, cand_name):
    """0..1 score, or 0 if the candidate is not a sure match."""
    sc, reason, _ = match_explain(ours_title, ours_brand, cand_name)
    return sc if reason is None else 0.0


def best_match(ours_title, ours_brand, candidates):
    best = None
    for c in candidates:
        sc = match_score(ours_title, ours_brand, c.name)
        if sc < MIN_SCORE:
            continue
        key = (sc, -c.price)  # higher score first, then cheaper
        if best is None or key > best[0]:
            best = (key, c)
    return best[1] if best else None


AUTO_MIN_RATIO, AUTO_MAX_RATIO = 0.6, 1.6   # checklist: a believable price is 40% cheaper to 60% dearer
AUTO_MIN_WORDS = 0.6                        # checklist: most of our words appear in their title


def pick_match(ours_title, ours_brand, candidates, our_price, category=""):
    """(best plausible match or None, up to 2 same-name listings rejected only because of their price).

    Sure match: every rule passes, including the model code. Failing that, the CHECKLIST may still accept a
    listing ("auto-matched", marked how="auto") when: brand, specs and size agree (no hard difference), it is the
    same kind of item (phone/phone, heater/heater), most of our words appear, and the price is believable."""
    ok, rejected, autos = [], [], []
    ok_kinds = our_kinds(ours_title, category)
    generic_brand = _compact(ours_brand) in {_compact(g) for g in GENERIC_BRANDS}
    for c in candidates:
        ratio = c.price / our_price if our_price else 1.0
        sc, reason, hard = match_explain(ours_title, ours_brand, c.name, c.brand, category, ratio, c.category)
        if reason is None and sc >= MIN_SCORE:
            (ok if HARD_MIN_RATIO <= ratio <= HARD_MAX_RATIO else rejected).append(c)
            continue
        if hard or reason is None or generic_brand or not ok_kinds:
            continue
        soft_ok = (reason.startswith("their name has model code")
                   or (reason.startswith("names only partly match") and sc >= AUTO_MIN_WORDS))
        if (soft_ok and AUTO_MIN_RATIO <= ratio <= AUTO_MAX_RATIO
                and listing_kind(c.name, c.category) in ok_kinds):
            autos.append((_similarity(ours_title, c.name), sc, c, reason))
    if ok:
        best = max(ok, key=lambda c: (match_explain(ours_title, ours_brand, c.name, c.brand, category,
                                                    None, c.category)[0], -c.price))
        return best, [asdict(c) for c in rejected[:2]]
    if autos:
        sim, sc, c, reason = max(autos, key=lambda a: (a[0], a[1], -a[2].price))
        c = Candidate(**{**asdict(c), "how": "auto",
                         "note": f"auto-matched: same brand, same kind of item, believable price; {reason}"})
        return c, [asdict(x) for x in rejected[:2]]
    return None, [asdict(c) for c in rejected[:2]]


def _similarity(a, b):
    """0..1 how alike two product names are (word order ignored)."""
    from difflib import SequenceMatcher
    ta, tb = norm_tokens(strip_spec(a)), norm_tokens(strip_spec(b))
    if not ta or not tb:
        return 0.0
    common = set(ta) & set(tb)
    cover = len(common) / max(1, min(len(set(ta)), len(set(tb))))
    seq = SequenceMatcher(None, " ".join(sorted(ta)), " ".join(sorted(tb))).ratio()
    return 0.6 * cover + 0.4 * seq


def possible_matches(ours_title, ours_brand, candidates, our_price, limit=2, category=""):
    """Listings that MAY be the same product but did not pass every rule: shown under 'Possible matches' with
    the reason, never used as a price. Hard differences (other brand, other storage, accessory, Pro vs non-Pro,
    other processor) are never offered."""
    out = []
    for c in candidates:
        ratio = c.price / our_price if our_price else 1.0
        sc, reason, hard = match_explain(ours_title, ours_brand, c.name, c.brand, category, ratio, c.category)
        if hard:
            continue
        if reason is None:   # a clean match that failed only on price
            if not 0.2 <= ratio <= 5:
                continue      # Rs 939 is never a Rs 79,999 phone
            reason = f"price far from ours ({ratio:.0%} of our price)"
        if reason.startswith("names only partly match") and sc < 0.6:
            continue
        if not is_accessory(ours_title, category) and any(
                t in ACCESSORY_WORDS for t in norm_tokens(c.name) if t not in norm_tokens(ours_title)):
            continue          # somewhere in their full title it says case/cover/charger...
        sim = _similarity(ours_title, c.name)
        if sim < 0.55:
            continue
        d = asdict(c)
        d.update(reason=reason, similarity=round(sim, 2))
        out.append(d)
    out.sort(key=lambda d: -d["similarity"])
    seen, uniq = set(), []
    for d in out:   # one per listing page, and no copies of the same listing
        key = (_compact(d["name"]), d["price"])
        if d["url"] in seen or key in seen:
            continue
        seen.update({d["url"], key})
        uniq.append(d)
    return uniq[:limit]


# --------------------------------------------------------------------------- site adapters
CACHE_DIR = "."   # the dashboard points this at its data folder


class SiteError(Exception):
    """A site could not be checked. The message is a plain reason for the user.

    kind: "blocked" (rate limit / captcha: wait and retry), "network" (connection problem),
          "changed" (the site answered but not in the format we expect: the scraper needs updating).
    """
    def __init__(self, msg, kind="network"):
        super().__init__(msg)
        self.kind = kind


def fetch(url, session, retries=2, as_json=False):
    """Old helper used by the generic adapter: returns None on failure."""
    for attempt in range(retries + 1):
        try:
            r = session.get(url, headers=HEADERS, timeout=25)
            if r.status_code == 200:
                return r.json() if as_json else r.text
        except (requests.RequestException, ValueError):
            pass
        time.sleep(1.5 * (attempt + 1))
    return None


def get_or_raise(url, session, site, tries=3):
    """GET a page; return the Response, or raise SiteError saying why it failed."""
    reason = "unknown problem"
    for attempt in range(tries):
        try:
            r = session.get(url, headers=HEADERS, timeout=25)
        except requests.exceptions.SSLError:
            raise SiteError("secure connection failed (antivirus, office filter, or wrong date/time on this computer?)")
        except requests.exceptions.Timeout:
            reason = f"{site} took too long to answer (slow internet, or {site} is slowing this address down)"
        except requests.exceptions.ConnectionError:
            reason = f"no connection to {site} (internet down, or blocked by DNS/firewall/VPN)"
        except requests.RequestException as e:
            reason = f"request error: {e}"
        else:
            if r.status_code in (403, 429):
                raise SiteError(f"{site} refused this address (HTTP {r.status_code}): too many requests", "blocked")
            if r.status_code in (404, 410):
                return r
            if r.status_code == 200:
                return r
            reason = f"{site} answered HTTP {r.status_code}"
        time.sleep(2 * (attempt + 1))
    raise SiteError(reason)


# ---- Daraz: its own JSON search endpoint
def _daraz_json(url, session):
    r = get_or_raise(url, session, "Daraz")
    try:
        data = r.json()
    except ValueError:
        if re.search(r"captcha|punish|verify|slide", r.text[:5000], re.I):
            raise SiteError("Daraz showed a verification page (captcha) instead of results", "blocked")
        raise SiteError("Daraz answered with a web page instead of search data (captcha, or Daraz changed its site)",
                        "blocked")
    if not isinstance(data, dict) or "mods" not in data:
        if isinstance(data, dict) and re.search(r"rgv587|punish|captcha", json.dumps(data)[:3000], re.I):
            raise SiteError("Daraz showed a verification page (captcha) instead of results", "blocked")
        raise SiteError("Daraz search data has a new format (no 'mods' section). The Daraz scraper needs updating",
                        "changed")
    return data


def search_daraz(query, session, debug=False):
    data = _daraz_json(SITES["Daraz"].format(q=quote(query)), session)
    items = data["mods"].get("listItems")
    if items is None and data["mods"]:
        raise SiteError("Daraz search data has a new format (no 'listItems'). The Daraz scraper needs updating", "changed")
    out = []
    for it in items or []:
        price = parse_price(it.get("price") or it.get("priceShow"))
        if price:
            url = it.get("productUrl") or it.get("itemUrl") or ""
            if not url and it.get("itemId"):
                url = f"https://www.daraz.com.np/products/-i{it['itemId']}.html"
            url = "https:" + url if url.startswith("//") else url
            orig = parse_price(it.get("originalPrice") or it.get("originalPriceShow"))
            seller = it.get("sellerName") or None
            stock = it.get("inStock")
            img = it.get("image") or None
            if img and img.startswith("//"):
                img = "https:" + img
            cats = it.get("categories") or []
            out.append(Candidate(it.get("name", ""), price, url, orig if orig and orig > price else None,
                                 seller, None if stock is None else bool(stock), img,
                                 it.get("brandName") or None, f"daraz:{cats[-1]}" if cats else None))
    if items and not out:
        raise SiteError("Daraz listed products but no prices could be read. The Daraz scraper needs updating", "changed")
    if debug:
        print(f"   [Daraz] {len(out)} listings")
    return out


# ---- generic fallback (Jeeven etc.)
def _walk(obj, found):
    """Collect dicts that look like products from embedded JSON."""
    if isinstance(obj, dict):
        name = obj.get("name") or obj.get("title")
        price = obj.get("price") or obj.get("sale_price") or obj.get("selling_price")
        if isinstance(name, str) and price is not None:
            p = parse_price(price) if not isinstance(price, dict) else None
            if p:
                url = obj.get("url") or obj.get("link") or obj.get("slug") or ""
                found.append((name, p, str(url)))
        for v in obj.values():
            _walk(v, found)
    elif isinstance(obj, list):
        for v in obj:
            _walk(v, found)


def search_generic(site, query, session, debug=False):
    """Works for most shop sites: JSON-LD, then Next.js data, then plain HTML cards."""
    base = SITES[site].format(q=quote(query))
    html = fetch(base, session)
    if not html:
        raise SiteError(f"{site} did not answer")
    if debug:
        Path("debug").mkdir(exist_ok=True)
        Path(f"debug/{site}_{re.sub(r'[^a-z0-9]+', '_', query.lower())[:40]}.html").write_text(html, encoding="utf-8")
    soup = BeautifulSoup(html, "html.parser")
    root = base.split("/", 3)[0] + "//" + base.split("/")[2]
    found = []
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            _walk(json.loads(tag.string or ""), found)
        except ValueError:
            pass
    tag = soup.find("script", id="__NEXT_DATA__")
    if tag and tag.string:
        try:
            _walk(json.loads(tag.string), found)
        except ValueError:
            pass
    if not found:  # HTML fallback: a link whose surrounding card contains "Rs" and a price
        for a in soup.find_all("a", href=True):
            name = (a.get("title") or a.get_text(" ", strip=True) or "").strip()
            if len(name) < 6:
                continue
            node = a
            for _ in range(4):
                node = node.parent or node
                m = re.search(r"(?:Rs\.?|NPR|रू)\s*([\d,]+(?:\.\d+)?)", node.get_text(" ", strip=True))
                if m:
                    found.append((name, parse_price(m.group(1)), a["href"]))
                    break
    out, seen = [], set()
    for name, price, url in found:
        if url and not url.startswith("http"):
            url = root + ("" if url.startswith("/") else "/") + url
        if (name, price) not in seen:
            seen.add((name, price))
            out.append(Candidate(name, price, url))
    return out


# ---- structured data on product pages (JSON-LD), used by Hukut and as GBN's fallback
def _offer_info(offers):
    """(lowest price, in_stock or None) from an offers dict/list (Offer or AggregateOffer)."""
    if isinstance(offers, list):
        infos = [x for x in (_offer_info(o) for o in offers) if x[0]]
        if not infos:
            return None, None
        stock = [s for _, s in infos if s is not None]
        return min(p for p, _ in infos), (any(stock) if stock else None)
    if isinstance(offers, dict):
        price = parse_price(offers.get("price")) or parse_price(offers.get("lowPrice"))
        av = str(offers.get("availability") or "")
        stock = None if not av else ("InStock" in av or "PreOrder" in av)
        if price:
            return price, stock
        return _offer_info(offers.get("offers"))
    return None, None


def _offer_price(offers):
    return _offer_info(offers)[0]


def _ld_nodes(html):
    nodes = []

    def walk(o):
        if isinstance(o, dict):
            nodes.append(o)
            for v in o.values():
                walk(v)
        elif isinstance(o, list):
            for v in o:
                walk(v)
    for blk in re.findall(r'<script[^>]*application/ld\+json[^>]*>(.*?)</script>', html or "", re.S | re.I):
        try:
            walk(json.loads(blk))
        except ValueError:
            pass
    return nodes


def _ld_image(n):
    img = n.get("image")
    if isinstance(img, list):
        img = img[0] if img else None
    if isinstance(img, dict):
        img = img.get("url") or img.get("contentUrl")
    return str(img) if img else None


def _types(n):
    t = n.get("@type")
    return t if isinstance(t, list) else [t]


def products_from_ldjson(html, page_url, add_brand=False):
    """Candidates (variant-level when available) from a product page's JSON-LD."""
    nodes = _ld_nodes(html)
    variants, groups, brand, page_img, cat = [], [], "", None, None
    for n in nodes:
        t = _types(n)
        if "BreadcrumbList" in t and not cat:
            crumbs = [str(e.get("name") or (e.get("item") or {}).get("name") or "") for e in n.get("itemListElement") or []
                      if isinstance(e, dict)]
            if len(crumbs) >= 3:
                cat = crumbs[1]
        if "Product" in t and isinstance(n.get("category"), str) and n.get("category"):
            cat = n["category"]
        page_img = page_img or ((_ld_image(n)) if ("Product" in t or "ProductGroup" in t) else None)
        if "Product" in t and n.get("offers") is not None and n.get("name"):
            price, stock = _offer_info(n["offers"])
            if price:
                variants.append(Candidate(str(n["name"]), price, str(n.get("url") or page_url), in_stock=stock,
                                          image=_ld_image(n)))
            b = n.get("brand")
            brand = brand or (b.get("name") if isinstance(b, dict) else (b if isinstance(b, str) else ""))
        elif "ProductGroup" in t and n.get("name"):
            groups.append(n)
    if not variants:
        return []
    gname = groups[0]["name"] if groups else ""
    out = []
    for v in variants:
        nm = v.name if norm_tokens(gname)[:1] and norm_tokens(gname)[0] in norm_tokens(v.name) else f"{gname} {v.name}"
        nm = nm.strip()
        if add_brand and brand and brand.lower() not in nm.lower():
            nm = f"{brand} {nm}"
        out.append(Candidate(nm, v.price, v.url or page_url, in_stock=v.in_stock, image=v.image or page_img,
                             category=cat))
    return out


# ---- GBN Store: variant prices (with crossed-out price and flash sales) from the page's own data
def _next_flight(html):
    """The text Next.js streams into the page (self.__next_f.push([1,"..."])), decoded."""
    parts = []
    for lit in re.findall(r'self\.__next_f\.push\(\[1,("(?:[^"\\]|\\.)*")\]\)', html or "", re.S):
        try:
            parts.append(json.loads(lit))
        except ValueError:
            pass
    return "".join(parts)


def _json_array_at(text, start):
    """Parse the JSON array that begins at text[start] == '['."""
    depth, in_str, esc = 0, False, False
    for i in range(start, len(text)):
        ch = text[i]
        if in_str:
            if esc:
                esc = False
            elif ch == "\\":
                esc = True
            elif ch == '"':
                in_str = False
        elif ch == '"':
            in_str = True
        elif ch == "[":
            depth += 1
        elif ch == "]":
            depth -= 1
            if depth == 0:
                return json.loads(text[start:i + 1])
    raise ValueError("unterminated array")


def products_from_gbn(html, page_url):
    ld = products_from_ldjson(html, page_url, add_brand=True)
    slug = page_url.rstrip("/").rsplit("/", 1)[-1]
    flight = _next_flight(html)
    pos = flight.find(f'"slug":"{slug}"')
    vpos = flight.find('"variants":[', pos) if pos >= 0 else -1
    if vpos < 0:
        return ld   # page data not found: fall back to JSON-LD (no crossed-out prices)
    try:
        variants = _json_array_at(flight, vpos + len('"variants":'))
    except ValueError:
        return ld
    base, img = "", None
    for n in _ld_nodes(html):
        if "Product" in _types(n) and n.get("name"):
            base = str(n["name"])
            img = _ld_image(n)
            b = n.get("brand")
            b = b.get("name") if isinstance(b, dict) else (b or "")
            if b and b.lower() not in base.lower():
                base = f"{b} {base}"
            break
    if not base:
        return ld
    out, seen = [], set()
    for v in variants:
        if not isinstance(v, dict) or v.get("isActive") is False:
            continue
        price = parse_price(v.get("price"))
        if not price:
            continue
        sale = parse_price(v.get("flashSalePrice")) if v.get("flashSaleEnabled") else None
        selling = sale if sale and sale < price else price
        fake = parse_price(v.get("fakePrice"))
        original = max([x for x in (fake, price if selling < price else None) if x] or [0]) or None
        stock = v.get("onlineStock", v.get("stock"))
        name = f"{base} - {v.get('name') or ''}".strip(" -")
        key = (name, selling)
        if key in seen:
            continue
        seen.add(key)
        out.append(Candidate(name, selling, page_url, original if original and original > selling else None,
                             None, None if stock is None else bool(stock and stock > 0), img,
                             category=(ld[0].category if ld else None)))
    return out or ld


# ---- sitemap shops (Hukut, GBN Store): sitemap -> likely product pages -> prices from each page
SLUG_NOISE = {"price", "in", "nepal", "product"}
NETWORK_WORDS = {"4g", "5g"}
SIZE_RE = re.compile(r"\d+(?:\.\d+)?(?:mm|inch|in|cm)")   # watch case / screen sizes


def sizes_of(name):
    s = re.sub(r"(\d+(?:\.\d+)?)\s*(mm|inch|in|cm|\"|″)(?![a-z])", lambda m: m.group(1) + ("inch" if m.group(2) in ('"', "″", "in") else m.group(2)),
               str(name).lower())
    return {t for t in re.findall(r"\d+(?:\.\d+)?(?:mm|inch|cm)", s)}


def _moved_hint(html, old_url):
    """If a 'gone' page says the shop moved, name the new address it mentions."""
    text = re.sub(r"<[^>]+>", " ", html or "")
    if not re.search(r"moved|new (?:web)?site|new address|new home|relocat", text, re.I):
        return ""
    old_host = re.sub(r"^https?://(www\.)?", "", old_url).split("/")[0]
    hosts = [h for h in re.findall(r"\b((?:[a-z0-9-]+\.)+(?:com|store|np|shop|net|org|co)(?:\.np)?)\b", text, re.I)
             if old_host not in h.lower() and h.lower() not in old_host]
    return (f"The site says it has moved (new address mentioned: {hosts[0]}). " if hosts
            else "The site says it has moved. ")


class SitemapShop:
    def __init__(self, name, sitemap, page_parser, cache_name, need_brand_in_slug=True, pages_per_search=4,
                 page_pause=0.7):
        self.name, self.sitemap, self.page_parser = name, sitemap, page_parser
        self.cache_name, self.need_brand = cache_name, need_brand_in_slug
        self.pages_per_search, self.page_pause = pages_per_search, page_pause
        self.reset()

    def reset(self):
        self.urls = None    # [(url, slug tokens)]
        self.pages = {}     # url -> [Candidate]
        self.url_count = None

    def cache_path(self):
        return Path(CACHE_DIR) / self.cache_name

    def load_urls(self, session, fresh=False):
        if self.urls is not None and not fresh:
            return self.urls
        p = self.cache_path()
        urls = None
        if not fresh and p.exists() and time.time() - p.stat().st_mtime < 86400:
            try:
                urls = json.loads(p.read_text())
            except ValueError:
                urls = None
        if urls is None:
            r = get_or_raise(self.sitemap, session, self.name)
            if r.status_code != 200:
                raise SiteError(f"{self.name}'s product list (sitemap) is gone (HTTP {r.status_code}). "
                                + _moved_hint(r.text, self.sitemap) + f"The {self.name} scraper needs updating",
                                "changed")
            urls = re.findall(r"<loc>\s*(.*?)\s*</loc>", r.text)
            if not urls:
                raise SiteError(f"{self.name}'s product list (sitemap) is empty or has a new format. "
                                f"The {self.name} scraper needs updating", "changed")
            try:
                p.write_text(json.dumps(urls))
            except OSError:
                pass
        self.url_count = len(urls)
        self.urls = []
        for u in urls:
            slug = u.rstrip("/").rsplit("/", 1)[-1].lower()
            toks = [t for t in re.split(r"[-_%]+", slug) if t and t not in SLUG_NOISE]
            self.urls.append((u, toks))
        return self.urls

    def candidate_pages(self, query, session, brand=None):
        urls = self.load_urls(session)
        q = model_tokens(query)
        if not q:
            return []
        names = brand_names(brand) if brand and _compact(brand) not in GENERIC_BRANDS else set()
        brand = q[0]
        must = [t for t in q if any(ch.isdigit() for ch in t) and t not in NETWORK_WORDS and not SIZE_RE.fullmatch(t)]
        rest = [t for t in q[1:] if t not in must]
        scored = []
        for u, toks in urls:
            ts = set(toks)
            if any(m not in ts and not has_code(m, ts, "".join(toks)) for m in must):
                continue
            joined = "".join(toks)
            name_hit = any(n in ts or (len(n) >= 4 and n in joined) for n in names)
            if self.need_brand and not (name_hit if names else brand in ts):
                continue
            if not self.need_brand and not name_hit and brand not in ts and not (rest and rest[0] in ts) and not must:
                continue
            hit = sum(1 for t in q if t in ts)
            if hit == 0:
                continue
            scored.append((-hit, len(toks), u))
        scored.sort()
        return [u for _, _, u in scored[:self.pages_per_search]]

    def read_page(self, url, session):
        if url not in self.pages:
            r = get_or_raise(url, session, self.name)
            if r.status_code == 404:
                self.pages[url] = []
            else:
                self.pages[url] = self.page_parser(r.text, url)
            time.sleep(self.page_pause)
        return self.pages[url]

    def search(self, query, session, debug=False, brand=None):
        pages = self.candidate_pages(query, session, brand)
        out = []
        for u in pages:
            out.extend(self.read_page(u, session))
        if debug:
            print(f"   [{self.name}] {len(pages)} candidate pages, {len(out)} priced variants")
        return out


HUKUT = SitemapShop("Hukut", "https://hukut.com/sitemaps/sitemap/products.xml", products_from_ldjson,
                    "hukut_sitemap.json")
GBN = SitemapShop("GBN Store", "https://gbn.store/sitemaps/products.xml", products_from_gbn,
                  "gbn_sitemap.json", need_brand_in_slug=False)
SHOPS = {"Hukut": HUKUT, "GBN Store": GBN}


def search_hukut(query, session, debug=False):
    return HUKUT.search(query, session, debug)


def short_query(query, brand=""):
    """A second, shorter search for when the full title finds nothing: brand + model code(s),
    e.g. 'TCL 75 Inch QLED 4K Powered by Google TV 75P7K' -> 'TCL 75P7K', 'oraimo Watch Lumos N OSW-808N' -> 'oraimo OSW-808N'."""
    raw = [t.strip("()[],|") for t in str(query).split()]
    codes = [t for t in raw if re.search(r"[A-Za-z]", t) and re.search(r"\d", t)
             and not re.fullmatch(r"\d+(k|hz|w|mah|gb|tb|mm|cm|inch|in|l|ltr|g|kg|v|mp|p|x)", t.lower())
             and t.lower() not in NETWORK_WORDS and not storage_of(t)]
    toks = model_tokens(query)
    b = str(brand or "").strip()
    if not b or _compact(b) in GENERIC_BRANDS:
        b = toks[0] if toks else ""
    if codes:
        words = codes[:2]
    else:
        words = [t for t in toks if _compact(t) != _compact(b) and not re.fullmatch(r"\d+[a-z]*", t)
                 and t not in {"inch", "smart", "tv", "new", "with", "for"}][:3]
    q = " ".join([b] + words).strip()
    return q if q and _compact(q) != _compact(query) and len(q.split()) >= 2 else None


def search_site(site, query, session, debug=False, brand=None):
    if site == "Daraz":
        out = search_daraz(query, session, debug)
        if not out:   # nothing at all for the full title: try once with brand + model code
            alt = short_query(query, brand)
            if alt:
                time.sleep(SITE_PACE.get("Daraz", 6.0))
                out = search_daraz(alt, session, debug)
        return out
    if site in SHOPS:
        return SHOPS[site].search(query, session, debug, brand=brand)
    return search_generic(site, query, session, debug)


# --------------------------------------------------------------------------- status logic (mirrors the Excel formulas)
def lowest_match(matches):
    """(site, match) with the lowest competitor price, or None."""
    best = None
    for site, m in matches.items():
        if m and (best is None or m["price"] < best[1]["price"]):
            best = (site, m)
    return best


def status_of(our_price, matches, threshold_pct):
    lo = lowest_match(matches)
    if not lo:
        return "Not found"
    low = lo[1]["price"]
    if our_price < low:
        return "Cheaper"
    if our_price == low:
        return "Same"
    return "Much pricier" if (our_price - low) / low * 100 > threshold_pct else "Slightly pricier"


# --------------------------------------------------------------------------- Excel report
GREEN = PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")
RED = PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")
HEAD = PatternFill("solid", start_color="1F3864", end_color="1F3864")


def apply_validity(rows, min_pct=50.0, max_pct=200.0, overrides=None):
    """Copy of rows where competitor prices outside min..max % of OUR price are moved to 'ignored'.

    overrides maps "ID|Site" to "ok" (always use) or "bad" (always ignore), as chosen on the dashboard.
    """
    overrides = overrides or {}
    out = []
    for r in rows:
        keep, ignored = {}, []
        for s, m in (r.get("matches") or {}).items():
            ratio = m["price"] / r["Price"] * 100 if r["Price"] else 100.0
            bad = ratio < min_pct or ratio > max_pct
            ov = overrides.get(f'{r["ID"]}|{s}')
            if ov == "ok":
                bad = False
            elif ov == "bad":
                bad = True
            if bad:
                ignored.append({"site": s, "price": m["price"], "name": m.get("name") or "", "url": m.get("url") or "",
                                "ratio": round(ratio)})
            else:
                keep[s] = m
        out.append({**r, "matches": keep, "ignored": ignored})
    return out


def write_report(rows, out_path, threshold_pct, sites, info=None, health=None, problems=None):
    """Matched products -> 'Comparison' (green/red via formulas). No match anywhere -> 'Not found'.
    Optional sheets: 'Health' (scraper checks after the run) and 'Our listing problems'."""
    matched = [r for r in rows if r["matches"]]
    # same split as the dashboard: a close listing, or a match set aside for its price, is a possible match
    has_poss = lambda r: any(v for v in (r.get("possible") or {}).values()) or bool(r.get("ignored"))
    possible = [r for r in rows if not r["matches"] and has_poss(r)]
    notfound = [r for r in rows if not r["matches"] and not has_poss(r)]
    white = Font(bold=True, color="FFFFFF")

    wb = Workbook()
    ws = wb.active
    ws.title = "Comparison"
    cfg = wb.create_sheet("Settings")
    cfg["A1"], cfg["B1"] = "Red threshold (we are this much above lowest competitor)", threshold_pct / 100
    cfg["B1"].number_format = "0.0%"
    cfg["A1"].font = Font(bold=True)
    cfg.column_dimensions["A"].width = 58
    for i, (k, v) in enumerate((info or {}).items(), start=3):
        cfg[f"A{i}"], cfg[f"B{i}"] = k, v
    cfg.column_dimensions["B"].width = 36

    headers = ["ID", "Title", "Category", "Brand", "Our Price (Rs)", "Our Was (Rs)"]
    layout = []   # (site, price col, was col, link col, seller col or None)
    col = 7
    for s in sites:
        cols = [get_column_letter(col), get_column_letter(col + 1), get_column_letter(col + 2)]
        headers += [f"{s} Price", f"{s} Was", f"{s} Link"]
        col += 3
        seller = None
        if s == "Daraz":
            seller = get_column_letter(col)
            headers.append("Daraz Seller")
            col += 1
        layout.append((s, *cols, seller))
    price_cols = [x[1] for x in layout]
    low_c, diff_c, pct_c, stat_c, note_c = (get_column_letter(col + i) for i in range(5))
    headers += ["Lowest Competitor", "Diff (Rs)", "Diff %", "Status", "Note"]
    ws.append(headers)
    for c in ws[1]:
        c.font, c.fill = white, HEAD
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for i, r in enumerate(matched, start=2):
        line = [r["ID"], r["Title"], r["Category"], r["Brand"], r["Price"], r.get("Original")]
        notes = []
        for s, *_x, seller in layout:
            m = r["matches"].get(s)
            line += [m["price"] if m else None, (m.get("original") if m else None), m["url"] if m else None]
            if seller:
                line.append(m.get("seller") if m else None)
            if m and m.get("in_stock") is False:
                notes.append(f"{s}: out of stock")
            if m and m.get("how") == "approved":
                notes.append(f"{s}: confirmed by staff")
            elif m and m.get("how") == "auto":
                notes.append(f"{s}: auto-matched (checklist)")
        for g in r.get("ignored") or []:
            notes.append(f"Ignored {g['site']} Rs {g['price']:,.0f} (too far from our price)")
        for s, why in (r.get("errors") or {}).items():
            notes.append(f"{s} not checked")
        ws.append(line)
        plist = ",".join(f"{c}{i}" for c in price_cols)
        ws[f"{low_c}{i}"] = f'=IF(COUNT({plist})=0,"",MIN({plist}))'
        ws[f"{diff_c}{i}"] = f'=IF({low_c}{i}="","",E{i}-{low_c}{i})'
        ws[f"{pct_c}{i}"] = f'=IF({low_c}{i}="","",(E{i}-{low_c}{i})/{low_c}{i})'
        ws[f"{stat_c}{i}"] = (f'=IF({low_c}{i}="","No match",IF(E{i}<{low_c}{i},"Cheaper",'
                              f'IF({pct_c}{i}>Settings!$B$1,"Much pricier",IF(E{i}=({low_c}{i}),"Same","Slightly pricier"))))')
        ws[f"{note_c}{i}"] = "; ".join(notes) or None
        ws[f"{pct_c}{i}"].number_format = "0.0%"
        for c in ["E", "F", *price_cols, *[x[2] for x in layout], low_c, diff_c]:
            ws[f"{c}{i}"].number_format = "#,##0"

    last = max(len(matched) + 1, 2)
    rng = f"A2:{note_c}{last}"
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${stat_c}2="Cheaper"'], fill=GREEN))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${stat_c}2="Much pricier"'], fill=RED))
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{note_c}{last}"
    for c, w in {"A": 8, "B": 46, "C": 16, "D": 14, "E": 14, "F": 12}.items():
        ws.column_dimensions[c].width = w
    for s, pc, wc, lc, sc in layout:
        ws.column_dimensions[pc].width = 14
        ws.column_dimensions[wc].width = 12
        ws.column_dimensions[lc].width = 30
        if sc:
            ws.column_dimensions[sc].width = 22
    for c in (low_c, diff_c, pct_c, stat_c):
        ws.column_dimensions[c].width = 16
    ws.column_dimensions[note_c].width = 40

    nf = wb.create_sheet("Not found")
    nf.append(["ID", "Title", "Category", "Brand", "Our Price (Rs)", "Our Link", "Note"])
    for c in nf[1]:
        c.font, c.fill = white, HEAD
    for r in notfound:
        notes = [f"{s} not checked: {why}" for s, why in (r.get("errors") or {}).items()]
        notes += [f"Ignored {g['site']} Rs {g['price']:,.0f} (too far from our price)" for g in (r.get("ignored") or [])]
        if not notes:
            notes += [f"{s} had a same-name listing at Rs {x['price']:,.0f}, ignored (too far from our price)"
                      for s, lst in (r.get("rejected") or {}).items() for x in lst[:1]]
        nf.append([r["ID"], r["Title"], r["Category"], r["Brand"], r["Price"], r.get("Link") or "",
                   "; ".join(notes) or "Not listed on the checked sites (or no confident match)"])
        nf.cell(row=nf.max_row, column=5).number_format = "#,##0"
    for c, w in {"A": 8, "B": 56, "C": 16, "D": 14, "E": 14, "F": 44, "G": 50}.items():
        nf.column_dimensions[c].width = w
    nf.freeze_panes = "C2"

    if possible:
        pm = wb.create_sheet("Possible matches")
        pm.append(["ID", "Title", "Our Price (Rs)", "Site", "Their listing", "Their Price (Rs)", "Why not sure",
                   "Their link", "Our link"])
        for c in pm[1]:
            c.font, c.fill = white, HEAD
        for r in possible:
            items = [(site, x["name"], x["price"], x["reason"], x["url"])
                     for site, lst in (r.get("possible") or {}).items() for x in lst or []]
            items += [(g["site"], g.get("name") or "(matched listing)", g["price"],
                       f"same product, but the price looks wrong ({g.get('ratio', 0)}% of ours)", g.get("url") or "")
                      for g in r.get("ignored") or []]
            for site, name, price, why, url in items:
                    pm.append([r["ID"], r["Title"], r["Price"], site, name, price, why, url, r.get("Link") or ""])
                    for col in (3, 6):
                        pm.cell(row=pm.max_row, column=col).number_format = "#,##0"
        for c, w in {"A": 8, "B": 44, "C": 14, "D": 11, "E": 50, "F": 14, "G": 44, "H": 40, "I": 40}.items():
            pm.column_dimensions[c].width = w
        pm.freeze_panes = "C2"

    sm = wb.create_sheet("Summary", 1)
    sm.append(["Status", "Products"])
    for c in sm[1]:
        c.font = Font(bold=True)
    for k in ["Cheaper", "Same", "Slightly pricier", "Much pricier"]:
        sm.append([k, f'=COUNTIF(Comparison!${stat_c}$2:${stat_c}${last},"{k}")'])
    sm.append(["Possible matches (check by eye)", len(possible)])
    sm.append(["Not found anywhere", len(notfound)])
    sm.append(["Total", "=SUM(B2:B7)"])
    sm["A8"].font = sm["B8"].font = Font(bold=True)
    sm.column_dimensions["A"].width = 32

    if health:
        hs = wb.create_sheet("Health")
        hs.append(["Status", "Site", "Check", "Details", "Where to fix"])
        for c in hs[1]:
            c.font, c.fill = white, HEAD
        fills = {"fail": RED, "warn": PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C"), "ok": GREEN}
        for h in health:
            hs.append([{"ok": "OK", "warn": "Check", "fail": "Broken"}.get(h["status"], h["status"]),
                       h["site"], h["check"], h["detail"], h.get("fix") or ""])
            hs.cell(row=hs.max_row, column=1).fill = fills.get(h["status"], GREEN)
        for c, w in {"A": 10, "B": 12, "C": 30, "D": 80, "E": 60}.items():
            hs.column_dimensions[c].width = w
    if problems:
        ps = wb.create_sheet("Our listing problems")
        ps.append(["ID", "Title", "Problem", "Link"])
        for c in ps[1]:
            c.font, c.fill = white, HEAD
        for pr in problems:
            ps.append([pr["ID"], pr["Title"], pr["problem"], pr["Link"]])
        for c, w in {"A": 8, "B": 50, "C": 60, "D": 60}.items():
            ps.column_dimensions[c].width = w
    wb.save(out_path)


# --------------------------------------------------------------------------- engine
def prepare_products(df, categories=None, include_unavailable=False, limit=0):
    """Filter the export: published + in stock (unless asked), chosen categories, price > 0."""
    if not include_unavailable:
        df = df[(df["Status"] == "Published") & (df["Availability"] == "in stock")]
    if categories:
        df = df[df["Category"].isin(categories)]
    df = df[df["Price"] > 0]
    return df.head(limit) if limit else df


def check_sites(sites):
    """Quick reachability test per site: {site: (ok, detail)}."""
    session = requests.Session()
    out = {}
    for s in sites:
        try:
            if s == "Daraz":
                n = len(search_daraz("samsung", session))
                out[s] = (n > 0, f"{n} results for a test search" if n else "Daraz answered but listed no products")
            elif s in SHOPS:
                n = len(SHOPS[s].load_urls(session, fresh=True))
                out[s] = (n > 0, f"{n} product pages listed")
            else:
                n = len(search_generic(s, "samsung", session))
                out[s] = (n > 0, f"{n} results for a test search" if n else "no results")
        except SiteError as e:
            out[s] = (False, str(e))
        except Exception as e:  # noqa: BLE001
            out[s] = (False, f"error: {e}")
    return out


# Pace and memory per site. Daraz is the strict one: slow and polite, results kept 3 days.
SITE_PACE = {"Daraz": 6.0}            # seconds between searches; other sites use the run's delay
CACHE_HOURS = {"Daraz": 72.0}         # other sites use max_age_hours
COOLDOWN_MINUTES = 20.0               # wait this long when a site blocks us, then try again
MAX_COOLDOWNS = 3                     # after this many blocks in one run, stop asking that site
MAX_FAILS = 5                         # network failures in a row before a cooldown
MAX_CHANGED = 5                       # "site changed" errors in a row before giving up on the site


def norm_url(u):
    """One key per listing: Daraz item number, or the page address without tracking bits."""
    u = str(u or "").strip()
    m = re.search(r"-i(\d+)(?:-s\d+)?\.html", u)
    if m and "daraz" in u:
        return f"daraz:{m.group(1)}"
    return re.sub(r"[?#].*$", "", u).rstrip("/").lower().replace("://www.", "://")


def choose_variant(title, brand, cands, our_price, category=""):
    """For a page staff confirmed: the variant that fits our product best (same storage when stated)."""
    def rank(c):
        ratio = c.price / our_price if our_price else 1.0
        sc, reason, hard = match_explain(title, brand, c.name, c.brand, category, ratio, c.category)
        return (not hard, reason is None, sc, _similarity(title, c.name))
    return max(cands, key=rank) if cands else None


def _load_daraz_kinds():
    try:
        DARAZ_KINDS.update(json.loads((Path(CACHE_DIR) / "daraz_kinds.json").read_text(encoding="utf-8")))
    except (OSError, ValueError):
        pass


def _save_daraz_kinds():
    try:
        (Path(CACHE_DIR) / "daraz_kinds.json").write_text(json.dumps(DARAZ_KINDS, indent=1), encoding="utf-8")
    except OSError:
        pass


def _row_skeleton(p):
    link = p.get("Link")
    return {"ID": int(p["ID"]) if str(p["ID"]).isdigit() else str(p["ID"]),
            "Title": str(p["Title"]), "Category": str(p["Category"]),
            "Brand": "" if pd.isna(p["Brand"]) else str(p["Brand"]),
            "Price": float(p["Price"]), "Link": "" if link is None or pd.isna(link) else str(link),
            "Original": (float(p["Original Price"]) if "Original Price" in p and not pd.isna(p["Original Price"])
                         and p["Original Price"] else None),
            "Image": (str(p["Image"]) if "Image" in p and isinstance(p["Image"], str) and p["Image"] else None),
            "matches": {}, "errors": {}, "rejected": {}, "possible": {}}


def _hit_to_match(hit):
    return {"price": hit["price"], "original": hit.get("original"), "url": hit["url"],
            "seller": hit.get("seller"), "in_stock": hit.get("in_stock"), "name": hit.get("name"),
            "image": hit.get("image"), "how": hit.get("how"), "note": hit.get("note")}


def run_check(df, sites, delay=1.0, cache_path="price_cache.json", max_age_hours=12.0, force=False,
              on_row=None, stop=None, demo=False, debug=False, on_update=None, on_status=None,
              control=None, site_pace=None, cooldown_minutes=None, stats=None, decisions=None):
    """Check every product in df on every site. Returns the list of result rows.

    Each site runs in its own worker thread at its own pace, so a slow or blocked site never holds up
    the others. Rows are reported in order through on_row(n, total, row) as soon as every site has an
    answer (a result, an error, or "waiting for cooldown"). Products a site skipped during a cooldown
    are checked again at the end; those rows are reported again through on_update(index, row).

    on_status(site, info): live state per site, e.g. {"state": "cooldown", "until": ts, "reason": "..."}.
    control: dict the caller may set {site: "retry"} (end a cooldown now) or {site: "skip"} (give up).
    stats: dict filled with per-site health counters (searches, empty, matched, errors, ...).
    """
    import threading
    stop = stop or threading.Event()
    control = control if control is not None else {}
    pace = dict(SITE_PACE, **(site_pace or {}))
    cool_s = 60.0 * (COOLDOWN_MINUTES if cooldown_minutes is None else cooldown_minutes)
    stats = stats if stats is not None else {}
    decisions = decisions or {}
    approved = decisions.get("approved") or {}     # "ID|Site" -> {url, name, price, at}
    rejected = decisions.get("rejected") or {}     # "ID|Site" -> [{url, name, ...}]
    _load_daraz_kinds()
    for shop in SHOPS.values():
        shop.reset()   # never reuse page prices from an earlier run (sitemaps stay cached 24h on disk)
    cache_path = Path(cache_path)
    cache = {}
    if cache_path.exists() and not demo:
        try:
            cache = json.loads(cache_path.read_text())
        except ValueError:
            cache = {}
        # results saved before GBN Store moved to gbn.store point at the dead address: check them again
        cache = {k: v for k, v in cache.items() if "gbnstore.com" not in json.dumps(v)}
    lock = threading.Lock()
    products = [p for _, p in df.iterrows()]
    total = len(products)
    rows = [_row_skeleton(p) for p in products]
    answers = [dict() for _ in products]       # i -> {site: "done" | "deferred" | "error"}
    emitted = [False] * total

    def status(site, **info):
        if on_status:
            on_status(site, info)

    def wait(seconds, site=None):
        """Sleep, but wake up for Stop or a 'retry now' / 'skip' from the dashboard."""
        end = time.time() + seconds
        while time.time() < end:
            if stop.is_set() or (site and control.get(site) in ("retry", "skip")):
                return
            time.sleep(0.25)

    def record(i, site, kind, value=None):
        with lock:
            r = rows[i]
            r["errors"].pop(site, None)
            if kind == "entry":
                if value.get("hit"):
                    r["matches"][site] = _hit_to_match(value["hit"])
                if value.get("rejected"):
                    r["rejected"][site] = value["rejected"]
                if value.get("possible") and not value.get("hit"):
                    r.setdefault("possible", {})[site] = value["possible"]
            elif kind in ("error", "deferred"):
                r["errors"][site] = value
            answers[i][site] = kind
            again = emitted[i]
        if again and on_update:
            on_update(i, rows[i])

    def worker(site):
        session = requests.Session()
        st = stats.setdefault(site, {"searches": 0, "empty": 0, "matched": 0, "cached": 0, "errors": 0,
                                     "blocked": 0, "changed": 0, "network": 0, "cooldowns": 0, "last_error": None})
        my_pace = pace.get(site, delay)
        max_age = CACHE_HOURS.get(site, max_age_hours)
        fails = changed = 0
        cool_until = 0.0
        gave_up = None
        deferred = []

        def check(i):
            nonlocal fails, changed, cool_until, gave_up
            p = products[i]
            pid = str(p["ID"])
            key = f"{pid}|{site}"
            entry = cache.get(key)
            gone = {norm_url(x.get("url")) for x in rejected.get(key, [])}
            if isinstance(entry, dict):
                # a staff decision made after this was saved makes the saved answer out of date
                hit, appr = entry.get("hit"), approved.get(key)
                if appr:
                    fresh_ok = bool(hit) and hit.get("how") == "approved" and norm_url(hit.get("url")) == norm_url(appr["url"])
                else:
                    fresh_ok = not (hit and (hit.get("how") == "approved" or norm_url(hit.get("url")) in gone))
                if not fresh_ok:
                    entry = None
                else:
                    entry = {**entry, "possible": [x for x in entry.get("possible") or []
                                                   if norm_url(x.get("url")) not in gone]}
            if (not force and isinstance(entry, dict) and "t" in entry
                    and time.time() - entry["t"] < max_age * 3600):
                st["cached"] += 1
                st["matched"] += bool(entry.get("hit"))
                record(i, site, "entry", entry)
                return "ok"
            if gave_up:
                record(i, site, "error", f"not checked: {gave_up}")
                return "skip"
            if time.time() < cool_until:
                record(i, site, "deferred", f"waiting: {site} is cooling down, will retry later in this run")
                return "deferred"
            appr = approved.get(key)
            cat = p["Category"] if "Category" in p else ""
            chosen, appr_note = None, None
            try:
                cands = []
                if appr and site in SHOPS:     # staff confirmed this page: read it directly
                    page = SHOPS[site].read_page(appr["url"], session)
                    chosen = choose_variant(p["Title"], p["Brand"], page, float(p["Price"]), cat)
                    if not chosen:
                        appr_note = "the confirmed page is gone from the site; showing a fresh search instead"
                if chosen is None:
                    cands = search_site(site, strip_spec(p["Title"]), session, debug, brand=p["Brand"])
            except Exception as e:  # noqa: BLE001  one failing product must not stop the run
                kind = e.kind if isinstance(e, SiteError) else "changed"
                reason = (str(e) if isinstance(e, SiteError) else f"unexpected {type(e).__name__}: {e}")[:220]
                st["errors"] += 1
                st[kind] = st.get(kind, 0) + 1
                st["last_error"] = reason
                if kind == "changed":
                    changed += 1
                    if changed >= MAX_CHANGED:
                        gave_up = f"{site} looks different from what the scraper expects ({reason})"
                        status(site, state="broken", reason=reason)
                    record(i, site, "error", reason)
                    return "error"
                fails += 1
                if kind == "blocked" or fails >= MAX_FAILS:
                    st["cooldowns"] += 1
                    if st["cooldowns"] > MAX_COOLDOWNS:
                        gave_up = f"{site} kept blocking us after {MAX_COOLDOWNS} cooldowns ({reason})"
                        status(site, state="stopped", reason=reason)
                        record(i, site, "error", f"not checked: {gave_up}")
                        return "skip"
                    cool_until = time.time() + cool_s
                    fails = 0
                    status(site, state="cooldown", until=cool_until, reason=reason, round=st["cooldowns"])
                    record(i, site, "deferred", f"waiting: {reason}")
                    return "deferred"
                record(i, site, "error", reason)
                wait(my_pace, site)
                return "error"
            fails = changed = 0
            st["searches"] += 1
            st["empty"] += not (cands or chosen)
            cands = [c for c in cands if norm_url(c.url) not in gone]   # "Not the same" / "Not accurate"
            if chosen is None and appr:
                same = [c for c in cands if norm_url(c.url) == norm_url(appr["url"])]
                if same:
                    chosen = choose_variant(p["Title"], p["Brand"], same, float(p["Price"]), cat)
                elif site not in SHOPS and appr.get("price"):
                    chosen = Candidate(appr.get("name") or "", float(appr["price"]), appr["url"], image=appr.get("image"),
                                       note=f"price as confirmed on {appr.get('at', '')[:10]}; this listing was not in "
                                            f"today's {site} results")
            if chosen is not None:
                m = Candidate(**{**asdict(chosen), "how": "approved",
                                 "note": chosen.note or appr_note or "confirmed by staff"})
                rej, poss = [], []
            else:
                m, rej = pick_match(p["Title"], p["Brand"], cands, float(p["Price"]), cat)
                poss = [] if m else possible_matches(p["Title"], p["Brand"], cands, float(p["Price"]), category=cat)
            st["matched"] += bool(m)
            if (m and m.how is None and site == "Daraz" and m.category and m.category.startswith("daraz:")
                    and len(our_kinds(p["Title"], cat)) == 1):
                with lock:   # learn what this Daraz category number means
                    DARAZ_KINDS.setdefault(m.category[6:], our_kind(p["Title"], cat))
            st["possible"] = st.get("possible", 0) + bool(poss)
            entry = {"t": time.time(), "hit": asdict(m) if m else None, "rejected": rej, "possible": poss}
            with lock:
                cache[key] = entry
            record(i, site, "entry", entry)
            if debug:
                print(f"   [{site}] {len(cands)} results -> {entry['hit']}")
            wait(my_pace, site)
            return "ok"

        status(site, state="running")
        for i in range(total):
            if stop.is_set():
                break
            if control.get(site) == "skip" and not gave_up:
                gave_up = "skipped by you for this run"
                status(site, state="stopped", reason=gave_up)
            if control.get(site) == "retry":
                control.pop(site, None)
                cool_until = 0.0
                status(site, state="running")
            if cool_until and time.time() >= cool_until:
                cool_until = 0.0
                status(site, state="running")
            if check(i) == "deferred":
                deferred.append(i)
        # second pass: products skipped while the site was cooling down
        while deferred and not stop.is_set() and not gave_up:
            if control.get(site) == "skip":
                gave_up = "skipped by you for this run"
                break
            left = cool_until - time.time()
            if left > 0:
                status(site, state="cooldown", until=cool_until, reason=st["last_error"], round=st["cooldowns"],
                       waiting=len(deferred))
                wait(left, site)
                if control.get(site) == "retry":
                    control.pop(site, None)
                cool_until = 0.0
                status(site, state="running", waiting=len(deferred))
                if stop.is_set():
                    break
            i = deferred.pop(0)
            if check(i) == "deferred":
                deferred.insert(0, i)
        for i in deferred:   # stopped or gave up: say so on the row
            record(i, site, "error", f"not checked: {gave_up or 'the run was stopped before ' + site + ' recovered'}")
        status(site, state="done" if not gave_up else "stopped", reason=gave_up)

    if demo:
        done = 0
        for i, r in enumerate(rows):
            if stop.is_set():
                break
            done = i + 1
            for s in sites:
                if random.random() < 0.7:
                    r["matches"][s] = {"price": round(r["Price"] * random.uniform(0.88, 1.12), -1), "original": None,
                                       "url": f"https://example.com/{s.lower()}/{r['ID']}", "seller": None,
                                       "in_stock": True}
            if on_row:
                on_row(i + 1, total, r)
        return rows[:done]

    threads = [threading.Thread(target=worker, args=(s,), daemon=True) for s in sites]
    for t in threads:
        t.start()
    nxt, last_save = 0, time.time()
    while True:
        alive = any(t.is_alive() for t in threads)
        while nxt < total:
            with lock:
                ready = all(s in answers[nxt] for s in sites)
            if not ready and alive:
                break
            if not ready and not alive:   # worker ended early (stop): emit only answered rows
                if not answers[nxt]:
                    break
            with lock:
                emitted[nxt] = True
            if on_row:
                on_row(nxt + 1, total, rows[nxt])
            nxt += 1
        if time.time() - last_save > 10 and not demo:
            with lock:
                snapshot = json.dumps(cache)
            cache_path.write_text(snapshot)
            last_save = time.time()
        if not alive:
            break
        time.sleep(0.2)
    with lock:
        cache_path.write_text(json.dumps(cache))
    _save_daraz_kinds()
    return rows[:nxt]


# --------------------------------------------------------------------------- command line
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--csv", required=True)
    ap.add_argument("--out", default="competitor_price_report.xlsx")
    ap.add_argument("--categories", nargs="*", default=DEFAULT_CATEGORIES, help="Category names from the CSV")
    ap.add_argument("--all-categories", action="store_true")
    ap.add_argument("--include-unavailable", action="store_true", help="Include out-of-stock / unpublished")
    ap.add_argument("--threshold", type=float, default=5.0, help="Red if we are this %% above lowest competitor")
    ap.add_argument("--sites", nargs="*", default=["Hukut", "Daraz", "GBN Store"], choices=list(SITES))
    ap.add_argument("--limit", type=int, default=0, help="Only process the first N products (for testing)")
    ap.add_argument("--delay", type=float, default=2.0, help="Seconds between requests")
    ap.add_argument("--cache", default="price_cache.json")
    ap.add_argument("--force", action="store_true", help="Ignore saved results")
    ap.add_argument("--debug", action="store_true", help="Save fetched HTML to ./debug and print details")
    ap.add_argument("--demo", action="store_true", help="Fake competitor prices; tests the Excel only")
    a = ap.parse_args()

    df = pd.read_csv(a.csv)
    df = prepare_products(df, None if a.all_categories else a.categories, a.include_unavailable, a.limit)
    print(f"{len(df)} products to compare against {', '.join(a.sites)}")
    rows = []

    def on_row(n, total, row):
        rows.append(row)
        if n % 10 == 0 or n == total:
            print(f"  {n}/{total} done")

    try:
        run_check(df, a.sites, a.delay, a.cache, 12.0, a.force, on_row, None, a.demo, a.debug)
    except KeyboardInterrupt:
        print("Stopped early, writing what we have so far...")
    write_report(rows, a.out, a.threshold, a.sites)
    print(f"Wrote {a.out}: {len(rows)} products, {sum(1 for r in rows if r['matches'])} with a competitor price")


if __name__ == "__main__":
    sys.exit(main())
