# Mobilemandu Data Scraper by Shubham Sharma

Compares Mobilemandu's prices with **Hukut**, **Daraz** and **GBN Store**. Load the product list, pick
categories, press **Run check**, and get a table with green rows (we are cheaper), red rows (more than 5%
above the lowest price) and a **Not found** list. Everything runs on your own computer.

## Start it (Windows)

1. Unzip the folder anywhere, for example `D:\Mobilemandu Data Scraper`.
2. Double-click **`run.bat`**.
   - The first time it sets itself up. This takes a few minutes and needs internet.
   - After that it opens in a few seconds.
3. Your browser opens the dashboard. If it doesn't, open <http://localhost:5000>.

Optional: double-click `create_desktop_shortcut.bat` to put a shortcut on the Desktop.

Keep the black window open while you use the dashboard. Closing it stops the app.

## Use it

1. **Product list.** Press **Load from mobilemandu.com** (about 2 to 3 minutes). It reads our live
   website, so it always has today's selling prices and stock. You can still upload a CSV export from the
   admin instead, but the export's Price can be the price *before* discount, so the website is more accurate.
2. **What to check.** Tick the categories. "Suggested" selects the ones with comparable products
   (phones, laptops, TVs, appliances and similar). Leave all three sites ticked.
3. **Run.** Press **Run check**. Results appear while it works. You can press **Stop** at any time and
   keep what has been checked.

### Reading the results

The **Products** page has tabs: **All products** (everything, with colours), **We are cheaper**,
**Within the limit**, **Much pricier**, **Possible matches** and **Not found**.

| What you see | Meaning |
|---|---|
| Green row | Our price is below the lowest competitor price |
| Red row | Our price is more than 5% above the lowest competitor price (change the 5 on the page) |
| No colour | Same price, or slightly above but within the limit |
| was ~~Rs 32,999~~ −12% | The crossed-out price the shop shows next to its sale price |
| Seller name under a Daraz price | Who sells it on Daraz (official store or a reseller) |
| out of stock | The shop lists it but has none |
| Ours ↗ Hukut ↗ Daraz ↗ GBN ↗ | Open the product on each site, to check the match yourself |
| Pictures | Our product and the competitor listings side by side, with photos |
| confirmed | A match someone on the team confirmed. It is reused and re-priced on every run |
| auto-matched | Matched by the checklist (see below), not by an exact model code. Hover to see why |
| Not accurate | Removes a wrong match for good. That listing is never used for that product again |
| ≈ Rs 30,690? | A possible match: a close listing the app is not sure about (the reason is shown under it) |
| Possible matches | No sure match anywhere, but a close listing was found. Not used for prices: click **Pictures** to judge it |
| Not found | No sure or close match on any site. Mostly products the competitors simply don't sell |

Hover a competitor price to see exactly which listing it was matched with.

**Wrong prices.** A competitor price far from ours (default: below 50% or above 200% of our price) is
treated as a wrong match and ignored. It shows crossed out with a warning. Change the range on the page,
or press **Use this price** / **Ignore this price** on a single row. Your choices are kept in the browser
and are used by Download Excel too.

**Confirming possible matches.** In the **Possible matches** tab, tick the listings that are right (filter by site
or reason first if you like, or use **Select all shown**) and press **Confirm selected**. They move into the
comparison straight away and stay matched on every future run. **Not the same** hides a wrong suggestion for good.
The same buttons are in the **Pictures** window. Every decision can be undone, from the message that appears or
from the list on the Health page. Decisions are shared: everyone using the dashboard sees the same.

**Possible matches.** When a site has a listing that is close but fails one check (for example their name has
an extra model code, or the price is far from ours), it is shown as a possible match with the reason, never used as
a price. Clearly different products are never offered: another brand, other storage, Pro vs non-Pro, another size,
a case instead of the phone. Click **Pictures** to see our photo next to theirs.

**Charts** page: five charts, one at a time. Use the arrows, the dots or the left/right keys.

**Health** page: see "When a competitor changes its website" below. It also lists problems on **our own**
website, such as a sale price higher than the original price, or products without a brand or category.

**Download Excel** saves the same table plus Summary, Not found, Health and Our listing problems sheets.
A copy of every finished check is also saved in the `reports` folder.

## Daraz cooldown

Daraz shows a captcha when it gets too many searches. So:

- Daraz is checked slowly (one search every 6 seconds by default) and its results are kept for 3 days.
  Hukut and GBN are checked at the same time, so they don't wait for Daraz.
- If Daraz blocks us anyway, it **pauses** and the page shows a countdown ("Retrying in 18:42").
  Hukut and GBN keep going. When the countdown ends, Daraz carries on, and the products it skipped are
  checked at the end of the run. **Try now** retries straight away. **Skip Daraz this run** gives up on it.
- Change the speed and the wait under **Daraz speed and cooldown** in the setup panel.

A full check of about 900 products takes roughly 1.5 to 2 hours because of the Daraz pace. A second run
within 3 days is much faster.

## When a competitor changes its website

Shops change their websites, and then a scraper can quietly stop working. The app watches for that:

- **Health → Check the scrapers** (about 30 seconds) tests every site: does it still answer, can prices
  still be read, did the product list suddenly shrink, and do products that matched last time still match?
- **After every run** it compares each site's match rate with the previous run. A sudden drop, searches that
  find nothing at all, or a site answering in an unexpected format is shown in red on the Health page and in
  the Excel. A site that keeps answering in a new format is stopped for the rest of the run.
- A red **Broken** line names the file and function to fix. A yellow **Check** line about blocking just
  means "wait and try again later".

## The matching checklist

Each competitor listing goes through a checklist:

| Check | Rule |
|---|---|
| Same kind of item (phone / case / heater / fan ...) | must pass |
| Same brand (including learned sub-brands) | must pass |
| Specs agree when both state them (storage, size, processor) | must pass |
| Model code | sure match |
| Most of our words in their title | supports |
| Price 60% to 160% of ours (40% cheaper to 60% dearer) | supports |

- **Sure match:** all must-pass checks plus the model code.
- **Auto-matched:** all must-pass checks, same kind of item, most words, believable price. Tagged *auto-matched*.
- Everything else that is close goes to **Possible matches** for the team.

Price only ever *supports* a match, so a competitor that is much cheaper is still found when the model code agrees.

## How it finds products (no keywords to type)

- **Brand names are learned automatically** from our own catalogue before each run: our Anker products are titled
  "Soundcore…", our Nothing ones "CMF…", Acer ones "Nitro/Aspire…", so those words count as that brand. The list is
  shown on the Health page.
- **Daraz:** when a full product title finds nothing, it searches once more with just brand + model code
  (for example "TCL 75P7K"). Daraz's own brand field is used, so a listing filed under another brand is never matched.
- **Hukut and GBN:** pages are picked by our brand (including learned names) and model code, ignoring sizes and
  storage, which are checked afterwards.
- Sizes (40mm vs 44mm, 43 vs 55 inch) and storage must agree when both sides state them.
- An accessory of ours (a case, a charger) is never matched to the much more expensive phone it fits.

Most of what stays in **Not found** are brands and accessories the competitors don't sell.

## Where decisions are kept

Confirmed and rejected matches and price choices are saved on the computer running the app, in
`data\decisions.json`. Nothing is online and it costs nothing. The `data` folder is not on GitHub, and
`update.bat` leaves it alone. If you install a fresh copy, copy the old `data` folder into it. It is worth backing
up `decisions.json` now and then (USB or Google Drive): it is your team's work.

## Good to know

- Only products that are published and in stock are checked, unless you tick the option.
- Matching is strict on purpose. A Realme P4 will not be matched with a P4 Pro, a Nord 5 not with a
  Nord CE 5, an 8/256GB phone not with the 12/256GB one, and a laptop only when its processor, RAM and SSD
  agree. A product with no sure match shows as Not found. It never shows a guessed price.
- Prices compared are the current selling prices on each site.
- Please don't run many checks at the same time from one office.

## Let others in the office use it

Open **`run_shared.bat`** on one computer instead. It prints an address like
`http://192.168.1.20:5000` that anyone on the same Wi-Fi can open. Windows may ask to allow network
access: choose Allow. That computer must stay on while others use it.

## Update it

If you downloaded it with Git, run `update.bat`. If you got a zip, download the new zip and copy your
old `data` and `reports` folders into it to keep your saved results.

## If something goes wrong

- **A site shows "not reachable".** The message says why (internet, blocked, captcha). Press Test connection.
- **Setup fails.** Delete the `.venv` folder and open `run.bat` again.
- **Lots of "Not found" suddenly.** Open the Health page and press Check the scrapers. Tell Shubham what it says.

---

## For the maintainer

- `app.py` is the dashboard (Flask). `templates/index.html` is the page. `compare_prices.py` is the engine.
  It also works from the command line: `python compare_prices.py --csv export.csv --limit 10 --debug`.
- `mobilemandu_source.py` reads our own catalogue from the public API the website uses
  (`admin.mobilemandu.com/api/v1`, category and brand listings, 100 products per request).
- **Daraz**: its JSON search results (`search_daraz`). **Hukut** and **GBN Store**: their product
  sitemaps, then each product page (`SitemapShop`). Hukut prices come from JSON-LD
  (`products_from_ldjson`); GBN prices, crossed-out prices and flash sales come from the page's Next.js
  data (`products_from_gbn`), with JSON-LD as a fallback. GBN's robots.txt disallows `/api/`, so it is not used.
  GBN Store moved from gbnstore.com to **gbn.store** in November 2026; if a shop moves again, the Health page says
  "the site says it has moved (new address mentioned: …)" and the address to change is the `SitemapShop(...)` line.
- Staff decisions: `/api/decide` in `app.py` (confirm, reject, not_accurate, price picks, undo) writes
  `data/decisions.json`; `run_check(decisions=...)` re-prices confirmed pages and skips rejected listings.
  The checklist lives in `pick_match()` (`AUTO_MIN_RATIO`, `AUTO_MAX_RATIO`, `AUTO_MIN_WORDS`) and `ITEM_KINDS`.
- `match_explain()` gives every rejection a reason and marks it hard (another product) or soft (possible match).
  `learn_brand_aliases()` learns sub-brands from our catalogue; `short_query()` builds Daraz's second search.
- `health.py` has the checks, and `MATCH_CASES`: known product pairs that must (or must not) match.
  **After any change to the matching rules run `python dev/test_matching.py`**, and add a case whenever you
  find a wrong match in a report.
- To see what a page contains: `python dev/diagnose_site.py "<page address>"`.
- Saved prices, health history and reports live in `data/` and `reports/`. Both are in `.gitignore`.

Ideas for later: price history across runs, alerts after a run, an update button in the app, a nightly run.
