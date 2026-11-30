#!/usr/bin/env python3
"""
Mobilemandu Data Scraper by Shubham Sharma - local dashboard.

Run:   python app.py            (opens http://localhost:5000 in your browser)
Share: python app.py --share    (other computers on the same Wi-Fi can open the printed address)

Everything runs on this computer. Results are saved in ./data and Excel reports in ./reports.
"""
import argparse
import json
import os
import socket
import threading
import time
import webbrowser
from datetime import datetime
from io import BytesIO
from pathlib import Path

import pandas as pd
from flask import Flask, abort, jsonify, render_template, request, send_file, send_from_directory

import compare_prices as cp
import health
import mobilemandu_source as mm

VERSION = "2.2.0"
BASE = Path(__file__).resolve().parent
DATA, REPORTS = BASE / "data", BASE / "reports"
DATA.mkdir(exist_ok=True)
REPORTS.mkdir(exist_ok=True)
cp.CACHE_DIR = str(DATA)

CSV_PATH = DATA / "products.csv"
META_PATH = DATA / "products_meta.json"
PROBLEMS_PATH = DATA / "own_problems.json"
RESULTS_PATH = DATA / "last_results.json"
CACHE_PATH = DATA / "price_cache.json"
DECISIONS_PATH = DATA / "decisions.json"   # staff decisions: confirmed / rejected matches, price picks
REQUIRED_COLUMNS = ["ID", "Title", "Availability", "Price", "Category", "Brand", "Status"]
SITE_CHOICES = ["Hukut", "Daraz", "GBN Store"]
DEMO_ALLOWED = os.environ.get("PRICECHECK_DEMO") == "1"   # only for testing the screen without internet

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 60 * 1024 * 1024
LOCK = threading.Lock()
STOP = threading.Event()
JOB = {"run_id": 0, "running": False, "stopping": False, "total": 0, "rows": [], "settings": {},
       "started": None, "finished": None, "partial": False, "error": None, "report": None,
       "rev": 0, "row_rev": {}, "site_status": {}, "health_run": []}
CONTROL = {}   # site -> "retry" / "skip", set from the page during a run
LOAD = {"running": False, "done": 0, "total": 0, "label": "", "error": None}
HEALTH = {"running": False, "result": None, "error": None}
DEC_LOCK = threading.Lock()


def load_decisions():
    d = {}
    try:
        d = json.loads(DECISIONS_PATH.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        pass
    for k in ("approved", "rejected", "price"):
        d.setdefault(k, {})
    d.setdefault("log", [])
    return d


DECISIONS = load_decisions()   # the engine reads this live during a run, so it is only ever changed in place


def save_decisions():
    tmp = DECISIONS_PATH.with_suffix(".tmp")
    tmp.write_text(json.dumps(DECISIONS, indent=1, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, DECISIONS_PATH)


# --------------------------------------------------------------------------- saved state
def save_results():
    with LOCK:
        payload = {k: JOB[k] for k in ("run_id", "total", "rows", "settings", "finished", "partial", "report",
                                       "health_run")}
    RESULTS_PATH.write_text(json.dumps(payload), encoding="utf-8")


def load_results():
    if not RESULTS_PATH.exists():
        return
    try:
        d = json.loads(RESULTS_PATH.read_text(encoding="utf-8"))
    except ValueError:
        return
    JOB.update(run_id=d.get("run_id", 0), total=d.get("total", 0), rows=d.get("rows", []),
               settings=d.get("settings", {}), finished=d.get("finished"), partial=d.get("partial", False),
               report=d.get("report"), health_run=d.get("health_run", []))
    hp = DATA / "health_last.json"
    if hp.exists():
        try:
            HEALTH["result"] = json.loads(hp.read_text(encoding="utf-8"))
        except ValueError:
            pass


_df_cache = {"mtime": None, "df": None}


def get_df():
    if not CSV_PATH.exists():
        return None
    m = CSV_PATH.stat().st_mtime
    if _df_cache["mtime"] != m:
        _df_cache.update(mtime=m, df=pd.read_csv(CSV_PATH))
    return _df_cache["df"]


def csv_info():
    df = get_df()
    if df is None:
        return None
    meta = json.loads(META_PATH.read_text()) if META_PATH.exists() else {}
    ok = (df["Status"] == "Published") & (df["Availability"] == "in stock") & (df["Price"] > 0)
    cats = []
    for name, grp in df.groupby("Category"):
        cats.append({"name": str(name), "all": int((grp["Price"] > 0).sum()), "eligible": int(ok[grp.index].sum())})
    cats.sort(key=lambda c: -c["eligible"])
    problems = []
    if PROBLEMS_PATH.exists():
        try:
            problems = json.loads(PROBLEMS_PATH.read_text(encoding="utf-8"))
        except ValueError:
            problems = []
    return {"name": meta.get("name", "products.csv"), "uploaded": meta.get("uploaded"), "rows": int(len(df)),
            "eligible": int(ok.sum()), "categories": cats, "source": meta.get("source", "csv"),
            "problems": problems}


def list_reports():
    files = sorted(REPORTS.glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)[:15]
    return [{"name": f.name, "when": datetime.fromtimestamp(f.stat().st_mtime).strftime("%d %b %Y, %H:%M")}
            for f in files]


def job_summary():
    with LOCK:
        elapsed = (time.time() - JOB["started"]) if (JOB["running"] and JOB["started"]) else None
        return {"run_id": JOB["run_id"], "running": JOB["running"], "stopping": JOB["stopping"],
                "total": JOB["total"], "count": len(JOB["rows"]), "settings": JOB["settings"],
                "finished": JOB["finished"], "partial": JOB["partial"], "error": JOB["error"],
                "report": JOB["report"], "elapsed": elapsed, "rev": JOB["rev"],
                "sites": JOB["site_status"], "now": time.time(), "health_run": JOB["health_run"]}


# --------------------------------------------------------------------------- the checking job
def run_job(df, settings):
    def on_row(n, total, row):
        with LOCK:
            JOB["rows"].append(row)

    def on_update(i, row):
        with LOCK:
            if i < len(JOB["rows"]):
                JOB["rows"][i] = row
                JOB["rev"] += 1
                JOB["row_rev"][i] = JOB["rev"]

    def on_status(site, info):
        with LOCK:
            JOB["site_status"][site] = {k: v for k, v in info.items() if v is not None}

    stats = {}
    error = None
    try:
        cp.run_check(df, settings["sites"], delay=settings["delay"], cache_path=str(CACHE_PATH),
                     max_age_hours=12.0, force=settings["force"], on_row=on_row, stop=STOP,
                     demo=settings.get("demo", False), on_update=on_update, on_status=on_status,
                     control=CONTROL, site_pace={"Daraz": settings["daraz_pace"]},
                     cooldown_minutes=settings["cooldown"], stats=stats, decisions=DECISIONS)
    except Exception as e:  # noqa: BLE001
        error = f"{type(e).__name__}: {e}"
    with LOCK:
        JOB["partial"] = STOP.is_set() or error is not None or len(JOB["rows"]) < JOB["total"]
        JOB["error"] = error
        JOB["finished"] = datetime.now().strftime("%d %b %Y, %H:%M")
        rows = list(JOB["rows"])
    review = []
    try:
        if not settings.get("demo"):
            review = health.review_run(stats, DATA, len(rows))
            if rows and not JOB["partial"] and not any(c["status"] == "fail" for c in review):
                health.update_canaries(DATA / "canaries.json", rows)
    except Exception as e:  # noqa: BLE001
        review = [{"site": "App", "check": "Run review", "status": "warn", "detail": str(e), "fix": ""}]
    with LOCK:
        JOB["health_run"] = review
    name = f"price_report_{datetime.now():%Y-%m-%d_%H%M}{'_partial' if JOB['partial'] else ''}.xlsx"
    try:
        if rows:
            valid_rows = cp.apply_validity(rows, settings.get("min_pct", 50), settings.get("max_pct", 200),
                                           dict(DECISIONS.get("price") or {}))
            cp.write_report(valid_rows, str(REPORTS / name), settings["threshold"], settings["sites"],
                            {"Checked at": JOB["finished"], "Sites": ", ".join(settings["sites"]),
                             "Products checked": len(rows),
                             "Plausible price range": f'{settings.get("min_pct", 50):g}% to {settings.get("max_pct", 200):g}% of our price'},
                            health=review, problems=(csv_info() or {}).get("problems"))
            JOB["report"] = name
    except Exception as e:  # noqa: BLE001
        JOB["error"] = (JOB["error"] or "") + f" (report not saved: {e})"
    with LOCK:
        JOB["running"] = False
        JOB["stopping"] = False
    save_results()


def load_job():
    def progress(done, total, label):
        LOAD.update(done=done, total=total, label=label)
    try:
        df = mm.load_products(on_progress=progress)
        problems = mm.own_price_problems(df)
        df.to_csv(CSV_PATH, index=False)
        META_PATH.write_text(json.dumps({"name": "mobilemandu.com (live)", "source": "site",
                                         "uploaded": datetime.now().strftime("%d %b %Y, %H:%M")}))
        PROBLEMS_PATH.write_text(json.dumps(problems), encoding="utf-8")
        LOAD["error"] = None
    except Exception as e:  # noqa: BLE001
        LOAD["error"] = f"Could not load from mobilemandu.com: {e}"
    LOAD["running"] = False


def learned_aliases():
    try:
        return json.loads((DATA / "learned_aliases.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def health_job(sites):
    try:
        res = health.run_health(sites, DATA)
        HEALTH["result"] = res
        HEALTH["error"] = None
        (DATA / "health_last.json").write_text(json.dumps(res), encoding="utf-8")
    except Exception as e:  # noqa: BLE001
        HEALTH["error"] = f"{type(e).__name__}: {e}"
    HEALTH["running"] = False


# --------------------------------------------------------------------------- pages and API
@app.route("/")
def index():
    return render_template("index.html", version=VERSION)


@app.route("/api/state")
def api_state():
    return jsonify({"version": VERSION, "csv": csv_info(), "job": job_summary(), "reports": list_reports(),
                    "defaults": {"categories": cp.DEFAULT_CATEGORIES, "sites": SITE_CHOICES,
                                 "daraz_pace": cp.SITE_PACE["Daraz"], "cooldown": cp.COOLDOWN_MINUTES},
                    "decisions": decisions_summary(),
                    "load": dict(LOAD), "health": {"running": HEALTH["running"], "error": HEALTH["error"],
                                                   "result": HEALTH["result"], "learned": learned_aliases()},
                    "demo_allowed": DEMO_ALLOWED})


@app.route("/api/rows")
def api_rows():
    run = request.args.get("run", type=int)
    since = request.args.get("since", 0, type=int)
    rev = request.args.get("rev", 0, type=int)
    with LOCK:
        reset = run != JOB["run_id"]
        start = 0 if reset else since
        updated = {} if reset else {str(i): JOB["rows"][i] for i, r in JOB["row_rev"].items()
                                    if r > rev and i < start}
        return jsonify({"run_id": JOB["run_id"], "reset": reset, "start": start, "rows": JOB["rows"][start:],
                        "updated": updated, "rev": JOB["rev"]})


@app.route("/api/upload", methods=["POST"])
def api_upload():
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify({"error": "Choose a CSV file first."}), 400
    raw = f.read()
    try:
        try:
            df = pd.read_csv(BytesIO(raw))
        except UnicodeDecodeError:
            df = pd.read_csv(BytesIO(raw), encoding="latin-1")
    except Exception:  # noqa: BLE001
        return jsonify({"error": "That file could not be read as a CSV."}), 400
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        return jsonify({"error": "This doesn't look like the product export. Missing columns: " + ", ".join(missing)}), 400
    df["Price"] = pd.to_numeric(df["Price"], errors="coerce").fillna(0)
    CSV_PATH.write_bytes(raw)
    META_PATH.write_text(json.dumps({"name": f.filename, "source": "csv",
                                     "uploaded": datetime.now().strftime("%d %b %Y, %H:%M")}))
    if PROBLEMS_PATH.exists():
        PROBLEMS_PATH.unlink()
    return jsonify({"csv": csv_info()})


@app.route("/api/run", methods=["POST"])
def api_run():
    body = request.get_json(silent=True) or {}
    df = get_df()
    if df is None:
        return jsonify({"error": "Load the product list first (from mobilemandu.com or a CSV export)."}), 400
    sites = [s for s in body.get("sites", []) if s in SITE_CHOICES]
    if not sites:
        return jsonify({"error": "Choose at least one site to check."}), 400
    cats = body.get("categories") or []
    if not cats:
        return jsonify({"error": "Choose at least one category."}), 400
    limit = int(body.get("limit") or 0)
    products = cp.prepare_products(df.assign(Price=pd.to_numeric(df["Price"], errors="coerce").fillna(0)),
                                   cats, bool(body.get("include_unavailable")), limit)
    if products.empty:
        return jsonify({"error": "No products match those choices."}), 400
    try:   # learn sub-brand names (Anker = Soundcore, Nothing = CMF...) from our whole catalogue
        learned = cp.learn_brand_aliases(df)
        (DATA / "learned_aliases.json").write_text(json.dumps({k: sorted(v) for k, v in learned.items()}, indent=1),
                                                    encoding="utf-8")
    except Exception:  # noqa: BLE001  learning is a bonus, never a reason to stop
        pass
    settings = {"sites": sites, "categories": cats, "threshold": float(body.get("threshold", 5)),
                "min_pct": float(body.get("min_pct", 50)), "max_pct": float(body.get("max_pct", 200)),
                "delay": max(0.5, float(body.get("delay", 1))), "force": bool(body.get("force")),
                "daraz_pace": max(3.0, float(body.get("daraz_pace", cp.SITE_PACE["Daraz"]))),
                "cooldown": min(120.0, max(5.0, float(body.get("cooldown", cp.COOLDOWN_MINUTES)))),
                "include_unavailable": bool(body.get("include_unavailable")), "limit": limit,
                "demo": bool(body.get("demo")) and DEMO_ALLOWED}
    with LOCK:
        if JOB["running"]:
            return jsonify({"error": "A check is already running."}), 409
        if LOAD["running"]:
            return jsonify({"error": "Wait until the product list has loaded."}), 409
        STOP.clear()
        CONTROL.clear()
        JOB.update(run_id=JOB["run_id"] + 1, running=True, stopping=False, total=len(products), rows=[],
                   settings=settings, started=time.time(), finished=None, partial=False, error=None, report=None,
                   rev=0, row_rev={}, site_status={}, health_run=[])
    threading.Thread(target=run_job, args=(products, settings), daemon=True).start()
    return jsonify({"ok": True, "total": len(products)})


@app.route("/api/stop", methods=["POST"])
def api_stop():
    with LOCK:
        if JOB["running"]:
            JOB["stopping"] = True
            STOP.set()
    return jsonify({"ok": True})


# --------------------------------------------------------------------------- staff decisions
def _now():
    return datetime.now().isoformat(timespec="seconds")


def _row_index(pid):
    for i, r in enumerate(JOB["rows"]):
        if str(r.get("ID")) == str(pid):
            return i
    return None


def _touch(i):
    JOB["rev"] += 1
    JOB["row_rev"][i] = JOB["rev"]


def _same(a, b):
    return cp.norm_url(a) == cp.norm_url(b)


MATCH_FIELDS = ("price", "original", "url", "seller", "in_stock", "name", "image", "how", "note")


def _apply(action, it, log_entry):
    """Change decisions + the open report for one listing. Called with LOCK and DEC_LOCK held."""
    pid, site, url = str(it["id"]), it["site"], it.get("url") or ""
    key = f"{pid}|{site}"
    i = _row_index(pid)
    row = JOB["rows"][i] if i is not None else None
    if action == "confirm":
        item = None
        if row:
            for x in (row.get("possible") or {}).get(site, []) or []:
                if _same(x.get("url"), url):
                    item = x
            m = (row.get("matches") or {}).get(site)
            if item is None and m and _same(m.get("url"), url):
                item = m
        item = dict(item or it)
        log_entry.update(prev_approved=DECISIONS["approved"].get(key), was_possible=item,
                         prev_match=(row.get("matches") or {}).get(site) if row else None)
        DECISIONS["approved"][key] = {"url": url, "name": item.get("name") or it.get("name") or "",
                                      "price": item.get("price") or it.get("price"), "image": item.get("image"),
                                      "at": _now()}
        DECISIONS["rejected"][key] = [x for x in DECISIONS["rejected"].get(key, []) if not _same(x.get("url"), url)]
        if not DECISIONS["rejected"][key]:
            del DECISIONS["rejected"][key]
        if row:
            poss = row.setdefault("possible", {})
            poss[site] = [x for x in poss.get(site, []) or [] if not _same(x.get("url"), url)]
            row.setdefault("matches", {})[site] = {**{k: item.get(k) for k in MATCH_FIELDS}, "url": url,
                                                   "how": "approved", "note": "confirmed by staff"}
            _touch(i)
    elif action in ("reject", "not_accurate"):
        item = dict(it)
        if row:
            m = (row.get("matches") or {}).get(site)
            if action == "not_accurate" and m and _same(m.get("url"), url):
                item = dict(m)
                del row["matches"][site]
            poss = row.setdefault("possible", {})
            for x in poss.get(site, []) or []:
                if _same(x.get("url"), url):
                    item = dict(x)
            poss[site] = [x for x in poss.get(site, []) or [] if not _same(x.get("url"), url)]
            _touch(i)
        log_entry.update(prev_approved=DECISIONS["approved"].get(key), item=item)
        if DECISIONS["approved"].get(key) and _same(DECISIONS["approved"][key].get("url"), url):
            del DECISIONS["approved"][key]
        lst = DECISIONS["rejected"].setdefault(key, [])
        if not any(_same(x.get("url"), url) for x in lst):
            lst.append({"url": url, "name": item.get("name") or "", "price": item.get("price"), "at": _now(),
                        "was": "match" if action == "not_accurate" else "possible"})
    elif action in ("price_ok", "price_bad", "price_reset"):
        log_entry.update(prev_price=DECISIONS["price"].get(key))
        if action == "price_reset":
            DECISIONS["price"].pop(key, None)
        else:
            DECISIONS["price"][key] = "ok" if action == "price_ok" else "bad"
        if i is not None:
            _touch(i)


def _undo(entry):
    pid, site, url = str(entry["id"]), entry["site"], entry.get("url") or ""
    key = f"{pid}|{site}"
    i = _row_index(pid)
    row = JOB["rows"][i] if i is not None else None
    a = entry["action"]
    if a == "confirm":
        if entry.get("prev_approved"):
            DECISIONS["approved"][key] = entry["prev_approved"]
        else:
            DECISIONS["approved"].pop(key, None)
        if row:
            m = (row.get("matches") or {}).get(site)
            if m and _same(m.get("url"), url) and m.get("how") == "approved":
                del row["matches"][site]
                if entry.get("prev_match"):
                    row["matches"][site] = entry["prev_match"]
                item = entry.get("was_possible") or m
                if not entry.get("prev_match") or not _same(entry["prev_match"].get("url"), url):
                    row.setdefault("possible", {}).setdefault(site, []).insert(
                        0, {**item, "reason": item.get("reason") or "confirmed, then undone"})
            _touch(i)
    elif a in ("reject", "not_accurate"):
        DECISIONS["rejected"][key] = [x for x in DECISIONS["rejected"].get(key, []) if not _same(x.get("url"), url)]
        if not DECISIONS["rejected"][key]:
            del DECISIONS["rejected"][key]
        if entry.get("prev_approved"):
            DECISIONS["approved"][key] = entry["prev_approved"]
        item = entry.get("item") or {}
        if row and item:
            if a == "not_accurate":
                row.setdefault("matches", {})[site] = {k: item.get(k) for k in MATCH_FIELDS}
            else:
                row.setdefault("possible", {}).setdefault(site, []).insert(0, item)
            _touch(i)
    elif a.startswith("price_"):
        if entry.get("prev_price"):
            DECISIONS["price"][key] = entry["prev_price"]
        else:
            DECISIONS["price"].pop(key, None)
        if i is not None:
            _touch(i)


@app.route("/api/decide", methods=["POST"])
def api_decide():
    """Staff decisions. body: {action: confirm | reject | not_accurate | price_ok | price_bad | price_reset,
    items: [{id, site, url, name, price, image, title}]}  or  {action: "undo", log_ids: [..]}"""
    body = request.get_json(silent=True) or {}
    action = body.get("action")
    done = []
    with LOCK, DEC_LOCK:
        if action == "undo":
            ids = set(body.get("log_ids") or [])
            for e in DECISIONS["log"]:
                if e["log_id"] in ids and not e.get("undone"):
                    _undo(e)
                    e["undone"] = _now()
                    done.append(e["log_id"])
        elif action in ("confirm", "reject", "not_accurate", "price_ok", "price_bad", "price_reset"):
            items = [x for x in (body.get("items") or []) if x.get("id") is not None and x.get("site") in SITE_CHOICES]
            if not items:
                return jsonify({"error": "Nothing selected."}), 400
            next_id = max([e["log_id"] for e in DECISIONS["log"]] or [0]) + 1
            for it in items:
                entry = {"log_id": next_id, "action": action, "id": str(it["id"]), "site": it["site"],
                         "url": it.get("url") or "", "name": it.get("name") or "", "title": it.get("title") or "",
                         "at": _now()}
                _apply(action, it, entry)
                DECISIONS["log"].append(entry)
                done.append(next_id)
                next_id += 1
            DECISIONS["log"] = DECISIONS["log"][-3000:]
        else:
            return jsonify({"error": "Unknown action."}), 400
        save_decisions()
    save_results()
    return jsonify({"ok": True, "log_ids": done, "summary": decisions_summary()})


def decisions_summary():
    return {"price": dict(DECISIONS.get("price") or {}),
            "approved": len(DECISIONS.get("approved") or {}),
            "rejected": sum(len(v) for v in (DECISIONS.get("rejected") or {}).values())}


@app.route("/api/decisions")
def api_decisions():
    """Recent decisions for the Health page (newest first), with undo."""
    with DEC_LOCK:
        log = [e for e in reversed(DECISIONS["log"]) if not e["action"].startswith("price_")][:300]
        return jsonify({"log": [{k: e.get(k) for k in ("log_id", "action", "id", "site", "url", "name", "title", "at",
                                                       "undone")} for e in log],
                        "summary": decisions_summary()})


@app.route("/api/site-control", methods=["POST"])
def api_site_control():
    body = request.get_json(silent=True) or {}
    site, action = body.get("site"), body.get("action")
    if site not in SITE_CHOICES or action not in ("retry", "skip"):
        return jsonify({"error": "unknown site or action"}), 400
    with LOCK:
        if JOB["running"]:
            CONTROL[site] = action
    return jsonify({"ok": True})


@app.route("/api/load-site", methods=["POST"])
def api_load_site():
    with LOCK:
        if JOB["running"]:
            return jsonify({"error": "Wait until the current check has finished."}), 409
        if LOAD["running"]:
            return jsonify({"ok": True})
        LOAD.update(running=True, done=0, total=0, label="starting", error=None)
    threading.Thread(target=load_job, daemon=True).start()
    return jsonify({"ok": True})


@app.route("/api/health", methods=["POST"])
def api_health():
    if JOB["running"]:
        return jsonify({"error": "Run the scraper check when no price check is running."}), 409
    if not HEALTH["running"]:
        HEALTH.update(running=True, error=None)
        threading.Thread(target=health_job, args=(SITE_CHOICES,), daemon=True).start()
    return jsonify({"ok": True})


@app.route("/api/check-sites")
def api_check_sites():
    if JOB["running"]:
        return jsonify({"busy": True})
    res = cp.check_sites(SITE_CHOICES)
    return jsonify({s: {"ok": ok, "detail": d} for s, (ok, d) in res.items()})


@app.route("/download.xlsx", methods=["GET", "POST"])
def download():
    """Excel of the current results, using the same rules the page is showing (POST body from the page)."""
    with LOCK:
        rows = list(JOB["rows"])
        settings = dict(JOB["settings"])
        finished = JOB["finished"]
    if not rows:
        abort(404)
    sites = list(settings.get("sites") or SITE_CHOICES)
    body = request.get_json(silent=True) or {}
    thr = float(body.get("threshold", request.args.get("threshold", settings.get("threshold", 5.0))))
    min_pct = float(body.get("min_pct", settings.get("min_pct", 50)))
    max_pct = float(body.get("max_pct", settings.get("max_pct", 200)))
    overrides = dict(DECISIONS.get("price") or {})   # shared price picks, the same for everyone
    rows = cp.apply_validity(rows, min_pct, max_pct, overrides)
    name = f"price_report_{datetime.now():%Y-%m-%d_%H%M}.xlsx"
    path = DATA / "_download.xlsx"
    with LOCK:
        review = list(JOB["health_run"])
    cp.write_report(rows, str(path), thr, sites,
                    {"Checked at": finished or "in progress", "Sites": ", ".join(sites),
                     "Products checked": len(rows),
                     "Plausible price range": f"{min_pct:g}% to {max_pct:g}% of our price",
                     "Prices set by hand": len(overrides)},
                    health=review, problems=(csv_info() or {}).get("problems"))
    return send_file(path, as_attachment=True, download_name=name,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/reports/<path:name>")
def report_file(name):
    return send_from_directory(REPORTS, name, as_attachment=True)


# --------------------------------------------------------------------------- start
def free_port(start):
    for port in range(start, start + 20):
        with socket.socket() as s:
            if s.connect_ex(("127.0.0.1", port)) != 0:
                return port
    return start


def lan_ip():
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("10.255.255.255", 1))
            return s.getsockname()[0]
    except OSError:
        return "your-computer-ip"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--share", action="store_true", help="let other computers on the same network open the page")
    ap.add_argument("--port", type=int, default=5000)
    ap.add_argument("--no-browser", action="store_true")
    a = ap.parse_args()
    load_results()
    port = free_port(a.port)
    host = "0.0.0.0" if a.share else "127.0.0.1"
    print(f"\n  Mobilemandu Data Scraper by Shubham Sharma  (v{VERSION})\n  Open: http://localhost:{port}")
    if a.share:
        print(f"  Others on this network: http://{lan_ip()}:{port}")
    print("  Keep this window open while you use it. Close it to stop.\n")
    if not a.no_browser:
        threading.Timer(1.2, lambda: webbrowser.open(f"http://localhost:{port}")).start()
    app.run(host=host, port=port, threaded=True)


if __name__ == "__main__":
    main()
