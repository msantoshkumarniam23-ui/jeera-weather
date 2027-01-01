"""Jeera weather updater: IMD + Open-Meteo + NASA POWER -> Excel + dashboard.
Run:  python update_weather.py            (normal)
      python update_weather.py --find-imd (search IMD station numbers again)
"""
import csv, json, os, re, shutil, ssl, sys, time, traceback
import html as htmllib
import urllib.error, urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta, timezone

BASE = os.path.dirname(os.path.abspath(__file__))
def P(*a): return os.path.join(BASE, *a)
IST = timezone(timedelta(hours=5, minutes=30))
START, END = date(2026, 11, 1), date(2027, 2, 28)
DATES = [(START + timedelta(i)).isoformat() for i in range((END - START).days + 1)]
METRICS = ["dmax", "dmin", "nmax", "nmin"]
LAYERS = ["imd", "imdf", "om", "omf", "nasa"]
NAMES = ["IMD actual", "IMD forecast", "Open-Meteo actual", "Open-Meteo forecast", "NASA POWER"]
MNAMES = ["Day max", "Day min", "Night max", "Night min"]
IMD_URLS = ["https://city.imd.gov.in/citywx/city_weather_test_try_warnings.php?id=%s",
            "https://city.imd.gov.in/citywx/citywxnew.php?id=%s"]

EXTRA = []
DEADLINE = {}
def over(name): return time.time() > DEADLINE.get(name, 1e18)

def now(): return datetime.now(IST)

def log(msg):
    line = "%s  %s" % (now().strftime("%Y-%m-%d %H:%M:%S"), msg)
    os.makedirs(P("logs"), exist_ok=True)
    with open(P("logs", "update.log"), "a", encoding="utf-8") as f:
        f.write(line + "\n")
    if sys.stdout:                      # pythonw has no console
        try: print(line, flush=True)
        except Exception: pass

def fetch(url, tries=4, timeout=60):
    ctx = None
    for n in range(tries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36", "Accept": "text/html,application/json;q=0.9,*/*;q=0.8", "Accept-Language": "en-IN,en;q=0.9"})
            with urllib.request.urlopen(req, timeout=timeout, context=ctx) as r:
                return r.read().decode("utf-8", "replace")
        except Exception as e:
            reason = getattr(e, "reason", e)
            # IMD's certificate chain is sometimes incomplete; relax only for imd.gov.in
            if isinstance(reason, ssl.SSLError) and "imd.gov.in/" in url and ctx is None:
                ctx = ssl._create_unverified_context()
                continue
            if n == tries - 1 or getattr(e, "code", 0) in (403, 404): raise
            time.sleep(20 if getattr(e, "code", 0) == 429 else 5 * (n + 1))
    raise RuntimeError("could not fetch " + url)

def wait_for_internet(minutes=10):
    stop = time.time() + minutes * 60
    while True:
        for u in ("https://api.open-meteo.com", "https://power.larc.nasa.gov", "https://city.imd.gov.in"):
            try:
                urllib.request.urlopen(u, timeout=15); return True
            except urllib.error.HTTPError: return True
            except Exception: pass
        if time.time() > stop: return False
        time.sleep(30)

def write_atomic(path, text):
    with open(path + ".tmp", "w", encoding="utf-8", newline="") as f:
        f.write(text)
    os.replace(path + ".tmp", path)

def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))

def valid(v):
    try: v = float(v)
    except (TypeError, ValueError): return None
    return round(v, 1) if -10 <= v <= 55 else None

# ---------- hourly -> day / night ----------
def day_night(hours, t_now):
    """hours: {naive IST datetime: temp}. Day 07:00-18:59, night 19:00-06:59 (+1 day)."""
    b = {}
    for t, v in hours.items():
        v = valid(v)
        if v is None: continue
        if 7 <= t.hour < 19: key = (t.date(), 0)
        else: key = ((t - timedelta(hours=7)).date(), 1)
        b.setdefault(key, []).append(v)
    past, future = {}, {}
    today = t_now.date()
    for (d, night), vals in b.items():
        if d < START or d > END or len(vals) < 12: continue
        if d >= today: target = future
        else:
            end = datetime.combine(d + timedelta(1), datetime.min.time()) + timedelta(hours=7)
            if night and end > t_now.replace(tzinfo=None): continue
            target = past
        row = target.setdefault(d.isoformat(), [None] * 4)
        i = 2 if night else 0
        row[i], row[i + 1] = max(vals), min(vals)
    return past, future

# ---------- Open-Meteo ----------
def window_start(have, today):
    """first full run loads the whole season; later runs only refresh the last 15 days"""
    return START if len(have) < 5 else max(START, today - timedelta(15))

def get_open_meteo(locs, store):
    DEADLINE["om"] = time.time() + 12 * 60
    today = now().date()
    ok = 0
    for i in range(0, len(locs), 10):
        if over("om"):
            log("Open-Meteo: time limit reached - keeping saved data for the remaining towns"); break
        chunk = locs[i:i + 10]
        w0 = min(window_start(store["om"].get(x["town"], {}), today) for x in chunk)
        q = "latitude=%s&longitude=%s&hourly=temperature_2m&timezone=Asia%%2FKolkata" % (
            ",".join(x["latitude"] for x in chunk), ",".join(x["longitude"] for x in chunk))
        hours = [dict() for _ in chunk]
        urls = []
        hist_end = min(today - timedelta(1), END + timedelta(1))
        if hist_end >= w0:
            urls.append("https://historical-forecast-api.open-meteo.com/v1/forecast?%s&start_date=%s&end_date=%s" % (q, w0, hist_end))
        urls.append("https://api.open-meteo.com/v1/forecast?%s&past_days=3&forecast_days=16" % q)
        try:
            for u in urls:
                res = json.loads(fetch(u, tries=2))
                res = res if isinstance(res, list) else [res]
                for k, r in enumerate(res):
                    for t, v in zip(r["hourly"]["time"], r["hourly"]["temperature_2m"]):
                        if v is not None: hours[k][datetime.fromisoformat(t)] = v
                time.sleep(2)
        except Exception as e:
            log("Open-Meteo failed for %s...: %s" % (chunk[0]["town"], e)); continue
        for x, h in zip(chunk, hours):
            past, fut = day_night(h, now())
            if past or fut:
                store["om"].setdefault(x["town"], {}).update(past)
                store["omf"][x["town"]] = fut
                ok += 1
    return ok

# ---------- NASA POWER ----------
def nasa_one(x, have=None):
    if over("nasa"): return x["town"], None
    w0 = window_start(have or {}, now().date())
    url = ("https://power.larc.nasa.gov/api/temporal/hourly/point?parameters=T2M&community=AG"
           "&latitude=%s&longitude=%s&start=%s&end=%s&format=JSON&time-standard=UTC") % (
        x["latitude"], x["longitude"], (w0 - timedelta(1)).strftime("%Y%m%d"),
        min(now().date(), END + timedelta(1)).strftime("%Y%m%d"))
    try:
        data = json.loads(fetch(url, tries=2, timeout=90))["properties"]["parameter"]["T2M"]
        hours = {datetime.strptime(k, "%Y%m%d%H") + timedelta(hours=5, minutes=30): v
                 for k, v in data.items() if v is not None and v > -900}
        past, _ = day_night(hours, now())
        return x["town"], past
    except Exception as e:
        log("NASA failed for %s: %s" % (x["town"], e))
        return x["town"], None

def get_nasa(locs, store):
    DEADLINE["nasa"] = time.time() + 10 * 60
    ok = 0
    with ThreadPoolExecutor(3) as pool:
        for town, past in pool.map(lambda x: nasa_one(x, store["nasa"].get(x["town"])), locs):
            if past:
                store["nasa"].setdefault(town, {}).update(past); ok += 1
    return ok

# ---------- IMD ----------
def text_of(page):
    page = re.sub(r"(?is)<(script|style).*?</\1>", " ", page)
    page = re.sub(r"<[^>]+>", " ", page)
    return " ".join(htmllib.unescape(page).split())

def station_name(text):
    m = re.search(r"Forecast\s*For\s*:?\s*(.{2,60}?)\s*Dated", text, re.I)
    return m.group(1).strip() if m else None

def parse_imd(page, today):
    t = text_of(page)
    actual, fc = {}, {}
    for label, idx in (("Maximum", 0), ("Minimum", 3)):
        m = re.search(label + r"\s*Temp.{0,40}?Recorded\.?\s*on\s*(\d{1,2}/\d{1,2}/\d{2,4})\s*\)\s*(-?\d+(?:\.\d+)?|NA)", t, re.I)
        if m:
            d, mo, y = map(int, m.group(1).split("/"))
            v = valid(m.group(2))
            if v is not None:
                actual.setdefault(date(y + 2000 if y < 100 else y, mo, d).isoformat(), [None] * 4)[idx] = v
    start = re.search(r"7\s*Day'?s?\s*Forecast", t, re.I)
    if start:
        for m in re.finditer(r"\b(\d{1,2})-([A-Z][a-z]{2})\b\s+(-?\d+(?:\.\d+)?)\s+(-?\d+(?:\.\d+)?)", t[start.end():]):
            try: d = datetime.strptime("%s %s %d" % (m[1], m[2], today.year), "%d %b %Y").date()
            except ValueError: continue
            if (d - today).days < -180: d = d.replace(year=today.year + 1)
            if (d - today).days > 180: d = d.replace(year=today.year - 1)
            lo, hi = valid(m[3]), valid(m[4])
            if d >= today and (d - today).days < 10:
                fc[d.isoformat()] = [hi, None, None, lo]     # max -> Day max, min -> Night min
    return actual, fc


def chart_url():
    try:
        with open(P("imd_chart_url.txt"), encoding="utf-8") as f:
            u = f.read().strip()
        if "{id}" in u: return u.replace("{id}", "%s")
    except OSError: pass
    return "https://city.imd.gov.in/yogi/chart_min_max_main.php?id=%s"
CHART = {"dead": False}

def _num(x):
    return valid(x) if x not in (None, "", "null", "NaN", "NA") else None

def _label_date(lbl, today):
    lbl = lbl.strip()
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y", "%d-%b-%Y", "%d %b %Y", "%d-%b-%y"):
        try: return datetime.strptime(lbl, f).date()
        except ValueError: pass
    for f in ("%d-%b", "%d %b", "%d/%m", "%d-%m"):
        try:
            d = datetime.strptime(lbl, f).date().replace(year=today.year)
            if (d - today).days > 60: d = d.replace(year=today.year - 1)
            return d
        except ValueError: pass
    return None

def parse_chart(page, today):
    """History page: last days of daily max / min. Tries common chart layouts. Returns {date: [dmax,None,None,nmin]}."""
    out = {}
    def put(d, idx, v):
        if d and v is not None and START <= d <= today:
            out.setdefault(d.isoformat(), [None] * 4)[idx] = v
    # layout A: labels array + series with name/data (Highcharts / Chart.js style)
    for arr in re.finditer(r"\[\s*((?:['\"][^'\"\]]{3,14}['\"]\s*,\s*){3,}['\"][^'\"\]]{3,14}['\"])\s*,?\s*\]", page):
        labels = [_label_date(x, today) for x in re.findall(r"['\"]([^'\"]+)['\"]", arr.group(1))]
        if not all(labels): continue
        rest = page[arr.end(): arr.end() + 6000]
        for m in re.finditer(r"(?is)(?:name|label)\s*:\s*['\"]([^'\"]*)['\"].{0,200}?data\s*:\s*\[([^\]]*)\]", rest):
            nm = m.group(1).lower(); vals = [x.strip().strip("'\"") for x in m.group(2).split(",")]
            if len(vals) != len(labels): continue
            idx = 0 if "max" in nm else 3 if "min" in nm else None
            if idx is None: continue
            for d, v in zip(labels, vals): put(d, idx, _num(v))
        if out: return out
    # layout B: rows like ['10-Dec', 23.4, 11.2] (Google Charts); column order from the header
    hdr = re.search(r"(?is)\[\s*['\"]\s*(?:date|day)[^'\"]*['\"]\s*,\s*['\"]([^'\"]*)['\"]\s*,\s*['\"]([^'\"]*)['\"]", page)
    order = [0, 3]
    if hdr and "min" in hdr.group(1).lower() and "max" in hdr.group(2).lower(): order = [3, 0]
    for m in re.finditer(r"\[\s*['\"]([^'\"]{3,14})['\"]\s*,\s*(-?[\d.]+|null)\s*,\s*(-?[\d.]+|null)", page):
        d = _label_date(m.group(1), today)
        if d:
            put(d, order[0], _num(m.group(2))); put(d, order[1], _num(m.group(3)))
    # layout C: plain table rows  Date | Max | Min
    if not out:
        t = text_of(page)
        for m in re.finditer(r"(\d{1,2}[-/ ](?:\d{1,2}|[A-Za-z]{3})(?:[-/ ]\d{2,4})?)\s+(-?\d+(?:\.\d+)?)\s+(-?\d+(?:\.\d+)?)", t):
            d = _label_date(m.group(1), today)
            if d and START <= d <= today and valid(m.group(2)) is not None and valid(m.group(3)) is not None \
               and valid(m.group(2)) >= valid(m.group(3)):
                put(d, 0, valid(m.group(2))); put(d, 3, valid(m.group(3)))
    return out

def norm(s): return re.sub(r"[^a-z]", "", s.lower())

ALIASES = {"Sriganganagar": ["sriganganagar", "ganganagar"], "Baroda (Vadodara)": ["vadodara", "baroda"],
           "Dang (Ahwa)": ["ahwa", "dang"], "Sikar": ["sikar", "siker"], "Kandla": ["kandla", "newkandla"],
           "Deesa": ["deesa", "disa"], "Ahmedabad": ["ahmedabad", "ahmadabad"], "Jalore": ["jalore", "jalor"],
           "Chittorgarh": ["chittorgarh", "chittaurgarh"], "Bhuj": ["bhuj"], "Veraval": ["veraval", "veravalsomnath"]}

def scan_one(i):
    try:
        name = station_name(text_of(fetch(IMD_URLS[0] % i, tries=2, timeout=30)))
        return (str(i), name) if name else None
    except Exception:
        return None

def find_imd_stations(locs):
    log("Searching IMD station numbers (first run only, may take 5-15 minutes)...")
    with ThreadPoolExecutor(4) as pool:
        found = [r for r in pool.map(scan_one, range(42100, 42951)) if r]
    if len(found) < 50:
        log("IMD site not answering properly (%d pages). Will retry next run." % len(found))
        return []
    with open(P("imd_all_stations_found.csv"), "w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows([("imd_id", "imd_name")] + found)
    rows = []
    for x in locs:
        want = ALIASES.get(x["town"], [norm(x["town"])])
        hits = []
        for sid, name in found:
            first = re.split(r"[-(,/]", name)[0]
            if norm(first) in want or norm((first.split() or [""])[0]) in want:
                hits.append((norm(name) not in want, len(name), sid, name))
        if hits:
            _, _, sid, name = min(hits)
            rows.append((x["town"], sid, name))
        else:
            log("No IMD station found for %s (add it by hand in imd_stations.csv if it exists)" % x["town"])
    with open(P("imd_stations.csv"), "w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows([("town", "imd_id", "imd_name")] + rows)
    return rows

def imd_alive():
    for u in IMD_URLS:
        try:
            a, f = parse_imd(fetch(u % "42348", tries=1, timeout=20), now().date())
            if a or f: return True
        except Exception:
            pass
    return False

def get_imd(locs, store, imd_only):
    if "--find-imd" in sys.argv or not os.path.exists(P("imd_stations.csv")):
        find_imd_stations(locs)
    ids = {}
    if os.path.exists(P("imd_stations.csv")):
        ids = {r["town"]: r["imd_id"].strip() for r in read_csv(P("imd_stations.csv")) if r["imd_id"].strip()}
    ids.update(imd_only)
    if not imd_alive():
        EXTRA.append("IMD unavailable (its old city pages no longer answer)")
        log("IMD probe failed - skipping IMD this run")
        return 0, 0
    today = now().date()
    errors = {}
    def read_page(u, sid):
        try:
            return parse_imd(fetch(u % sid, tries=2, timeout=45), today)
        except Exception as e:
            msg = str(e)[:60]
            errors[msg] = errors.get(msg, 0) + 1
            return {}, {}
    def one_full(item):
        key, sid = item
        a, f = read_page(IMD_URLS[1], sid)           # one page per station is enough most times
        if not a:                                    # fall back to the other page only if needed
            a, f = read_page(IMD_URLS[0], sid)
        time.sleep(0.3)
        return key, sid, a, f
    results = {}
    with ThreadPoolExecutor(2) as pool:
        for key, sid, a, f in pool.map(one_full, ids.items()):
            results[key] = (sid, a, f)
    missing = [k for k, (sid, a, f) in results.items() if not (a or f)]
    if missing and len(missing) < len(ids):          # second try for the stations that failed
        time.sleep(30)
        for k in missing:
            sid = results[k][0]
            _, _, a, f = one_full((k, sid))
            results[k] = (sid, a, f)
    ok = 0
    for key, (sid, a, f) in results.items():
        cur = store["imd"].setdefault(key, {})
        for d, row in a.items():
            if START.isoformat() <= d <= END.isoformat():
                old = cur.get(d, [None] * 4)
                cur[d] = [n if n is not None else o for n, o in zip(row, old)]
        if f: store["imdf"][key] = f
        ok += bool(a or f)
    if errors:
        worst = sorted(errors.items(), key=lambda kv: -kv[1])[:2]
        EXTRA.append("IMD problems: " + "; ".join("%s x%d" % kv for kv in worst))
        log("IMD errors: %s" % errors)
    # how many stations have the latest day's maximum (IMD posts it in the evening)
    days = [d for v in store["imd"].values() for d, r in v.items() if r[0] is not None]
    if days:
        last = max(days)
        n = sum(1 for k in ids if (store["imd"].get(k, {}).get(last) or [None])[0] is not None)
        EXTRA.append("IMD day-max for %s: %d/%d stations" % (last, n, len(ids)))
    return ok, len(ids)

def merge_manual(store):
    """IMD_manual.csv: date (YYYY-MM-DD), town, day_max, night_min - for days that were missed."""
    if not os.path.exists(P("IMD_manual.csv")): return
    for r in read_csv(P("IMD_manual.csv")):
        d, town = (r.get("date") or "").strip(), (r.get("town") or "").strip()
        if d not in DATES or not town:
            if d or town: log("IMD_manual.csv row skipped (date must be YYYY-MM-DD): %s %s" % (d, town))
            continue
        row = store["imd"].setdefault(town, {}).setdefault(d, [None] * 4)
        for col, i in (("day_max", 0), ("night_min", 3)):
            v = valid(r.get(col))
            if v is not None: row[i] = v

# ---------- template, store, requirement ----------
def read_template():
    with open(P("template_dashboard.html"), encoding="utf-8", newline="") as f:
        page = f.read()
    i = page.index("const D = ") + len("const D = ")
    D, n = json.JSONDecoder().raw_decode(page[i:])
    return page[:i], D, page[i + n:]

def load_store(D):
    path = P("data", "store.json")
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    store = {k: {} for k in LAYERS}
    for key, layers in D["series"].items():        # keep history already in your dashboard
        if key.startswith("G:"): continue
        name = key[2:] if key.startswith("T:") else key
        for layer, ms in layers.items():
            for j, m in enumerate(METRICS):
                for d, v in zip(D["dates"], ms.get(m) or []):
                    if v is not None:
                        store[layer].setdefault(name, {}).setdefault(d, [None] * 4)[j] = v
    store["log"] = []
    return store

def read_requirement(D):
    import openpyxl
    try:
        ws = openpyxl.load_workbook(P("Jeera_requirement.xlsx"), data_only=True)["Sheet4"]
        req = {k: [None] * len(DATES) for k in METRICS + ["stage"]}
        stage, count = "Pre-sowing", 0
        for r in ws.iter_rows(min_row=3, max_col=6, values_only=True):
            if r[0]: stage = str(r[0]).strip().capitalize().replace(" and ", " & ")
            m = re.match(r"\s*(\d+)\s*(?:st|nd|rd|th)?\s+([A-Za-z]{3})", str(r[1] or ""))
            if not m: continue
            mon = datetime.strptime(m[2].title(), "%b").month
            d = date(2026 if mon >= 11 else 2027, mon, int(m[1])).isoformat()
            if d not in DATES: continue
            i = DATES.index(d); count += 1
            for k, v in zip(METRICS, r[2:6]):
                req[k][i] = None if v is None else round(float(v), 1)
            req["stage"][i] = stage
        if count < 30: raise ValueError("only %d dated rows found" % count)
        return req
    except Exception as e:
        log("Requirement sheet problem (%s) - using the values already in the dashboard" % e)
        return D["req"]

# ---------- averages ----------
def mean(v):
    v = [x for x in v if x is not None]
    return round(sum(v) / len(v), 1) if v else None

def arrays(by_date):
    return {m: [by_date.get(d, [None] * 4)[j] for d in DATES] for j, m in enumerate(METRICS)}

def group_rows(members, data):
    """average towns into districts first, then average the districts"""
    districts = {}
    for x in members:
        districts.setdefault((x["state"], x["district"]), []).append(data.get(x["town"], {}))
    out = {}
    for d in DATES:
        row = [mean([mean([t.get(d, [None] * 4)[j] for t in towns]) for towns in districts.values()]) for j in range(4)]
        if any(v is not None for v in row): out[d] = row
    return out

def build_series(D, locs, store):
    today = now().date().isoformat()
    view = {l: dict(store[l]) for l in LAYERS}
    for l in ("imdf", "omf"):                          # forecasts: today onwards only
        view[l] = {k: {d: r for d, r in v.items() if d >= today} for k, v in store[l].items()}
    has_imd = {x["town"] for x in locs if view["imd"].get(x["town"]) or view["imdf"].get(x["town"])}
    series, common = {}, {}
    for o in D["options"]:
        key = o["key"]
        if not key.startswith("G:"):
            name = key[2:] if key.startswith("T:") else key
            series[key] = {l: arrays(view[l].get(name, {})) for l in LAYERS}
            continue
        g = key[2:]
        members = [x for x in locs if (x["state"] == g[4:] if g.startswith("All ") else x["cluster"] == g)]
        series[key] = {l: arrays(group_rows(members, view[l])) for l in LAYERS}
        common[key] = {l: arrays(group_rows([x for x in members if x["town"] in has_imd], view[l])) for l in LAYERS}
    return series, common

# ---------- outputs ----------
def write_dashboard(head, D, tail, status):
    D["notes"] = [n for n in D["notes"] if not n.startswith("Last run:")] + ["Last run: " + status]
    head = re.sub(r"Updated: [^<]*?IST", "Updated: " + now().strftime("%d %b %Y %H:%M IST"), head)
    text = json.dumps(D).replace("</", "<\\/")
    write_atomic(P("Dashboard_Compare_All.html"), head + text + tail)

def write_excel(D, status, store):
    import openpyxl
    from openpyxl.chart import LineChart, Reference
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = openpyxl.Workbook()
    ch = wb.active; ch.title = "Chart"
    data, lists, logs = wb.create_sheet("Daily_Data"), wb.create_sheet("Lists"), wb.create_sheet("Run_Log")
    bold = Font(name="Arial", bold=True)
    head = ["Date", "Location"] + ["%s - %s" % (m, n) for m in MNAMES for n in ["Required"] + NAMES]
    data.append(head)
    labels = [o["label"] for o in D["options"]]
    for o in D["options"]:
        s = D["series"][o["key"]]
        for i, d in enumerate(DATES):
            row = [date.fromisoformat(d), o["label"]]
            for m in METRICS:
                row += [D["req"][m][i]] + [s[l][m][i] for l in LAYERS]
            data.append(row)
    for r in data.iter_rows(min_row=2, max_col=1):
        r[0].number_format = "dd-mmm-yy"
    for c in data[1]:
        c.font = bold; c.alignment = Alignment(wrap_text=True, vertical="top")
        c.fill = PatternFill("solid", fgColor="DDEBF7")
    for i in range(1, len(head) + 1):
        data.column_dimensions[get_column_letter(i)].width = 14
    data.column_dimensions["B"].width = 40
    data.freeze_panes = "C2"
    data.auto_filter.ref = data.dimensions
    for i, v in enumerate(labels, 1): lists.cell(i, 1, v)
    for i, v in enumerate(MNAMES, 1): lists.cell(i, 2, v)
    ch["A1"], ch["B1"] = "Location (pick)", labels[0]
    ch["A2"], ch["B2"] = "Measure (pick)", "Day max"
    for c in ("A1", "A2"): ch[c].font = bold
    for c, rng in (("B1", "Lists!$A$1:$A$%d" % len(labels)), ("B2", "Lists!$B$1:$B$4")):
        ch[c].fill = PatternFill("solid", fgColor="FFF2CC")
        dv = DataValidation(type="list", formula1=rng); ch.add_data_validation(dv); dv.add(c)
    for j, v in enumerate(["Date", "Required"] + NAMES, 1):
        ch.cell(4, j, v).font = bold
    n = len(DATES)
    for i, d in enumerate(DATES):
        r = 5 + i
        ch.cell(r, 1, date.fromisoformat(d)).number_format = "dd-mmm"
        for k in range(6):
            pos = "(MATCH($B$1,Lists!$A$1:$A$%d,0)-1)*%d+%d" % (len(labels), n, i + 1)
            col = "(MATCH($B$2,Lists!$B$1:$B$4,0)-1)*6+%d" % (k + 1)
            ref = "INDEX(Daily_Data!$C$2:$Z$%d,%s,%s)" % (data.max_row, pos, col)
            # #N/A on purpose: the chart leaves a gap instead of drawing zero
            ch.cell(r, 2 + k, '=IF(ISNUMBER(%s),%s,NA())' % (ref, ref)).number_format = "0.0"
    ch.column_dimensions["A"].width = 16
    ch.column_dimensions["B"].width = 42
    for c in "CDEFG": ch.column_dimensions[c].width = 18
    line = LineChart(); line.title = "Temperature vs Jeera requirement"; line.width = 32; line.height = 14
    line.add_data(Reference(ch, min_col=2, max_col=7, min_row=4, max_row=4 + n), titles_from_data=True)
    line.set_categories(Reference(ch, min_col=1, min_row=5, max_row=4 + n))
    for s, color, dash in zip(line.series, ["C00000", "7030A0", "7030A0", "ED7D31", "ED7D31", "2E75B6"],
                              [False, False, True, False, True, False]):
        s.smooth = False; s.marker.symbol = "none"
        s.graphicalProperties.line.solidFill = color; s.graphicalProperties.line.width = 22000
        if dash: s.graphicalProperties.line.dashStyle = "dash"
    line.x_axis.delete = False; line.y_axis.delete = False; line.roundedCorners = False
    line.x_axis.number_format = "dd-mmm"; line.x_axis.tickLblSkip = 7
    line.y_axis.title = "Temperature (C)"; line.y_axis.scaling.min = 0
    line.legend.position = "b"; line.legend.overlay = False; line.title.overlay = False
    line.y_axis.title.overlay = False
    ch.add_chart(line, "I4")
    ch.freeze_panes = "A5"
    logs.append(["Run time (IST)", "Result"])
    for row in reversed(store["log"]): logs.append(row)
    logs.column_dimensions["A"].width = 20; logs.column_dimensions["B"].width = 100
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                c.font = Font(name="Arial", bold=c.font.bold)
    tmp = P("Jeera_Weather_Data.tmp.xlsx")
    wb.save(tmp)
    try:
        os.replace(tmp, P("Jeera_Weather_Data.xlsx"))
    except PermissionError:
        os.replace(tmp, P("Jeera_Weather_Data_NEW.xlsx"))
        log("Excel file is open - saved as Jeera_Weather_Data_NEW.xlsx instead")

def main():
    log("=== Update started ===")
    head, D, tail = read_template()
    locs = read_csv(P("locations.csv"))
    imd_only = {o["key"]: o["key"][2:] for o in D["options"] if o["key"].startswith("I:")}
    store = load_store(D)
    online = wait_for_internet()
    status, good = [], True
    if not online:
        status.append("No internet - showing saved data"); good = False
    else:
        jobs = [("IMD", lambda: get_imd(locs, store, imd_only), None)]
        if "--imd-only" not in sys.argv:
            jobs += [("Open-Meteo", lambda: get_open_meteo(locs, store), len(locs)),
                     ("NASA", lambda: get_nasa(locs, store), len(locs))]
        for name, fn, total in jobs:
            try:
                res = fn()
                ok, tot = res if total is None else (res, total)
                if tot == 0:                       # IMD skipped: reported in the status line, not an error
                    continue
                status.append("%s %d/%d locations" % (name, ok, tot))
                good = good and ok >= 0.8 * tot and ok > 0
            except Exception:
                log(name + " error:\n" + traceback.format_exc())
                status.append(name + " FAILED"); good = False
    merge_manual(store)
    status = "; ".join(status + EXTRA)
    store["log"] = (store["log"] + [[now().strftime("%Y-%m-%d %H:%M"), status]])[-500:]
    os.makedirs(P("data", "backup"), exist_ok=True)
    if os.path.exists(P("data", "store.json")):
        shutil.copy(P("data", "store.json"), P("data", "backup", "store_%s.json" % now().strftime("%a")))
    write_atomic(P("data", "store.json"), json.dumps(store))
    D["dates"] = DATES
    D["today"] = now().date().isoformat()
    D["req"] = read_requirement(D)
    D["series"], D["common"] = build_series(D, locs, store)
    write_dashboard(head, D, tail, status)
    write_excel(D, status, store)
    log("=== Finished: %s ===" % status)
    return 0 if good else 1          # 1 makes Windows retry

def check_imd():
    ok = False
    for u in IMD_URLS:
        try:
            page = fetch(u % "42348", tries=2, timeout=40)
            a, f = parse_imd(page, now().date())
            print("OK   %s -> %d bytes, actual=%s, forecast days=%d" % (u % "42348", len(page), a, len(f)))
            ok = ok or bool(a or f)
        except Exception as e:
            print("FAIL %s -> %s" % (u % "42348", e))
    print("RESULT: IMD reachable and readable" if ok else "RESULT: IMD NOT reachable from here")
    return 0 if ok else 1

if __name__ == "__main__":
    if "--check-imd" in sys.argv:
        sys.exit(check_imd())
    try:
        sys.exit(main())
    except Exception:
        log("FATAL:\n" + traceback.format_exc())
        sys.exit(1)
