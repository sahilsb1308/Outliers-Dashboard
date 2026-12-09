"""
Shopify Sales Outliers  –  Swiss Beauty
Uses Shopify GraphQL Bulk Operations API: server-side export, no pagination limits.
Runs two bulk jobs (current quarter + same period LY) then writes two Google Sheet tabs.
"""

import sys, math, time, json, os, requests, gspread
from datetime import datetime, date, timedelta, timezone, timedelta as td
from collections import defaultdict

IST = timezone(td(hours=5, minutes=30))
from google.oauth2.service_account import Credentials

# ── CONFIG — reads from env vars (CI) or falls back to local config.py ────────
try:
    import config as _cfg
    _SHOPIFY_STORE   = getattr(_cfg, "SHOPIFY_STORE",   "swiss-beauty-dev.myshopify.com")
    _TOKEN_API_URL   = getattr(_cfg, "TOKEN_API_URL",   "https://backgroundprocessor.swiss-custom.site/api/public/token/generate")
    _TOKEN_API_KEY   = getattr(_cfg, "TOKEN_API_KEY",   "")
    _SHEET_ID        = getattr(_cfg, "SHEET_ID",        "")
    _SERVICE_ACCOUNT = getattr(_cfg, "SERVICE_ACCOUNT", "")
except ImportError:
    _SHOPIFY_STORE   = ""
    _TOKEN_API_URL   = "https://backgroundprocessor.swiss-custom.site/api/public/token/generate"
    _TOKEN_API_KEY   = ""
    _SHEET_ID        = ""
    _SERVICE_ACCOUNT = ""

SHOPIFY_STORE   = os.environ.get("SHOPIFY_STORE",   _SHOPIFY_STORE)
TOKEN_API_URL   = os.environ.get("TOKEN_API_URL",   _TOKEN_API_URL)
TOKEN_API_KEY   = os.environ.get("TOKEN_API_KEY",   _TOKEN_API_KEY)
TOKEN_SCOPES    = ["read_all_orders", "read_products", "read_customers", "read_inventory", "read_orders"]
SHEET_ID        = os.environ.get("SHEET_ID",        _SHEET_ID)
SERVICE_ACCOUNT = os.environ.get("SERVICE_ACCOUNT_PATH", _SERVICE_ACCOUNT)
GQL_URL         = f"https://{SHOPIFY_STORE}/admin/api/2024-01/graphql.json"
SCOPES          = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
HEADERS         = {"Content-Type": "application/json"}  # populated at runtime by main()

def get_shopify_token():
    r = requests.post(TOKEN_API_URL, headers={"Authorization": TOKEN_API_KEY, "Content-Type": "application/json"}, json={"scopes": TOKEN_SCOPES})
    r.raise_for_status()
    token = r.json()["data"]["token"]
    print(f"  Token refreshed: {token[:12]}...")
    return token
# ── BULK OPERATIONS ───────────────────────────────────────────────────────────

BULK_QUERY = """
mutation BulkQuery($query: String!) {
  bulkOperationRunQuery(query: $query) {
    bulkOperation { id status }
    userErrors { field message }
  }
}
"""

ORDER_QUERY_TPL = """
{{
  orders(query: "created_at:>={start}T00:00:00+05:30 created_at:<={end}T23:59:59+05:30 financial_status:paid") {{
    edges {{
      node {{
        id
        createdAt
        lineItems {{
          edges {{
            node {{
              product {{ id legacyResourceId title }}
              variant {{ id sku }}
              title
              quantity
              originalUnitPriceSet {{ shopMoney {{ amount }} }}
            }}
          }}
        }}
      }}
    }}
  }}
}}
"""

STATUS_QUERY = """
{ currentBulkOperation { id status errorCode url objectCount } }
"""


def gql(payload):
    r = requests.post(GQL_URL, headers=HEADERS, json=payload)
    r.raise_for_status()
    return r.json()


def cancel_running_bulk():
    """Cancel any in-progress bulk operation and wait until it's gone."""
    for _ in range(30):
        data   = gql({"query": STATUS_QUERY})
        op     = (data.get("data") or {}).get("currentBulkOperation") or {}
        status = op.get("status")
        if not status or status in ("COMPLETED", "FAILED", "CANCELED"):
            return
        if status in ("RUNNING", "CREATED"):
            cancel = """mutation { bulkOperationCancel(id: "%s") { bulkOperation { status } } }""" % op["id"]
            gql({"query": cancel})
        # CANCELING or just cancelled — wait for it to finish
        print(f"  Waiting for previous bulk op to clear ({status}) …")
        time.sleep(5)


def run_bulk(start: date, end: date, label: str) -> str:
    """Kick off a bulk operation, wait for completion, return download URL."""
    cancel_running_bulk()
    query_body = ORDER_QUERY_TPL.format(start=start.isoformat(), end=end.isoformat())
    resp = gql({"query": BULK_QUERY, "variables": {"query": query_body}})
    errs = (resp.get("data", {}).get("bulkOperationRunQuery") or {}).get("userErrors", [])
    if errs:
        raise RuntimeError(f"Bulk start errors: {errs}")

    print(f"  [{label}] Bulk job started. Waiting …", end="", flush=True)
    while True:
        time.sleep(5)
        data = gql({"query": STATUS_QUERY})
        op   = (data.get("data") or {}).get("currentBulkOperation") or {}
        status = op.get("status", "UNKNOWN")
        count  = op.get("objectCount", "?")
        print(f"\r  [{label}] {status} — {count} objects …     ", end="", flush=True)
        if status == "COMPLETED":
            print()
            return op["url"]
        if status in ("FAILED", "CANCELED"):
            raise RuntimeError(f"Bulk op {status}: {op.get('errorCode')}")


def download_jsonl(url: str) -> list:
    """Stream-download the JSONL result file."""
    r = requests.get(url, stream=True)
    r.raise_for_status()
    lines = []
    for raw in r.iter_lines():
        if raw:
            lines.append(json.loads(raw))
    return lines


# ── AGGREGATION ───────────────────────────────────────────────────────────────

def aggregate(lines: list) -> dict:
    """
    JSONL has two record types:
      - order node  (has 'createdAt')
      - lineItem    (has '__parentId' pointing to the order)
    We join them to get per-product daily sales.
    """
    order_dates = {}   # order_gid → date_str
    products    = defaultdict(lambda: {
        "title": "", "sku": "",
        "by_date": defaultdict(lambda: [0, 0.0]),
    })

    for obj in lines:
        if "createdAt" in obj:
            # Order record
            order_dates[obj["id"]] = obj["createdAt"][:10]
        elif "__parentId" in obj:
            # Line item record
            parent_id = obj["__parentId"]
            day = order_dates.get(parent_id)
            if not day:
                continue
            prod    = obj.get("product") or {}
            variant = obj.get("variant") or {}
            pid     = prod.get("legacyResourceId") or prod.get("id") or obj.get("id", "unknown")
            qty     = int(obj.get("quantity", 0))
            price   = float((obj.get("originalUnitPriceSet") or {}).get("shopMoney", {}).get("amount", 0))
            rev     = qty * price
            p       = products[str(pid)]
            if not p["title"]:
                p["title"] = prod.get("title") or obj.get("title", str(pid))
                p["sku"]   = variant.get("sku", "")
            p["by_date"][day][0] += qty
            p["by_date"][day][1] += rev

    return products


def span_totals(by_date, start: date, end: date):
    u, r = 0, 0.0
    d = start
    while d <= end:
        row = by_date.get(d.isoformat(), [0, 0.0])
        u += row[0]; r += row[1]
        d += timedelta(days=1)
    return u, r


def daily_avg(by_date, start: date, end: date):
    u, r = span_totals(by_date, start, end)
    days = (end - start).days + 1
    return (u / days, r / days) if days > 0 else (0, 0.0)


def uplift(val, avg):
    if avg == 0:
        return None if val == 0 else float("inf")
    return (val / avg - 1) * 100


def fmt(pct):
    if pct is None:      return "–"
    if math.isinf(pct):  return "NA"
    if abs(pct) < 0.5:   return "0%"   # effectively no change
    rounded = round(pct) if abs(pct) >= 10 else round(pct, 1)
    return f"{'+'if pct>0 else ''}{rounded}%"


def fmt_units(x):
    return int(round(x))


def fmt_rev(x):
    return int(round(x))


def parse_pct(val):
    if val in ("NA", "–", "", "0%"): return None
    try: return float(val.replace("%","").replace("+",""))
    except: return None


def consensus_flag(v7, v15, vm, vq, oos_prior=False):
    """
    oos_prior=True means prior 7D had 0 sales (possible OOS window).
    In that case the 7D uplift is infinite/NA and unreliable as a spike signal,
    so we cap the flag at ⚡ even if other windows look strong.
    """
    vals = [v for v in [v7, v15, vm, vq] if v is not None]
    if not vals: return ""
    pos = sum(1 for v in vals if v > 0)
    neg = sum(1 for v in vals if v < 0)
    if not oos_prior:
        if v7 and v7 > 100 and all(v > 0 for v in vals): return "🔥"
        if v7 and v7 > 50  and pos < len(vals):           return "⚡"
    if pos >= 3: return "⚡" if oos_prior else "📈"  # downgrade if prior-zero window
    if neg >= 3: return "📉"
    return ""


def get_inventory(product_ids, at_date=None):
    """
    Fetch inventory for given legacy product IDs.
    Returns {pid: {"current": int, "at_date": int|None}}
    If at_date (a date object) is given, also reconstructs the inventory level
    at that date by reversing all adjustments that occurred after it.
    """
    result = {}
    ids = list(product_ids)
    for i in range(0, len(ids), 50):
        batch = ids[i:i + 50]
        gid_args = ", ".join(f'"gid://shopify/Product/{pid}"' for pid in batch)
        if at_date:
            q = """
            {
              nodes(ids: [%s]) {
                ... on Product {
                  legacyResourceId
                  variants(first: 100) {
                    nodes {
                      inventoryQuantity
                      inventoryItem {
                        inventoryAdjustments(first: 250) {
                          nodes { adjustedAt delta name }
                        }
                      }
                    }
                  }
                }
              }
            }
            """ % gid_args
        else:
            q = """
            {
              nodes(ids: [%s]) {
                ... on Product {
                  legacyResourceId
                  variants(first: 100) {
                    nodes { inventoryQuantity }
                  }
                }
              }
            }
            """ % gid_args
        data = gql({"query": q}).get("data", {})
        for node in (data.get("nodes") or []):
            if not node:
                continue
            pid = node.get("legacyResourceId", "")
            if not pid:
                continue
            current = 0
            post_cutoff_delta = 0
            for variant in node.get("variants", {}).get("nodes", []):
                current += (variant.get("inventoryQuantity") or 0)
                if at_date:
                    inv_item = variant.get("inventoryItem") or {}
                    for adj in (inv_item.get("inventoryAdjustments") or {}).get("nodes", []):
                        if adj.get("name") != "available":
                            continue
                        adj_date = adj.get("adjustedAt", "")[:10]
                        if adj_date > at_date.isoformat():
                            post_cutoff_delta += (adj.get("delta") or 0)
            at_date_inv = max(0, current - post_cutoff_delta) if at_date else None
            result[pid] = {"current": current, "at_date": at_date_inv}
    print(f"  ✓ Inventory fetched for {len(result)} products.")
    return result


# ── SHEETS ────────────────────────────────────────────────────────────────────

def connect_sheet():
    sa_json = os.environ.get("SERVICE_ACCOUNT_JSON")
    if sa_json:
        import io
        info = json.loads(sa_json)
        creds = Credentials.from_service_account_info(info, scopes=SCOPES)
    else:
        creds = Credentials.from_service_account_file(SERVICE_ACCOUNT, scopes=SCOPES)
    gc = gspread.authorize(creds)
    return gc.open_by_key(SHEET_ID)


def get_ws(sh, name):
    try:    return sh.worksheet(name)
    except gspread.WorksheetNotFound:
        return sh.add_worksheet(title=name, rows=3000, cols=25)


def write_ws(ws, header, rows):
    ws.clear()
    ws.update(range_name="A1", values=[header] + rows, value_input_option="RAW")
    ws.format("1:1", {
        "textFormat":      {"bold": True, "foregroundColor": {"red":1,"green":1,"blue":1}},
        "backgroundColor": {"red": 0.13, "green": 0.13, "blue": 0.13},
    })
    ws.freeze(rows=1)
    print(f"  ✓ '{ws.title}' written — {len(rows)} products.")


def apply_pct_formatting(ws, num_rows):
    """Apply green/red conditional formatting to uplift % columns. Clears old rules first."""
    sheet_id = ws.id
    sp = ws.spreadsheet

    # Get existing conditional format rule count for this sheet
    meta = sp.client.request(
        'get',
        f'https://sheets.googleapis.com/v4/spreadsheets/{sp.id}',
        params={'fields': 'sheets(properties/sheetId,conditionalFormats)'}
    ).json()
    existing_count = 0
    for s in meta.get('sheets', []):
        if s['properties']['sheetId'] == sheet_id:
            existing_count = len(s.get('conditionalFormats', []))
            break

    reqs = []
    # Delete old rules in reverse index order so indices stay valid
    for i in range(existing_count - 1, -1, -1):
        reqs.append({"deleteConditionalFormatRule": {"sheetId": sheet_id, "index": i}})

    # 0-indexed columns: 7D Units%=8, 7D Rev%=9, Rev%/7D=10,
    #                    15D Units%=13, 15D Rev%=14, Rev%/15D=15,
    #                    1M Units%=18, 1M Rev%=19, 1Q Units%=22, 1Q Rev%=23
    PCT_COLS = [8, 9, 10, 13, 14, 15, 18, 19, 22, 23]
    GREEN = {"red": 0.714, "green": 0.902, "blue": 0.773}  # light green
    RED   = {"red": 0.957, "green": 0.800, "blue": 0.800}  # light red

    for col_idx in PCT_COLS:
        col_letter = chr(ord('A') + col_idx)
        for prefix, color in [("+", GREEN), ("-", RED)]:
            reqs.append({
                "addConditionalFormatRule": {
                    "rule": {
                        "ranges": [{
                            "sheetId": sheet_id,
                            "startRowIndex": 1,
                            "endRowIndex": num_rows + 1,
                            "startColumnIndex": col_idx,
                            "endColumnIndex": col_idx + 1,
                        }],
                        "booleanRule": {
                            "condition": {
                                "type": "CUSTOM_FORMULA",
                                "values": [{"userEnteredValue": f'=LEFT({col_letter}2,1)="{prefix}"'}]
                            },
                            "format": {"backgroundColor": color}
                        }
                    },
                    "index": 0
                }
            })

    sp.batch_update({"requests": reqs})
    print(f"  ✓ Conditional formatting applied to {len(PCT_COLS)} % columns.")


# ── PHASE 1 — OUTLIERS DASHBOARD ─────────────────────────────────────────────

def phase1(sh, today):
    yesterday = today - timedelta(days=1)

    # Rolling windows (today excluded from all comparisons)
    # Current windows: [today - N, yesterday]
    # Prior windows:   [today - 2N, today - N - 1]
    c7_start  = today - timedelta(days=7)
    c7_end    = yesterday
    p7_start  = today - timedelta(days=14)
    p7_end    = today - timedelta(days=8)

    c15_start = today - timedelta(days=15)
    c15_end   = yesterday
    p15_start = today - timedelta(days=30)
    p15_end   = today - timedelta(days=16)

    cm_start  = today - timedelta(days=30)
    cm_end    = yesterday
    pm_start  = today - timedelta(days=60)
    pm_end    = today - timedelta(days=31)

    cq_start  = today - timedelta(days=91)
    cq_end    = yesterday
    pq_start  = today - timedelta(days=182)
    pq_end    = today - timedelta(days=92)

    # Fetch must cover the furthest lookback (182 days) plus today for "Units Sold Today"
    fetch_start = pq_start

    print(f"\n[Phase 1] {fetch_start} → {today}  (Outliers Dashboard)")
    url   = run_bulk(fetch_start, today, "P1")
    print(f"  Downloading …")
    lines = download_jsonl(url)
    print(f"  {len(lines)} records downloaded.")
    products = aggregate(lines)

    header = [
        "Product", "SKU", "Flag",
        "DRR - Units", "DRR - Revenue", "Rev%/day",
        "Units 7D", "Rev 7D (INR)", "7D Units %", "7D Rev %", "Rev % / 7D",
        "Units 15D", "Rev 15D (INR)", "15D Units %", "15D Rev %", "Rev % / 15D",
        "Units 1M", "Rev 1M (INR)", "1M Units %", "1M Rev %",
        "Units 1Q", "Rev 1Q (INR)", "1Q Units %", "1Q Rev %",
        "Stock",
    ]

    # First pass — collect window data for products sold today
    pw = {}
    for pid, p in products.items():
        bd = p["by_date"]
        tu, _ = bd.get(today.isoformat(), [0, 0.0])
        if tu == 0:
            continue
        c7u,  c7r  = span_totals(bd, c7_start,  c7_end)
        c15u, c15r = span_totals(bd, c15_start, c15_end)
        cmu,  cmr  = span_totals(bd, cm_start,  cm_end)
        cqu,  cqr  = span_totals(bd, cq_start,  cq_end)
        p7u,  p7r  = span_totals(bd, p7_start,  p7_end)
        p15u, p15r = span_totals(bd, p15_start, p15_end)
        pmu,  pmr  = span_totals(bd, pm_start,  pm_end)
        pqu,  pqr  = span_totals(bd, pq_start,  pq_end)
        pw[pid] = dict(p=p, c7u=c7u, c7r=c7r, c15u=c15u, c15r=c15r,
                       cmu=cmu, cmr=cmr, cqu=cqu, cqr=cqr,
                       p7u=p7u, p7r=p7r, p15u=p15u, p15r=p15r,
                       pmu=pmu, pmr=pmr, pqu=pqu, pqr=pqr)

    # Store-wide totals for revenue share columns
    total_c7r  = sum(v["c7r"]  for v in pw.values()) or 1
    total_c15r = sum(v["c15r"] for v in pw.values()) or 1

    print("  Fetching inventory + adjustment history …")
    prior_7d_end = today - timedelta(days=8)
    inventory = get_inventory(pw.keys(), at_date=prior_7d_end)

    rows = []
    for pid, w in pw.items():
        p = w["p"]
        c7u, c7r   = w["c7u"], w["c7r"]
        c15u, c15r = w["c15u"], w["c15r"]
        cmu,  cmr  = w["cmu"],  w["cmr"]
        cqu,  cqr  = w["cqu"],  w["cqr"]
        p7u, p7r   = w["p7u"],  w["p7r"]
        p15u, p15r = w["p15u"], w["p15r"]
        pmu,  pmr  = w["pmu"],  w["pmr"]
        pqu,  pqr  = w["pqu"],  w["pqr"]

        s7  = fmt(uplift(c7u,  p7u))
        s15 = fmt(uplift(c15u, p15u))
        sm  = fmt(uplift(cmu,  pmu))
        sq  = fmt(uplift(cqu,  pqu))

        drr_u       = round(c7u / 7, 1)
        drr_r       = int(round(c7r / 7))
        rev_pct_7d  = f"{c7r  / total_c7r  * 100:.2f}%"
        rev_pct_15d = f"{c15r / total_c15r * 100:.2f}%"

        inv_data   = inventory.get(pid, {})
        stock      = inv_data.get("current", 0)
        stock_str  = str(stock) if inv_data else "–"

        # oos_prior: inventory was 0 at end of prior 7D window (confirmed OOS, not just slow mover)
        inv_at_prior = inv_data.get("at_date")
        oos_prior = (p7u == 0 and c7u > 0 and inv_at_prior is not None and inv_at_prior == 0)

        flag = consensus_flag(
            parse_pct(s7), parse_pct(s15), parse_pct(sm), parse_pct(sq),
            oos_prior=oos_prior,
        )

        rows.append([
            p["title"], p["sku"], flag,
            drr_u, drr_r, rev_pct_7d,
            fmt_units(c7u),  fmt_rev(c7r),  s7,  fmt(uplift(c7r,  p7r)),  rev_pct_7d,
            fmt_units(c15u), fmt_rev(c15r), s15, fmt(uplift(c15r, p15r)), rev_pct_15d,
            fmt_units(cmu),  fmt_rev(cmr),  sm,  fmt(uplift(cmr,  pmr)),
            fmt_units(cqu),  fmt_rev(cqr),  sq,  fmt(uplift(cqr,  pqr)),
            stock_str,
        ])

    def sort_key(r):
        v = r[8]  # 7D Units % (index shifts due to new DRR columns)
        if v in ("–", "NA"): return -9999
        try: return float(v.replace("%","").replace("+",""))
        except: return 0

    rows.sort(key=sort_key, reverse=True)
    ws = get_ws(sh, "Outliers Dashboard")
    write_ws(ws, header, rows)
    apply_pct_formatting(ws, len(rows))


# ── PHASE 2 — YOY COMPARISON ─────────────────────────────────────────────────

def phase2(sh, today):
    mo  = today.replace(day=1)
    qm  = ((today.month - 1) // 3) * 3 + 1
    qtr = today.replace(month=qm, day=1)

    ly_mo_start  = mo.replace(year=today.year - 1)
    ly_mo_end    = ly_mo_start.replace(day=today.day)
    ly_qtr_start = qtr.replace(year=today.year - 1)
    ly_qtr_end   = ly_qtr_start + timedelta(days=(today - qtr).days)

    print(f"\n[Phase 2] {ly_qtr_start} → {ly_qtr_end}  (YoY — same period last year)")
    url_ly   = run_bulk(ly_qtr_start, ly_qtr_end, "P2-LY")
    print("  Downloading LY …")
    lines_ly = download_jsonl(url_ly)
    prod_ly  = aggregate(lines_ly)

    print(f"\n[Phase 2] {qtr} → {today}  (YoY — current period)")
    url_now   = run_bulk(qtr, today, "P2-Now")
    print("  Downloading current …")
    lines_now = download_jsonl(url_now)
    prod_now  = aggregate(lines_now)

    all_pids = set(prod_ly) | set(prod_now)

    print("  Fetching inventory levels …")
    inventory = get_inventory(all_pids)

    qn = (qm - 1) // 3 + 1
    header = [
        "Product", "SKU", "Flag",
        f"Units - {mo.strftime('%b %Y')}", f"Revenue - {mo.strftime('%b %Y')} (INR)",
        f"Units - {ly_mo_start.strftime('%b %Y')} (LY)", f"Revenue - {ly_mo_start.strftime('%b %Y')} (LY) (INR)",
        "Month YoY Uplift (Units %)", "Month YoY Uplift (Rev %)",
        f"Units - Q{qn} {today.year}", f"Revenue - Q{qn} {today.year} (INR)",
        f"Units - Q{qn} {today.year-1} (LY)", f"Revenue - Q{qn} {today.year-1} (LY) (INR)",
        "Quarter YoY Uplift (Units %)", "Quarter YoY Uplift (Rev %)",
        "Stock",
    ]
    rows = []
    for pid in all_pids:
        now_bd = (prod_now.get(pid) or {}).get("by_date", {})
        ly_bd  = (prod_ly.get(pid)  or {}).get("by_date", {})
        title  = ((prod_now.get(pid) or prod_ly.get(pid)) or {}).get("title", pid)
        sku    = ((prod_now.get(pid) or prod_ly.get(pid)) or {}).get("sku", "")

        tmu, tmr = span_totals(now_bd, mo,           today)
        lmu, lmr = span_totals(ly_bd,  ly_mo_start,  ly_mo_end)
        tqu, tqr = span_totals(now_bd, qtr,          today)
        lqu, lqr = span_totals(ly_bd,  ly_qtr_start, ly_qtr_end)

        if tmu + lmu + tqu + lqu == 0:
            continue

        sm = fmt(uplift(tmu, lmu))
        sq = fmt(uplift(tqu, lqu))
        vm, vq = parse_pct(sm), parse_pct(sq)
        if vm is not None and vq is not None and vm > 100 and vq > 0:
            flag = "🔥"
        elif vm is not None and vm > 50 and (vq is None or vq <= 0):
            flag = "⚡"
        elif vm is not None and vq is not None and vm > 0 and vq > 0:
            flag = "📈"
        elif vm is not None and vq is not None and vm < 0 and vq < 0:
            flag = "📉"
        else:
            flag = ""

        inv_data  = inventory.get(pid, {})
        stock     = inv_data.get("current", 0)
        stock_str = str(stock) if inv_data else "–"

        rows.append([
            title, sku, flag,
            fmt_units(tmu), fmt_rev(tmr),
            fmt_units(lmu), fmt_rev(lmr), sm, fmt(uplift(tmr,lmr)),
            fmt_units(tqu), fmt_rev(tqr),
            fmt_units(lqu), fmt_rev(lqr), sq, fmt(uplift(tqr,lqr)),
            stock_str,
        ])

    rows.sort(key=lambda r: r[3], reverse=True)
    write_ws(get_ws(sh, "YoY Comparison"), header, rows)


# ── MAIN ──────────────────────────────────────────────────────────────────────

def main():
    global HEADERS
    today = date.today()
    print(f"Swiss Beauty Sales Outliers  |  {today}  (Bulk Operations mode)")
    print("  Fetching fresh Shopify token ...")
    token = get_shopify_token()
    HEADERS = {"X-Shopify-Access-Token": token, "Content-Type": "application/json"}
    sh = connect_sheet()
    print("  ✓ Sheet connected.")
    phase1(sh, today)
    phase2(sh, today)
    print(f"\nAll done! → https://docs.google.com/spreadsheets/d/{SHEET_ID}")

if __name__ == "__main__":
    main()
