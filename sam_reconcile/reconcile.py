#!/usr/bin/env python3
"""
SAM (Samkrg Pistons) statement reconciliation for Piston Agency.

Reads (never modifies) the files in the input folder:
  * SAM outstanding statements (.xlsx)  "RM OUTSTANDING BILLS AS ON DATE dd.mm.yyyy"
  * payments.csv                          Date, UTR, Amount, Bill numbers
  * SAM pending-orders sheet (.xlsx)      cust_name, GDA_no, Gda_date, De_model, Gr_Code, sizes..., Total
  * SAM dispatch register (.pdf)          "R.M Despatch Register"

Writes one Excel report  reports/SAM_Reconciliation_<today>.xlsx  and a WhatsApp text file.

Usage:  python reconcile.py [--input FOLDER] [--output FOLDER] [--pay AMOUNT] [--today dd.mm.yyyy]
Needs only: Python 3.8+, openpyxl, pdfplumber. No internet.
"""

# =============================================================================
#  SETTINGS - change these if SAM's rules change
# =============================================================================
BUSINESS_NAME = "Piston Agency"
CASH_DISCOUNT_DAYS = 21      # 2% cash discount if paid within this many days of invoice date
LONG_DUE_DAYS = 60           # second deadline
WARN_DAYS_BEFORE = 5         # "approaching" = deadline is this many days away or less
PAYMENT_GRACE_DAYS = 3       # days SAM gets to post a payment before we call it "not adjusted"
AMOUNT_TOLERANCE = 1.00      # Rs difference ignored when comparing amounts (rounding)
DISTRIBUTOR_FILTER = ""      # e.g. "PISTON AGENCY" if a statement has several distributors; "" = all
FILL_GAPS = False            # payment plan: False = strictly oldest first, stop at first bill that
                             # does not fit.  True = skip a bill that does not fit and try newer ones.

# Pending orders: category is decided by looking for these words in Gr_Code + De_model.
# First matching rule wins. Words of 3 letters or less must match as a whole word.
CATEGORY_RULES = [
    ("Cylinder & block kits", ["CYL", "CYLINDER", "BLOCK", "CK", "BK", "CBK"]),
    ("Valves",                ["VALVE", "VLV", "VL"]),
    ("Pistons",               ["PISTON", "PST", "PK"]),
]
OTHER_CATEGORY = "Other"
ORDER_AGE_BUCKETS = [(0, 7, "0-7 days"), (8, 15, "8-15 days"), (16, 30, "16-30 days"),
                     (31, 60, "31-60 days"), (61, 10 ** 6, "Over 60 days")]
# =============================================================================

import argparse
import csv
import datetime as dt
import glob
import hashlib
import os
import re
import sys
from collections import OrderedDict, defaultdict

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("openpyxl is not installed. Run once:  pip install openpyxl pdfplumber")
    sys.exit(1)
try:
    import pdfplumber
except ImportError:
    pdfplumber = None

WARNINGS = []


def warn(msg):
    WARNINGS.append(msg)
    print("  ! " + msg)


# ----------------------------------------------------------------------------- helpers
DATE_FORMATS = ["%d.%m.%Y", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%y", "%d-%m-%y", "%d/%m/%y",
                "%d-%b-%Y", "%d-%b-%y", "%d %b %Y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S",
                "%d.%m.%Y %H:%M:%S", "%d/%m/%Y %H:%M:%S"]


def parse_date(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 20000 < v < 80000:          # Excel serial date
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    s = str(v).strip()
    for f in DATE_FORMATS:
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def parse_amount(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().upper().replace("RS.", "").replace("RS", "").replace("₹", "")
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    if s.endswith("CR"):
        neg, s = True, s[:-2]
    elif s.endswith("DR"):
        s = s[:-2]
    s = s.replace(",", "").replace(" ", "")
    if s.startswith("-"):
        neg, s = True, s[1:]
    try:
        x = float(s)
    except ValueError:
        return None
    return -x if neg else x


def norm_inv(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", "", str(v)).upper()


def inv_suffix(inv):
    """'2026-27/605601' -> '605601' (the running number)."""
    m = re.search(r"(\d+)\s*$", inv)
    return m.group(1).lstrip("0") if m else inv


def norm_header(v):
    return re.sub(r"[^A-Z0-9]", "", str(v).upper()) if v is not None else ""


def inr(x, decimals=2):
    """Indian digit grouping: 1234567.5 -> '12,34,567.50'."""
    if x is None:
        return ""
    neg = x < 0
    whole, _, frac = ("%.*f" % (decimals, abs(x))).partition(".")
    if len(whole) > 3:
        head, groups = whole[:-3], []
        while head:
            groups.insert(0, head[-2:])
            head = head[:-2]
        whole = ",".join(groups) + "," + whole[-3:]
    return ("-" if neg else "") + whole + ("." + frac if frac else "")


def dstr(d):
    return d.strftime("%d.%m.%Y") if d else ""


def scheme_period(d):
    """SAM scheme periods: Apr-Jul, Aug-Nov, Dec-Mar inside the Apr-Mar financial year."""
    fy = d.year if d.month >= 4 else d.year - 1
    fy_label = "%d-%02d" % (fy, (fy + 1) % 100)
    if 4 <= d.month <= 7:
        return (fy, 1), "FY %s  Apr-Jul" % fy_label
    if 8 <= d.month <= 11:
        return (fy, 2), "FY %s  Aug-Nov" % fy_label
    return (fy, 3), "FY %s  Dec-Mar" % fy_label


def file_hash(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def find_header(rows, aliases, required, search_rows=40):
    """Find the header row. aliases: field -> list of normalised header names."""
    for i, row in enumerate(rows[:search_rows]):
        cols = {}
        for j, c in enumerate(row):
            h = norm_header(c)
            if not h:
                continue
            for field, names in aliases.items():
                if field not in cols and h in names:
                    cols[field] = j
        if all(r in cols for r in required):
            return i, cols
    return None, None


# ----------------------------------------------------------------------------- readers
STATEMENT_ALIASES = {
    "distributor": ["DISTRIBUTOR", "DISTRIBUTORNAME", "PARTY", "PARTYNAME", "CUSTOMER", "CUSTNAME"],
    "inv_no": ["INVNO", "INVOICENO", "INVNUMBER", "INVOICENUMBER", "BILLNO", "INV"],
    "inv_date": ["INVDATE", "INVOICEDATE", "BILLDATE", "DATE"],
    "od_days": ["ODDAYS", "OD", "OVERDUEDAYS", "DAYS", "ODDAY"],
    "amount": ["AMOUNT", "AMT", "BALANCE", "OUTSTANDING", "PENDINGAMOUNT", "BALAMOUNT"],
    "remarks": ["REMARKS", "REMARK", "NARRATION"],
}
ORDER_ALIASES = {
    "cust_name": ["CUSTNAME", "CUSTOMERNAME", "CUSTOMER"],
    "gda_no": ["GDANO", "GDA"],
    "gda_date": ["GDADATE"],
    "de_model": ["DEMODEL", "MODEL"],
    "gr_code": ["GRCODE", "GROUPCODE"],
    "total": ["TOTAL", "TOTALQTY"],
}
ASON_RE = re.compile(r"OUTSTANDING.*?AS\s*ON(?:\s*DATE)?\s*[:\-]?\s*(\d{1,2}[./-]\d{1,2}[./-]\d{2,4})", re.I)


def sheet_rows(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
    wb.close()
    return out


def read_statement(path, title, rows):
    as_on = None
    for row in rows[:30]:
        m = ASON_RE.search(" ".join(str(c) for c in row if c is not None))
        if m:
            as_on = parse_date(m.group(1))
            break
    hi, cols = find_header(rows, STATEMENT_ALIASES, ["inv_no", "amount"])
    if hi is None:
        return None
    if as_on is None:
        m = re.search(r"(\d{1,2}[._-]\d{1,2}[._-]\d{4})", os.path.basename(path))
        as_on = parse_date(m.group(1).replace("_", ".")) if m else None
        if as_on is None:
            as_on = dt.date.fromtimestamp(os.path.getmtime(path))
            warn("%s: 'AS ON DATE' not found - using the file's saved date %s" % (os.path.basename(path), dstr(as_on)))
    bills, credits, seen = OrderedDict(), [], set()
    for r in rows[hi + 1:]:
        get = lambda f: r[cols[f]] if f in cols and cols[f] < len(r) else None
        inv = norm_inv(get("inv_no"))
        amt = parse_amount(get("amount"))
        if not inv or amt is None or "TOTAL" in inv:
            continue
        dist = str(get("distributor") or "").strip()
        if DISTRIBUTOR_FILTER and DISTRIBUTOR_FILTER.upper() not in dist.upper():
            continue
        rec = {"inv": inv, "date": parse_date(get("inv_date")), "od_days": get("od_days"),
               "amount": round(amt, 2), "remarks": str(get("remarks") or "").strip(), "distributor": dist}
        remark_u = rec["remarks"].upper()
        if amt < 0 or inv.startswith("CN") or "CREDIT" in remark_u:
            credits.append(rec)
            continue
        if inv in seen:
            warn("%s: bill %s appears twice - amounts added together" % (os.path.basename(path), inv))
            bills[inv]["amount"] = round(bills[inv]["amount"] + amt, 2)
            continue
        seen.add(inv)
        bills[inv] = rec
    return {"path": path, "file": os.path.basename(path), "sheet": title, "as_on": as_on,
            "bills": bills, "credits": credits}


def read_pending_orders(path, title, rows):
    hi, cols = find_header(rows, ORDER_ALIASES, ["gda_no", "de_model"])
    if hi is None:
        return None
    header = rows[hi]
    known = set(cols.values())
    size_cols = [j for j, h in enumerate(header) if j not in known and h not in (None, "")]
    orders = []
    for r in rows[hi + 1:]:
        get = lambda f: r[cols[f]] if f in cols and cols[f] < len(r) else None
        gda = norm_inv(get("gda_no"))
        model = str(get("de_model") or "").strip()
        if not gda or "TOTAL" in gda or not model:
            continue
        sizes = OrderedDict()
        for j in size_cols:
            q = parse_amount(r[j]) if j < len(r) else None
            if q:
                sizes[str(header[j]).strip()] = q
        total = parse_amount(get("total"))
        if total is None:
            total = sum(sizes.values())
        orders.append({"cust": str(get("cust_name") or "").strip(), "gda": gda,
                       "date": parse_date(get("gda_date")), "model": model,
                       "gr_code": str(get("gr_code") or "").strip(), "sizes": sizes, "qty": total})
    size_names = [str(header[j]).strip() for j in size_cols]
    return {"path": path, "file": os.path.basename(path), "orders": orders, "size_names": size_names}


INV_RE = re.compile(r"(?<![\d/])(\d{4}-\d{2}/\d{3,})")
DATE_RE = re.compile(r"(?<![\d/.])(\d{1,2}[./-]\d{1,2}[./-]\d{2,4}|\d{1,2}-[A-Za-z]{3}-\d{2,4})(?![\d/.])")
AMT_RE = re.compile(r"(?<![\d/.,])(\d{1,3}(?:,\d{2,3})+(?:\.\d{1,2})?|\d+\.\d{1,2})(?![\d/.,])")
TOKEN_INT_RE = re.compile(r"^\d{1,6}$")
SKIP_LINE_RE = re.compile(r"DESPATCH\s+REGISTER|DISPATCH\s+REGISTER|^PAGE\b|PAGE\s+\d+\s+OF|INVOICE\s+NO.*DATE|ITEM\s+CODE|DESCRIPTION.*QTY", re.I)


def read_dispatch_pdf(path):
    if pdfplumber is None:
        warn("pdfplumber is not installed - dispatch register skipped (pip install pdfplumber)")
        return None
    lines = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            lines.extend((page.extract_text() or "").splitlines())
    text_all = "\n".join(lines).upper()
    if "DESPATCH" not in text_all and "DISPATCH" not in text_all:
        return None
    invoices, cur = OrderedDict(), None
    for raw in lines:
        line = raw.strip()
        if not line:
            continue
        m = INV_RE.search(line)
        if m:
            inv = norm_inv(m.group(1))
            rest = line[:m.start()] + " " + line[m.end():]
            dm = DATE_RE.search(rest)
            date = parse_date(dm.group(1)) if dm else None
            if dm:
                rest = rest[:dm.start()] + " " + rest[dm.end():]
            amts = [(parse_amount(a.group(1)), a) for a in AMT_RE.finditer(rest)]
            value = max((a for a, _ in amts), default=None)
            for _, a in amts:
                rest = rest.replace(a.group(1), " ", 1)
            transport = re.sub(r"\s+", " ", re.sub(r"(?i)\b(INV(OICE)?\s*(NO|VALUE|VAL|DT|DATE)?|VALUE|DATE)\b\s*[:.]?", " ", rest)).strip(" :-")
            cur = invoices.get(inv) or {"inv": inv, "date": date, "value": value, "transport": transport, "items": []}
            invoices[inv] = cur
            continue
        if cur is None or SKIP_LINE_RE.search(line):
            continue
        upper = line.upper()
        if "TOTAL" in upper or "VALUE" in upper:
            if cur["value"] is None:
                amts = [parse_amount(a.group(1)) for a in AMT_RE.finditer(line)]
                if amts:
                    cur["value"] = max(amts)
            continue
        tokens = line.split()
        dec_idx = [i for i, t in enumerate(tokens) if AMT_RE.fullmatch(t)]
        int_idx = [i for i, t in enumerate(tokens) if TOKEN_INT_RE.match(t) and i > 0]
        # item line layout is "... description  qty  rate  value": qty = last whole number followed by a rate
        followed = [i for i in int_idx if i + 1 in dec_idx]
        qi = followed[-1] if followed else (int_idx[-1] if int_idx and not dec_idx else None)
        if qi is None:
            continue
        qty = int(tokens[qi])
        desc = " ".join(tokens[:qi])
        item_value = parse_amount(tokens[dec_idx[-1]]) if dec_idx else None
        cur["items"].append({"desc": desc, "qty": qty, "value": item_value, "line": line})
    dates = [i["date"] for i in invoices.values() if i["date"]]
    return {"path": path, "file": os.path.basename(path), "invoices": invoices,
            "from": min(dates) if dates else None, "to": max(dates) if dates else None}


def read_payments(path):
    raw = None
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            with open(path, encoding=enc, newline="") as f:
                raw = list(csv.reader(f))
            break
        except UnicodeDecodeError:
            continue
    if not raw:
        return []
    hdr = [norm_header(h) for h in raw[0]]

    def col(*names):
        for n in names:
            for i, h in enumerate(hdr):
                if h == n or h.startswith(n):
                    return i
        return None
    c_date, c_utr = col("DATE", "PAYMENTDATE"), col("UTR", "REF", "UTRNO")
    c_amt, c_bills = col("AMOUNT", "AMT"), col("BILLNUMBERS", "BILLNO", "BILLS", "BILL", "INVOICES", "INVNO")
    if None in (c_date, c_amt, c_bills):
        warn("payments.csv: need columns Date, Amount, Bill numbers - found %s" % raw[0])
        return []
    pays = []
    for n, r in enumerate(raw[1:], start=2):
        if not any(x.strip() for x in r):
            continue
        g = lambda i: r[i].strip() if i is not None and i < len(r) else ""
        d, a = parse_date(g(c_date)), parse_amount(g(c_amt))
        bills = [norm_inv(b) for b in re.split(r"[,;\s]+", g(c_bills)) if b.strip()]
        if d is None or a is None:
            warn("payments.csv line %d: could not read date/amount - skipped (%s)" % (n, ",".join(r)))
            continue
        pays.append({"line": n, "date": d, "utr": g(c_utr), "amount": a, "bills_raw": bills})
    return pays


# ----------------------------------------------------------------------------- analysis
def resolve_bills(payments, universe):
    by_suffix = defaultdict(set)
    for inv in universe:
        by_suffix[inv_suffix(inv)].add(inv)
    for p in payments:
        p["bills"], p["unresolved"] = [], []
        for b in p["bills_raw"]:
            if b in universe:
                p["bills"].append(b)
            else:
                cands = by_suffix.get(inv_suffix(b), set())
                if len(cands) == 1:
                    p["bills"].append(next(iter(cands)))
                else:
                    p["bills"].append(b)
                    p["unresolved"].append(b)


def analyse(cur, prev, payments, dispatch, orders, today, budget):
    R = {}
    cur_bills = cur["bills"]
    prev_bills = prev["bills"] if prev else {}
    disp = dispatch["invoices"] if dispatch else {}

    universe = set(cur_bills) | set(prev_bills) | set(disp)
    resolve_bills(payments, universe)
    paid = {}                                      # bill -> latest payment that names it
    for p in sorted(payments, key=lambda p: p["date"]):
        for b in p["bills"]:
            paid[b] = p

    def bill_amount(b):
        for src in (prev_bills, cur_bills):
            if b in src:
                return src[b]["amount"]
        if b in disp and disp[b]["value"]:
            return disp[b]["value"]
        return None

    def bill_date(b):
        for src in (cur_bills, prev_bills):
            if b in src and src[b]["date"]:
                return src[b]["date"]
        if b in disp:
            return disp[b]["date"]
        return None

    # 1. paid but still outstanding
    r1 = []
    for b, rec in cur_bills.items():
        if b in paid:
            p = paid[b]
            late = (cur["as_on"] - p["date"]).days
            if late >= PAYMENT_GRACE_DAYS:
                status, lvl = "NOT ADJUSTED - paid %d days before statement date, ask SAM to adjust" % late, "bad"
            elif late >= 0:
                status, lvl = "Paid only %d day(s) before statement - check next statement" % late, "warn"
            else:
                status, lvl = "Paid after statement date - will show on next statement", "info"
            r1.append(([b, rec["date"], rec["amount"], p["date"], p["utr"], p["amount"], status], lvl))
    R["paid_not_adjusted"] = r1

    # 2. disappeared but not paid  /  amount changed
    r2, cleared_ok, r2b = [], [], []
    if prev:
        for b, rec in prev_bills.items():
            if b not in cur_bills:
                if b in paid:
                    cleared_ok.append(b)
                else:
                    r2.append(([b, rec["date"], rec["amount"],
                                "Removed from statement but you did NOT pay it - SAM probably adjusted "
                                "your money against this bill"], "bad"))
            else:
                diff = round(cur_bills[b]["amount"] - rec["amount"], 2)
                if abs(diff) > AMOUNT_TOLERANCE:
                    why = ("Reduced by Rs %s - part payment/credit adjusted. You did not pay this bill"
                           % inr(-diff)) if diff < 0 and b not in paid else \
                          ("Reduced by Rs %s - part adjusted against your payment" % inr(-diff)) if diff < 0 else \
                          ("INCREASED by Rs %s - ask SAM why" % inr(diff))
                    r2b.append(([b, rec["date"], rec["amount"], cur_bills[b]["amount"], diff, why],
                                "warn" if diff < 0 and b in paid else "bad"))
    R["wrong_adjust"], R["amount_changed"], R["cleared_ok"] = r2, r2b, cleared_ok
    # where did the money go? -> my paid bills still open
    R["money_should_have_gone"] = [row for row, lvl in r1 if lvl == "bad"]

    # 3. new bills vs dispatch register
    r3, new_ok = [], 0
    new_bills = [b for b in cur_bills if b not in prev_bills]
    for b in new_bills:
        rec = cur_bills[b]
        if not dispatch:
            r3.append(([b, rec["date"], rec["amount"], None, None, "No dispatch register loaded"], "warn"))
            continue
        if b not in disp:
            outside = rec["date"] and dispatch["from"] and not (dispatch["from"] <= rec["date"] <= dispatch["to"])
            if outside:
                r3.append(([b, rec["date"], rec["amount"], None, None,
                            "Not in dispatch register (bill date is outside the register's %s - %s)"
                            % (dstr(dispatch["from"]), dstr(dispatch["to"]))], "warn"))
            else:
                r3.append(([b, rec["date"], rec["amount"], None, None,
                            "NOT IN DISPATCH REGISTER - goods may not have been sent. Ask SAM"], "bad"))
            continue
        dv = disp[b]["value"]
        if dv is None:
            r3.append(([b, rec["date"], rec["amount"], None, None, "In register but value could not be read"], "warn"))
        elif abs(dv - rec["amount"]) > AMOUNT_TOLERANCE:
            r3.append(([b, rec["date"], rec["amount"], dv, round(rec["amount"] - dv, 2),
                        "AMOUNT DIFFERS from dispatch register"], "bad"))
        else:
            new_ok += 1
            r3.append(([b, rec["date"], rec["amount"], dv, 0.0, "OK - matches dispatch register"], "ok"))
    R["new_bills"], R["new_ok"], R["new_count"] = r3, new_ok, len(new_bills)
    # dispatched but never on a statement and not paid
    R["dispatch_missing"] = [([b, d["date"], d["value"], d["transport"]], "info") for b, d in disp.items()
                             if b not in cur_bills and b not in prev_bills and b not in paid]

    # payments.csv checks
    pc = []
    for p in payments:
        for u in p["unresolved"]:
            pc.append(([dstr(p["date"]), p["utr"], p["amount"], u,
                        "Bill number not found on either statement or the dispatch register - check the number"], "warn"))
        amts = [bill_amount(b) for b in p["bills"]]
        if p["bills"] and None not in amts:
            tot = round(sum(amts), 2)
            diff = round(p["amount"] - tot, 2)
            if abs(diff) > AMOUNT_TOLERANCE:
                pct = -diff / tot * 100 if tot else 0
                note = ("Looks like 2%% cash discount taken (%.2f%%)" % pct) if 1.8 <= pct <= 2.2 else \
                       "Payment amount does not equal the bills' total"
                pc.append(([dstr(p["date"]), p["utr"], p["amount"], ", ".join(p["bills"]),
                            "%s: bills total Rs %s, difference Rs %s" % (note, inr(tot), inr(diff))],
                           "info" if 1.8 <= pct <= 2.2 else "warn"))
    R["payment_checks"] = pc

    # 4. periods and months
    periods = {}
    def pslot(d):
        key, label = scheme_period(d)
        return periods.setdefault(key, {"label": label, "count": 0, "total": 0.0, "paid_pending": 0.0,
                                         "paid_count": 0, "seen": False})
    for b in universe | set(paid):
        d = bill_date(b)
        if d:
            pslot(d)["seen"] = True
    months = OrderedDict()
    undated = []
    for b, rec in cur_bills.items():
        if not rec["date"]:
            undated.append(b)
            continue
        s = pslot(rec["date"])
        s["count"] += 1
        s["total"] += rec["amount"]
        if b in paid:
            s["paid_count"] += 1
            s["paid_pending"] += rec["amount"]
        mk = (rec["date"].year, rec["date"].month)
        m = months.setdefault(mk, {"count": 0, "total": 0.0})
        m["count"] += 1
        m["total"] += rec["amount"]
    today_key = scheme_period(today)[0]
    prow = []
    for key in sorted(periods):
        s = periods[key]
        running = " (period still running)" if key == today_key else ""
        if s["count"] == 0:
            status, lvl = "CLEARED on SAM statement - claim credit note" + running, "ok"
        elif s["paid_count"] == s["count"]:
            status, lvl = ("Cleared by you, but SAM still shows %d bill(s) - get them adjusted to release the credit note"
                           % s["count"]), "warn"
        else:
            status, lvl = "NOT CLEAR - %d bill(s), Rs %s still to pay%s" % (
                s["count"] - s["paid_count"], inr(s["total"] - s["paid_pending"]), running), ("warn" if running else "bad")
        prow.append(([s["label"], s["count"], round(s["total"], 2), round(s["paid_pending"], 2),
                      round(s["total"] - s["paid_pending"], 2), status], lvl))
    R["periods"] = prow
    R["months"] = [([dt.date(y, m, 1).strftime("%b %Y"), scheme_period(dt.date(y, m, 1))[1], v["count"],
                     round(v["total"], 2)], None) for (y, m), v in sorted(months.items())]
    R["undated"] = undated

    # 5. deadlines
    r5 = []
    counts = {"cd_soon": [0, 0.0], "cd_open": [0, 0.0], "d60_soon": [0, 0.0], "over60": [0, 0.0]}
    for b, rec in cur_bills.items():
        d = rec["date"]
        if not d:
            continue
        age = (today - d).days
        to21, to60 = CASH_DISCOUNT_DAYS - age, LONG_DUE_DAYS - age
        already = "Yes - " + dstr(paid[b]["date"]) if b in paid else ""
        if age <= CASH_DISCOUNT_DAYS:
            if to21 <= WARN_DAYS_BEFORE:
                st, lvl, k = "2%% CD: pay by %s (%d day(s) left) - saves Rs %s" % (
                    dstr(d + dt.timedelta(days=CASH_DISCOUNT_DAYS)), to21, inr(rec["amount"] * 0.02)), "bad", "cd_soon"
            else:
                st, lvl, k = "Within 2%% CD window (%d days left)" % to21, "ok", "cd_open"
        elif age <= LONG_DUE_DAYS:
            if to60 <= WARN_DAYS_BEFORE:
                st, lvl, k = "60-day limit on %s (%d day(s) left)" % (dstr(d + dt.timedelta(days=LONG_DUE_DAYS)), to60), "bad", "d60_soon"
            else:
                st, lvl, k = "CD missed; %d days to 60-day limit" % to60, None, None
        else:
            st, lvl, k = "OVER %d DAYS (%d days old)" % (LONG_DUE_DAYS, age), "bad", "over60"
        if already:
            lvl = "info"
        elif k:
            counts[k][0] += 1
            counts[k][1] += rec["amount"]
        r5.append(([b, d, rec["amount"], age, rec["od_days"], to21 if to21 >= 0 else None,
                    to60 if to60 >= 0 else None, already, st], lvl))
    r5.sort(key=lambda x: x[0][1])
    R["deadlines"], R["deadline_counts"] = r5, counts

    # 6. payment plan
    plan = {"budget": budget, "rows": [], "total": 0.0, "skipped": [], "next": None}
    candidates = sorted([rec for b, rec in cur_bills.items() if b not in paid and rec["date"]],
                        key=lambda r: (r["date"], r["inv"]))
    if budget is not None:
        left = budget
        for rec in candidates:
            if rec["amount"] <= left + 0.001:
                plan["rows"].append(rec)
                left -= rec["amount"]
            elif FILL_GAPS:
                plan["skipped"].append(rec)
            else:
                plan["next"] = rec
                break
        plan["total"] = round(sum(r["amount"] for r in plan["rows"]), 2)
        plan["left"] = round(budget - plan["total"], 2)
        lines = ["Payment Rs %s – please adjust bill-wise:" % inr(plan["total"])]
        lines += ["%s  Rs %s" % (r["inv"], inr(r["amount"])) for r in plan["rows"]]
        plan["whatsapp"] = "\n".join(lines) if plan["rows"] else ""
    R["plan"], R["unpaid_candidates"] = plan, candidates

    # 7. pending orders
    R["orders"] = analyse_orders(orders, dispatch, today) if orders else None
    return R


def categorise(text):
    t = text.upper()
    words = set(re.findall(r"[A-Z0-9]+", t))
    for cat, keys in CATEGORY_RULES:
        for k in keys:
            if (len(k) <= 3 and k in words) or (len(k) > 3 and k in t):
                return cat
    return OTHER_CATEGORY


def analyse_orders(orders, dispatch, today):
    # approximate rates from the dispatch register item lines (value / qty)
    items = []
    if dispatch:
        for inv in dispatch["invoices"].values():
            for it in inv["items"]:
                if it["qty"] and it["value"]:
                    items.append((it["desc"].upper(), categorise(it["desc"]), it["qty"], it["value"]))
    cat_rate = {}
    for cat in set(i[1] for i in items):
        q = sum(i[2] for i in items if i[1] == cat)
        v = sum(i[3] for i in items if i[1] == cat)
        cat_rate[cat] = v / q if q else None
    rows, by_cat, by_age = [], OrderedDict(), OrderedDict((b[2], [0, 0.0, 0]) for b in ORDER_AGE_BUCKETS)
    for c, _ in CATEGORY_RULES + [(OTHER_CATEGORY, None)]:
        by_cat[c] = [0, 0.0, 0, 0]                       # pieces, value, lines, lines without rate
    for o in orders:
        cat = categorise(o["gr_code"] + " " + o["model"])
        model = re.sub(r"\s+", " ", o["model"].upper()).strip()
        match = [i for i in items if model and model in i[0] and i[1] == cat]
        if match:
            rate, src = sum(i[3] for i in match) / sum(i[2] for i in match), "Model rate from dispatch register"
        elif cat_rate.get(cat):
            rate, src = cat_rate[cat], "Average %s rate from dispatch register" % cat.lower()
        else:
            rate, src = None, "No rate found - value not counted"
        value = round(o["qty"] * rate, 2) if rate else None
        age = (today - o["date"]).days if o["date"] else None
        bucket = next((b[2] for b in ORDER_AGE_BUCKETS if age is not None and b[0] <= age <= b[1]), "No date")
        by_age.setdefault(bucket, [0, 0.0, 0])
        by_age[bucket][0] += o["qty"]
        by_age[bucket][1] += value or 0
        by_age[bucket][2] += 1
        bc = by_cat[cat]
        bc[0] += o["qty"]
        bc[1] += value or 0
        bc[2] += 1
        bc[3] += 0 if rate else 1
        rows.append((o, cat, rate, value, age, bucket, src))
    return {"rows": rows, "by_cat": by_cat, "by_age": by_age,
            "pieces": sum(o["qty"] for o in orders), "value": sum(r[3] or 0 for r in rows),
            "no_rate": sum(1 for r in rows if r[2] is None)}


# ----------------------------------------------------------------------------- Excel output
NAVY = "1F3864"
FILL = {"bad": PatternFill("solid", fgColor="F8CBAD"), "warn": PatternFill("solid", fgColor="FFE699"),
        "ok": PatternFill("solid", fgColor="C6EFCE"), "info": PatternFill("solid", fgColor="DDEBF7")}
HDR_FILL, HDR_FONT = PatternFill("solid", fgColor=NAVY), Font(bold=True, color="FFFFFF")
TITLE_FONT, H2_FONT = Font(bold=True, size=15, color=NAVY), Font(bold=True, size=12, color=NAVY)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY_FMT = '[>=100000]##\\,##\\,##0.00;[<0]\\-#,##0.00;#,##0.00'   # Indian lakh grouping, minus kept
DATE_FMT = "DD.MM.YYYY"


def write_table(ws, r, headers, rows, money=(), dates=(), wrap_last=True, empty_msg="Nothing to report - all clear."):
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h)
        c.fill, c.font, c.border = HDR_FILL, HDR_FONT, BORDER
        c.alignment = Alignment(wrap_text=True, vertical="center")
    r += 1
    if not rows:
        c = ws.cell(r, 1, empty_msg)
        c.fill, c.font = FILL["ok"], Font(italic=True)
        return r + 2
    for vals, lvl in rows:
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = BORDER
            if j - 1 in money:
                c.number_format = MONEY_FMT
            if j - 1 in dates or isinstance(v, dt.date):
                c.number_format = DATE_FMT
            if lvl:
                c.fill = FILL[lvl]
            if wrap_last and j == len(vals):
                c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    return r + 1


def set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def heading(ws, r, text, sub=None):
    ws.cell(r, 1, text).font = H2_FONT
    if sub:
        ws.cell(r + 1, 1, sub).font = Font(italic=True, color="595959")
        return r + 2
    return r + 1


def build_workbook(R, cur, prev, payments, dispatch, orders_src, today, out_path):
    wb = openpyxl.Workbook()
    S = wb.active
    S.title = "Summary"
    set_widths(S, [44, 16, 10, 18, 70])

    # ---------- detail sheets
    ws = wb.create_sheet("1 Paid not adjusted")
    set_widths(ws, [18, 12, 15, 13, 24, 15, 70])
    r = heading(ws, 1, "1. Bills you PAID that are STILL on SAM's latest statement",
                "Statement as on %s. Grace allowed for SAM to post a payment: %d days." % (dstr(cur["as_on"]), PAYMENT_GRACE_DAYS))
    write_table(ws, r, ["Bill no", "Bill date", "Statement amt", "Paid on", "UTR", "Payment amt", "Status"],
                R["paid_not_adjusted"], money=(2, 5))
    ws.freeze_panes = ws.cell(r + 1, 1)

    ws = wb.create_sheet("2 Wrong adjustment")
    set_widths(ws, [18, 12, 15, 14, 24, 75])
    if prev:
        r = heading(ws, 1, "2. Bills that DISAPPEARED between %s and %s but you did NOT pay"
                    % (dstr(prev["as_on"]), dstr(cur["as_on"])),
                    "SAM has most likely adjusted your money against these instead of the bills you named.")
        r = write_table(ws, r, ["Bill no", "Bill date", "Amount", "", "", "What it means"],
                        [([v[0], v[1], v[2], None, None, v[3]], l) for v, l in R["wrong_adjust"]], money=(2,))
        if R["wrong_adjust"] and R["money_should_have_gone"]:
            r = heading(ws, r, "Your payments that should have cleared these bills instead (still open):")
            r = write_table(ws, r, ["Bill no", "Bill date", "Statement amt", "Paid on", "UTR", "Payment amt"],
                            [(v[:6], "warn") for v in R["money_should_have_gone"]], money=(2, 5), wrap_last=False)
        r = heading(ws, r, "2b. Bills still on the statement whose AMOUNT CHANGED")
        r = write_table(ws, r, ["Bill no", "Bill date", "Previous amt", "Latest amt", "Change", "What it means"],
                        R["amount_changed"], money=(2, 3, 4))
        heading(ws, r, "Bills correctly removed after your payment: %d  (%s)"
                % (len(R["cleared_ok"]), ", ".join(R["cleared_ok"]) or "-"))
    else:
        heading(ws, 1, "Only one statement found - put the previous statement in the input folder to run this check.")

    ws = wb.create_sheet("3 New bills check")
    set_widths(ws, [18, 12, 15, 15, 13, 70])
    sub = "New bills = on the %s statement but not on the %s statement." % (
        dstr(cur["as_on"]), dstr(prev["as_on"])) if prev else "No previous statement - every bill is treated as new."
    if dispatch:
        sub += "  Dispatch register covers %s to %s." % (dstr(dispatch["from"]), dstr(dispatch["to"]))
    r = heading(ws, 1, "3. NEW bills compared with SAM's dispatch register", sub)
    r = write_table(ws, r, ["Bill no", "Bill date", "Statement amt", "Dispatch value", "Difference", "Result"],
                    R["new_bills"], money=(2, 3, 4), empty_msg="No new bills on this statement.")
    r = heading(ws, r, "In dispatch register, not on any statement and not paid by you (normally just not billed yet):")
    write_table(ws, r, ["Bill no", "Date", "Dispatch value", "Transport / LR"], R["dispatch_missing"], money=(2,),
                empty_msg="None.")

    ws = wb.create_sheet("4 Periods & months")
    set_widths(ws, [24, 10, 16, 20, 18, 80])
    r = heading(ws, 1, "4. Outstanding by SAM scheme period (credit notes are released only when a period is fully clear)",
                "From the %s statement. 'Paid by you' = bills you paid that SAM has not yet removed." % dstr(cur["as_on"]))
    r = write_table(ws, r, ["Scheme period", "Bills", "Outstanding", "Paid by you (not adjusted)", "Still to pay", "Status"],
                    R["periods"], money=(2, 3, 4))
    r = heading(ws, r, "Outstanding by month")
    r = write_table(ws, r, ["Month", "Scheme period", "Bills", "Outstanding"], R["months"], money=(3,), wrap_last=False)
    if cur["credits"]:
        r = heading(ws, r, "Credit notes / credits on the statement (not counted above)")
        write_table(ws, r, ["Number", "Date", "Amount", "Remarks"],
                    [([c["inv"], c["date"], c["amount"], c["remarks"]], "info") for c in cur["credits"]], money=(2,))

    ws = wb.create_sheet("5 Deadlines")
    set_widths(ws, [18, 12, 15, 9, 11, 14, 14, 18, 62])
    r = heading(ws, 1, "5. Every open bill with its %d-day (2%% cash discount) and %d-day deadlines, as of %s"
                % (CASH_DISCOUNT_DAYS, LONG_DUE_DAYS, dstr(today)),
                "Age counted from invoice date. Red = act now. Blue = you have already paid it.")
    write_table(ws, r, ["Bill no", "Bill date", "Amount", "Age (days)", "SAM O/D days", "Days left for 2% CD",
                        "Days left to 60", "Already paid?", "Status"], R["deadlines"], money=(2,))
    ws.freeze_panes = ws.cell(r + 1, 1)

    ws = wb.create_sheet("6 Payment plan")
    set_widths(ws, [8, 18, 12, 16, 16, 24])
    plan = R["plan"]
    if plan["budget"] is None:
        r = heading(ws, 1, "6. Payment plan - no amount given",
                    "Run again and type the amount you have when asked (or use  --pay 150000). "
                    "Unpaid bills, oldest first, are listed below.")
        rows, run = [], 0.0
        for i, rec in enumerate(R["unpaid_candidates"], 1):
            run += rec["amount"]
            rows.append(([i, rec["inv"], rec["date"], rec["amount"], round(run, 2), scheme_period(rec["date"])[1]], None))
        write_table(ws, r, ["#", "Bill no", "Bill date", "Amount", "Running total", "Scheme period"], rows,
                    money=(3, 4), wrap_last=False)
    else:
        r = heading(ws, 1, "6. Pay Rs %s - bills to pay, OLDEST FIRST, whole bills only" % inr(plan["budget"]),
                    "Total of selected bills Rs %s, left over Rs %s.%s" % (
                        inr(plan["total"]), inr(plan["left"]),
                        ("  Next bill %s needs Rs %s (Rs %s more)." % (plan["next"]["inv"], inr(plan["next"]["amount"]),
                                                                       inr(plan["next"]["amount"] - plan["left"])))
                        if plan["next"] else ""))
        rows, run = [], 0.0
        for i, rec in enumerate(plan["rows"], 1):
            run += rec["amount"]
            rows.append(([i, rec["inv"], rec["date"], rec["amount"], round(run, 2), scheme_period(rec["date"])[1]], "ok"))
        r = write_table(ws, r, ["#", "Bill no", "Bill date", "Amount", "Running total", "Scheme period"], rows,
                        money=(3, 4), wrap_last=False, empty_msg="The amount is smaller than the oldest unpaid bill.")
        if plan["whatsapp"]:
            r = heading(ws, r, "WhatsApp text (click the cell, copy, paste into WhatsApp):")
            c = ws.cell(r, 1, plan["whatsapp"])
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            ws.row_dimensions[r].height = 15 * (plan["whatsapp"].count("\n") + 2)

    if R["orders"]:
        O = R["orders"]
        ws = wb.create_sheet("7 Pending orders")
        sizes = orders_src["size_names"]
        set_widths(ws, [16, 14, 12, 22, 14, 22, 11] + [8] * len(sizes) + [9, 11, 14, 14, 42])
        r = heading(ws, 1, "7. Pending orders: %s pieces, approx value Rs %s" % (inr(O["pieces"], 0), inr(O["value"])),
                    "Approx value = pieces x rate taken from the dispatch register item lines (value / qty). "
                    "It is an estimate, before checking SAM's price list.")
        r = write_table(ws, r, ["Category", "Order lines", "Pieces", "Approx value", "Lines without rate"],
                        [([c, v[2], v[0], round(v[1], 2), v[3]], None) for c, v in O["by_cat"].items()] +
                        [(["TOTAL", sum(v[2] for v in O["by_cat"].values()), O["pieces"], round(O["value"], 2), O["no_rate"]], "info")],
                        money=(3,), wrap_last=False)
        r = heading(ws, r, "Ageing by order (GDA) date")
        r = write_table(ws, r, ["Age", "Order lines", "Pieces", "Approx value"],
                        [([k, v[2], v[0], round(v[1], 2)], "bad" if k == "Over 60 days" and v[2] else None)
                         for k, v in O["by_age"].items()], money=(3,), wrap_last=False)
        r = heading(ws, r, "All pending order lines (oldest first)")
        rows = []
        for o, cat, rate, value, age, bucket, src in sorted(O["rows"], key=lambda x: (x[0]["date"] or today)):
            rows.append(([o["cust"], o["gda"], o["date"], o["model"], o["gr_code"], cat, age] +
                         [o["sizes"].get(s) for s in sizes] +
                         [o["qty"], round(rate, 2) if rate else None, value, bucket, src], None))
        n = 7 + len(sizes)
        write_table(ws, r, ["Customer", "GDA no", "GDA date", "Model", "Gr code", "Category", "Age"] + sizes +
                    ["Total pcs", "Approx rate", "Approx value", "Age group", "Rate source"], rows,
                    money=(n + 1, n + 2))

    ws = wb.create_sheet("Payment checks")
    set_widths(ws, [12, 24, 15, 36, 80])
    r = heading(ws, 1, "Checks on your own payments.csv")
    write_table(ws, r, ["Date", "UTR", "Amount", "Bill(s)", "Note"], R["payment_checks"], money=(2,))

    # ---------- raw data (as read) so every number can be checked
    for st, name in ((cur, "Data latest statement"), (prev, "Data previous statement")):
        if not st:
            continue
        ws = wb.create_sheet(name)
        set_widths(ws, [30, 18, 12, 10, 15, 30])
        r = heading(ws, 1, "%s  -  as on %s  (read only, not changed)" % (st["file"], dstr(st["as_on"])))
        write_table(ws, r, ["Distributor", "INV NO", "INV DATE", "O D Days", "Amount", "Remarks"],
                    [([b["distributor"], b["inv"], b["date"], b["od_days"], b["amount"], b["remarks"]], None)
                     for b in list(st["bills"].values()) + st["credits"]], money=(4,), wrap_last=False)
    if dispatch:
        ws = wb.create_sheet("Data dispatch register")
        set_widths(ws, [18, 12, 15, 40, 50, 8, 14])
        r = heading(ws, 1, "%s  -  as read from the PDF. Check a few lines against the PDF." % dispatch["file"])
        rows = []
        for d in dispatch["invoices"].values():
            rows.append(([d["inv"], d["date"], d["value"], d["transport"], None, None, None], "info"))
            for it in d["items"]:
                rows.append(([None, None, None, None, it["desc"], it["qty"], it["value"]], None))
        write_table(ws, r, ["Invoice no", "Date", "Invoice value", "Transport / LR", "Item", "Qty", "Item value"],
                    rows, money=(2, 6), wrap_last=False)
    ws = wb.create_sheet("Data payments")
    set_widths(ws, [12, 24, 15, 45, 45])
    r = heading(ws, 1, "payments.csv as read  (bill numbers matched to SAM's full numbers)")
    write_table(ws, r, ["Date", "UTR", "Amount", "Bill numbers you gave", "Matched to"],
                [([p["date"], p["utr"], p["amount"], ", ".join(p["bills_raw"]), ", ".join(p["bills"])], None)
                 for p in payments], money=(2,), wrap_last=False)

    # ---------- summary sheet
    S["A1"] = "SAM Statement Reconciliation - %s" % BUSINESS_NAME
    S["A1"].font = TITLE_FONT
    S["A2"] = "Report date %s.  Latest statement as on %s (%s).  Previous: %s." % (
        dstr(today), dstr(cur["as_on"]), cur["file"],
        ("as on %s (%s)" % (dstr(prev["as_on"]), prev["file"])) if prev else "none")
    S["A3"] = "Dispatch register: %s.   Pending orders: %s.   Payments: %d entries.   Source files were only read, never changed." % (
        ("%s, %s to %s" % (dispatch["file"], dstr(dispatch["from"]), dstr(dispatch["to"]))) if dispatch else "none",
        orders_src["file"] if orders_src else "none", len(payments))
    for a in ("A2", "A3"):
        S[a].font = Font(italic=True, color="595959")
    r = 5
    sum_amt = lambda rows, i: round(sum((v[i] or 0) for v, l in rows if l == "bad"), 2)
    bad = lambda rows: sum(1 for _, l in rows if l == "bad")
    dc = R["deadline_counts"]
    checks = [
        ("1. Paid by you, NOT adjusted by SAM", bad(R["paid_not_adjusted"]), sum_amt(R["paid_not_adjusted"], 2), "1 Paid not adjusted"),
        ("   ...paid recently, check next statement", sum(1 for _, l in R["paid_not_adjusted"] if l != "bad"),
         round(sum(v[2] for v, l in R["paid_not_adjusted"] if l != "bad"), 2), "1 Paid not adjusted"),
        ("2. Removed but NOT paid by you (wrong adjustment)", len(R["wrong_adjust"]), sum_amt(R["wrong_adjust"], 2), "2 Wrong adjustment"),
        ("2b. Bill amount changed between statements", len(R["amount_changed"]),
         round(sum(abs(v[4]) for v, _ in R["amount_changed"]), 2), "2 Wrong adjustment"),
        ("3. New bills NOT in dispatch register / amount differs", bad(R["new_bills"]),
         round(sum(v[2] for v, l in R["new_bills"] if l == "bad"), 2), "3 New bills check"),
        ("   New bills matching dispatch register", R["new_ok"], None, "3 New bills check"),
        ("5. 2%% cash discount deadline within %d days" % WARN_DAYS_BEFORE, dc["cd_soon"][0], round(dc["cd_soon"][1], 2), "5 Deadlines"),
        ("5. 60-day limit within %d days" % WARN_DAYS_BEFORE, dc["d60_soon"][0], round(dc["d60_soon"][1], 2), "5 Deadlines"),
        ("5. Already over 60 days", dc["over60"][0], round(dc["over60"][1], 2), "5 Deadlines"),
        ("Payments.csv issues", sum(1 for _, l in R["payment_checks"] if l == "warn"), None, "Payment checks"),
    ]
    r = heading(S, r, "CHECKS  (red = needs action today)")
    rows = []
    for label, n, amt, sheet in checks:
        lvl = "ok" if n == 0 else ("warn" if label.startswith("   ") or label.startswith("2b") or label.startswith("Pay") else "bad")
        if label.startswith("   New bills matching"):
            lvl = "ok"
        rows.append(([label, "ACTION" if lvl == "bad" else ("CHECK" if lvl == "warn" else "OK"), n, amt,
                      "see sheet '%s'" % sheet], lvl))
    r = write_table(S, r, ["Check", "Result", "Count", "Amount (Rs)", "Details"], rows, money=(3,), wrap_last=False)

    tot_bills = round(sum(b["amount"] for b in cur["bills"].values()), 2)
    tot_cr = round(sum(c["amount"] for c in cur["credits"]), 2)
    paid_open = round(sum(v[2] for v, l in R["paid_not_adjusted"]), 2)
    r = heading(S, r, "OUTSTANDING ON LATEST STATEMENT")
    r = write_table(S, r, ["", "Bills", "", "Amount (Rs)", ""],
                    [(["Bills outstanding", len(cur["bills"]), None, tot_bills, ""], None),
                     (["Credit notes / credits", len(cur["credits"]), None, tot_cr, ""], None),
                     (["Net as per SAM", None, None, round(tot_bills + tot_cr, 2), ""], "info"),
                     (["Less: already paid by you, not yet adjusted", len(R["paid_not_adjusted"]), None, -paid_open, ""], None),
                     (["Really still to pay (bills)", None, None, round(tot_bills - paid_open, 2), ""], "info")],
                    money=(3,), wrap_last=False)

    r = heading(S, r, "4. SCHEME PERIODS")
    r = write_table(S, r, ["Scheme period", "Status", "Bills", "Outstanding", "Details"],
                    [([v[0], ("CLEAR" if v[1] == 0 else "ADJUST PENDING" if v[4] <= AMOUNT_TOLERANCE else
                              "RUNNING" if "running" in v[5] else "NOT CLEAR"), v[1], v[2], v[5]], l)
                     for v, l in R["periods"]], money=(3,), wrap_last=False)

    r = heading(S, r, "6. PAYMENT PLAN")
    if plan["budget"] is None:
        S.cell(r, 1, "No amount given. Run again and type the amount you have to pay when asked.").font = Font(italic=True)
        r += 2
    else:
        S.cell(r, 1, "You have Rs %s -> pay %d bill(s) totalling Rs %s, Rs %s left over." % (
            inr(plan["budget"]), len(plan["rows"]), inr(plan["total"]), inr(plan["left"])))
        r += 1
        if plan["whatsapp"]:
            c = S.cell(r, 1, plan["whatsapp"])
            S.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.fill = FILL["ok"]
            S.row_dimensions[r].height = 15 * (plan["whatsapp"].count("\n") + 2)
            r += 1
        r += 1

    if R["orders"]:
        O = R["orders"]
        r = heading(S, r, "7. PENDING ORDERS")
        r = write_table(S, r, ["Category", "Order lines", "Pieces", "Approx value", ""],
                        [([c, v[2], v[0], round(v[1], 2), ""], None) for c, v in O["by_cat"].items()] +
                        [(["TOTAL", sum(v[2] for v in O["by_cat"].values()), O["pieces"], round(O["value"], 2), ""], "info")],
                        money=(3,), wrap_last=False)
        old = O["by_age"].get("Over 60 days", [0, 0, 0])
        S.cell(r - 1, 1, "Orders older than 60 days: %d line(s), %s pcs" % (old[2], inr(old[0], 0)))
        r += 1
    if WARNINGS:
        r = heading(S, r, "Notes while reading the files")
        for w in WARNINGS:
            S.cell(r, 1, w).font = Font(color="9C5700")
            r += 1
    S.freeze_panes = "A5"
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation = "landscape"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
    # save (if today's report is open in Excel, save with a time suffix instead)
    try:
        wb.save(out_path)
    except PermissionError:
        out_path = out_path.replace(".xlsx", "_%s.xlsx" % dt.datetime.now().strftime("%H%M%S"))
        wb.save(out_path)
    return out_path


# ----------------------------------------------------------------------------- main
def discover(input_dir):
    statements, orders, dispatch, payments_path = [], None, None, None
    files = sorted(glob.glob(os.path.join(input_dir, "*")))
    for f in files:
        name = os.path.basename(f)
        low = name.lower()
        if name.startswith("~$") or os.path.isdir(f):
            continue
        if low.endswith((".xlsx", ".xlsm")):
            try:
                sheets = sheet_rows(f)
            except Exception as e:
                warn("%s: could not open (%s)" % (name, e))
                continue
            used = False
            for title, rows in sheets:
                st = read_statement(f, title, rows)
                if st and (st["bills"] or st["credits"]):
                    statements.append(st)
                    used = True
                    break
                po = read_pending_orders(f, title, rows)
                if po and po["orders"]:
                    if orders:
                        orders["orders"].extend(po["orders"])
                    else:
                        orders = po
                    used = True
                    break
            if not used:
                warn("%s: not recognised as a statement or pending-orders sheet - ignored" % name)
        elif low.endswith(".xls"):
            warn("%s: old .xls format - open it in Excel and 'Save As' .xlsx, then run again" % name)
        elif low.endswith(".pdf"):
            try:
                d = read_dispatch_pdf(f)
            except Exception as e:
                warn("%s: could not read PDF (%s)" % (name, e))
                d = None
            if d and d["invoices"]:
                if dispatch:            # several registers -> merge
                    dispatch["invoices"].update(d["invoices"])
                    dispatch["file"] += ", " + d["file"]
                    ds = [i["date"] for i in dispatch["invoices"].values() if i["date"]]
                    dispatch["from"], dispatch["to"] = min(ds), max(ds)
                else:
                    dispatch = d
            elif d is not None:
                warn("%s: no invoices found in the dispatch register" % name)
        elif low.endswith(".csv") and ("payment" in low or payments_path is None):
            payments_path = f
    return files, statements, orders, dispatch, payments_path


def main():
    here = os.path.dirname(os.path.abspath(__file__))
    ap = argparse.ArgumentParser(description="Reconcile SAM statements against your records")
    ap.add_argument("--input", default=os.path.join(here, "input"))
    ap.add_argument("--output", default=os.path.join(here, "reports"))
    ap.add_argument("--pay", help="amount you have to pay now, e.g. 150000")
    ap.add_argument("--today", help="pretend today is dd.mm.yyyy (for testing)")
    ap.add_argument("--no-open", action="store_true", help="do not open the report afterwards")
    a = ap.parse_args()
    today = parse_date(a.today) if a.today else dt.date.today()

    print("=" * 72)
    print(" SAM statement reconciliation - %s - %s" % (BUSINESS_NAME, dstr(today)))
    print("=" * 72)
    if not os.path.isdir(a.input):
        print("Input folder not found: %s" % a.input)
        return 1
    print("Reading files in: %s" % a.input)
    before = {f: file_hash(f) for f in glob.glob(os.path.join(a.input, "*")) if os.path.isfile(f)}
    files, statements, orders, dispatch, pay_path = discover(a.input)
    if not statements:
        print("\nNo SAM outstanding statement (.xlsx) found in the input folder. Put the files there and run again.")
        return 1
    statements.sort(key=lambda s: s["as_on"])
    cur = statements[-1]
    prev = statements[-2] if len(statements) > 1 else None
    if len(statements) > 2:
        print("  %d statements found - comparing the latest two." % len(statements))
    if prev and prev["as_on"] == cur["as_on"]:
        warn("Both statements have the same date %s - check you have the right files" % dstr(cur["as_on"]))
    payments = read_payments(pay_path) if pay_path else []
    if not pay_path:
        warn("payments.csv not found - checks 1 and 2 assume you paid nothing")
    print("  Latest statement  : %s (as on %s, %d bills)" % (cur["file"], dstr(cur["as_on"]), len(cur["bills"])))
    if prev:
        print("  Previous statement: %s (as on %s, %d bills)" % (prev["file"], dstr(prev["as_on"]), len(prev["bills"])))
    print("  Payments          : %s (%d entries)" % (os.path.basename(pay_path) if pay_path else "-", len(payments)))
    print("  Dispatch register : %s" % ("%s (%d invoices)" % (dispatch["file"], len(dispatch["invoices"])) if dispatch else "-"))
    print("  Pending orders    : %s" % ("%s (%d lines)" % (orders["file"], len(orders["orders"])) if orders else "-"))

    budget = parse_amount(a.pay) if a.pay else None
    if budget is None and a.pay is None and sys.stdin and sys.stdin.isatty():
        try:
            s = input("\nHow much do you have to pay SAM now? (Rs, or just press Enter to skip): ").strip()
            budget = parse_amount(s) if s else None
        except EOFError:
            budget = None

    R = analyse(cur, prev, payments, dispatch, orders["orders"] if orders else None, today, budget)

    os.makedirs(a.output, exist_ok=True)
    if os.path.abspath(a.output) == os.path.abspath(a.input):
        print("Output folder must be different from the input folder.")
        return 1
    out = os.path.join(a.output, "SAM_Reconciliation_%s.xlsx" % today.strftime("%Y-%m-%d"))
    out = build_workbook(R, cur, prev, payments, dispatch, orders, today, out)
    plan = R["plan"]
    if plan.get("whatsapp"):
        with open(os.path.join(a.output, "WhatsApp_Payment_%s.txt" % today.strftime("%Y-%m-%d")), "w", encoding="utf-8") as f:
            f.write(plan["whatsapp"] + "\n")

    after = {f: file_hash(f) for f in before}
    changed = [os.path.basename(f) for f in before if before[f] != after.get(f)]

    # ---------- screen summary
    print("\n" + "-" * 72 + "\n RESULT\n" + "-" * 72)
    def line(flag, text):
        print(" [%s] %s" % (flag, text))
    na = [v for v, l in R["paid_not_adjusted"] if l == "bad"]
    line("!!" if na else "OK", "1. Paid but NOT adjusted by SAM: %d bill(s) Rs %s" % (len(na), inr(sum(v[2] for v in na))))
    for v in na:
        print("        %s  Rs %s  paid %s  UTR %s" % (v[0], inr(v[2]), dstr(v[3]), v[4]))
    rec = [v for v, l in R["paid_not_adjusted"] if l != "bad"]
    if rec:
        line("..", "   Paid recently, check next statement: %s" % ", ".join(v[0] for v in rec))
    wa = R["wrong_adjust"]
    line("!!" if wa else "OK", "2. Removed but NOT paid by you (wrong adjustment): %d bill(s) Rs %s" % (
        len(wa), inr(sum(v[2] for v, _ in wa))))
    for v, _ in wa:
        print("        %s  Rs %s  dated %s" % (v[0], inr(v[2]), dstr(v[1])))
    if R["amount_changed"]:
        line("??", "   Amount changed: " + ", ".join("%s (%s)" % (v[0], inr(v[4])) for v, _ in R["amount_changed"]))
    nb = [v for v, l in R["new_bills"] if l == "bad"]
    line("!!" if nb else "OK", "3. New bills: %d, matching dispatch %d, PROBLEMS %d" % (R["new_count"], R["new_ok"], len(nb)))
    for v in nb:
        print("        %s  Rs %s  -> %s" % (v[0], inr(v[2]), v[5]))
    print(" [--] 4. Scheme periods:")
    for v, l in R["periods"]:
        print("        %-20s %2d bills  Rs %14s  %s" % (v[0], v[1], inr(v[2]), v[5]))
    dc = R["deadline_counts"]
    line("!!" if dc["cd_soon"][0] else "OK", "5. 2%% CD deadline within %d days: %d bill(s) Rs %s" % (
        WARN_DAYS_BEFORE, dc["cd_soon"][0], inr(dc["cd_soon"][1])))
    line("!!" if dc["d60_soon"][0] else "OK", "   60-day limit within %d days: %d bill(s) Rs %s" % (
        WARN_DAYS_BEFORE, dc["d60_soon"][0], inr(dc["d60_soon"][1])))
    line("!!" if dc["over60"][0] else "OK", "   Already over 60 days: %d bill(s) Rs %s" % (dc["over60"][0], inr(dc["over60"][1])))
    for v, l in R["deadlines"]:
        if l == "bad":
            print("        %s  Rs %s  %s" % (v[0], inr(v[2]), v[8]))
    if plan["budget"] is not None:
        print(" [--] 6. Payment plan for Rs %s: %d bill(s) Rs %s, left Rs %s" % (
            inr(plan["budget"]), len(plan["rows"]), inr(plan["total"]), inr(plan["left"])))
        if plan["whatsapp"]:
            print("\n" + "\n".join("        " + l for l in plan["whatsapp"].splitlines()) + "\n")
    else:
        print(" [--] 6. Payment plan: no amount given (skipped)")
    if R["orders"]:
        O = R["orders"]
        print(" [--] 7. Pending orders: %s pcs, approx Rs %s" % (inr(O["pieces"], 0), inr(O["value"])))
        for c, v in O["by_cat"].items():
            print("        %-24s %6s pcs  Rs %14s" % (c, inr(v[0], 0), inr(v[1])))
        print("        Ageing: " + ", ".join("%s: %s pcs" % (k, inr(v[0], 0)) for k, v in O["by_age"].items() if v[2]))
    pcw = [v for v, l in R["payment_checks"] if l == "warn"]
    if pcw:
        line("??", "payments.csv: %d item(s) to check (see 'Payment checks' sheet)" % len(pcw))
    print("-" * 72)
    print(" Report saved: %s" % out)
    print(" Source files unchanged: %s" % ("YES" if not changed else "NO - CHANGED: " + ", ".join(changed)))
    print("-" * 72)
    if os.name == "nt" and not a.no_open:
        try:
            os.startfile(out)
        except Exception:
            pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
