#!/usr/bin/env python3
"""
Creates MADE-UP sample files in sample_input/ in the same layout as SAM's files, so the tool
can be tried without real data. Needs reportlab (only for the sample PDF).
Planted mistakes (what the report should catch):
  * 605241 paid 10.11 but still outstanding           -> check 1 (not adjusted)
  * 605548 paid 20.11 (2% CD taken), still shown       -> check 1 (recent, wait)
  * 605255 vanished from statement, never paid         -> check 2 (wrong adjustment)
  * 605402 reduced 44,100 -> 24,100, never paid        -> check 2b
  * 605622 statement amount != dispatch register       -> check 3
  * 605640 not in dispatch register                    -> check 3
  * 605101 (Jul) still open -> Apr-Jul period not clear -> check 4
"""
import csv
import datetime as dt
import os

import openpyxl
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sample_input")
os.makedirs(OUT, exist_ok=True)
D = lambda s: dt.datetime.strptime(s, "%d.%m.%Y")
DIST = "PISTON AGENCY, NAGPUR"
GST = 1.18

# dispatch register invoices: no, date, transport, LR, items (code, desc, qty, rate)
DISPATCH = [
    ("605512", "03.11.2026", "VRL LOGISTICS", "884512", [("PK-SPL-STD", "PISTON KIT SPLENDOR PLUS STD", 40, 245.00),
                                                         ("PK-PLS-STD", "PISTON KIT PULSAR 150 STD", 30, 362.00)]),
    ("605530", "05.11.2026", "VRL LOGISTICS", "884790", [("CK-PLS-150", "CYL KIT PULSAR 150", 12, 1840.00),
                                                         ("VL-ACT-IN", "VALVE INLET ACTIVA", 60, 92.00)]),
    ("605548", "08.11.2026", "TCI EXPRESS", "TC55120", [("PK-SPL-025", "PISTON KIT SPLENDOR PLUS 0.25", 50, 248.00),
                                                        ("PK-APC-STD", "PISTON KIT APACHE 160 STD", 20, 395.00)]),
    ("605601", "15.11.2026", "VRL LOGISTICS", "885344", [("BK-APC-160", "BLOCK KIT APACHE 160", 10, 2150.00),
                                                         ("PK-SPL-STD", "PISTON KIT SPLENDOR PLUS STD", 45, 245.00)]),
    ("605622", "17.11.2026", "GATI", "GT90211", [("CK-PLS-150", "CYL KIT PULSAR 150", 15, 1840.00),
                                                 ("VL-ACT-EX", "VALVE EXHAUST ACTIVA", 50, 96.00)]),
    ("605655", "20.11.2026", "VRL LOGISTICS", "885901", [("PK-PLS-STD", "PISTON KIT PULSAR 150 STD", 60, 362.00),
                                                         ("RG-SPL-STD", "RING SET SPLENDOR PLUS STD", 100, 118.00)]),
    ("605668", "21.11.2026", "TCI EXPRESS", "TC55301", [("PK-APC-STD", "PISTON KIT APACHE 160 STD", 40, 395.00)]),
]
DVAL = {no: round(sum(q * r for _, _, q, r in items) * GST, 2) for no, _, _, _, items in DISPATCH}

OTHER = {  # bills from before the register period / not in register
    "605101": ("18.07.2026", 48250.00), "605230": ("02.09.2026", 36400.00), "605241": ("05.09.2026", 52780.00),
    "605255": ("12.09.2026", 29960.00), "605318": ("24.09.2026", 18240.00), "605300": ("26.09.2026", 61315.50),
    "605402": ("10.10.2026", 44100.00), "605455": ("21.10.2026", 33870.00), "605640": ("18.11.2026", 19880.00),
}
DATES = {no: d for no, d, *_ in DISPATCH}
AMT = dict(DVAL)
for k, (d, a) in OTHER.items():
    DATES[k], AMT[k] = d, a
CN = ("CN/2026-27/1042", "31.10.2026", -3450.00, "CREDIT NOTE QPS JUL")


def statement(fname, as_on, bills, overrides=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["SAMKRG PISTONS AND RINGS LIMITED"])
    ws.append(["RM OUTSTANDING BILLS AS ON DATE %s" % as_on])
    ws.append([])
    ws.append(["Distributor", "INV NO", "INV DATE", "O D Days", "Amount", "Remarks"])
    tot = 0
    for b in sorted(bills, key=lambda b: D(DATES[b])):
        amt = (overrides or {}).get(b, AMT[b])
        ws.append([DIST, "2026-27/" + b, D(DATES[b]), (D(as_on) - D(DATES[b])).days, amt, ""])
        ws.cell(ws.max_row, 3).number_format = "DD.MM.YYYY"
        tot += amt
    ws.append([DIST, CN[0], D(CN[1]), (D(as_on) - D(CN[1])).days, CN[2], CN[3]])
    ws.cell(ws.max_row, 3).number_format = "DD.MM.YYYY"
    ws.append(["", "TOTAL", "", "", round(tot + CN[2], 2), ""])
    wb.save(os.path.join(OUT, fname))


prev_bills = ["605101", "605230", "605241", "605255", "605300", "605318", "605402", "605455",
              "605512", "605530", "605548"]
cur_bills = ["605101", "605241", "605300", "605318", "605402", "605455", "605512", "605530", "605548",
             "605601", "605622", "605640", "605655"]
statement("RM OUTSTANDING 14.11.2026.xlsx", "14.11.2026", prev_bills)
statement("RM OUTSTANDING 21.11.2026.xlsx", "21.11.2026", cur_bills,
          {"605402": 24100.00, "605622": round(DVAL["605622"] + 2000, 2)})

with open(os.path.join(OUT, "payments.csv"), "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["Date", "UTR", "Amount", "Bill numbers"])
    w.writerow(["28.10.2026", "SBINR52026102800417", "15000.00", "2026-27/604999"])
    w.writerow(["05.11.2026", "SBINR52026110500821", "36400.00", "2026-27/605230"])
    w.writerow(["10.11.2026", "HDFCR52026111000377", "52780.00", "605241"])
    w.writerow(["20.11.2026", "SBINR52026112000163", "%.2f" % round(AMT["605548"] * 0.98, 2), "2026-27/605548"])

# pending orders
wb = openpyxl.Workbook()
ws = wb.active
ws.append(["cust_name", "GDA_no", "Gda_date", "De_model", "Gr_Code", "STD", "0.25", "0.50", "0.75", "1.00", "Total"])
rows = [
    ("PISTON AGENCY", "GDA/26/3101", "12.08.2026", "SPLENDOR PLUS", "PISTON KIT", 20, 10, 10, 0, 0),
    ("PISTON AGENCY", "GDA/26/3388", "28.09.2026", "PULSAR 150", "CYL KIT", 8, 0, 0, 0, 0),
    ("PISTON AGENCY", "GDA/26/3412", "02.10.2026", "APACHE 160", "PISTON KIT", 15, 10, 5, 5, 0),
    ("PISTON AGENCY", "GDA/26/3590", "25.10.2026", "ACTIVA", "VALVE", 40, 0, 0, 0, 0),
    ("PISTON AGENCY", "GDA/26/3655", "04.11.2026", "APACHE 160", "BLOCK KIT", 6, 0, 0, 0, 0),
    ("PISTON AGENCY", "GDA/26/3702", "12.11.2026", "SPLENDOR PLUS", "RING SET", 50, 25, 25, 0, 0),
    ("PISTON AGENCY", "GDA/26/3731", "18.11.2026", "PULSAR 150", "PISTON KIT", 30, 20, 10, 0, 0),
    ("PISTON AGENCY", "GDA/26/3744", "20.11.2026", "DISCOVER 125", "PISTON KIT", 25, 0, 0, 0, 0),
]
for c, g, d, m, gr, *s in rows:
    ws.append([c, g, D(d), m, gr] + list(s) + [sum(s)])
    ws.cell(ws.max_row, 3).number_format = "DD.MM.YYYY"
wb.save(os.path.join(OUT, "SAM pending orders.xlsx"))

# dispatch register PDF
pdf = canvas.Canvas(os.path.join(OUT, "RM Despatch Register Nov 2026.pdf"), pagesize=A4)
y = 800


def put(text, bold=False):
    global y
    if y < 60:
        pdf.drawString(40, 30, "Page continues")
        pdf.showPage()
        y = 800
    pdf.setFont("Courier-Bold" if bold else "Courier", 8.5)
    pdf.drawString(30, y, text)
    y -= 13


put("SAMKRG PISTONS AND RINGS LIMITED", True)
put("R.M Despatch Register  From 01.11.2026 To 21.11.2026   Party: %s" % DIST, True)
put("Invoice No        Date        Value        Transport          LR No", True)
for no, d, tr, lr, items in DISPATCH:
    put("2026-27/%-9s %s  %12s   %-18s %s" % (no, d, "{:,.2f}".format(DVAL[no]), tr, lr), True)
    for code, desc, q, r in items:
        put("     %-12s %-32s %5d %9.2f %11s" % (code, desc, q, r, "{:,.2f}".format(q * r)))
    y -= 4
pdf.save()
print("Sample files written to", OUT)
