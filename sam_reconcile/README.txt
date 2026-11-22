SAM STATEMENT RECONCILIATION - Piston Agency
=============================================

WHAT IT DOES
Compares SAM's outstanding statements with your own payments and SAM's dispatch register,
and writes one Excel report (Summary sheet on top) to the "reports" folder, named with
today's date, e.g. reports\SAM_Reconciliation_2026-11-22.xlsx.
It only READS your files. It never changes them; at the end it re-checks them and prints
"Source files unchanged: YES".


ONE-TIME SETUP (Windows)
1. Install Python 3 from python.org. Tick "Add python.exe to PATH" during install.
2. Open Command Prompt and run once:   py -m pip install openpyxl pdfplumber
   (This is the only step that needs internet. The tool itself works offline.)


EVERY DAY
1. Copy into the "input" folder:
     - the LATEST SAM outstanding statement (.xlsx)
     - the PREVIOUS SAM outstanding statement (.xlsx)
     - payments.csv (your payments)
     - SAM pending-orders sheet (.xlsx)            (optional)
     - SAM R.M Despatch Register PDF (.pdf)       (optional, needed for check 3)
   File names do not matter. The tool recognises each file by what is inside it, and
   reads the statement date from "RM OUTSTANDING BILLS AS ON DATE dd.mm.yyyy".
   If there are more than two statements, it compares the newest two.
   Old .xls files: open them in Excel and use "Save As" .xlsx.
2. Double-click  Run_Reconciliation.bat
3. It asks "How much do you have to pay SAM now?". Type the amount (e.g. 150000) or
   just press Enter to skip.
4. A short summary appears on screen and the Excel report opens.
   The WhatsApp text is also saved as reports\WhatsApp_Payment_<date>.txt


payments.csv FORMAT (first line = headings)
   Date,UTR,Amount,Bill numbers
   10.11.2026,HDFCR52026111000377,52780.00,"2026-27/605241, 2026-27/605255"
 - Date as dd.mm.yyyy (dd/mm/yyyy and dd-mm-yyyy also work).
 - Put several bills in ONE cell, separated by commas (use quotes in a text editor;
   Excel does this for you).
 - Short bill numbers like 605241 are matched to SAM's full 2026-27/605241 automatically.


WHAT THE REPORT SHOWS (one sheet each)
 1 Paid not adjusted   Bills in payments.csv that are still on the latest statement.
                       Red = paid 3 or more days before the statement date. Yellow = paid
                       just before the statement, so wait for the next one.
 2 Wrong adjustment    Bills that disappeared since the previous statement although you did
                       NOT pay them. SAM probably used your money against the wrong bill.
                       Also lists bills whose amount changed (part adjustments).
 3 New bills check     New bills compared with the dispatch register: missing from it, or a
                       different amount.
 4 Periods & months    Outstanding per SAM scheme period (Apr-Jul, Aug-Nov, Dec-Mar) and per
                       month, with count, total and whether the period is fully clear
                       (credit notes are released only then).
 5 Deadlines           Every open bill with days left for the 2% cash discount (21 days) and
                       for 60 days. Red = 5 days or less left, or already over 60 days.
 6 Payment plan        Bills to pay for the amount you typed: OLDEST FIRST, whole bills only,
                       never more than the amount, plus the WhatsApp text. Bills you already
                       paid (in payments.csv) are left out.
 7 Pending orders      Pieces and approximate value split into pistons / cylinder & block kits
                       / valves / other, plus ageing by order date.
 Payment checks        Problems in your own payments.csv (unknown bill numbers, payment
                       amount not equal to the bills; 2% cash discount is recognised).
 Data ...              Exactly what was read from each file, so you can check any number.


ASSUMPTIONS (change them at the top of reconcile.py, under SETTINGS)
 - 21 and 60 days are counted from the invoice date. "Approaching" means 5 days or less left.
 - SAM gets 3 days to post a payment before it counts as "not adjusted".
 - Payment plan is strictly oldest first. It stops at the first bill that does not fit, so
   older bills are never skipped (this keeps periods clearing in order). Set FILL_GAPS = True
   to skip a bill that does not fit and fill the rest with newer, smaller bills.
 - Pending-order value is APPROXIMATE: pieces x rate taken from the dispatch register item
   lines (item value / qty) for the same model, else the average rate for that category.
   These are the rates printed on the item lines (normally before GST).
 - Category (pistons / kits / valves / other) comes from words in Gr_Code and De_model, set in
   CATEGORY_RULES. If SAM uses other codes, add them there.
 - Credit notes (negative amounts or numbers starting with CN) are listed separately and are
   not counted as bills.


RUNNING FROM COMMAND PROMPT (optional)
   py reconcile.py --pay 150000
   py reconcile.py --input "D:\SAM\files" --output "D:\SAM\reports"
   py reconcile.py --today 22.11.2026        (pretend it is another day)


TRY IT WITH THE MADE-UP SAMPLE FILES
   py reconcile.py --input sample_input --output sample_output --pay 150000 --today 22.11.2026
 sample_input contains invented data with deliberate mistakes; sample_output has the report.
