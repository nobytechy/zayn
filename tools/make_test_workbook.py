"""Generates samples/Zayn_Test_Workbook.xlsx: one sheet per Zayn feature, with planted mistakes.

Run:  python tools/make_test_workbook.py
Needs: pip install openpyxl

Regenerate whenever a feature is added, and add its test to the "Start here" sheet.
All names and amounts are fictional.
"""
from datetime import date, timedelta
from pathlib import Path
import random

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

OUT = Path(__file__).resolve().parent.parent / "samples" / "Zayn_Test_Workbook.xlsx"
BRAND = "0F7B5F"
HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor=BRAND)
NOTE_FONT = Font(italic=True, color="888888")


def header(ws, titles, widths):
    ws.append(titles)
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
        cell = ws.cell(row=1, column=i)
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
    ws.freeze_panes = "A2"


def start_here(wb):
    ws = wb.active
    ws.title = "Start here"
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["C"].width = 70
    ws["B1"] = "Zayn for Excel: test workbook"
    ws["B1"].font = Font(bold=True, size=16, color=BRAND)
    ws["B2"] = "Open a sheet, then Zayn → Ask Zayn. Tick each test when it behaves as expected."
    ws["B2"].font = NOTE_FONT
    tests = [
        ("Sales", 'Ask: "What\'s the total?"', "Total Sales (and Qty), with =SUM(...). Dates and prices are NOT added up."),
        ("Sales", 'Ask: "total sales per branch"', "4 branches with amounts + a =SUMIF(...) example"),
        ("Sales", 'Ask: "average price by product"', "4 products with average price"),
        ("Sales", 'Ask: "how many rows"', "Number of rows with data: 42"),
        ("Sales", 'Ask: "highest sales"', "The single biggest sale"),
        ("Sales", 'Ask: "check my sheet"', "Possible misspelling in Branch: Masasa (row 42), did you mean Msasa? Plus Avondale / avondale typed differently (row 43)"),
        ("Sales", 'Ask: "breakdown for msasah sales"', "Typo understood: note 'I read msasah as Msasa', then the Msasa breakdown"),
        ("Salaries", 'Ask: "change gross for nyash to 500"', "Typo understood, but ASKS first: Did you mean this? I read nyash as Nyasha Phiri"),
        ("Sales", 'Ask: "sales from 7/12 to 12/12"', "Total for 7–12 Dec 2026 only, with =SUMIFS(... DATE(2026,12,7) ...)"),
        ("Sales", 'Ask: "msasa sales in december", then "what about november"', "Msasa in December, then Msasa in November (no rows: the data is all December)"),
        ("Sales", 'Ask: "sales per day"', "One line per day in date order (Tue 1 Dec …), real dates, not numbers like 46357"),
        ("Sales", 'Ask: "top 1 branch by sales"', "Top: the best branch (ranked BY sales, split by Branch)"),
        ("Cash", 'Ask: "cash on fri 11 dec"', "Text dates are understood too ('Fri 11 Dec')"),
        ("Any", 'Help → About this workbook', "Shows a Zayn ID (wb_…). Save, close, reopen: the SAME ID"),
        ("Any", 'File → Save As a new name, make a change, close', "Debug report: \"Saved as a new file: … → …\""),
        ("Any", 'Help → Check Zayn\'s records', "✅ intact, with the number of entries since the first one"),
        ("Salaries", 'Change C3, save, close. Edit the file in another program (or with Zayn off), reopen', "Debug report: \"… while Zayn wasn't watching\" for every changed cell"),
        ("Salaries", 'Change B5, then kill Excel in Task Manager. Open Excel again', "Debug report: rebuilt from the journal, \"Excel closed without Zayn\""),
        ("Sales", 'Ask: "give me breakdown for Msasa sales"', "Msasa only, split by Product, with % share, an All line and a =SUMIFS(...) example"),
        ("Sales", 'Ask: "beer sales by branch"', "Beer only, split by Branch"),
        ("Sales", 'Ask: "top 3 products"', "3 products ranked by Sales (Qty shown too)"),
        ("Sales", 'Ask: "bottom 2 branches"', "The 2 weakest branches"),
        ("Sales", 'Ask: "how many sales for CBD"', "Count of rows where Branch is CBD"),
        ("Mistakes", 'Ask: "check my sheet"', "#DIV/0! (D10), number stored as text (B4), typed number in formula column (D5), odd formulas (D6, D10), missing price (C8), duplicate row (row 7)"),
        ("Salaries", "Save, close (Ctrl+W), reopen. Change John's Gross, type over Rudo's Net Pay, change Tendai's Deductions and back. Save, Ctrl+W.",
         "Developer report: Alert with all three changes, names and %"),
        ("(new)", "Ctrl+N, type a few numbers, Ctrl+W → Don't Save", "Report: Nothing to report (new entries only)"),
        ("Phones", 'Ask: "what is this sheet?"', "A phone / contact list, with column meanings and suggestions"),
        ("Phones", 'Ask: "check phone numbers"', "Too short (row 7), letter (row 8), UK number (row 12), repeated 263772123456 (rows 2, 10)"),
        ("Phones", 'Ask: "format numbers to 263"', "Preview with examples; reply yes -> numbers become 263... text, wrong ones left alone"),
        ("Phones", 'Ask: "undo"', "Numbers back exactly as before (including C4 as a number)"),
        ("Sales", 'Ask "breakdown for Msasa sales", then "what about Avondale?"', "Same breakdown for Avondale (local follow-up, instant)"),
        ("Sales", 'Then ask "now by branch" and "only beer"', "Follow-ups keep what you didn't change"),
        ("Number slips", 'Ask: "check my sheet"', "Total E14 leaves out 3 rows; Sales = Qty × Price wrong in E10; decimal slip D5; different price D8; missing price D11; extra space A7"),
        ("Number slips", 'Ask: "fix my sheet", reply yes, then undo', "Fixes the total, E10, D5, D11, A7. D8 (2.0) is left: say \"use the usual prices\" if it wasn't a discount"),
        ("Mistakes", 'Ask: "correct this sheet"', "Lists B4 (text → 12), D5 (typed 99 → =B5*C5), D6 (=B6*C5 → =B6*C6), D10; C8 and row 7 under 'These need you'. Reply yes, check, then undo"),
        ("Mistakes", 'Ask: "clear duplicate rows"', "Offers to empty row 7 (same as row 2) and waits for yes"),
        ("Salaries", 'Ask: "fix my sheet"', "Nothing to fix: the Total row's =SUM formulas are left alone"),
        ("Sales", 'Ask: "change beer price to 3"', "Lists every Beer row's Price cell and asks first; yes, then undo"),
        ("Sales", '(backend running) Ask: "which branch is performing well?"', "AI plans it: Sales by Branch, best first, with Best/Weakest line"),
        ("Sales", '(backend running) Ask: "which product makes profit?"', "Honest reply: a Cost column is needed"),
        ("Sales", 'Right-click a reply -> Copy this message; double-click a bubble', "Text copied to the clipboard"),
        ("Sales", 'Ask: "change F5 to 300"', "Warns F5 has a formula and asks first; reply no"),
        ("Sales", 'Ask: "change 25 to 30"', "Lists every Whisky price of 25 and asks to change all; reply yes, then undo"),
        ("Mistakes", 'Ask: "change B4 to 12"', "Changed straight away (Water qty becomes a real number); undo puts it back"),
        ("Salaries", 'Ask: "change gross for nyasha to 500"', "First name is enough: Gross of Nyasha Phiri (B7) changed 480 -> 500; undo"),
        ("Salaries", 'Ask: "change gross for nobody to 500"', "Clear message: Gross column found, but no row called nobody"),
        ("Salaries", "Ask Zayn to change a Gross value, then Ctrl+W", "Activity report marks it '(done through the Zayn chat)'"),
        ("Cash", "Select B2:B8 → Help → Protect selected cells… → \"Cash\". Then change B4.", "Change recorded instantly for the protected range"),
    ]
    ws.append([])
    ws.append(["✓", "Where / what to do", "Expected"])
    for c in "ABC":
        ws[f"{c}4"].font = Font(bold=True)
    for sheet, do, expect in tests:
        ws.append(["☐", f"{sheet}: {do}", expect])
    for row in ws.iter_rows(min_row=5):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")


def sales(wb):
    ws = wb.create_sheet("Sales")
    header(ws, ["Date", "Branch", "Product", "Qty", "Price", "Sales"], [12, 14, 12, 8, 10, 12])
    rnd = random.Random(2026)
    branches = ["Avondale", "CBD", "Borrowdale", "Msasa"]
    products = {"Beer": 2.5, "Wine": 8.0, "Whisky": 25.0, "Soda": 1.0}
    start = date(2026, 12, 1)
    for i in range(40):
        product = rnd.choice(list(products))
        r = i + 2
        ws.append([start + timedelta(days=i % 12), rnd.choice(branches), product,
                   rnd.randint(5, 60), products[product], f"=D{r}*E{r}"])
        ws.cell(row=r, column=1).number_format = "dd mmm yyyy"
        ws.cell(row=r, column=5).number_format = "#,##0.00"
        ws.cell(row=r, column=6).number_format = "#,##0.00"

    # Two realistic data-entry slips for the spelling check: a typo and a lower-case name.
    for r, branch in ((42, "Masasa"), (43, "avondale")):
        ws.append([start + timedelta(days=3), branch, "Beer", 10, 2.5, f"=D{r}*E{r}"])
        ws.cell(row=r, column=1).number_format = "dd mmm yyyy"


def salaries(wb):
    ws = wb.create_sheet("Salaries")
    header(ws, ["Name", "Gross", "Deductions", "Net Pay"], [18, 10, 12, 10])
    people = [("John Moyo", 500, 50), ("Rudo Banda", 600, 60), ("Tendai Ncube", 550, 55),
              ("Chipo Dube", 400, 40), ("Farai Sibanda", 720, 80), ("Nyasha Phiri", 480, 45)]
    for i, (name, gross, ded) in enumerate(people, start=2):
        ws.append([name, gross, ded, f"=B{i}-C{i}"])
    total = len(people) + 2
    ws.append(["Total", f"=SUM(B2:B{total-1})", f"=SUM(C2:C{total-1})", f"=SUM(D2:D{total-1})"])
    ws.cell(row=total, column=1).font = Font(bold=True)


def mistakes(wb):
    ws = wb.create_sheet("Mistakes")
    header(ws, ["Item", "Qty", "Price", "Total", "Notes (planted mistake)"], [12, 8, 8, 10, 46])
    rows = [
        ["Beer", 10, 2, "=B2*C2", ""],
        ["Wine", 5, 8, "=B3*C3", ""],
        ["Water", "12", 1, "=B4*C4", "Qty stored as TEXT: SUM ignores it"],
        ["Juice", 4, 3, 99, "Total TYPED over the formula"],
        ["Soda", 6, 1, "=B6*C5", "Formula points at the wrong row (C5)"],
        ["Beer", 10, 2, "=B7*C7", ""],  # exact DUPLICATE of row 2 (note left blank on purpose)
        ["Snacks", 8, None, "=B8*C8", "Price missing (gap in the column)"],
        ["Ice", 3, 0.5, "=B9*C9", ""],
        ["Cups", 0, 2, "=C10/B10", "#DIV/0! error (and a different formula)"],
    ]
    for r in rows:
        ws.append(r)
    for r in range(2, 11):
        ws.cell(row=r, column=5).font = NOTE_FONT


def phones(wb):
    ws = wb.create_sheet("Phones")
    header(ws, ["Name", "Phone", "Branch", "Notes (planted problem)"], [18, 20, 12, 44])
    rows = [
        ["Tafadzwa Moyo", "0772 123 456", "CBD", "local format -> convert"],
        ["Rumbi Chari", "+263 77 212 3456", "Msasa", "international with spaces -> convert"],
        ["Kuda Mlambo", 772987654, "Avondale", "stored as a NUMBER: Excel dropped the 0"],
        ["Nyasha Gumbo", "2630773555111", "CBD", "0 kept after 263 -> convert"],
        ["Tino Marufu", "00263719888777", "Borrowdale", "00 prefix -> convert"],
        ["Farai Chuma", "0712 345", "Msasa", "TOO SHORT"],
        ["Precious Dube", "07721234S6", "CBD", "contains a LETTER"],
        ["Blessing Ncube", "263782444333", "Avondale", "already correct"],
        ["Tafadzwa Moyo", "0772-123-456", "CBD", "REPEATED (same as row 2)"],
        ["Ruvimbo Sithole", "0733 222 111", "Msasa", "local format -> convert"],
        ["James Banda", "+44 7700 900123", "CBD", "UK number: not Zimbabwe"],
    ]
    for r in rows:
        ws.append(r)
    for r in range(2, len(rows) + 2):
        ws.cell(row=r, column=4).font = NOTE_FONT


def cash(wb):
    ws = wb.create_sheet("Cash")
    header(ws, ["Day", "Cash banked"], [14, 14])
    for i, amount in enumerate([1250, 980, 1430, 1100, 1675, 2010], start=2):
        ws.append([(date(2026, 12, 7) + timedelta(days=i - 2)).strftime("%a %d %b"), amount])
    ws.append(["Week total", "=SUM(B2:B7)"])
    ws["A8"].font = Font(bold=True)


def number_slips(wb):
    """One planted example of each 'numbers that don't add up' check (all TYPED, like many real sheets)."""
    ws = wb.create_sheet("Number slips")
    header(ws, ["Branch", "Product", "Qty", "Price", "Sales", "Notes (planted mistake)"], [12, 10, 6, 8, 9, 52])
    rows = [
        ["Msasa", "Beer", 10, 2.5, 25, ""],
        ["CBD", "Beer", 4, 2.5, 10, ""],
        ["Avondale", "Wine", 2, 8, 16, ""],
        ["Msasa", "Beer", 6, 25, 150, "Price 25: decimal slip (Beer is 2.5)"],
        ["CBD", "Wine", 3, 8, 24, ""],
        ["Msasa ", "Beer", 8, 2.5, 20, "Branch has a trailing space"],
        ["Avondale", "Beer", 12, 2.0, 24, "Beer at 2.0: a different price (discount?)"],
        ["CBD", "Wine", 1, 8, 8, ""],
        ["Msasa", "Wine", 5, 8, 50, "Sales should be 40 (5 x 8)"],
        ["Avondale", "Beer", 4, None, 10, "Price missing (Beer is 2.5)"],
        ["CBD", "Beer", 6, 2.5, 15, ""],
        ["Msasa", "Wine", 2, 8, 16, ""],
    ]
    for r in rows:
        ws.append(r)
    last = len(rows) + 1
    ws.append(["Total", "", f"=SUM(C2:C{last})", "", f"=SUM(E2:E{last - 3})", "Sales total leaves out the last 3 rows"])
    ws.cell(row=last + 1, column=1).font = Font(bold=True)
    for r in range(2, last + 2):
        ws.cell(row=r, column=6).font = NOTE_FONT


def main():
    wb = Workbook()
    start_here(wb)
    sales(wb)
    salaries(wb)
    mistakes(wb)
    phones(wb)
    cash(wb)
    number_slips(wb)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
