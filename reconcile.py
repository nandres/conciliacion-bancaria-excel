"""Monthly bank reconciliation: matches a bank statement against the accounting ledger.

Usage: put the bank CSV and the ledger XLSX in `input/` and run `reconcile.bat`.
Result: `output/bank_reconciliation.xlsx`.

Matching, in order:
  1. Same reference (INV-1043, CHECK 5012 = CHK-5012) and same amount.
  2. Same amount within 5 days, closest date first, party name as tie-breaker.
  3. Same party within 2 days but a different amount: reported as a difference (likely a typo).
Whatever is left is classified (outstanding checks, deposits in transit, bank fees, interest...)
and the reconciliation statement proves both sides land on the same adjusted balance.
"""

import re
import sys
from pathlib import Path

import openpyxl
import pandas as pd
import xlsxwriter

HERE = Path(__file__).resolve().parent
INPUT, OUTPUT = HERE / "input", HERE / "output"


def extract_ref(description: str) -> str | None:
    if m := re.search(r"\bINV-?(\d+)", description):
        return f"INV-{m.group(1)}"
    if m := re.search(r"\b(?:CHECK|CHK)\s*#?-?(\d+)", description):
        return f"CHK-{m.group(1)}"
    return None


def load():
    csv_path = next(INPUT.glob("*.csv"))
    xlsx_path = next(INPUT.glob("*.xlsx"))
    bank = pd.read_csv(csv_path, dtype=str, encoding="utf-8-sig")
    bank = pd.DataFrame({
        "date": pd.to_datetime(bank["Posting Date"], format="%m/%d/%Y"),
        "description": bank["Description"].str.strip(),
        "amount": bank["Amount"].astype(float).round(2),
        "balance": bank["Balance"].astype(float),
    })
    bank["ref"] = bank["description"].map(extract_ref)

    ledger = pd.read_excel(xlsx_path, usecols="A:E")
    ledger.columns = ["date", "ref", "party", "amount", "type"]
    ledger["date"] = pd.to_datetime(ledger["date"])
    ledger["amount"] = ledger["amount"].astype(float).round(2)
    opening = float(openpyxl.load_workbook(xlsx_path, read_only=True).active["H1"].value)
    return bank, ledger, opening


def name_in(party: str, description: str) -> bool:
    key = re.sub(r"[^A-Z ]", "", party.upper().replace("&", "AND")).split()
    return all(word in description for word in key[:2])


def reconcile(bank: pd.DataFrame, ledger: pd.DataFrame):
    matched, differences = [], []
    free_bank, free_book = set(bank.index), set(ledger.index)

    # 1. By reference
    for b in sorted(free_bank):
        ref = bank.at[b, "ref"]
        if not ref:
            continue
        hits = [l for l in free_book if ledger.at[l, "ref"] == ref]
        if not hits:
            continue
        l = hits[0]
        if bank.at[b, "amount"] == ledger.at[l, "amount"]:
            matched.append((b, l, "Reference"))
        else:
            differences.append((b, l))
        free_bank.discard(b)
        free_book.discard(l)

    # 2. By amount and date
    for b in sorted(free_bank, key=lambda i: bank.at[i, "date"]):
        candidates = [
            l for l in free_book
            if ledger.at[l, "amount"] == bank.at[b, "amount"]
            and abs((ledger.at[l, "date"] - bank.at[b, "date"]).days) <= 5
        ]
        if not candidates:
            continue
        l = min(candidates, key=lambda c: (abs((ledger.at[c, "date"] - bank.at[b, "date"]).days),
                                           not name_in(ledger.at[c, "party"], bank.at[b, "description"])))
        matched.append((b, l, "Amount + date"))
        free_bank.discard(b)
        free_book.discard(l)

    # 3. Same party, close date, different amount: a difference to review
    for b in sorted(free_bank, key=lambda i: bank.at[i, "date"]):
        candidates = [
            l for l in free_book
            if name_in(ledger.at[l, "party"], bank.at[b, "description"])
            and abs((ledger.at[l, "date"] - bank.at[b, "date"]).days) <= 2
            and (ledger.at[l, "amount"] > 0) == (bank.at[b, "amount"] > 0)
        ]
        if candidates:
            l = candidates[0]
            differences.append((b, l))
            free_bank.discard(b)
            free_book.discard(l)

    return matched, differences, sorted(free_bank), sorted(free_book)


def classify_bank(description: str, amount: float) -> tuple[str, str]:
    if "FEE" in description:
        return "Bank fee", "Record the fee in the books"
    if "INTEREST" in description:
        return "Interest earned", "Record the interest in the books"
    return "Unrecorded transaction", "Find the source document and record it"


def classify_book(amount: float) -> tuple[str, str]:
    if amount < 0:
        return "Outstanding payment", "Not cleared yet: check again next month"
    return "Deposit in transit", "Should appear in the first days of next month"


def write(bank, ledger, opening, matched, differences, bank_only, book_only, path: Path):
    with xlsxwriter.Workbook(str(path)) as wb:
        head = wb.add_format({"bold": True, "bg_color": "#14271E", "font_color": "#FFFFFF"})
        money = wb.add_format({"num_format": "$#,##0.00;[Red]-$#,##0.00"})
        money_b = wb.add_format({"num_format": "$#,##0.00;[Red]-$#,##0.00", "bold": True, "top": 1})
        date = wb.add_format({"num_format": "mm/dd/yyyy"})
        title = wb.add_format({"bold": True, "font_size": 16, "font_color": "#14271E"})
        sub = wb.add_format({"bold": True, "font_size": 12, "font_color": "#14271E"})
        grey = wb.add_format({"font_color": "#52655A"})
        ok = wb.add_format({"bold": True, "font_color": "#1E7A46", "font_size": 12})
        bad = wb.add_format({"bold": True, "font_color": "#B42318", "font_size": 12})

        summary = wb.add_worksheet("Reconciliation")

        def table(name, headers, rows, widths, formats):
            ws = wb.add_worksheet(name)
            ws.add_table(0, 0, max(len(rows), 1), len(headers) - 1, {
                "data": rows or [[None] * len(headers)],
                "name": name.replace(" ", ""),
                "style": "Table Style Light 15",
                "columns": [{"header": h, "header_format": head, "format": f} for h, f in zip(headers, formats)],
            })
            for i, w in enumerate(widths):
                ws.set_column(i, i, w)
            ws.freeze_panes(1, 0)

        d = lambda ts: ts.to_pydatetime()
        table("Matched",
              ["Bank date", "Bank description", "Book date", "Reference", "Party", "Amount", "Matched by"],
              [[d(bank.at[b, "date"]), bank.at[b, "description"], d(ledger.at[l, "date"]), ledger.at[l, "ref"],
                ledger.at[l, "party"], bank.at[b, "amount"], rule] for b, l, rule in matched],
              [11, 40, 11, 13, 22, 13, 15], [date, None, date, None, None, money, None])

        table("Bank only",
              ["Date", "Description", "Amount", "Category", "Action"],
              [[d(bank.at[b, "date"]), bank.at[b, "description"], bank.at[b, "amount"],
                *classify_bank(bank.at[b, "description"], bank.at[b, "amount"])] for b in bank_only],
              [11, 34, 13, 24, 40], [date, None, money, None, None])

        table("Books only",
              ["Date", "Reference", "Party", "Amount", "Category", "Action"],
              [[d(ledger.at[l, "date"]), ledger.at[l, "ref"], ledger.at[l, "party"], ledger.at[l, "amount"],
                *classify_book(ledger.at[l, "amount"])] for l in book_only],
              [11, 13, 22, 13, 22, 46], [date, None, None, money, None, None])

        diff_rows = []
        for b, l in differences:
            gap = round(bank.at[b, "amount"] - ledger.at[l, "amount"], 2)
            note = "Correct the amount in the books"
            if round(abs(gap) * 100) % 9 == 0:
                note += " (difference divisible by 9: typical of two swapped digits)"
            diff_rows.append([d(ledger.at[l, "date"]), ledger.at[l, "ref"], ledger.at[l, "party"],
                              bank.at[b, "amount"], ledger.at[l, "amount"], gap, note])
        table("Differences",
              ["Date", "Reference", "Party", "Bank amount", "Book amount", "Difference", "Note"],
              diff_rows, [11, 13, 22, 13, 13, 12, 62], [date, None, None, money, money, money, None])

        # Reconciliation statement, with formulas over the tables above
        bank_end = float(bank["balance"].iloc[-1])
        book_end = round(opening + ledger["amount"].sum(), 2)
        summary.set_column("A:A", 46)
        summary.set_column("B:B", 16)
        summary.set_column("D:D", 30)
        summary.set_column("E:E", 12)
        summary.write("A1", "Bank reconciliation — October 2026", title)
        summary.write("A2", "Sample company (fictional data)", grey)

        lines = [
            ("Bank side", None, sub),
            ("Ending balance per bank statement", bank_end, None),
            ("+ Deposits in transit", '=SUMIFS(BooksOnly[Amount],BooksOnly[Category],"Deposit in transit")', None),
            ("+ Outstanding payments", '=SUMIFS(BooksOnly[Amount],BooksOnly[Category],"Outstanding payment")', None),
            ("Adjusted bank balance", "=SUM(B5:B7)", "total"),
            ("", None, None),
            ("Book side", None, sub),
            ("Ending balance per books", book_end, None),
            ("+ Bank fees not recorded", '=SUMIFS(BankOnly[Amount],BankOnly[Category],"Bank fee")', None),
            ("+ Interest not recorded", '=SUMIFS(BankOnly[Amount],BankOnly[Category],"Interest earned")', None),
            ("+ Other unrecorded transactions", '=SUMIFS(BankOnly[Amount],BankOnly[Category],"Unrecorded transaction")', None),
            ("+ Corrections of errors in the books", "=SUM(Differences[Difference])", None),
            ("Adjusted book balance", "=SUM(B11:B15)", "total"),
            ("", None, None),
            ("Difference (must be zero)", "=B8-B16", "total"),
        ]
        for i, (label, value, kind) in enumerate(lines, start=3):
            fmt = sub if kind is sub else None
            summary.write(i, 0, label, fmt)
            if value is None:
                continue
            cell_fmt = money_b if kind == "total" else money
            if isinstance(value, str):
                summary.write_formula(i, 1, value, cell_fmt)
            else:
                summary.write_number(i, 1, value, cell_fmt)

        # Same math in Python, to report the status without opening Excel
        adjusted_bank = bank_end + sum(ledger.at[l, "amount"] for l in book_only)
        adjusted_book = (book_end + sum(bank.at[b, "amount"] for b in bank_only)
                         + sum(r[5] for r in diff_rows))
        balanced = round(adjusted_bank - adjusted_book, 2) == 0
        summary.write("A20", "Reconciled: both sides match." if balanced else "Not reconciled: review the tabs.",
                      ok if balanced else bad)

        summary.write("D4", "Transactions", sub)
        counts = [("Bank lines", len(bank)), ("Ledger entries", len(ledger)), ("Matched", len(matched)),
                  ("Bank only", len(bank_only)), ("Books only", len(book_only)), ("Differences", len(differences))]
        for i, (label, n) in enumerate(counts, start=4):
            summary.write(i, 3, label)
            summary.write_number(i, 4, n)
        summary.activate()
    return balanced, adjusted_bank, adjusted_book


def main() -> int:
    OUTPUT.mkdir(exist_ok=True)
    bank, ledger, opening = load()
    matched, differences, bank_only, book_only = reconcile(bank, ledger)
    path = OUTPUT / "bank_reconciliation.xlsx"
    balanced, adj_bank, adj_book = write(bank, ledger, opening, matched, differences, bank_only, book_only, path)
    print(f"Matched {len(matched)} | differences {len(differences)} | bank only {len(bank_only)} "
          f"| books only {len(book_only)}")
    print(f"Adjusted bank {adj_bank:,.2f} | adjusted books {adj_book:,.2f} | reconciled: {balanced}")
    print("Saved to", path)
    return 0 if balanced else 1


if __name__ == "__main__":
    sys.exit(main())
