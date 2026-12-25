"""Monthly bank reconciliation: matches a bank statement against the accounting ledger.

Usage: put the bank CSV and the ledger XLSX in `input/` and run `reconcile.bat`.
Result: `output/bank_reconciliation.xlsx`.

Matching, in order:
  1. Same reference (INV-1043, CHECK 5012 = CHK-5012) and same amount.
  2. Same amount and party within 5 days, only if unambiguous on both sides.
  3. Same party within 2 days but a different amount: reported as a difference (likely a typo).
Competing candidates and conflicting references need manual review, even if balances agree.
"""

import re
import sys
from collections import Counter
from pathlib import Path

import openpyxl
import pandas as pd
import xlsxwriter

HERE = Path(__file__).resolve().parent
INPUT, OUTPUT = HERE / "input", HERE / "output"


def extract_ref(description: str) -> str | None:
    description = description.upper()
    if m := re.search(r"\bINV-?(\d+)\b", description):
        return f"INV-{m.group(1)}"
    if m := re.search(r"\b(?:CHECK|CHK)\s*#?-?(\d+)\b", description):
        return f"CHK-{m.group(1)}"
    if m := re.search(r"\bACH-(\d+)\b", description):
        return f"ACH-{m.group(1)}"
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
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    try:
        opening = float(wb.active["H1"].value)
    finally:
        wb.close()
    return bank, ledger, opening


def name_in(party: str, description: str) -> bool:
    if pd.isna(party) or pd.isna(description):
        return False
    def words(text):
        return re.findall(r"[^\W_]+", str(text).upper().replace("&", " AND "))
    key = words(party)
    statement = words(description)
    return bool(key) and any(statement[i:i + len(key)] == key for i in range(len(statement)))


def reference(value):
    if pd.isna(value):
        return ""
    text = str(value).strip().upper()
    return extract_ref(text) or text


def unique_pairs(candidates):
    """Never allocate a transaction when two lines on either side could claim it."""
    bank_counts = Counter(b for b, _ in candidates)
    book_counts = Counter(l for _, l in candidates)
    return [(b, l) for b, l in candidates if bank_counts[b] == book_counts[l] == 1]


def pending_pairs(bank, ledger, bank_ids, book_ids):
    """Show suspected matches without treating them as adjustments."""
    for b in sorted(bank_ids):
        ref = reference(bank.at[b, "ref"])
        for l in sorted(book_ids):
            other = reference(ledger.at[l, "ref"])
            days = abs((ledger.at[l, "date"] - bank.at[b, "date"]).days)
            same_amount = bank.at[b, "amount"] == ledger.at[l, "amount"]
            same_sign = (ledger.at[l, "amount"] > 0) == (bank.at[b, "amount"] > 0)
            if ref and ref == other:
                yield b, l, "Repeated reference"
            elif (same_amount and days <= 5) or (days <= 2 and same_sign and
                    name_in(ledger.at[l, "party"], bank.at[b, "description"])):
                reason = "Conflicting references" if ref and other else "Check party and possible duplicates"
                yield b, l, reason


def reconcile(bank: pd.DataFrame, ledger: pd.DataFrame):
    matched, differences = [], []
    free_bank, free_book = set(bank.index), set(ledger.index)

    bank_refs = {b: reference(bank.at[b, "ref"]) for b in free_bank}
    book_refs = {l: reference(ledger.at[l, "ref"]) for l in free_book}
    # 1. Only a unique, non-empty reference on both sides establishes a pair.
    by_ref = [(b, l) for b in sorted(free_bank) if bank_refs[b]
              for l in sorted(free_book) if book_refs[l] == bank_refs[b]]
    for b, l in unique_pairs(by_ref):
        if bank.at[b, "amount"] == ledger.at[l, "amount"]:
            matched.append((b, l, "Reference"))
        else:
            differences.append((b, l))
        free_bank.discard(b)
        free_book.discard(l)

    # Reserve both sides of repeated references. No fallback may override them.
    blocked_bank = {b for b, _ in by_ref}
    blocked_book = {l for _, l in by_ref}
    # 2. Amount matches. 3. Possible typos. Never use a disputed match as a typo.
    for exact, window in [(True, 5), (False, 2)]:
        candidates = []
        for b in sorted(free_bank - blocked_bank):
            for l in sorted(free_book - blocked_book):
                if bank_refs[b] and book_refs[l]:
                    continue
                bank_amt, book_amt = bank.at[b, "amount"], ledger.at[l, "amount"]
                if (bank_amt > 0) != (book_amt > 0) or bool(bank_amt == book_amt) != exact:
                    continue
                if abs((ledger.at[l, "date"] - bank.at[b, "date"]).days) > window:
                    continue
                if name_in(ledger.at[l, "party"], bank.at[b, "description"]):
                    candidates.append((b, l))
        for b, l in unique_pairs(candidates):
            if exact:
                matched.append((b, l, "Party + amount + date"))
            else:
                differences.append((b, l))
            free_bank.remove(b)
            free_book.remove(l)
        for b, l in candidates:
            blocked_bank.add(b)
            blocked_book.add(l)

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
    pending = list(pending_pairs(bank, ledger, bank_only, book_only))
    review_bank = {b for b, _, _ in pending}
    review_book = {l for _, l, _ in pending}
    review = ("Manual review", "Check the Review sheet before posting any adjustment")
    bank_types = {b: review if b in review_bank else classify_bank(bank.at[b, "description"], bank.at[b, "amount"])
                  for b in bank_only}
    book_types = {l: review if l in review_book else classify_book(ledger.at[l, "amount"]) for l in book_only}
    with xlsxwriter.Workbook(str(path), {"strings_to_formulas": False}) as wb:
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
            rows = [[None if pd.isna(value) else value for value in row] for row in rows]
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
              [13, 42, 13, 15, 24, 15, 25], [date, None, date, None, None, money, None])

        table("Bank only",
              ["Date", "Description", "Amount", "Category", "Action"],
              [[d(bank.at[b, "date"]), bank.at[b, "description"], bank.at[b, "amount"],
                *bank_types[b]] for b in bank_only],
              [13, 42, 15, 26, 58], [date, None, money, None, None])

        table("Books only",
              ["Date", "Reference", "Party", "Amount", "Category", "Action"],
              [[d(ledger.at[l, "date"]), ledger.at[l, "ref"], ledger.at[l, "party"], ledger.at[l, "amount"],
                *book_types[l]] for l in book_only],
              [13, 15, 24, 15, 24, 58], [date, None, None, money, None, None])

        table("Review",
              ["Bank date", "Description", "Bank amount", "Book date", "Book reference", "Party", "Book amount", "Reason"],
              [[d(bank.at[b, "date"]), bank.at[b, "description"], bank.at[b, "amount"], d(ledger.at[l, "date"]),
                ledger.at[l, "ref"], ledger.at[l, "party"], ledger.at[l, "amount"], reason] for b, l, reason in pending],
              [13, 42, 15, 13, 18, 24, 15, 44], [date, None, money, date, None, None, money, None])

        diff_rows = []
        for b, l in differences:
            gap = round(bank.at[b, "amount"] - ledger.at[l, "amount"], 2)
            note = "Check the original amount"
            if round(abs(gap) * 100) % 9 == 0:
                note += " (difference divisible by 9: typical of two swapped digits)"
            diff_rows.append([d(ledger.at[l, "date"]), ledger.at[l, "ref"], ledger.at[l, "party"],
                              bank.at[b, "amount"], ledger.at[l, "amount"], gap, note])
        table("Differences",
              ["Date", "Reference", "Party", "Bank amount", "Book amount", "Difference", "Note"],
              diff_rows, [13, 15, 24, 15, 15, 15, 84], [date, None, None, money, money, money, None])

        # Reconciliation statement, with formulas over the tables above
        bank_end = float(bank["balance"].iloc[-1])
        book_end = round(opening + ledger["amount"].sum(), 2)
        # Cache each formula for viewers that cannot recalculate structured references.
        def subtotal(frame, categories, category):
            return round(sum(float(frame.at[i, "amount"]) for i, (name, _) in categories.items()
                             if name == category), 2)

        cached = {
            6: subtotal(ledger, book_types, "Deposit in transit"),
            7: subtotal(ledger, book_types, "Outstanding payment"),
            12: subtotal(bank, bank_types, "Bank fee"),
            13: subtotal(bank, bank_types, "Interest earned"),
            14: subtotal(bank, bank_types, "Unrecorded transaction"),
            15: round(sum(row[5] for row in diff_rows), 2),
        }
        cached[8] = adjusted_bank = round(bank_end + cached[6] + cached[7], 2)
        cached[16] = adjusted_book = round(book_end + sum(cached[row] for row in range(12, 16)), 2)
        cached[18] = round(adjusted_bank - adjusted_book, 2)
        summary.set_column("A:A", 46)
        summary.set_column("B:B", 16)
        summary.set_column("D:D", 30)
        summary.set_column("E:E", 12)
        summary.write("A1", "Bank reconciliation", title)
        summary.write("A2", f"Statement dates {bank.date.min():%Y-%m-%d} to {bank.date.max():%Y-%m-%d}", grey)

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
            ("+ Proposed corrections to verify", "=SUM(Differences[Difference])", None),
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
                summary.write_formula(i, 1, value, cell_fmt, cached[i + 1])
            else:
                summary.write_number(i, 1, value, cell_fmt)

        balanced = cached[18] == 0 and not pending
        status = "Adjusted balances agree." if balanced else "Not reconciled. Check the differences."
        if pending:
            status = "Manual review required. See Review before recording adjustments."
        summary.write("A20", status, ok if balanced else bad)
        if differences:
            summary.write("A21", "Verify any proposed corrections on the Differences sheet.", grey)

        summary.write("D4", "Transactions", sub)
        counts = [("Bank lines", len(bank)), ("Ledger entries", len(ledger)), ("Matched", len(matched)),
                  ("Bank only", len(bank_only)), ("Books only", len(book_only)), ("Differences", len(differences)),
                  ("Pairs to review", len(pending))]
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
