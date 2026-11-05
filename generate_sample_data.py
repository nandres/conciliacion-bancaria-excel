"""Builds the sample inputs: one month of a fictional company's bank statement and accounting ledger.

The two files disagree the way real ones do:
  - the bank describes transactions differently ("CHECK 5012" vs "CHK-5012"), often without a reference;
  - checks written at month end have not cleared yet, and late deposits are still in transit;
  - the bank charged fees and paid interest that were never recorded in the books;
  - one payment was typed into the books with the wrong amount.

All names and numbers are made up (fixed seed, so the output is always the same).
"""

import csv
import datetime as dt
import random
from pathlib import Path

import openpyxl

INPUT = Path(__file__).resolve().parent / "input"
rnd = random.Random(1026)
OPENING = 48250.00

CUSTOMERS = ["Brightline Media", "Harbor & Pine Studio", "Cedar Valley Clinic", "Summit Ridge Realty",
             "Bluefin Logistics", "Maple Street Bakery", "Ironwood Fitness", "Lakeside Dental"]
VENDORS = ["Oakridge Supply", "Clearpath Internet", "Metro Office Rent", "Quickprint Services",
           "Greenline Utilities", "Atlas Insurance", "Northgate Payroll"]


def day(n: int) -> dt.date:
    return dt.date(2026, 10, 1) + dt.timedelta(days=n)


def build():
    ledger, bank = [], []  # ledger: date, ref, party, amount ; bank: date, description, amount
    invoice, check = 1040, 5010
    for n in range(31):
        date = day(n)
        if date.weekday() >= 5:
            continue
        for _ in range(rnd.randint(1, 3)):  # customer payments received
            invoice += 1
            amount = round(rnd.uniform(350, 4800), 2)
            party = rnd.choice(CUSTOMERS)
            ledger.append([date, f"INV-{invoice}", party, amount, "Customer payment"])
            lag = rnd.randint(0, 2)
            if n + lag <= 30:
                if rnd.random() < 0.55:
                    desc = f"DEPOSIT INV-{invoice} {party.upper()}"
                else:
                    desc = f"ACH CREDIT {party.upper().replace('&', 'AND')}"
                bank.append([day(n + lag), desc, amount])
        if rnd.random() < 0.6:  # vendor payment by check
            check += 1
            amount = -round(rnd.uniform(120, 2600), 2)
            party = rnd.choice(VENDORS)
            ledger.append([date, f"CHK-{check}", party, amount, "Vendor payment (check)"])
            lag = rnd.randint(2, 6)
            if n + lag <= 30:
                bank.append([day(n + lag), f"CHECK {check}", amount])
        if rnd.random() < 0.35:  # vendor payment by ACH
            amount = -round(rnd.uniform(80, 1900), 2)
            party = rnd.choice(VENDORS)
            ref = f"ACH-{rnd.randint(70000, 79999)}"
            ledger.append([date, ref, party, amount, "Vendor payment (ACH)"])
            bank.append([date, f"ACH DEBIT {party.upper()}", amount])

    # Month-end items the bank hasn't processed yet: checks not cashed, a deposit still in transit
    for n, amount, party in [(27, -1840.00, "Metro Office Rent"), (28, -365.75, "Quickprint Services"),
                             (29, -912.30, "Atlas Insurance")]:
        check += 1
        ledger.append([day(n), f"CHK-{check}", party, amount, "Vendor payment (check)"])
    invoice += 1
    ledger.append([day(29), f"INV-{invoice}", "Lakeside Dental", 2750.00, "Customer payment"])

    # Bank-only items the books don't have yet
    bank.append([day(14), "MONTHLY SERVICE FEE", -35.00])
    bank.append([day(21), "WIRE TRANSFER FEE", -25.00])
    bank.append([day(29), "OVERDRAFT PROTECTION FEE", -12.50])
    bank.append([day(30), "INTEREST PAYMENT", 18.42])

    # One payment typed with the wrong amount in the books (two digits swapped)
    for row in ledger:
        if row[4] == "Vendor payment (ACH)" and day(8) <= row[0] <= day(20):
            real = row[3]
            cents = f"{abs(real):.2f}"
            swapped = cents[:-5] + cents[-4] + cents[-5] + cents[-3:]
            if swapped != cents:
                row[3] = -float(swapped)
                break

    ledger.sort(key=lambda r: (r[0], r[1]))
    bank.sort(key=lambda r: r[0])
    return ledger, bank


def write(ledger, bank):
    INPUT.mkdir(exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ledger"
    ws.append(["Date", "Reference", "Party", "Amount", "Type"])
    for row in ledger:
        ws.append(row)
    ws["G1"], ws["H1"] = "Opening balance", OPENING
    wb.save(INPUT / "ledger_october_2026.xlsx")

    with (INPUT / "bank_statement_october_2026.csv").open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["Posting Date", "Description", "Amount", "Balance"])
        balance = OPENING
        for date, desc, amount in bank:
            balance = round(balance + amount, 2)
            w.writerow([date.strftime("%m/%d/%Y"), desc, f"{amount:.2f}", f"{balance:.2f}"])


if __name__ == "__main__":
    write(*build())
    print("Sample inputs written to", INPUT)
