"""TallyPrime AI Data Analyst.

Reads a company from a TallyPrime running on this PC (ODBC, port 9000), cleans and
analyses it, shows an executive dashboard and exports an Excel report.

Run with:  streamlit run app.py

Sign convention used everywhere, same as Tally: debit is negative, credit is positive.
"""

import html
import io
import ipaddress
import re
import socket
import sqlite3
from datetime import date, datetime, timedelta
from decimal import Decimal

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# Streamlit listens on the whole network by default. The books should stay on this PC,
# so browsers on other machines are refused unless this is changed to True.
ALLOW_OTHER_COMPUTERS = False

DEFAULT_DSN = "TallyODBC64_9000"
DEFAULT_PORT = 9000
DEMO_FROM, DEMO_TO = date(2025, 4, 1), date(2026, 3, 31)

# ---------------------------------------------------------------------------
# Tally's 28 standard groups
# ---------------------------------------------------------------------------
NATURE_GROUPS = {
    "Assets": [
        "Fixed Assets", "Investments", "Current Assets", "Bank Accounts", "Cash-in-Hand",
        "Deposits (Asset)", "Loans & Advances (Asset)", "Stock-in-Hand", "Sundry Debtors",
        "Misc. Expenses (ASSET)",
    ],
    "Liabilities": [
        "Capital Account", "Reserves & Surplus", "Loans (Liability)", "Bank OD A/c",
        "Secured Loans", "Unsecured Loans", "Current Liabilities", "Duties & Taxes",
        "Provisions", "Sundry Creditors", "Suspense A/c", "Branch / Divisions",
    ],
    "Income": ["Sales Accounts", "Direct Incomes", "Indirect Incomes"],
    "Expenses": ["Purchase Accounts", "Direct Expenses", "Indirect Expenses"],
}
GROUP_NATURE = {g: nature for nature, groups in NATURE_GROUPS.items() for g in groups}
UNCLASSIFIED = "Unclassified"
PNL_LEDGER = "Profit & Loss A/c"

# Closing stock is added separately, so Stock-in-Hand is left out of this list.
CURRENT_ASSETS = ["Current Assets", "Bank Accounts", "Cash-in-Hand", "Deposits (Asset)",
                  "Loans & Advances (Asset)", "Sundry Debtors"]
CURRENT_LIABILITIES = ["Current Liabilities", "Duties & Taxes", "Provisions", "Sundry Creditors"]
BORROWINGS = ["Loans (Liability)", "Bank OD A/c", "Secured Loans", "Unsecured Loans"]


def name_key(text):
    return re.sub(r"[^a-z0-9]", "", str(text).lower())


STANDARD_GROUP = {name_key(g): g for g in GROUP_NATURE}
STANDARD_GROUP.update({
    name_key(alias): group for alias, group in {
        "Bank OCC A/c": "Bank OD A/c",
        "Expenses (Direct)": "Direct Expenses",
        "Expenses (Indirect)": "Indirect Expenses",
        "Income (Direct)": "Direct Incomes",
        "Income (Indirect)": "Indirect Incomes",
        "Retained Earnings": "Reserves & Surplus",
    }.items()
})

# Column names vary between Tally versions and queries; each maps to one name used here.
COLUMN_ALIASES = {
    "Name": ["Name", "LedgerName"],
    "Parent": ["Parent", "ParentGroup", "Group"],
    "PrimaryGroup": ["PrimaryGroup"],
    "ReservedName": ["ReservedName"],
    "OpeningBalance": ["OpeningBalance"],
    "ClosingBalance": ["ClosingBalance"],
    "OpeningValue": ["OpeningValue"],
    "ClosingValue": ["ClosingValue"],
    "PartyGSTIN": ["PartyGSTIN", "GSTIN", "GSTRegistrationNumber"],
    "Date": ["Date", "VoucherDate"],
    "VoucherTypeName": ["VoucherTypeName", "VoucherType", "VchType"],
    "VoucherNumber": ["VoucherNumber", "VchNo"],
    "PartyLedgerName": ["PartyLedgerName", "PartyName"],
    "Amount": ["Amount"],
    "Narration": ["Narration"],
    "IsOptional": ["IsOptional"],
    "IsCancelled": ["IsCancelled"],
}
CANONICAL = {name_key(a): canon for canon, aliases in COLUMN_ALIASES.items() for a in aliases}


# ---------------------------------------------------------------------------
# Number formatting (Indian lakh / crore grouping)
# ---------------------------------------------------------------------------
def is_missing(x):
    return x is None or (isinstance(x, (float, np.floating)) and np.isnan(x))


def inr(x, decimals=0):
    if is_missing(x):
        return "n/a"
    whole, _, frac = f"{abs(x):.{decimals}f}".partition(".")
    head, tail = whole[:-3], whole[-3:]
    while head:
        head, tail = head[:-2], head[-2:] + "," + tail
    text = tail + (f".{frac}" if frac else "")
    negative = x < 0 and float(f"{abs(x):.{decimals}f}") != 0
    return f"{'-' if negative else ''}₹{text}"


def inr_short(x):
    if is_missing(x):
        return "n/a"
    sign = "-" if x < 0 else ""
    if abs(x) >= 1e7:
        return f"{sign}₹{abs(x) / 1e7:.2f} Cr"
    if abs(x) >= 1e5:
        return f"{sign}₹{abs(x) / 1e5:.2f} L"
    return inr(x)


def dr_cr(x):
    return "Dr" if x < 0 else "Cr" if x > 0 else ""


def axis_unit(values):
    """Divisor and axis title so chart ticks read in lakh or crore."""
    top = max((abs(v) for v in values), default=0)
    if top >= 1e7:
        return 1e7, "₹ crore"
    if top >= 1e5:
        return 1e5, "₹ lakh"
    return 1, "₹"


# ---------------------------------------------------------------------------
# Reading from Tally
# ---------------------------------------------------------------------------
class TallyError(Exception):
    """A problem the user can fix; the message is shown as is."""


VOUCHER_KEY_COLUMNS = "$Date, $VoucherTypeName, $VoucherNumber, $PartyLedgerName, $Amount"


def connect_tally(dsn, port):
    try:
        import pyodbc
    except ImportError as exc:
        raise TallyError("The pyodbc package is missing. Run: pip install -r requirements.txt") from exc

    try:
        socket.create_connection(("localhost", port), timeout=3).close()
    except OSError as exc:
        raise TallyError(
            f"Nothing is listening on port {port}. Open TallyPrime, load your company, then check "
            "F1 (Help) > Settings > Connectivity: acts as Both or Server, Enable ODBC Yes, "
            f"Port {port}."
        ) from exc

    errors = []
    for conn_str in (f"DSN={dsn}",
                     f"DRIVER={{Tally ODBC Driver64}};SERVER=(local);PORT={port}"):
        try:
            conn = pyodbc.connect(conn_str, autocommit=True, timeout=10)
        except pyodbc.Error as exc:
            errors.append(str(exc))
            continue
        try:
            conn.timeout = 180
        except pyodbc.Error:
            pass  # some driver versions do not support a query timeout
        return conn
    raise TallyError(
        f"Tally is running on port {port} but the ODBC connection failed. Open Windows 'ODBC Data "
        f"Sources (64-bit)' and check the exact DSN name (tried '{dsn}') and that 'Tally ODBC "
        f"Driver64' is on the Drivers tab. Driver message: {errors[0]}"
    )


def run_query(conn, sql):
    cursor = conn.cursor()
    try:
        cursor.execute(sql)
        columns = [c[0] for c in cursor.description]
        rows = [tuple(r) for r in cursor.fetchall()]
    finally:
        cursor.close()
    return pd.DataFrame.from_records(rows, columns=columns)


def first_working_query(conn, queries, notes, accept=lambda df: len(df) > 0):
    for sql in queries:
        try:
            df = run_query(conn, sql)
        except Exception as exc:  # the driver raises several types for an unknown table
            notes.append(f"Not available: {sql} ({str(exc)[:160]})")
            continue
        if accept(df):
            notes.append(f"Read {len(df):,} rows: {sql}")
            return df
        notes.append(f"No usable rows: {sql}")
    return None


def list_tables(conn, notes):
    try:
        cursor = conn.cursor()
        names = sorted({row[2] for row in cursor.tables() if row[2]})
        cursor.close()
        return names
    except Exception as exc:
        notes.append(f"Tally did not list its tables ({str(exc)[:160]})")
        return []


def looks_like_vouchers(df):
    return len(df) > 0 and {"Date", "Amount"} <= set(tidy_columns(df).columns)


def fetch_groups(conn, notes):
    return first_working_query(conn, [
        "SELECT * FROM Groups",
        "SELECT * FROM Group",
        "SELECT $Name, $Parent FROM Groups",
    ], notes)


def fetch_live(dsn, port, fast_vouchers):
    conn = connect_tally(dsn, port)
    notes = []
    try:
        available = list_tables(conn, notes)
        ledger = first_working_query(conn, [
            "SELECT * FROM Ledger",
            "SELECT $Name, $Parent, $OpeningBalance, $ClosingBalance FROM Ledger",
            "SELECT $Name, $Parent, $OpeningBalance, $_ClosingBalance FROM Ledger",
        ], notes)
        if ledger is None:
            raise TallyError("Connected to Tally, but no ledgers came back. Load a company in "
                             "Tally (F3) and fetch again.\n\n" + "\n\n".join(notes))

        tables = {"Ledger": ledger}
        groups = fetch_groups(conn, notes)
        stock = first_working_query(
            conn, ["SELECT * FROM StockItem", "SELECT * FROM StockItems"], notes)

        voucher_tables = ["CompanyVouchers", "RTSAllVouchers", "Voucher", "Vouchers"]
        voucher_tables += [t for t in available
                           if "voucher" in t.lower() and "type" not in t.lower()
                           and t not in voucher_tables]
        selections = [VOUCHER_KEY_COLUMNS, "*"] if fast_vouchers else ["*", VOUCHER_KEY_COLUMNS]
        vouchers = first_working_query(
            conn, [f"SELECT {cols} FROM {t}" for t in voucher_tables for cols in selections],
            notes, accept=looks_like_vouchers)

        for name, df in (("Groups", groups), ("StockItem", stock), ("Vouchers", vouchers)):
            if df is not None:
                tables[name] = df

        company = first_working_query(conn, ["SELECT $Name FROM Company"], notes)
        label = "Company loaded in Tally"
        if company is not None and len(company) == 1:
            label = str(company.iloc[0, 0]).strip() or label
    finally:
        conn.close()
    return {"source": "live", "company": label, "tables": tables, "available": available,
            "notes": notes, "fetched": datetime.now()}


def check_select(sql):
    """Only a single SELECT may be sent to Tally."""
    sql = sql.strip().rstrip(";").strip()
    if not re.match(r"(?is)^select\b", sql) or ";" in sql:
        raise TallyError("Only a single SELECT query is allowed.")
    return sql


def run_custom(sql, base, dsn, port):
    """Run the user's query on Tally, or on the sample tables in demo mode."""
    sql = check_select(sql)
    groups = None
    if base and base["source"] == "demo":
        with sqlite3.connect(":memory:") as db:
            for name, df in base["tables"].items():
                df.to_sql(name, db, index=False)
            try:
                # SQLite reads $Name as a parameter, so quote it as a column name.
                result = pd.read_sql_query(re.sub(r"(\$\w+)", r'"\1"', sql), db)
            except Exception as exc:
                raise TallyError(f"The query failed on the sample data: {exc}") from exc
        groups = base["tables"]["Groups"]
        source, company = "demo", base["company"]
    else:
        conn = connect_tally(dsn, port)
        try:
            result = run_query(conn, sql)
            if detect_kind(result) == "Ledger":
                groups = fetch_groups(conn, [])
        except Exception as exc:
            raise TallyError(f"Tally rejected the query: {exc}") from exc
        finally:
            conn.close()
        source, company = "live", base["company"] if base else "Company loaded in Tally"

    if result.empty:
        raise TallyError("The query ran but returned no rows.")
    tables = {detect_kind(result): result}
    if groups is not None and "Ledger" in tables:
        tables["Groups"] = groups
    return {"source": source, "company": company, "tables": tables, "available": [],
            "notes": [f"Custom query: {sql}"], "fetched": datetime.now(), "custom": sql}


# ---------------------------------------------------------------------------
# Sample company (double-entry, so the figures tie up like real books)
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def demo_bundle():
    rng = np.random.default_rng(42)
    custom_groups = {
        "Debtors - Gujarat": "Sundry Debtors",
        "Debtors - Maharashtra": "Sundry Debtors",
        "Creditors - Local": "Sundry Creditors",
    }
    parents = {
        "Bank Accounts": "Current Assets", "Cash-in-Hand": "Current Assets",
        "Deposits (Asset)": "Current Assets", "Loans & Advances (Asset)": "Current Assets",
        "Stock-in-Hand": "Current Assets", "Sundry Debtors": "Current Assets",
        "Duties & Taxes": "Current Liabilities", "Provisions": "Current Liabilities",
        "Sundry Creditors": "Current Liabilities", "Bank OD A/c": "Loans (Liability)",
        "Secured Loans": "Loans (Liability)", "Unsecured Loans": "Loans (Liability)",
        "Reserves & Surplus": "Capital Account",
    }
    groups = pd.DataFrame(
        [(g, parents.get(g, "Primary")) for g in GROUP_NATURE] + list(custom_groups.items()),
        columns=["$Name", "$Parent"])

    customers = {
        "Kulkarni Electricals": "Debtors - Maharashtra", "Mehta Hardware Mart": "Debtors - Gujarat",
        "Patel Lighting House": "Debtors - Gujarat", "Om Sai Traders": "Debtors - Maharashtra",
        "Bright Future Projects": "Debtors - Maharashtra", "Surat Switchgear Co": "Debtors - Gujarat",
        "Nashik Power Supplies": "Debtors - Maharashtra", "Royal Interiors": "Sundry Debtors",
        "Vadodara Electric Stores": "Debtors - Gujarat", "Shakti Contractors": "Sundry Debtors",
        "Deccan Infra Services": "Debtors - Maharashtra", "Anand Retail LLP": "Debtors - Gujarat",
    }
    suppliers = {
        "Lumina Lights Pvt Ltd": "Sundry Creditors", "Western Cables Ltd": "Sundry Creditors",
        "Precision Switch Works": "Creditors - Local", "Galaxy Fans Industries": "Sundry Creditors",
        "Metro Packaging": "Creditors - Local", "Reliable Wires": "Creditors - Local",
        "Prime Fittings": "Creditors - Local", "National Conduits": "Sundry Creditors",
    }
    opening = {  # name: (group, opening balance; debit negative)
        "Cash": ("Cash-in-Hand", -185000.0),
        "HDFC Bank Current A/c": ("Bank Accounts", -1420000.0),
        "SBI Savings A/c": ("Bank Accounts", -310000.0),
        "Axis Bank OD A/c": ("Bank OD A/c", 900000.0),
        "Office Premises": ("Fixed Assets", -3200000.0),
        "Motor Car": ("Fixed Assets", -860000.0),
        "Furniture & Fixtures": ("Fixed Assets", -350000.0),
        "Computers": ("Fixed Assets", -120000.0),
        "Rent Deposit": ("Deposits (Asset)", -300000.0),
        "Staff Advances": ("Loans & Advances (Asset)", -45000.0),
        "Car Loan - HDFC": ("Secured Loans", 540000.0),
        "Loan from Relative": ("Unsecured Loans", 600000.0),
        "Output CGST": ("Duties & Taxes", 0.0), "Output SGST": ("Duties & Taxes", 0.0),
        "Input CGST": ("Duties & Taxes", 0.0), "Input SGST": ("Duties & Taxes", 0.0),
        "TDS Payable": ("Duties & Taxes", 18000.0),
        "Audit Fees Payable": ("Provisions", 54000.0),
        "Bonus Payable": ("Provisions", 150000.0),
        "Sales - GST 18%": ("Sales Accounts", 0.0),
        "Purchase - GST 18%": ("Purchase Accounts", 0.0),
        "Freight Inward": ("Direct Expenses", 0.0),
        "Loading & Unloading": ("Direct Expenses", 0.0),
        "Salaries & Wages": ("Indirect Expenses", 0.0), "Rent": ("Indirect Expenses", 0.0),
        "Electricity": ("Indirect Expenses", 0.0), "Professional Fees": ("Indirect Expenses", 0.0),
        "Interest on Loan": ("Indirect Expenses", 0.0), "Bank Charges": ("Indirect Expenses", 0.0),
        "Travelling Expenses": ("Indirect Expenses", 0.0), "Depreciation": ("Indirect Expenses", 0.0),
        "Telephone & Internet": ("Indirect Expenses", 0.0),
        "Discount Received": ("Indirect Incomes", 0.0),
        "Interest on Fixed Deposit": ("Indirect Incomes", 0.0),
        "Old Suspense": ("Suspense A/c", 0.0),
    }
    for name, group in customers.items():
        opening[name] = (group, -float(rng.integers(150, 520) * 1000))
    for name, group in suppliers.items():
        opening[name] = (group, float(rng.integers(150, 480) * 1000))

    stock = pd.DataFrame([
        ("LED Bulb 9W", "Lighting", -310000.0, -365000.0),
        ("LED Tube 20W", "Lighting", -275000.0, -298000.0),
        ("Ceiling Fan 48in", "Fans", -420000.0, -512000.0),
        ("Copper Wire 1.5mm", "Cables", -365000.0, -402000.0),
        ("Copper Wire 2.5mm", "Cables", -290000.0, -331000.0),
        ("Modular Switch 6A", "Switchgear", -145000.0, -158000.0),
        ("MCB 32A", "Switchgear", -175000.0, -174000.0),
    ], columns=["$Name", "$Parent", "$OpeningValue", "$ClosingValue"])

    # Capital is the balancing figure of the opening balance sheet.
    total = sum(v for _, v in opening.values()) + stock["$OpeningValue"].sum()
    opening["Proprietor's Capital"] = ("Capital Account", -total)
    opening["Drawings"] = ("Capital Account", 0.0)

    closing = {name: value for name, (_, value) in opening.items()}
    vouchers, counters = [], {}

    def post(day, vtype, party, amount, entries, narration=""):
        assert abs(sum(entries.values())) < 0.01, (vtype, narration)
        for ledger, value in entries.items():
            closing[ledger] += value
        counters[vtype] = counters.get(vtype, 0) + 1
        prefix = "".join(word[0] for word in vtype.split())
        vouchers.append((day, vtype, f"{prefix}/{counters[vtype]:03d}", party, amount, narration))

    def sale(day, party, taxable, narration="Goods sold"):
        tax = round(taxable * 0.09, 2)
        gross = round(taxable + 2 * tax, 2)
        post(day, "Sales", party, -gross, {party: -gross, "Sales - GST 18%": taxable,
                                           "Output CGST": tax, "Output SGST": tax}, narration)

    def purchase(day, party, taxable):
        tax = round(taxable * 0.09, 2)
        gross = round(taxable + 2 * tax, 2)
        post(day, "Purchase", party, gross, {party: gross, "Purchase - GST 18%": -taxable,
                                             "Input CGST": -tax, "Input SGST": -tax}, "Goods purchased")

    bank = "HDFC Bank Current A/c"

    def pay(day, ledger, amount, narration, via=bank):
        post(day, "Payment", ledger, -amount, {ledger: -amount, via: amount}, narration)

    season = [0.85, 0.9, 0.85, 0.8, 0.95, 1.1, 1.35, 1.25, 0.95, 0.95, 1.0, 1.15]
    customer_names, supplier_names = list(customers), list(suppliers)
    weights = np.array([3, 2.5, 2.2, 1.8, 2.6, 1.5, 1.2, 1, 1.4, 1.1, 1, 0.8])
    weights = weights / weights.sum()
    for m in range(12):
        first = date(2025 + (3 + m) // 12, (3 + m) % 12 + 1, 1)
        following = date(first.year + first.month // 12, first.month % 12 + 1, 1)
        last = following - timedelta(days=1)

        def on(d):
            return first + timedelta(days=min(int(d), last.day) - 1)

        for _ in range(18):
            party = customer_names[rng.choice(len(customer_names), p=weights)]
            sale(on(rng.integers(1, 29)), party,
                 float(round(rng.normal(225000, 55000) * season[m], -2)))
        for _ in range(9):
            party = supplier_names[rng.integers(len(supplier_names))]
            purchase(on(rng.integers(1, 26)), party,
                     float(round(rng.normal(385000, 70000) * season[m], -2)))
        for party in customer_names:
            due = -closing[party]
            if due > 50000 and not (party == "Shakti Contractors" and m > 4):
                amount = float(round(due * rng.uniform(0.45, 0.75), -2))
                post(on(rng.integers(10, 29)), "Receipt", party, amount,
                     {party: amount, bank: -amount}, "Received by NEFT")
        for party in supplier_names:
            due = closing[party]
            if due > 50000:
                amount = float(round(due * rng.uniform(0.5, 0.8), -2))
                pay(on(rng.integers(12, 29)), party, amount, "Paid by RTGS")

        salary = float(152000 + 4000 * (m // 4))
        pay(last, "Salaries & Wages", salary, f"Salary for {first:%b %Y}")
        pay(on(5), "Rent", 45000.0, f"Rent for {first:%b %Y}")
        pay(on(12), "Electricity", float(rng.integers(95, 180) * 100), "Electricity bill")
        pay(on(15), "Telephone & Internet", 3200.0, "Broadband and mobile")
        pay(on(18), "Freight Inward", float(rng.integers(180, 360) * 100), "Inward freight")
        pay(on(20), "Loading & Unloading", float(rng.integers(40, 90) * 100), "Hamali", via="Cash")
        pay(on(22), "Travelling Expenses", float(rng.integers(30, 95) * 100), "Travel", via="Cash")
        pay(on(25), "Drawings", 70000.0, "Proprietor drawings")
        post(on(7), "Contra", "Cash", -15000.0, {"Cash": -15000.0, bank: 15000.0}, "Cash withdrawn")
        interest = round(closing["Car Loan - HDFC"] * 0.09 / 12, 2)
        post(on(10), "Payment", "Car Loan - HDFC", -18000.0,
             {"Car Loan - HDFC": -(18000.0 - interest), "Interest on Loan": -interest,
              bank: 18000.0}, "EMI")
        pay(last, "Bank Charges", float(rng.integers(6, 22) * 50), "Bank charges")

        output = round(closing["Output CGST"], 2)
        credit = round(min(output, -closing["Input CGST"]), 2)
        if credit > 0:
            post(last, "Journal", "", 2 * credit,
                 {"Output CGST": -credit, "Output SGST": -credit,
                  "Input CGST": credit, "Input SGST": credit}, "GST set-off")
        payable = round(closing["Output CGST"], 2)
        if payable > 0 and m < 11:
            post(last, "Payment", "Output CGST", -2 * payable,
                 {"Output CGST": -payable, "Output SGST": -payable, bank: 2 * payable}, "GST paid")

    # Items planted so the review checks have something to find.
    sale(date(2026, 3, 20), "Bright Future Projects", 1450000.0, "Project supply, bulk order")
    advance = round(-closing["Anand Retail LLP"] + 85000.0, 2)
    post(date(2026, 3, 30), "Receipt", "Anand Retail LLP", advance,
         {"Anand Retail LLP": advance, bank: -advance}, "Advance received")
    overpaid = round(closing["Metro Packaging"] + 42000.0, 2)
    pay(date(2026, 3, 30), "Metro Packaging", overpaid, "Paid, includes advance")
    for _ in range(2):
        pay(date(2026, 2, 14), "Professional Fees", 60000.0, "Legal consultation")
    post(date(2026, 3, 31), "Journal", "", 378408.0,
         {"Depreciation": -378408.0, "Office Premises": 160000.0, "Motor Car": 129000.0,
          "Furniture & Fixtures": 34873.0, "Computers": 54535.0}, "Depreciation for FY 2025-26")
    post(date(2026, 3, 31), "Journal", "", 31000.0,
         {"Electricity": -31000.0, "Audit Fees Payable": 31000.0}, "Year-end provision")
    post(date(2026, 3, 31), "Receipt", "Interest on Fixed Deposit", 24500.0,
         {"Interest on Fixed Deposit": 24500.0, "SBI Savings A/c": -24500.0}, "Interest credited")
    post(date(2026, 3, 31), "Journal", "Lumina Lights Pvt Ltd", -36000.0,
         {"Lumina Lights Pvt Ltd": -36000.0, "Discount Received": 36000.0}, "Turnover discount")

    # Untidy text, as found in real exports, for the cleaning step to fix.
    parties = {**customers, **suppliers}
    rows = []
    for i, (name, (group, open_value)) in enumerate(opening.items()):
        value = round(closing[name], 2)
        shown = value
        if i % 5 == 0 and value:
            shown = f"{inr(abs(value), 2).replace('₹', '₹ ')} {dr_cr(value)}"
        gstin = None
        if name in parties and name not in ("Royal Interiors", "Reliable Wires"):
            state = "24" if "Gujarat" in group else "27"
            gstin = f"{state}ABCDE{1000 + i}F1Z{i % 10}"
        rows.append((f" {name} " if i % 9 == 4 else name, group, open_value or None,
                     shown if value else None, gstin))
    rows.append(rows[6])
    ledger = pd.DataFrame(
        rows, columns=["$Name", "$Parent", "$OpeningBalance", "$ClosingBalance", "$PartyGSTIN"])

    vouchers.sort(key=lambda v: v[0])
    voucher_df = pd.DataFrame(vouchers, columns=["$Date", "$VoucherTypeName", "$VoucherNumber",
                                                 "$PartyLedgerName", "$Amount", "$Narration"])
    voucher_df["$Date"] = [d.strftime("%d-%b-%Y") if i % 7 == 0 else d.strftime("%Y%m%d")
                           for i, d in enumerate(voucher_df["$Date"])]
    voucher_df["$PartyLedgerName"] = voucher_df["$PartyLedgerName"].replace("", None)

    tables = {"Ledger": ledger, "Groups": groups, "StockItem": stock, "Vouchers": voucher_df}
    return {"source": "demo", "company": "Sample Trading Co (Demo)", "tables": tables,
            "available": list(tables), "notes": ["Built-in sample data, not from Tally."],
            "fetched": datetime.now()}


# ---------------------------------------------------------------------------
# Cleaning
# ---------------------------------------------------------------------------
AMOUNT_COLUMN = re.compile(r"(balance|amount|value|debit|credit|total|turnover)", re.I)
SIGNED_COLUMN = re.compile(r"(balance|amount)", re.I)
DATE_COLUMN = re.compile(r"date", re.I)
# The analysis relies on these, so they are always converted, however untidy the content.
REQUIRED_AMOUNTS = {"OpeningBalance", "ClosingBalance", "OpeningValue", "ClosingValue", "Amount"}
CONTROL_CHARS = re.compile(r"[\x00-\x1f\x7f]")


def tidy_columns(df):
    """Drop Tally's $ prefixes, unify known names and keep every column name unique."""
    seen, names = {}, []
    for col in df.columns:
        base = str(col).strip().lstrip("$_").strip() or "Column"
        base = CANONICAL.get(name_key(base), base)
        seen[base] = seen.get(base, 0) + 1
        names.append(base if seen[base] == 1 else f"{base}_{seen[base]}")
    out = df.copy()
    out.columns = names
    for canon in COLUMN_ALIASES:  # e.g. $ClosingBalance is empty but $_ClosingBalance is filled
        twin = f"{canon}_2"
        if canon in out and twin in out and out[canon].isna().all():
            out[canon] = out[twin]
    return out


def detect_kind(df):
    cols = set(tidy_columns(df).columns)
    if {"Date", "Amount"} <= cols:
        return "Vouchers"
    if {"Name", "ClosingBalance"} <= cols and cols & {"Parent", "PrimaryGroup"}:
        return "Ledger"
    return "Custom Query"


def parse_amount(value):
    """Return (number, had a Dr/Cr marker). None as the number means it is not an amount."""
    if value is None or value is pd.NaT:
        return np.nan, False
    if isinstance(value, (bool, np.bool_)):
        return None, False
    if isinstance(value, (int, float, np.number, Decimal)):
        return float(value), False
    text = str(value).strip()
    if not text:
        return np.nan, False
    marker = re.search(r"(?i)(dr|cr)\.?$", text)
    if marker:
        text = text[:marker.start()]
    text = re.sub(r"(?i)₹|\brs\b\.?|\binr\b|[,\s]", "", text)
    negative = text.startswith(("-", "(")) or text.endswith("-")
    text = text.strip("-()")
    if not re.fullmatch(r"\d+(\.\d*)?|\.\d+", text):
        return None, False
    number = -float(text) if negative else float(text)
    if marker and marker.group(1).lower() == "dr":
        number = -number
    return number, bool(marker)


def parse_date(value):
    if value is None or value is pd.NaT or (isinstance(value, float) and np.isnan(value)):
        return pd.NaT
    if isinstance(value, (date, datetime, pd.Timestamp)):
        return pd.Timestamp(value)
    text = re.sub(r"\.0$", "", str(value).strip())  # 20250401 may arrive as a number
    for fmt in ("%Y%m%d", "%Y-%m-%d", "%d-%b-%Y", "%d-%b-%y", "%d-%m-%Y", "%d/%m/%Y",
                "%d-%m-%y", "%d/%m/%y", "%d %b %Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return pd.Timestamp(datetime.strptime(text, fmt))
        except ValueError:
            continue
    return pd.NaT


def clean_table(raw, table, debit_positive):
    """Return the cleaned table, a log of every fix, and records that need review."""
    df = tidy_columns(raw).reset_index(drop=True)
    log, issues = [], []

    def record(column, fix, count):
        if count:
            log.append({"Table": table, "Column": column, "Fix": fix, "Records": int(count)})

    renamed = sum(str(a) != b for a, b in zip(raw.columns, df.columns))
    record("(column names)", "Standardised column names (removed Tally's $ prefix)", renamed)

    for col in df.columns:
        if df[col].dtype.kind in "biufM":
            continue
        is_text = df[col].map(lambda v: isinstance(v, str))
        if not is_text.any():
            continue
        before = df.loc[is_text, col]
        # Tally marks built-in names with control characters.
        after = before.map(lambda v: re.sub(r"\s+", " ", CONTROL_CHARS.sub(" ", v)).strip())
        record(col, "Trimmed extra spaces and hidden characters", (before != after).sum())
        blank = after == ""
        record(col, "Converted blank text to missing", blank.sum())
        df[col] = df[col].astype(object)
        df.loc[is_text, col] = after.where(~blank, None)

    empty = [c for c in df.columns if df[c].isna().all() and c not in COLUMN_ALIASES]
    record("(whole columns)", "Dropped columns with no data at all", len(empty))
    df = df.drop(columns=empty)

    def describe(row):
        parts = [str(row[c]) for c in ("Name", "VoucherNumber", "PartyLedgerName")
                 if c in df and pd.notna(row[c])]
        return " / ".join(parts) or f"Row {row.name + 1}"

    for col in df.columns:
        base = re.sub(r"_\d+$", "", col)
        if AMOUNT_COLUMN.search(base):
            original = df[col]
            parsed = [parse_amount(v) for v in original]
            filled = original.notna().sum()
            good = sum(n is not None and not np.isnan(n) for n, _ in parsed)
            if base not in REQUIRED_AMOUNTS and (not filled or good / filled < 0.8):
                continue  # quantities such as "100 Nos" stay as text
            record(col, "Converted currency text (₹, commas, Dr/Cr) to numbers",
                   original.map(lambda v: isinstance(v, str)).sum())
            record(col, "Set debit to negative and credit to positive from Dr/Cr text",
                   sum(marked for _, marked in parsed))
            bad = [i for i, (n, _) in enumerate(parsed) if n is None]
            for i in bad:
                issues.append({"Source": table, "Record": describe(df.loc[i]),
                               "Check": "Unreadable amount",
                               "Detail": f"{col} contains '{original[i]}'", "Amount": np.nan})
            record(col, "Unreadable amount set to zero and flagged", len(bad))
            values = pd.Series([np.nan if n is None else n for n, _ in parsed], index=df.index)
            if debit_positive and SIGNED_COLUMN.search(base) and table in ("Ledger", "Vouchers"):
                unmarked = pd.Series([not marked for _, marked in parsed], index=df.index)
                flip = unmarked & values.notna() & (values != 0)
                values = values.where(~flip, -values)
                record(col, "Reversed the sign (debit was positive)", flip.sum())
            record(col, "Empty amount set to zero (Tally leaves nil balances empty)",
                   values.isna().sum() - len(bad))
            df[col] = values.fillna(0.0)
        elif DATE_COLUMN.search(base) and (base == "Date" or df[col].dtype.kind not in "biuf"):
            filled = df[col].notna()
            parsed_dates = pd.to_datetime(df[col].map(parse_date))
            if base != "Date" and (not filled.any()
                                   or parsed_dates.notna().sum() / filled.sum() < 0.6):
                continue
            record(col, "Standardised dates",
                   df.loc[filled, col].map(lambda v: isinstance(v, str)).sum())
            for i in df.index[filled & parsed_dates.isna()]:
                issues.append({"Source": table, "Record": describe(df.loc[i]),
                               "Check": "Unreadable date",
                               "Detail": f"{col} contains '{df.at[i, col]}'", "Amount": np.nan})
            df[col] = parsed_dates

    if table == "Ledger":
        # Ledger names are unique in Tally, so a repeated identical row is an export error.
        # Repeated voucher rows may be genuine; those are flagged for review, never removed.
        repeated = df.duplicated()
        record("(whole rows)", "Removed repeated identical ledger rows", repeated.sum())
        df = df[~repeated].reset_index(drop=True)
        for col in ("Name", "Parent"):
            if col in df:
                missing = df[col].isna()
                for i in df.index[missing]:
                    issues.append({"Source": table, "Record": describe(df.loc[i]),
                                   "Check": "Missing data", "Detail": f"{col} is empty",
                                   "Amount": float(df.at[i, "ClosingBalance"])
                                   if "ClosingBalance" in df else np.nan})
                record(col, "Empty value labelled 'Not specified'", missing.sum())
                df[col] = df[col].fillna("Not specified")

    if table == "Vouchers":
        for col, word in (("IsCancelled", "cancelled"), ("IsOptional", "optional")):
            if col in df:
                drop = df[col].map(lambda v: str(v).strip().lower() in ("yes", "true", "1", "1.0"))
                record(col, f"Left out {word} vouchers", drop.sum())
                df = df[~drop].reset_index(drop=True)
    return df, log, issues


def classify_ledgers(ledger, groups):
    """Add the standard Tally group by walking up the group tree from each ledger."""
    parent_of, reserved = {}, {}
    if groups is not None and {"Name", "Parent"} <= set(groups.columns):
        for row in groups.to_dict("records"):
            if pd.notna(row["Name"]):
                parent_of[row["Name"]] = row["Parent"]
                if pd.notna(row.get("ReservedName")):
                    reserved[row["Name"]] = row["ReservedName"]

    def resolve(start):
        visited = set()
        while isinstance(start, str) and start not in visited:
            visited.add(start)
            hit = (STANDARD_GROUP.get(name_key(start))
                   or STANDARD_GROUP.get(name_key(reserved.get(start, ""))))
            if hit:
                return hit
            start = parent_of.get(start)
        return None

    def group_for(row):
        if name_key(row["Name"]) == name_key(PNL_LEDGER):
            return PNL_LEDGER
        return resolve(row.get("Parent")) or resolve(row.get("PrimaryGroup")) or UNCLASSIFIED

    out = ledger.copy()
    out["StandardGroup"] = [group_for(r) for r in out.to_dict("records")]
    out["Nature"] = out["StandardGroup"].map(GROUP_NATURE).fillna("Other")
    out["DrCr"] = out["ClosingBalance"].map(dr_cr)
    out["AbsBalance"] = out["ClosingBalance"].abs()
    return out


@st.cache_data(show_spinner="Cleaning the data...", max_entries=4)
def clean_all(tables, debit_positive):
    cleaned, log, issues = {}, [], []
    for name, raw in tables.items():
        cleaned[name], table_log, table_issues = clean_table(raw, name, debit_positive)
        log += table_log
        issues += table_issues
    if "Ledger" in cleaned:
        cleaned["Ledger"] = classify_ledgers(cleaned["Ledger"], cleaned.get("Groups"))
    return (cleaned, pd.DataFrame(log, columns=["Table", "Column", "Fix", "Records"]),
            pd.DataFrame(issues, columns=["Source", "Record", "Amount", "Check", "Detail"]))


# ---------------------------------------------------------------------------
# Analysis
# ---------------------------------------------------------------------------
def ratio(top, bottom):
    return top / bottom if bottom else None


def compute_kpis(ledger, stock, days):
    """Company figures as a reader expects them: positive means the normal direction."""
    closing = ledger.groupby("StandardGroup")["ClosingBalance"].sum()

    def credit(*groups):
        return float(sum(closing.get(g, 0.0) for g in groups))

    def debit(*groups):
        return 0.0 - credit(*groups)

    in_hand = ledger[ledger["StandardGroup"] == "Stock-in-Hand"]
    if stock is not None and "ClosingValue" in stock and stock["ClosingValue"].abs().sum() > 0:
        closing_stock = abs(float(stock["ClosingValue"].sum()))
        opening_stock = abs(float(stock["OpeningValue"].sum())) if "OpeningValue" in stock else 0.0
        stock_source = "stock items"
    else:
        closing_stock = 0.0 - float(in_hand["ClosingBalance"].sum())
        opening_stock = (0.0 - float(in_hand["OpeningBalance"].sum())
                         if "OpeningBalance" in in_hand else 0.0)
        stock_source = "Stock-in-Hand ledgers" if len(in_hand) else "no stock found"

    k = {
        "cash": debit("Cash-in-Hand"), "bank": debit("Bank Accounts"), "od": credit("Bank OD A/c"),
        "sales": credit("Sales Accounts"), "purchases": debit("Purchase Accounts"),
        "direct_exp": debit("Direct Expenses"), "indirect_exp": debit("Indirect Expenses"),
        "direct_inc": credit("Direct Incomes"), "indirect_inc": credit("Indirect Incomes"),
        "opening_stock": opening_stock, "closing_stock": closing_stock, "stock_source": stock_source,
        "receivables": debit("Sundry Debtors"), "payables": credit("Sundry Creditors"),
        "duties": credit("Duties & Taxes"), "borrowings": credit(*BORROWINGS),
        "fixed_assets": debit("Fixed Assets"),
        "current_assets": debit(*CURRENT_ASSETS) + closing_stock,
        "current_liabilities": credit(*CURRENT_LIABILITIES),
    }
    k["net_liquidity"] = k["cash"] + k["bank"] - k["od"]
    k["gross_profit"] = (k["sales"] + k["direct_inc"] + closing_stock
                         - opening_stock - k["purchases"] - k["direct_exp"])
    k["net_profit"] = k["gross_profit"] + k["indirect_inc"] - k["indirect_exp"]
    k["working_capital"] = k["current_assets"] - k["current_liabilities"]

    liabilities = k["current_liabilities"] if k["current_liabilities"] > 0 else 0
    sales = k["sales"] if k["sales"] > 0 else 0
    k["current_ratio"] = ratio(k["current_assets"], liabilities)
    k["quick_ratio"] = ratio(k["current_assets"] - closing_stock, liabilities)
    for key, top in (("gp_margin", "gross_profit"), ("np_margin", "net_profit"),
                     ("stock_to_sales", "closing_stock")):
        value = ratio(k[top], sales)
        k[key] = None if value is None else value * 100
    dso = ratio(k["receivables"], sales)
    k["dso"] = None if dso is None else dso * days
    return k


def group_totals(ledger):
    g = ledger.groupby(["StandardGroup", "Nature"])["ClosingBalance"]
    out = pd.DataFrame({
        "Ledgers": g.size(),
        "Debit": g.apply(lambda s: -s[s < 0].sum()) + 0.0,
        "Credit": g.apply(lambda s: s[s > 0].sum()) + 0.0,
        "Net": g.sum(),
    }).reset_index()
    out["DrCr"] = out["Net"].map(dr_cr)
    out["Net"] = out["Net"].abs()
    return out.rename(columns={"StandardGroup": "Group"}).sort_values(
        "Net", ascending=False, ignore_index=True)


def upper_limit(values, method):
    """Value above which an amount is unusually large, or None if it cannot be judged."""
    values = values[values > 0]
    if len(values) < 6:
        return None
    if method == "IQR":
        q1, q3 = values.quantile([0.25, 0.75])
        spread = q3 - q1
        return q3 + 1.5 * spread if spread > 0 else 1.5 * q3
    deviation = values.std(ddof=0)
    return values.mean() + 3 * deviation if deviation > 0 else None


def find_anomalies(tables, issues, method):
    found = issues.to_dict("records")

    def add(source, record, check, detail, amount):
        found.append({"Source": source, "Record": record, "Check": check, "Detail": detail,
                      "Amount": amount})

    ledger = tables.get("Ledger")
    if ledger is not None:
        for group, rows in ledger.groupby("StandardGroup"):
            limit = upper_limit(rows["AbsBalance"], method)
            if limit is None or group == PNL_LEDGER:
                continue
            for row in rows[rows["AbsBalance"] > limit].itertuples():
                add("Ledger", row.Name, "Unusually large balance",
                    f"{group}: above {inr(limit)}, the {method} limit for this group",
                    row.ClosingBalance)
        wrong_side = {
            "Sundry Debtors": (1, "Debtor with a credit balance (advance or misposting)"),
            "Sundry Creditors": (-1, "Creditor with a debit balance (advance or misposting)"),
            "Cash-in-Hand": (1, "Cash balance is negative"),
            "Bank Accounts": (1, "Bank account is overdrawn"),
        }
        for group, (sign, detail) in wrong_side.items():
            rows = ledger[(ledger["StandardGroup"] == group)
                          & (ledger["ClosingBalance"] * sign > 0.005)]
            for row in rows.itertuples():
                add("Ledger", row.Name, "Balance on the wrong side", detail, row.ClosingBalance)
        if "PartyGSTIN" in ledger and ledger["PartyGSTIN"].notna().any():
            rows = ledger[ledger["StandardGroup"].isin(["Sundry Debtors", "Sundry Creditors"])
                          & ledger["PartyGSTIN"].isna()]
            for row in rows.itertuples():
                add("Ledger", row.Name, "Missing data", "Party has no GSTIN (fine if unregistered)",
                    row.ClosingBalance)
        keys = ledger["Name"].map(name_key)
        for row in ledger[keys.duplicated(keep=False) & (keys != "")].itertuples():
            add("Ledger", row.Name, "Possible duplicate ledger",
                "Another ledger has almost the same name", row.ClosingBalance)

    vouchers = tables.get("Vouchers")
    if vouchers is not None:
        v = vouchers.copy()
        for col in ("VoucherTypeName", "VoucherNumber", "PartyLedgerName"):
            if col not in v:
                v[col] = None
        v["Type"] = v["VoucherTypeName"].fillna("Voucher").astype(str)
        v["Size"] = v["Amount"].abs()

        def label(row):
            parts = [row.Type, row.VoucherNumber, row.PartyLedgerName]
            day = f"{row.Date:%d-%b-%Y}" if pd.notna(row.Date) else "no date"
            return " / ".join(str(p) for p in parts if pd.notna(p)) + f" ({day})"

        for vtype, rows in v.groupby("Type"):
            limit = upper_limit(rows["Size"], method)
            if limit is None:
                continue
            for row in rows[rows["Size"] > limit].itertuples():
                add("Vouchers", label(row), "Unusually large transaction",
                    f"{vtype}: above {inr(limit)}, the {method} limit for this type", row.Amount)
        same = ["Date", "Type", "PartyLedgerName", "Amount"]
        repeats = v[v["PartyLedgerName"].notna() & (v["Size"] > 0)
                    & v.duplicated(same, keep=False)]
        for row in repeats.itertuples():
            add("Vouchers", label(row), "Possible duplicate entry",
                "Same date, type, party and amount as another voucher", row.Amount)
        if vouchers.get("PartyLedgerName") is not None:
            needs_party = v["Type"].map(lambda t: voucher_class(t)[0] in ("Sales", "Purchases"))
            for row in v[needs_party & v["PartyLedgerName"].isna()].itertuples():
                add("Vouchers", label(row), "Missing data", "Party name is empty", row.Amount)

    other = tables.get("Custom Query")
    if other is not None:
        for col in other.select_dtypes("number").columns:
            limit = upper_limit(other[col].abs(), method)
            if limit is None:
                continue
            for i in other.index[other[col].abs() > limit]:
                add("Custom Query", f"Row {i + 1}: {other.iloc[i, 0]}", "Unusually large value",
                    f"{col}: above {limit:,.2f} ({method})", float(other.at[i, col]))
    return pd.DataFrame(found, columns=["Source", "Record", "Amount", "Check", "Detail"])


def voucher_class(vtype):
    """Map a voucher type name to (series, sign). Custom names work if they contain the word."""
    t = str(vtype).lower()
    if any(w in t for w in ("order", "quotation", "memo", "delivery", "receipt note", "rejection")):
        return "Other", 0
    if "credit note" in t:
        return "Sales", -1
    if "debit note" in t:
        return "Purchases", -1
    for word, series in (("sale", "Sales"), ("purchase", "Purchases"),
                         ("receipt", "Receipts"), ("payment", "Payments")):
        if word in t:
            return series, 1
    return "Other", 0


def with_series(vouchers):
    v = vouchers[vouchers["Date"].notna()].copy()
    types = v["VoucherTypeName"] if "VoucherTypeName" in v else pd.Series("", index=v.index)
    classes = types.map(voucher_class)
    v["Series"] = classes.map(lambda c: c[0])
    v["Value"] = v["Amount"].abs() * classes.map(lambda c: c[1])
    return v


def monthly_trend(vouchers, start, end):
    v = with_series(vouchers)
    v = v[(v["Date"].dt.date >= start) & (v["Date"].dt.date <= end) & (v["Series"] != "Other")]
    if v.empty:
        return None
    table = v.pivot_table(index=v["Date"].dt.to_period("M"), columns="Series", values="Value",
                          aggfunc="sum", fill_value=0.0)
    months = pd.period_range(table.index.min(), table.index.max(), freq="M")
    order = [c for c in ("Sales", "Purchases", "Receipts", "Payments") if c in table]
    return table.reindex(months, fill_value=0.0)[order]


AGE_BUCKETS = ["0-30 days", "31-90 days", "91-180 days", "Over 180 days", "Not matched to an invoice"]


def ageing(ledger, vouchers, as_on, receivable=True):
    """Estimate ageing: the balance is assumed to be the party's most recent invoices."""
    group, series = (("Sundry Debtors", "Sales") if receivable else ("Sundry Creditors", "Purchases"))
    parties = ledger[ledger["StandardGroup"] == group]
    balances = parties.set_index("Name")["ClosingBalance"] * (-1 if receivable else 1)
    balances = balances[balances > 0.005]
    v = with_series(vouchers)
    if balances.empty or "PartyLedgerName" not in v:
        return None
    v = v[(v["Series"] == series) & (v["Value"] > 0) & (v["Date"].dt.date <= as_on)]
    invoices = dict(tuple(v.sort_values("Date", ascending=False).groupby("PartyLedgerName")))
    rows = []
    for party, balance in balances.items():
        buckets, left = dict.fromkeys(AGE_BUCKETS, 0.0), balance
        for day, value in (invoices[party][["Date", "Value"]].itertuples(index=False)
                           if party in invoices else ()):
            if left <= 0:
                break
            age, part = (as_on - day.date()).days, min(left, value)
            slot = 0 if age <= 30 else 1 if age <= 90 else 2 if age <= 180 else 3
            buckets[AGE_BUCKETS[slot]] += part
            left -= part
        buckets[AGE_BUCKETS[4]] = max(left, 0.0)
        rows.append({"Party": party, "Balance": balance, **buckets})
    return pd.DataFrame(rows).sort_values("Balance", ascending=False, ignore_index=True)


# ---------------------------------------------------------------------------
# Excel report
# ---------------------------------------------------------------------------
MONEY_FORMAT = '"₹"#,##0.00;[Red]-"₹"#,##0.00'
HEADER_FILL = PatternFill("solid", fgColor="16365C")
HEADER_FONT = Font(bold=True, color="FFFFFF")


def put(ws, row, col, value, number_format=None, bold=False):
    if isinstance(value, (pd.Timestamp, datetime)):
        value = None if pd.isna(value) else value.to_pydatetime() if isinstance(value, pd.Timestamp) else value
        number_format = number_format or "dd-mmm-yyyy"
    elif isinstance(value, np.generic):
        value = value.item()
    elif isinstance(value, Decimal):
        value = float(value)
    elif value is not None and not isinstance(value, (str, int, float, bool, date)):
        value = None if value is pd.NaT or value is pd.NA else str(value)
    if isinstance(value, float) and not np.isfinite(value):
        value = None
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)
    cell = ws.cell(row=row, column=col, value=value)
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"  # a ledger name must never run as a formula
    if number_format and value is not None and not isinstance(value, str):
        cell.number_format = number_format
    if bold:
        cell.font = Font(bold=True)
    return cell


def put_table(ws, top, df, money=()):
    for c, name in enumerate(df.columns, 1):
        cell = put(ws, top, c, str(name))
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for r, row in enumerate(df.itertuples(index=False, name=None), top + 1):
        for c, value in enumerate(row, 1):
            put(ws, r, c, value, MONEY_FORMAT if df.columns[c - 1] in money else None)
    return top + len(df) + 1


def fit_columns(ws, first_row=1):
    widths = {}
    for row in ws.iter_rows(min_row=first_row):
        for cell in row:
            if cell.value is None:
                continue
            length = len(str(cell.value))
            if isinstance(cell.value, float):
                length = len(f"{cell.value:,.2f}") + 2
            elif isinstance(cell.value, datetime):
                length = 12
            widths[cell.column] = max(widths.get(cell.column, 0), length)
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = min(max(width + 3, 11), 70)


def kpi_rows(k):
    """(label, value, kind) for the report."""
    return [
        ("Cash-in-Hand", k["cash"], "money"), ("Bank Accounts", k["bank"], "money"),
        ("Bank OD / OCC Utilisation", k["od"], "money"),
        ("Net Available Liquidity", k["net_liquidity"], "money"),
        ("Total Sales", k["sales"], "money"), ("Purchases", k["purchases"], "money"),
        ("Direct Expenses", k["direct_exp"], "money"),
        ("Indirect Expenses", k["indirect_exp"], "money"),
        ("Direct Incomes", k["direct_inc"], "money"),
        ("Indirect Incomes", k["indirect_inc"], "money"),
        ("Opening Stock", k["opening_stock"], "money"),
        ("Closing Stock", k["closing_stock"], "money"),
        ("Gross Profit / (Loss)", k["gross_profit"], "money"),
        ("Net Profit / (Loss)", k["net_profit"], "money"),
        ("Total Receivables", k["receivables"], "money"),
        ("Total Payables", k["payables"], "money"),
        ("Duties & Taxes (payable)", k["duties"], "money"),
        ("Loans & Borrowings (incl. OD)", k["borrowings"], "money"),
        ("Fixed Assets", k["fixed_assets"], "money"),
        ("Net Working Capital", k["working_capital"], "money"),
        ("Current Ratio", k["current_ratio"], "0.00"), ("Quick Ratio", k["quick_ratio"], "0.00"),
        ("Gross Profit Margin %", k["gp_margin"], "0.00"),
        ("Net Profit Margin %", k["np_margin"], "0.00"),
        ("Average Receivable Days (DSO)", k["dso"], "0"),
        ("Inventory to Sales %", k["stock_to_sales"], "0.00"),
    ]


@st.cache_data(show_spinner="Preparing the Excel report...", max_entries=4)
def build_excel(heading, kpis, groups, data, anomalies):
    wb = Workbook()
    ws = wb.active
    ws.title = "Executive_Summary"
    for r, (label, value) in enumerate(heading, 1):
        put(ws, r, 1, label, bold=True)
        put(ws, r, 2, value)
    ws["A1"].font = Font(bold=True, size=14, color="16365C")
    row = len(heading) + 2
    if kpis:
        for c, name in enumerate(("Key figure", "Value"), 1):
            cell = put(ws, row, c, name)
            cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        for label, value, kind in kpis:
            row += 1
            put(ws, row, 1, label)
            put(ws, row, 2, "n/a" if value is None else value,
                MONEY_FORMAT if kind == "money" else kind).alignment = Alignment(horizontal="right")
        row += 2
    if groups is not None:
        put(ws, row, 1, "Group totals", bold=True)
        put_table(ws, row + 1, groups, ("Debit", "Credit", "Net"))
    elif not kpis:
        put(ws, row, 1, "Summary statistics", bold=True)
        numeric = data.select_dtypes("number")
        if numeric.shape[1]:
            put_table(ws, row + 1, numeric.describe().T.reset_index(names="Column"))
    fit_columns(ws, 2)

    ws = wb.create_sheet("Cleaned_Ledger_Data")
    money = [c for c in data.select_dtypes("number").columns if AMOUNT_COLUMN.search(c)]
    put_table(ws, 1, data, money)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    fit_columns(ws)

    ws = wb.create_sheet("Anomalies_Flagged")
    put_table(ws, 1, anomalies, ("Amount",))
    if anomalies.empty:
        put(ws, 2, 1, "Nothing was flagged.")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    fit_columns(ws)

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


# ---------------------------------------------------------------------------
# Display helpers
# ---------------------------------------------------------------------------
LIGHT = {"one": "#257de0", "two": "#f47230", "good": "#006c10", "bad": "#b91c1c", "ink": "#191919",
         "muted": "#666666", "grid": "#e7e7e7", "axis": "#c2c2c2", "surface": "#ffffff",
         "tile": "#2370cd"}
DARK = {"one": "#338ced", "two": "#e76624", "good": "#53c556", "bad": "#eb6263", "ink": "#efefef",
        "muted": "#9c9c9c", "grid": "#303030", "axis": "#474747", "surface": "#0e1117",
        "tile": "#2370cd"}


def theme_colors():
    try:
        return DARK if st.context.theme.type == "dark" else LIGHT
    except AttributeError:
        return LIGHT


def plain(text):
    """Escape a name so Markdown does not treat * _ $ and similar as formatting."""
    return re.sub(r"([\\`*_{}\[\]()#+!$~|<>:&-])", r"\\\1", str(text))


def show(df, money=(), height=None):
    """Table with lakh/crore grouping. Very large tables skip the styling to stay fast."""
    view = df.copy()
    for col in view.columns:
        if view[col].dtype == object:
            view[col] = view[col].map(lambda v: None if is_missing(v) else str(v))
        elif view[col].dtype.kind == "M":
            view[col] = view[col].dt.date
    options = {"hide_index": True, "width": "stretch"}
    if height:
        options["height"] = height
    money = [c for c in money if c in view]
    if view.size <= 40_000 and money:
        view = view.style.format({c: lambda v: "" if is_missing(v) else inr(v, 2) for c in money})
    st.dataframe(view, **options)


def draw(fig, colors, height, key):
    fig.update_layout(
        height=height, margin=dict(l=8, r=16, t=8, b=48), paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="system-ui, 'Segoe UI', sans-serif", size=13, color=colors["muted"]),
        legend=dict(orientation="h", y=1.02, yanchor="bottom", x=0, title=None),
        hoverlabel=dict(bgcolor=colors["surface"], font_color=colors["ink"],
                        bordercolor=colors["axis"]),
    )
    st.plotly_chart(fig, width="stretch", theme=None, key=key, config={"displayModeBar": False})


def bar_chart(labels, values, colors, key, series=None):
    """Horizontal bars, largest on top. `series` gives a Dr/Cr split with a legend."""
    divisor, unit = axis_unit(values)
    frame = pd.DataFrame({"label": [str(x) for x in labels], "value": list(values)})
    frame["series"] = list(series) if series is not None else ""
    parts = [("", colors["one"])] if series is None else [("Debit", colors["one"]),
                                                          ("Credit", colors["two"])]
    fig = go.Figure()
    for name, color in parts:
        rows = frame[frame["series"] == name]
        if rows.empty:
            continue
        fig.add_bar(
            y=rows["label"], x=rows["value"] / divisor, orientation="h", name=name,
            marker=dict(color=color, cornerradius=4), showlegend=series is not None,
            text=[inr_short(v) for v in rows["value"]], textposition="outside", cliponaxis=False,
            textfont_color=colors["ink"], customdata=[inr(v, 2) for v in rows["value"]],
            hovertemplate="%{y}<br><b>%{customdata}</b><extra>" + name + "</extra>")
    top = max((abs(v) for v in values), default=1) / divisor or 1
    fig.update_xaxes(title=dict(text=unit, font_size=12, standoff=8), automargin=True,
                     gridcolor=colors["grid"], zeroline=False, range=[0, top * 1.22])
    fig.update_yaxes(categoryorder="array", categoryarray=frame["label"][::-1].tolist(),
                     linecolor=colors["axis"], tickfont_color=colors["ink"], automargin=True)
    fig.update_layout(bargap=0.35)
    draw(fig, colors, 76 + 34 * len(frame) + (30 if series is not None else 0), key)


def line_chart(trend, names, colors, key):
    names = [n for n in names if n in trend]
    if not names:
        st.info("No vouchers of this kind in the selected period.")
        return
    divisor, unit = axis_unit(trend[names].to_numpy().ravel())
    months = [p.strftime("%b %Y") for p in trend.index]
    fig = go.Figure()
    for name, color in zip(names, (colors["one"], colors["two"])):
        fig.add_scatter(x=months, y=trend[name] / divisor, name=name, mode="lines+markers",
                        line=dict(color=color, width=2), marker=dict(size=8),
                        customdata=[inr(v) for v in trend[name]], hovertemplate="%{customdata}",
                        showlegend=True)
    fig.update_xaxes(linecolor=colors["axis"], showgrid=False, type="category", automargin=True)
    fig.update_yaxes(title=dict(text=unit, font_size=12, standoff=8), automargin=True,
                     gridcolor=colors["grid"], zeroline=False, rangemode="tozero")
    fig.update_layout(hovermode="x unified")
    draw(fig, colors, 320, key)


def treemap(rows, colors, key):
    rows = rows.sort_values("AbsBalance", ascending=False)
    if len(rows) > 60:
        st.caption("Showing the 60 largest ledgers.")
        rows = rows.head(60)
    ids, labels, parents, values = [], [], [], []
    for group, part in rows.groupby("StandardGroup"):
        ids.append(group)
        labels.append(html.escape(group))
        parents.append("")
        values.append(part["AbsBalance"].sum())
        for i, row in zip(part.index, part.itertuples()):
            ids.append(f"{group}/{i}")
            labels.append(html.escape(row.Name))
            parents.append(group)
            values.append(row.AbsBalance)
    fig = go.Figure(go.Treemap(
        ids=ids, labels=labels, parents=parents, values=values, branchvalues="total",
        customdata=[inr_short(v) for v in values], texttemplate="%{label}<br>%{customdata}",
        hovertemplate="%{label}<br><b>%{customdata}</b><extra></extra>",
        marker=dict(colors=[colors["tile"]] * len(ids), line=dict(color=colors["surface"], width=2)),
        textfont_color="#ffffff", pathbar_visible=False, tiling_pad=2))
    draw(fig, colors, 420, key)


def panel(title, rows, colors):
    """One dashboard card. Each row is (label, value, status) with status good, bad or None."""
    body = ""
    for label, value, status in rows:
        strong = label.startswith("*")
        mark, color = {"good": ("▲ ", colors["good"]), "bad": ("▼ ", colors["bad"])}.get(
            status, ("", "inherit"))
        line = "border-top:1px solid rgba(128,128,128,.35);font-weight:600;" if strong else ""
        body += (f"<tr style='{line}'><td style='padding:5px 0;border:0'>"
                 f"{html.escape(label.lstrip('*'))}</td>"
                 f"<td style='padding:5px 0;border:0;text-align:right;white-space:nowrap;"
                 f"font-variant-numeric:tabular-nums;color:{color}'>{mark}{html.escape(value)}</td></tr>")
    with st.container(border=True, height="stretch"):
        st.markdown(f"**{title}**")
        st.html(f"<table style='width:100%;border-collapse:collapse;font-size:.92rem'>{body}</table>")


def sign_status(value):
    return None if value is None else "good" if value >= 0 else "bad"


# ---------------------------------------------------------------------------
# Tabs
# ---------------------------------------------------------------------------
def tab_understanding(bundle):
    st.subheader("Data understanding and health check")
    st.caption("The data exactly as received, before any cleaning.")
    name = st.selectbox("Table", list(bundle["tables"]), key="raw_table")
    raw = bundle["tables"][name]
    missing = raw.apply(lambda s: s.map(
        lambda v: v is None or v is pd.NaT or is_missing(v)
        or (isinstance(v, str) and not v.strip())).sum())
    cells = raw.size or 1
    a, b, c, d = st.columns(4)
    a.metric("Rows", f"{len(raw):,}")
    b.metric("Columns", raw.shape[1])
    c.metric("Missing values", f"{missing.sum() / cells:.1%}")
    d.metric("Duplicate rows", int(raw.astype(str).duplicated().sum()))

    profile = pd.DataFrame({
        "Column": [str(c) for c in raw.columns],
        "Data type": [", ".join(sorted({type(v).__name__ for v in raw.iloc[:, i].dropna().head(500)}))
                      or "empty" for i in range(raw.shape[1])],
        "Missing": missing.to_numpy(),
        "Missing %": (missing.to_numpy() / max(len(raw), 1) * 100).round(1),
        "Distinct values": [raw.iloc[:, i].astype(str).nunique() for i in range(raw.shape[1])],
    })
    st.markdown("**Columns**")
    show(profile)
    st.markdown("**First 100 rows**")
    preview = raw.head(100).copy()
    preview.columns = [c if list(raw.columns).count(c) == 1 else f"{c} ({i + 1})"
                       for i, c in enumerate(raw.columns)]
    show(preview)
    with st.expander("Connection details and tables available in Tally"):
        for note in bundle["notes"]:
            st.text(note)
        if bundle["available"]:
            st.text("Tables: " + ", ".join(bundle["available"]))


def tab_cleaning(cleaned, log):
    st.subheader("Automated data cleaning")
    st.caption("Only this copy is cleaned. Nothing is ever written back to Tally.")
    st.markdown("**Cleaning log**")
    if log.empty:
        st.success("No fixes were needed.")
    else:
        show(log)
    st.markdown("**Cleaned data**")
    st.caption("Debit amounts are negative and credit amounts are positive, as in Tally.")
    name = st.selectbox("Table", list(cleaned), key="clean_table")
    df = cleaned[name]
    show(df.head(1000), [c for c in df.select_dtypes("number") if AMOUNT_COLUMN.search(c)], 420)
    if len(df) > 1000:
        st.caption(f"First 1,000 of {len(df):,} rows.")


def tab_analysis(cleaned, issues, start, end, colors):
    st.subheader("Financial and statistical analysis")
    ledger, vouchers = cleaned.get("Ledger"), cleaned.get("Vouchers")

    st.markdown("**Summary statistics**")
    stats = []
    for name, df in cleaned.items():
        for col in df.select_dtypes("number").columns:
            if col != "AbsBalance" and (AMOUNT_COLUMN.search(col) or name == "Custom Query"):
                s = df[col]
                stats.append({"Table": name, "Column": col, "Count": len(s), "Total": s.sum(),
                              "Average": s.mean(), "Median": s.median(),
                              "Std deviation": s.std(ddof=0), "Minimum": s.min(), "Maximum": s.max()})
    if stats:
        figures = ["Total", "Average", "Median", "Std deviation", "Minimum", "Maximum"]
        show(pd.DataFrame(stats), figures if "Custom Query" not in cleaned else ())
    else:
        st.info("There are no numeric columns to summarise.")

    if ledger is not None:
        left, right = st.columns([2, 3])
        with left:
            st.markdown("**Top 10 ledgers by closing balance**")
            top = ledger.nlargest(10, "AbsBalance")[["Name", "StandardGroup", "AbsBalance", "DrCr"]]
            show(top.rename(columns={"Name": "Ledger", "StandardGroup": "Group",
                                     "AbsBalance": "Closing balance", "DrCr": "Dr/Cr"}),
                 ["Closing balance"])
        with right:
            st.markdown("**Group totals**")
            show(group_totals(ledger).drop(columns="Nature"), ["Debit", "Credit", "Net"], 390)

    st.markdown("**Anomalies for review**")
    method = st.radio("How to judge 'unusually large'", ["IQR", "Z-score"], horizontal=True,
                      key="method", help="Each ledger is compared with its own group and each voucher "
                      "with its own type. IQR: above Q3 + 1.5 × IQR. Z-score: more than 3 standard "
                      "deviations above the average. Sets of fewer than 6 are not judged.")
    anomalies = find_anomalies(cleaned, issues, method)
    if anomalies.empty:
        st.success("Nothing was flagged.")
    else:
        counts = anomalies["Check"].value_counts()
        st.caption(" · ".join(f"{check}: {n}" for check, n in counts.items()))
        show(anomalies, ["Amount"] if "Custom Query" not in cleaned else (), 320)

    if vouchers is not None:
        if ledger is not None:
            st.markdown("**Ageing of outstanding balances**")
            side = st.radio("Show", ["Receivables", "Payables"], horizontal=True, key="age_side")
            table = ageing(ledger, vouchers, end, side == "Receivables")
            if table is None:
                st.info("No outstanding balances to age.")
            else:
                st.caption(
                    f"Estimate as on {end:%d-%b-%Y}: assumes each party's oldest invoices were settled "
                    "first. For bill-by-bill ageing use Bills Receivable / Payable in Tally.")
                totals = table[AGE_BUCKETS].sum()
                bar_chart(AGE_BUCKETS, totals.tolist(), colors, "age_chart")
                show(table, ["Balance", *AGE_BUCKETS])
        trend = monthly_trend(vouchers, start, end)
        if trend is not None:
            st.markdown("**Month-wise totals**")
            view = trend.copy()
            view.insert(0, "Month", [p.strftime("%b %Y") for p in trend.index])
            show(view, list(trend.columns))
    elif "Custom Query" not in cleaned:
        st.info("Ageing and monthly trends need vouchers, and Tally did not return a voucher table. "
                "See 'Connection details' in the first tab.")
    return anomalies


def tab_dashboard(bundle, cleaned, kpis, start, end, chosen_groups, search, colors):
    ledger, vouchers = cleaned.get("Ledger"), cleaned.get("Vouchers")
    st.subheader("Executive dashboard")

    if ledger is not None:
        k = kpis
        cols = st.columns(6)
        for col, (label, key) in zip(cols, (
                ("Net liquidity", "net_liquidity"), ("Sales", "sales"), ("Net profit", "net_profit"),
                ("Receivables", "receivables"), ("Payables", "payables"),
                ("Working capital", "working_capital"))):
            col.metric(label, inr_short(k[key]), help=inr(k[key], 2))

        left, right = st.columns(2)
        with left:
            panel("1. Liquidity and cash position", [
                ("Cash-in-Hand", inr(k["cash"]), "bad" if k["cash"] < 0 else None),
                ("Bank Accounts", inr(k["bank"]), "bad" if k["bank"] < 0 else None),
                ("Bank OD / OCC utilisation", inr(k["od"]), None),
                ("*Net available liquidity (cash + bank − OD)", inr(k["net_liquidity"]),
                 sign_status(k["net_liquidity"])),
            ], colors)
        with right:
            panel("2. Revenue and profitability", [
                ("Total sales", inr(k["sales"]), None),
                ("Purchases", inr(k["purchases"]), None),
                ("Direct expenses", inr(k["direct_exp"]), None),
                ("Closing inventory", inr(k["closing_stock"]), None),
                ("*Gross profit", inr(k["gross_profit"]), sign_status(k["gross_profit"])),
                ("Indirect expenses", inr(k["indirect_exp"]), None),
                ("*Net profit", inr(k["net_profit"]), sign_status(k["net_profit"])),
            ], colors)

            def against(value, benchmark):
                return None if value is None else "good" if value >= benchmark else "bad"

            def pct(value):
                return "n/a" if value is None else f"{value:.1f}%"

            def times(value):
                return "n/a" if value is None else f"{value:.2f} : 1"

        left, right = st.columns(2)
        with left:
            panel("3. Working capital, debt and statutory watch", [
                ("Total receivables (Sundry Debtors)", inr(k["receivables"]), None),
                ("Total payables (Sundry Creditors)", inr(k["payables"]), None),
                ("Duties & Taxes payable (GST / TDS)", inr(k["duties"]), None),
                ("Loans & borrowings (incl. OD)", inr(k["borrowings"]), None),
                ("Fixed assets", inr(k["fixed_assets"]), None),
                ("*Net working capital", inr(k["working_capital"]), sign_status(k["working_capital"])),
            ], colors)
        with right:
            panel("4. Key financial health ratios", [
                ("Current ratio (healthy from 1.50)", times(k["current_ratio"]),
                 against(k["current_ratio"], 1.5)),
                ("Quick ratio (healthy from 1.00)", times(k["quick_ratio"]),
                 against(k["quick_ratio"], 1.0)),
                ("Gross profit margin", pct(k["gp_margin"]), sign_status(k["gp_margin"])),
                ("Net profit margin", pct(k["np_margin"]), sign_status(k["np_margin"])),
                ("Average receivable days (DSO)",
                 "n/a" if k["dso"] is None else f"{k['dso']:.0f} days", None),
                ("Closing inventory to sales", pct(k["stock_to_sales"]), None),
            ], colors)
        st.caption(
            f"Panels 1 to 4 always cover the whole company. Stock value comes from {k['stock_source']}. "
            f"Gross profit also counts opening stock ({inr_short(k['opening_stock'])}) and direct "
            f"incomes ({inr_short(k['direct_inc'])}); net profit also counts indirect incomes "
            f"({inr_short(k['indirect_inc'])}). As in Tally's groups, bank OD counts as a loan, not a "
            "current liability.")

        view = ledger
        if chosen_groups:
            view = view[view["StandardGroup"].isin(chosen_groups)]
        if search:
            view = view[view["Name"].str.contains(search, case=False, regex=False)]
        if chosen_groups or search:
            st.info(f"Sidebar filters are on: the ledger charts below use {len(view)} of "
                    f"{len(ledger)} ledgers.")

        left, right = st.columns(2)
        for column, title, group, sign, key in (
                (left, "5. Top 5 receivables (Sundry Debtors)", "Sundry Debtors", -1, "top_dr"),
                (right, "6. Top 5 payables (Sundry Creditors)", "Sundry Creditors", 1, "top_cr")):
            with column, st.container(border=True):
                st.markdown(f"**{title}**")
                rows = view[(view["StandardGroup"] == group) & (view["ClosingBalance"] * sign > 0)]
                rows = rows.nlargest(5, "AbsBalance")
                if rows.empty:
                    st.info("No balances to show.")
                else:
                    bar_chart(rows["Name"], rows["AbsBalance"], colors, key)

        with st.container(border=True):
            st.markdown("**Net closing balance by group**")
            totals = group_totals(view)
            totals = totals[totals["Net"] > 0]
            if totals.empty:
                st.info("No balances to show.")
            else:
                bar_chart(totals["Group"], totals["Net"], colors, "groups",
                          totals["DrCr"].map({"Dr": "Debit", "Cr": "Credit"}))

        with st.container(border=True):
            st.markdown("**What makes up the total**")
            nature = st.radio("Show", list(NATURE_GROUPS), horizontal=True, key="nature")
            side = -1 if nature in ("Assets", "Expenses") else 1
            rows = view[(view["Nature"] == nature) & (view["ClosingBalance"] * side > 0)]
            if rows.empty:
                st.info("No balances to show.")
            else:
                treemap(rows, colors, "treemap")
                st.caption("Ledgers on their normal side only. Stock held as stock items is not a "
                           "ledger, so it is not in this chart.")

    if vouchers is not None:
        trend = monthly_trend(vouchers, start, end)
        if trend is None:
            st.info("No sales, purchase, receipt or payment vouchers in the selected period.")
        else:
            left, right = st.columns(2)
            with left, st.container(border=True):
                st.markdown("**Sales and purchases by month**")
                line_chart(trend, ["Sales", "Purchases"], colors, "trend_trade")
            with right, st.container(border=True):
                st.markdown("**Receipts and payments by month**")
                line_chart(trend, ["Receipts", "Payments"], colors, "trend_cash")
            st.caption("Trends use voucher totals, which normally include GST, so they are higher than "
                       "the sales and purchase ledgers. Sidebar filters do not apply to them.")

    if ledger is not None and not view.empty:
        st.markdown("**Drill down into a ledger**")
        party = view["StandardGroup"].isin(["Sundry Debtors", "Sundry Creditors"])
        names = view.assign(party=party).sort_values(["party", "AbsBalance"], ascending=False)["Name"]
        choice = st.selectbox("Ledger", names, key="drill")
        row = ledger[ledger["Name"] == choice].iloc[0]
        st.write(f"Closing balance: {inr(row['AbsBalance'], 2)} {row['DrCr']} · "
                 f"Group: {row['StandardGroup']}")
        if vouchers is not None and "PartyLedgerName" in vouchers:
            entries = vouchers[vouchers["PartyLedgerName"] == choice]
            if entries.empty:
                st.caption("No vouchers name this ledger as the party.")
            else:
                show(entries.sort_values("Date", ascending=False).head(500), ["Amount"], 320)

    other = cleaned.get("Custom Query")
    if other is not None:
        numbers = list(other.select_dtypes("number").columns)
        labels = [c for c in other.columns if c not in numbers]
        if not numbers or not labels:
            st.info("A chart needs at least one text column and one number column in the query.")
            return
        a, b = st.columns(2)
        label = a.selectbox("Label", labels, key="custom_label")
        value = b.selectbox("Value", numbers, key="custom_value")
        rows = other.assign(size=other[value].abs(), label=other[label].astype(str))
        rows = rows.groupby("label")["size"].sum().nlargest(15)
        rows = rows[rows > 0]
        st.markdown("**Largest 15, ignoring the sign**")
        if len(rows):
            bar_chart(rows.index, rows.tolist(), colors, "custom_chart")


def tab_export(bundle, cleaned, kpis, anomalies, start, end):
    st.subheader("Executive Excel report")
    st.markdown(
        "The workbook has three sheets:\n"
        "1. **Executive_Summary**: key figures, ratios and group totals\n"
        "2. **Cleaned_Ledger_Data**: the full cleaned data\n"
        "3. **Anomalies_Flagged**: unusual and incomplete records for review")
    ledger = cleaned.get("Ledger")
    data = ledger if ledger is not None else next(iter(cleaned.values()))
    heading = [
        (bundle["company"], None),
        ("Period", f"{start:%d-%b-%Y} to {end:%d-%b-%Y}"),
        ("Source", "SAMPLE DATA, not a real company" if bundle["source"] == "demo"
         else "TallyPrime (ODBC)"),
        ("Data read at", f"{bundle['fetched']:%d-%b-%Y %H:%M}"),
        ("Signs", "In the data sheets debit is negative and credit is positive"),
    ]
    if bundle.get("custom"):
        heading.append(("Custom query", bundle["custom"]))
    if len(data) > 1_048_000:
        st.error("This data has more rows than one Excel sheet can hold. Narrow the query first.")
        return
    content = build_excel(heading, kpi_rows(kpis) if kpis else None,
                          group_totals(ledger) if ledger is not None else None, data, anomalies)
    company = re.sub(r"[^A-Za-z0-9]+", "_", bundle["company"]).strip("_") or "Tally"
    st.download_button("Download Excel Report", content,
                       file_name=f"{company}_Report_{end:%Y%m%d}.xlsx", type="primary",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    a, b = st.columns(2)
    a.metric("Records in the report", f"{len(data):,}")
    b.metric("Items flagged for review", f"{len(anomalies):,}")


# ---------------------------------------------------------------------------
# Page
# ---------------------------------------------------------------------------
def is_this_pc(address):
    if address is None:  # what Streamlit reports for a local browser
        return True
    try:
        ip = ipaddress.ip_address(address)
    except ValueError:
        return False
    # Windows may report 127.0.0.1 as ::ffff:127.0.0.1
    return (getattr(ip, "ipv4_mapped", None) or ip).is_loopback


def refuse_other_computers():
    if not ALLOW_OTHER_COMPUTERS and not is_this_pc(st.context.ip_address):
        st.error("This dashboard can only be opened on the PC it runs on, at http://localhost:8501.")
        st.stop()


def sidebar():
    """Draw the controls and return the active data with the chosen options."""
    state = st.session_state
    with st.sidebar:
        st.header("Data source")
        demo = st.toggle("Use Sample Demo Data", key="demo",
                         help="A made-up company, so you can try the app without Tally.")
        dsn = st.text_input("DSN", DEFAULT_DSN, disabled=demo).strip()
        port = int(st.number_input("Port", 1, 65535, DEFAULT_PORT, disabled=demo))
        fast = st.checkbox("Read only the main voucher columns (faster)", disabled=demo)
        if st.button("Fetch Data from Tally", type="primary", disabled=demo, width="stretch"):
            state.pop("custom", None)
            try:
                with st.spinner("Reading from Tally..."):
                    state["live"] = fetch_live(dsn, port, fast)
            except Exception as exc:
                state.pop("live", None)  # never leave old figures on screen after a failed fetch
                st.error(str(exc) if isinstance(exc, TallyError) else f"Reading from Tally failed: {exc}")

        base = demo_bundle() if demo else state.get("live")

        with st.expander("Custom SQL query"):
            sql = st.text_area("Query", "SELECT $Name, $Parent, $ClosingBalance FROM Ledger")
            if st.button("Run query", width="stretch"):
                try:
                    with st.spinner("Running the query..."):
                        state["custom"] = run_custom(sql, base, dsn, port)
                except TallyError as exc:
                    state.pop("custom", None)
                    st.error(str(exc))
            # A result from the other source (demo or live) is not shown.
            if state.get("custom") and state["custom"]["source"] != ("demo" if demo else "live"):
                state.pop("custom")
            if state.get("custom") and st.button("Back to all data", width="stretch"):
                state.pop("custom")
        bundle = state.get("custom") or base
        if bundle is None:
            return None, None

        st.header("Period")
        if demo:
            start, end = DEMO_FROM, DEMO_TO
            st.caption(f"Sample year: {start:%d-%b-%Y} to {end:%d-%b-%Y}")
        else:
            today = date.today()
            year = today.year if today.month >= 4 else today.year - 1
            start = st.date_input("From", date(year, 4, 1), format="DD/MM/YYYY")
            end = st.date_input("To", today, format="DD/MM/YYYY")
            st.caption("Enter the same period that is set in Tally (F2). Balances come from Tally for "
                       "its own period; to change them, change F2 in Tally and fetch again.")
            if end < start:
                st.error("The 'To' date is before the 'From' date.")
                st.stop()
        debit_positive = False
        if not demo:
            debit_positive = st.checkbox(
                "Debit balances arrive as positive numbers",
                help="Tally normally sends debits as negative. Tick this only if debtors and "
                     "creditors look reversed.")
    return bundle, {"start": start, "end": end, "debit_positive": debit_positive}


def main():
    st.set_page_config(page_title="TallyPrime AI Data Analyst", page_icon="📊", layout="wide")
    refuse_other_computers()
    st.title("TallyPrime AI Data Analyst")
    colors = theme_colors()
    bundle, options = sidebar()

    if bundle is None:
        st.info("Click **Fetch Data from Tally** in the sidebar, or turn on **Use Sample Demo Data**.")
        st.markdown(
            "Before you fetch:\n"
            "1. Open TallyPrime and load your company.\n"
            "2. Press F1 (Help) > Settings > Connectivity > Client/Server configuration.\n"
            "3. Set *TallyPrime acts as* to Both, *Enable ODBC* to Yes and *Port* to 9000.\n\n"
            "The app only reads from Tally. It never changes your books.")
        return

    start, end = options["start"], options["end"]
    st.markdown(f"**{plain(bundle['company'])}** · {start:%d-%b-%Y} to {end:%d-%b-%Y} · "
                f"read at {bundle['fetched']:%d-%b-%Y %H:%M}")
    if bundle["source"] == "demo":
        st.warning("Sample data. These figures are made up and do not belong to a real company.")
    if bundle.get("custom"):
        st.warning("Showing the result of your custom query. Totals and ratios cover only the rows and "
                   "columns it returned, so they may not match the full books.")

    cleaned, log, issues = clean_all(bundle["tables"], options["debit_positive"])
    ledger, vouchers = cleaned.get("Ledger"), cleaned.get("Vouchers")
    kpis, chosen_groups, search = None, [], ""
    if ledger is not None:
        kpis = compute_kpis(ledger, cleaned.get("StockItem"), (end - start).days + 1)
        with st.sidebar:
            st.header("Dashboard filters")
            chosen_groups = st.multiselect("Ledger groups", sorted(ledger["StandardGroup"].unique()))
            search = st.text_input("Search ledger name").strip()
        unknown = ledger[(ledger["StandardGroup"] == UNCLASSIFIED) & (ledger["AbsBalance"] > 0)]
        if len(unknown):
            st.warning(f"{len(unknown)} ledgers with balances are not under a standard Tally group, so "
                       "the key figures leave them out: " + ", ".join(plain(n) for n in unknown["Name"].head(8)))
        if kpis["sales"] < 0 and kpis["receivables"] < 0:
            st.warning("Sales and receivables both look reversed. Try ticking 'Debit balances arrive as "
                       "positive numbers' in the sidebar.")
    if vouchers is not None and bundle["source"] == "live":
        days = vouchers["Date"].dropna()
        outside = int(((days.dt.date < start) | (days.dt.date > end)).sum())
        if outside:
            st.warning(f"{outside:,} of {len(vouchers):,} vouchers are outside the period in the sidebar. "
                       "Check that it matches the period set in Tally.")

    tabs = st.tabs(["1. Data health", "2. Cleaning", "3. Analysis", "4. Dashboard", "5. Excel report"])
    with tabs[0]:
        tab_understanding(bundle)
    with tabs[1]:
        tab_cleaning(cleaned, log)
    with tabs[2]:
        anomalies = tab_analysis(cleaned, issues, start, end, colors)
    with tabs[3]:
        tab_dashboard(bundle, cleaned, kpis, start, end, chosen_groups, search, colors)
    with tabs[4]:
        tab_export(bundle, cleaned, kpis, anomalies, start, end)


if __name__ == "__main__":
    main()
