"""expense-logger: parse bank CSVs, remove duplicates, categorize, append to Google Sheets.
 
Usage:
    python main.py              parse inputs/, preview, ask [y/n], write to the Ledger
    python main.py --dry-run    preview only: writes nothing and moves nothing
    python main.py --test-auth  only check that .env and the Google Sheet are set up
"""
 
import argparse
import hashlib
import os
import re
import shutil
import string
from datetime import datetime
from pathlib import Path
 
import gspread
import pandas as pd
from dotenv import load_dotenv
 
 
# ---------------------------------------------------------------------------
# Settings & constants
# ---------------------------------------------------------------------------
PROJECT_DIR = Path(__file__).resolve().parent
INPUT_DIR = PROJECT_DIR / "inputs"
ARCHIVE_DIR = INPUT_DIR / "archive"
 
# Ledger columns A-K, in order. The sheet's header row must match exactly.
LEDGER_COLUMNS = ["date", "month", "account", "merchant", "amount", "type",
                  "category", "status", "notes", "hash", "raw_description"]
 
 
def load_settings():
    """Read .env and return the settings, or stop with a message if one is missing."""
    load_dotenv(PROJECT_DIR / ".env")
    spreadsheet_id = os.getenv("SPREADSHEET_ID")
    credentials_path = os.getenv("GOOGLE_CREDENTIALS_PATH")
    if not spreadsheet_id or not credentials_path:
        raise SystemExit("ERROR: set SPREADSHEET_ID and GOOGLE_CREDENTIALS_PATH in .env")
    return {
        "spreadsheet_id": spreadsheet_id,
        # Joining keeps an absolute path as it is and makes a relative one
        # start from the project folder.
        "credentials_path": PROJECT_DIR / credentials_path,
        "worksheet_name": os.getenv("WORKSHEET_NAME") or "Ledger",
    }
 
 
# ---------------------------------------------------------------------------
# 1. Parsing
# ---------------------------------------------------------------------------
STANDARD_COLUMNS = ["date", "account", "raw_description", "amount", "direction"]

def to_iso_date(text):
    """Convert a bank date like "10/21/2026" into "2026-10-21".

    >>> to_iso_date("10/21/2026")
    '2026-10-21'
    >>> to_iso_date("01/05/2027")
    '2027-01-05'
    """

    return datetime.strftime(datetime.strptime(text, "%m/%d/%Y"), "%Y-%m-%d")

def standardize(dates, descriptions, signed_amounts, account, purchase_sign):
    """Build the standard 5-column DataFrame.

    dates:          sequence of "MM/DD/YYYY" strings
    descriptions:   sequence of raw description strings
    signed_amounts: sequence of numbers exactly as the bank wrote them
    account:        canonical account name, e.g. "BofA CCR"
    purchase_sign:  -1 if this bank writes purchases as negative,
                    +1 if it writes them as positive (Amex)

    Rules:
      * date      -> use to_iso_date
      * amount    -> abs(value), as a float
      * direction -> "debit" if the value has the SAME sign as a purchase,
                     otherwise "credit"

    Return pd.DataFrame(...) with columns in STANDARD_COLUMNS order.

    >>> out = standardize(["10/13/2026", "10/12/2026"],
    ...                   ["PANDA EXPRESS", "PAYMENT FROM CHK"],
    ...                   [-10, 100], "BofA CCR", purchase_sign=-1)
    >>> out.to_dict("records")   # doctest: +NORMALIZE_WHITESPACE
    [{'date': '2026-10-13', 'account': 'BofA CCR', 'raw_description': 'PANDA EXPRESS',
      'amount': 10.0, 'direction': 'debit'},
     {'date': '2026-10-12', 'account': 'BofA CCR', 'raw_description': 'PAYMENT FROM CHK',
      'amount': 100.0, 'direction': 'credit'}]
    >>> list(standardize(["10/25/2026"], ["TRADER JOE S"], [10], "Amex BCP", +1)["direction"])
    ['debit']
    >>> list(out.columns) == STANDARD_COLUMNS
    True
    """

    df = pd.DataFrame({
        "date": [to_iso_date(date) for date in dates],
        "account": account,
        "raw_description": list(descriptions),
        "amount": [float(abs(amt)) for amt in signed_amounts],
        "direction": ["debit" if amt * purchase_sign > 0 else "credit" for amt in signed_amounts]
    })

    return df

# Parsers for each bank

def bofa_ccr(path):

    df = pd.read_csv(path, thousands=",")
    return standardize(df["Posted Date"], df["Payee"], df["Amount"], "BofA CCR", -1)



def amex_bcp(path):
    """
    Watch the sign: Amex writes purchases as POSITIVE numbers.
    """

    df = pd.read_csv(path, thousands=",")
    return standardize(df["Date"], df["Description"], df["Amount"], "Amex BCP", 1)


def bofa_debit(path):

    header = find_header_line(path, PARSERS["bofa_debit"]["signature"])
    df = pd.read_csv(path, thousands=",", skiprows=header).dropna(subset="Amount")
    return standardize(df["Date"], df["Description"], df["Amount"], "BofA Debit", -1)


def chase_debit(path):

    df = pd.read_csv(path, thousands=",", index_col=False)
    return standardize(df["Posting Date"], df["Description"], df["Amount"], "Chase Debit", -1)

def usbank_credit(path):

    df = pd.read_csv(path, thousands=",")
    df["Date"] = pd.to_datetime(df["Date"], format="%Y-%m-%d").dt.strftime("%m/%d/%Y")
    return standardize(df["Date"], df["Name"], df["Amount"], "US Bank Credit", -1)

# Helper
def find_header_line(path, signature, max_lines=15):
    """Return the 0-based number of the first line that
    starts with `signature`, or None if none of the first max_lines do.

    encoding="utf-8-sig" quietly strips the invisible "BOM" character some
    banks put at the very start of the file, which would otherwise make the
    first line fail startswith().
    """
    with open(path, encoding="utf-8-sig") as f:
        for i, line in enumerate(f):
            if i >= max_lines:
                return None
            if line.startswith(signature):
                return i
    return None

PARSERS = {
    "bofa_ccr": {"signature": "Posted Date,Reference Number", "parse": bofa_ccr},
    "bofa_debit": {"signature": "Date,Description,Amount,Running Bal.", "parse": bofa_debit},
    "chase_debit": {"signature": "Details,Posting Date,Description", "parse": chase_debit},
    "amex_bcp": {"signature": "Date,Description,Amount,Extended Details", "parse": amex_bcp},
    "usbank_credit": {"signature": '"Date","Transaction","Name"', "parse": usbank_credit},
}


def detect_bank(path):
    """Return the PARSERS key whose signature appears in the file, or None.
    """

    for bank, entry in PARSERS.items():
        if find_header_line(path, entry["signature"]) is not None:
            return bank
    return None


def parse_file(path):
    """Detect the bank and run its parser. Unknown file -> print a warning
    and return None.
    """

    bank = detect_bank(path)

    if bank is None:
        print(f"WARNING: skipping {path.name} (unrecognized format)")
        return None
    return PARSERS[bank]["parse"](path)

# ---------------------------------------------------------------------------
# 2. Deduplication
# ---------------------------------------------------------------------------
# Uses raw description instead of cleaned merchant name to make hash key. Cleaned merchant name changes when the function changes,
# so it will create a new hash for an old transaction and be added again on the ledger.
def make_hash_key(date, amount, raw_description, account, occurrence_index):
    """Return the text we will feed to SHA-256.

    Join the five fields with "|". The amount must ALWAYS have exactly two
    decimal places, so that 4.5 and 4.50 produce the same key.

    >>> make_hash_key("2026-12-01", 4.5, "BLUE BOTTLE COFFEE", "Amex BCP", 0)
    '2026-12-01|4.50|BLUE BOTTLE COFFEE|Amex BCP|0'
    >>> make_hash_key("2026-12-01", 12, "CHIPOTLE 1234", "BofA CCR", 2)
    '2026-12-01|12.00|CHIPOTLE 1234|BofA CCR|2'
    """

    return f"{date}|{amount:.2f}|{raw_description}|{account}|{occurrence_index}"

def sha256_hex(text):
    """Return the SHA-256 hash of text as a 64-character hex string.

    Steps:
      1. hashlib works on bytes, not str, so convert text with .encode("utf-8").
      2. Pass those bytes to hashlib.sha256(...).
      3. Call .hexdigest() on the result to get a readable string.

    >>> sha256_hex("abc")
    'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad'
    >>> len(sha256_hex("anything at all"))
    64
    >>> sha256_hex("a") == sha256_hex("a")     # deterministic
    True
    >>> sha256_hex("a") == sha256_hex("b")     # sensitive
    False
    """

    string_in_bytes = text.encode("utf-8")
    return hashlib.sha256(string_in_bytes).hexdigest()


GROUP_COLUMNS = ["date", "amount", "raw_description", "account"]

def add_occurrence_index(df):
    """Return a copy of df with a new int column "occurrence_index".

    Rows that match on ALL of GROUP_COLUMNS get numbered 0, 1, 2, ... in the
    order they appear. A row with no twin gets 0.

    >>> df = pd.DataFrame({
    ...     "date":            ["2026-12-01", "2026-12-01", "2026-12-01", "2026-12-02"],
    ...     "amount":          [4.50,          4.50,         12.00,        4.50],
    ...     "raw_description": ["BLUE BOTTLE", "BLUE BOTTLE", "CHIPOTLE",  "BLUE BOTTLE"],
    ...     "account":         ["Amex BCP"] * 4,
    ... })
    >>> list(add_occurrence_index(df)["occurrence_index"])
    [0, 1, 0, 0]
    >>> "occurrence_index" in df.columns     # original left untouched
    False
    """
    copy = df.copy()
    copy["occurrence_index"] = copy.groupby(GROUP_COLUMNS).cumcount()
    return copy

def add_hashes(df):
    """Return a copy of df with "occurrence_index" and "hash" columns added.

    >>> df = pd.DataFrame({
    ...     "date": ["2026-12-01", "2026-12-01"],
    ...     "amount": [4.50, 4.50],
    ...     "raw_description": ["BLUE BOTTLE", "BLUE BOTTLE"],
    ...     "account": ["Amex BCP", "Amex BCP"],
    ... })
    >>> out = add_hashes(df)
    >>> out["hash"].nunique()                # two coffees -> two hashes
    2
    >>> out["hash"][0] == sha256_hex("2026-12-01|4.50|BLUE BOTTLE|Amex BCP|0")
    True
    """

    copy = add_occurrence_index(df)
    rows = zip(copy["date"], copy["amount"], copy["raw_description"], copy["account"], copy["occurrence_index"])
    hash_key = [make_hash_key(*row) for row in rows]
    copy["hash"] = [sha256_hex(key) for key in hash_key]
    return copy

def combine_and_filter(parsed_files, existing_hashes):
    # Files hashed before combining. A purchase that appears in two overlapping files would be logged twice.
    """Return one DataFrame of net-new rows.

    parsed_files:    a list of DataFrames, ONE PER CSV FILE, straight from
                     the parsers (no hash columns yet).
    existing_hashes: a set of hash strings already in Ledger column J.

    Must satisfy all three:
      (a) Two overlapping statements containing the same purchase -> 1 row.
      (b) Two identical purchases in the same statement -> 2 rows.
      (c) Anything whose hash is in existing_hashes -> dropped.

    >>> statement_nov = pd.DataFrame({
    ...     "date":            ["2026-11-30", "2026-12-01", "2026-12-01"],
    ...     "amount":          [20.00,        4.50,         4.50],
    ...     "raw_description": ["UBER TRIP",  "BLUE BOTTLE", "BLUE BOTTLE"],
    ...     "account":         ["BofA CCR"] * 3,
    ... })
    >>> statement_dec = pd.DataFrame({      # overlaps Nov on Dec 1
    ...     "date":            ["2026-12-01", "2026-12-01", "2026-12-03"],
    ...     "amount":          [4.50,         4.50,          9.99],
    ...     "raw_description": ["BLUE BOTTLE", "BLUE BOTTLE", "SPOTIFY"],
    ...     "account":         ["BofA CCR"] * 3,
    ... })
    >>> new = combine_and_filter([statement_nov, statement_dec], set())
    >>> len(new)                 # uber + 2 coffees + spotify
    4
    >>> already = set(new["hash"][:1])     # pretend uber is in the Ledger
    >>> len(combine_and_filter([statement_nov, statement_dec], already))
    3
    >>> len(combine_and_filter([statement_dec, statement_dec], set()))  # same file twice
    3
    """

    parsed_files_hashes = [add_hashes(df) for df in parsed_files]
    final = pd.concat(parsed_files_hashes, ignore_index=True)
    deduped = final.drop_duplicates(subset="hash")
    return deduped[~deduped["hash"].isin(existing_hashes)]
 
# ---------------------------------------------------------------------------
# 3. Cleaning & categorization
# ---------------------------------------------------------------------------
# Rule tables
 
# Payment processors that put their own name in front of the merchant's.
PREFIXES = ["AplPay ", "SQ *", "TST*", "DD *", "PY *", "SNACK*", "UEP*", "PAR*",
            "PAYPAL *", "POS DEBIT"]

# Junk at the END of a description, removed one after another in this order.
# (In a regex, $ means "end of text" and \s means "a space".)
JUNK_PATTERNS = [
    r"\s*(?:CA|NJ|NY|WA)$",                                        # state
    r"\s*(?i:SAN FRANCISCO|BERKELEY|MOUNTAIN VIEW|EMERYVILLE|SAUSALITO|SALINAS)$",  # city
    r"\s+\S*\.(?i:COM|SITE|CO)\S*$",                               # website
    r"\s+\d[\d-]{6,}$",                                            # phone number
    r"\s+#\d+.*$",                                                 # "#3487" and all after it
    r"\s+(?:T-)?\d{3,}$",                                          # store number
]

# Money moving between your own accounts, or paying off your own card.
TRANSFER_PHRASES = [
    "AUTOPAY PAYMENT",              # Amex side of a card payment
    "AMERICAN EXPRESS ACH PMT",     # Chase side of that same payment
    "PAYMENT FROM CHK",             # BofA CCR side
    "RECURRING FROM CHK",
    "PAYMENT TO CRD",               # BofA Debit side
    "SCHEDULED PAYMENT TO ACCT",
    "PAYMENT   THANK YOU"           # US Bank side
]

INVESTMENT_PHRASES = ["FIDELITY"]

# phrase -> Income category
INCOME_PHRASES = {
    "UNIVERSITY OF CA": "Paycheck",
    "ONLINE BANKING TRANSFER FROM": "Allowance",
    "CASH REWARDS STATEMENT CREDIT": "Cashback"
}

# Could be several categories, needs manual review.
AMBIGUOUS_WORDS = ["VENMO", "CASH APP", "AMAZON", "TARGET", "WALMART", "COSTCO", "ATM"]

# Keyword -> category. First match wins, so put specific names above general ones.
KEYWORDS = {
    KEYWORDS = {
    # --- Specific stores: add new ones in this part ---

    # Food
    "UBER EATS": "Food",
    "DOORDASH": "Food",
    "CHIPOTLE": "Food",
    "PANDA EXPRESS": "Food",
    "CANES": "Food",
    "SHAKE SHACK": "Food",
    "IN-N-OUT": "Food",
    "MCDONALD'S": "Food",
    "DAIRY QUEEN": "Food",
    "EIGHT GRAMS": "Food",
    "DH NOODLES": "Food",
    "CHAHALO": "Food",
    "FOGO DE CHAO": "Food",
    "HEYTEA": "Food",
    "IMPRESSION OF LANZHOU": "Food",
    "GYPSY'S": "Food",
    "SHENG KEE": "Food",
    "INSOMNIA COOKIES": "Food",
    "MARUGAME UDON": "Food",
    "IMM THAI": "Food",
    "DOOKKI": "Food",
    "SUL & BEANS": "Food",

    # Groceries
    "TRADER JOE": "Groceries",
    "WEEE": "Groceries",

    # Transportation
    "UBER": "Transportation",
    "LYFT": "Transportation",
    "VEO": "Transportation",

    # Shopping
    "WALGREEN": "Shopping",
    "WALGREENS": "Shopping",
    "TARGET": "Shopping",
    "BESTBUY": "Shopping",

    # Utilities
    "COMCAST": "Utilities",
    "PGANDE": "Utilities",
    "PAYRANGE MOBILE": "Utilities",

    # Entertainment
    "CAL PERFORMANCES": "Entertainment",

    # --- General words: keep these last ---
    "ESPORT": "Entertainment",
    "PARKING": "Transportation",
    "HOT POT": "Food",
    "MALA": "Food",
    "CHANG FEN": "Food",
    "DONUTS": "Food",
    "SUSHI": "Food",
    "SHAWARMA": "Food",
    "TACOS": "Food",
    "COFFEE": "Food",
    "ICE CREAM": "Food",
    "CAFE": "Food",
    "RESTAURANT": "Food",
}
}

# Prefix in the RAW description -> category. Used only if no merchant rule matches.
PREFIX_CATEGORIES = {
    "SNACK*": "Food",    # Snackpass
    "TST*": "Food",      # Toast, a restaurant payment system
}

# Functions

def clean_merchant(raw_description):
    """Return a readable merchant name.

    Steps:
      1. Collapse runs of spaces into one:  " ".join(text.split())
      2. If the text starts with one of PREFIXES, cut that prefix off.
         (AplPay can sit in front of ANOTHER prefix, so loop over all of
         PREFIXES instead of stopping at the first hit.)
      3. For each pattern in JUNK_PATTERNS:  text = re.sub(pattern, "", text)
      4. Return string.capwords(text).

    >>> clean_merchant("SQ *BLUE BOTTLE COFFEE San FranciscoCA")
    'Blue Bottle Coffee'
    >>> clean_merchant("AplPay TRADER JOE S BERKELEY            CA")
    'Trader Joe S'
    >>> clean_merchant("PANDA EXPRESS #3487 P olo.com CA")
    'Panda Express'
    >>> clean_merchant("TARGET T-3202 BERKELEY CA")
    'Target'
    >>> clean_merchant("DD *DOORDASH WINGSTOP 855-555-0100 CA")
    'Doordash Wingstop'
    >>> clean_merchant("AplPay SQ *GYPSY'S CAFE BERKELEY CA")
    "Gypsy's Cafe"
    """

    collapsed = " ".join(raw_description.split())

    changed = True
    while changed:
        changed = False
        for prefix in PREFIXES:
            if collapsed.startswith(prefix):
                collapsed = collapsed[len(prefix):].strip()
                changed = True

    for pattern in JUNK_PATTERNS:
        collapsed = re.sub(pattern, "", collapsed)

    return string.capwords(collapsed)


# Helper
def has_word(text, word):
    """True if word appears in text as a WHOLE word,
    ignoring case. \\b means "word boundary".

    >>> has_word("BofA ATM withdrawal", "ATM")
    True
    >>> "ATM" in "SKIN TREATMENT"          # a plain `in` check gets fooled
    True
    >>> has_word("SKIN TREATMENT", "ATM")
    False
    """
    return re.search(rf"\b{re.escape(word)}\b", text, re.IGNORECASE) is not None


def match_category(text):
    """Return the category of the first keyword found in text, or None.

    >>> match_category("Trader Joe S")
    'Groceries'
    >>> match_category("Uber Eats Order")
    'Food'
    >>> match_category("Uber Trip")
    'Transportation'
    >>> match_category("canes")               # works on Zelle memos too
    'Food'
    >>> match_category("Qwerty Zxcv") is None
    True
    """

    for word, category in KEYWORDS.items():
        if has_word(text, word):
            return category
    return None


def match_prefix(raw_description):
    """Return the category if the prefix is in the uppercase description. None if nothing matches.
    """

    text = raw_description.upper()

    for prefix, category in PREFIX_CATEGORIES.items():
        if prefix in text:
            return category
    return None

# Non-spending
def match_non_spending(raw_description, direction):
    """Return (type, category, status) for transfers, investments and known
    income. Return None for everything else.

      * any TRANSFER_PHRASES           -> ("Transfer", "Other", "")
      * INVESTMENT_PHRASES, debit only -> ("Investment", "Investment", "")
      * INCOME_PHRASES, credit only    -> ("Income", <its category>, "")

    >>> match_non_spending("AUTOPAY PAYMENT - THANK YOU", "credit")
    ('Transfer', 'Other', '')
    >>> match_non_spending("Online Banking transfer from CHK 0000 Confirmation# 1", "credit")
    ('Income', 'Allowance', '')
    >>> match_non_spending("Online Banking transfer to CHK 0000 Confirmation# 1", "debit") is None
    True
    >>> match_non_spending("FIDELITY BROKERAGE MONEYLINE", "debit")
    ('Investment', 'Investment', '')
    >>> match_non_spending("UNIVERSITY OF CA 000000X   PPD ID: 000", "credit")
    ('Income', 'Paycheck', '')
    >>> match_non_spending("UNIVERSITY OF CA HOUSING", "debit") is None  # paying THEM
    True
    >>> match_non_spending("Zelle payment to PAT LEE JPM000", "debit") is None
    True
    """

    text = raw_description.upper()

    if any(transfer in text for transfer in TRANSFER_PHRASES):
        return ("Transfer", "Other", "")
    if direction == "debit":
        if any(phrase in text for phrase in INVESTMENT_PHRASES):
            return ("Investment", "Investment", "")
    if direction == "credit":
        for phrase, category in INCOME_PHRASES.items():
            if phrase in text:
                return ("Income", category, "")
    return None

# Zelle
ZELLE_PATTERN = re.compile(
    r'Zelle payment (?:from|to) (?P<name>.+?)(?: for "(?P<memo>.*?)")?;? (?:Conf#|JPM)',
    re.IGNORECASE,
)

def match_zelle(raw_description, direction):
    """Return (type, category, "REVIEW") for a Zelle row, or None if it
    isn't Zelle.

      * type:     "Expense" if direction is "debit", else "Reimbursement"
      * category: whatever match_category finds in the memo, else "Other"
      * status:   always "REVIEW", because a memo is only a guess

    >>> match_zelle('Zelle payment from PAT LEE for "CANES"; Conf# AAA111', "credit")
    ('Reimbursement', 'Food', 'REVIEW')
    >>> match_zelle('Zelle payment to PAT LEE for "hsp"; Conf# AAA111', "debit")
    ('Expense', 'Other', 'REVIEW')
    >>> match_zelle("Zelle payment from PAT LEE Conf# AAA111", "credit")   # no memo
    ('Reimbursement', 'Other', 'REVIEW')
    >>> match_zelle("Zelle payment to Pat Lee JPM000abc", "debit")         # Chase style
    ('Expense', 'Other', 'REVIEW')
    >>> match_zelle("CHIPOTLE 2703 BERKELEY CA", "debit") is None
    True
    """

    match = ZELLE_PATTERN.search(raw_description)
    if match is None:
        return None
    tx_type = "Expense" if direction == "debit" else "Reimbursement"
    category = "Other"
    if match["memo"]:
        category = match_category(match["memo"]) or "Other"
    return (tx_type, category, "REVIEW")


def categorize(raw_description, direction):
    """Return (type, category, status), trying the 6 steps in order.

      1. match_non_spending  (if it isn't None, return it)
      2. match_zelle         (same)
      3. direction is "credit"           -> Reimbursement, category or "Other", REVIEW
      4. any AMBIGUOUS_WORDS (has_word)  -> Expense, category or "Other", REVIEW
      5. category was found              -> Expense, category, ""
      6. nothing matched                 -> Expense, "Other", REVIEW

    >>> categorize("AMERICAN EXPRESS ACH PMT    A0000   WEB ID: 000", "debit")
    ('Transfer', 'Other', '')
    >>> categorize('Zelle payment from PAT LEE for "canes"; Conf# A1', "credit")
    ('Reimbursement', 'Food', 'REVIEW')
    >>> categorize("CHIPOTLE 2703 BERKELEY CA", "credit")          # a refund
    ('Reimbursement', 'Food', 'REVIEW')
    >>> categorize("TARGET T-3202 BERKELEY CA", "debit")
    ('Expense', 'Shopping', 'REVIEW')
    >>> categorize("CHIPOTLE 2703 BERKELEY CA", "debit")
    ('Expense', 'Food', '')
    >>> categorize("QWERTY ZXCV BERKELEY CA", "debit")
    ('Expense', 'Other', 'REVIEW')
    >>> categorize("SNACK* PIN PIN 555-55550100 CA", "debit")
        ('Expense', 'Food', '')
    """

    non_spending = match_non_spending(raw_description, direction)
    if non_spending is not None:
        return non_spending

    zelle = match_zelle(raw_description, direction)
    if zelle is not None:
        return zelle
    
    merchant = clean_merchant(raw_description)
    category = match_category(merchant) or match_prefix(raw_description)

    if direction == "credit":
        return ("Reimbursement", category or "Other", "REVIEW")
    
    for word in AMBIGUOUS_WORDS:
        if has_word(raw_description, word):
            return ("Expense", category or "Other", "REVIEW")
    
    if category is not None:
        return ("Expense", category, "")
    
    return ("Expense", "Other", "REVIEW")

def add_categories(df):
    """Return a copy of df with 4 new columns: merchant, type, category, status.

    >>> df = pd.DataFrame({
    ...     "raw_description": ["SQ *BLUE BOTTLE COFFEE San FranciscoCA",
    ...                         "AUTOPAY PAYMENT - THANK YOU"],
    ...     "direction": ["debit", "credit"],
    ... })
    >>> out = add_categories(df)
    >>> list(out["merchant"])[0]
    'Blue Bottle Coffee'
    >>> list(out["type"]), list(out["category"]), list(out["status"])
    (['Expense', 'Transfer'], ['Food', 'Other'], ['', ''])
    >>> "merchant" in df.columns             # original left untouched
    False
    """

    copy = df.copy()
    args = zip(copy["raw_description"], copy["direction"])
    results = [categorize(*arg) for arg in args]
    copy["merchant"] = [clean_merchant(desc) for desc in copy["raw_description"]]
    copy["type"] = [tup[0] for tup in results]
    copy["category"] = [tup[1] for tup in results]
    copy["status"] = [tup[2] for tup in results]
    return copy
 
# ---------------------------------------------------------------------------
# 4. Google Sheets
# ---------------------------------------------------------------------------
def open_ledger(settings):
    """Connect to Google and return the Ledger worksheet.
 
    Stops if the header row isn't what we expect, because writing to a sheet
    with different columns would put values in the wrong places.
    """
    try:
        client = gspread.service_account(filename=settings["credentials_path"])
        workbook = client.open_by_key(settings["spreadsheet_id"])
        ledger = workbook.worksheet(settings["worksheet_name"])
    except FileNotFoundError:
        raise SystemExit(f"ERROR: no credentials file at {settings['credentials_path']}")
    except PermissionError:
        raise SystemExit("ERROR: access denied. Share the sheet (as Editor) with the client_email "
                         "in your credentials file, and check that the Google Sheets API is enabled.")
    except gspread.SpreadsheetNotFound:
        raise SystemExit("ERROR: no spreadsheet with that SPREADSHEET_ID.")
    except gspread.WorksheetNotFound:
        raise SystemExit(f"ERROR: the spreadsheet has no tab named {settings['worksheet_name']!r}.")
 
    header = ledger.row_values(1)[:len(LEDGER_COLUMNS)]
    if header != LEDGER_COLUMNS:
        raise SystemExit(f"ERROR: Ledger columns A-K don't match.\n"
                         f"  expected: {LEDGER_COLUMNS}\n  found:    {header}")
    return ledger
 
 
def read_hash_column(ledger):
    """Return the hash column (J) as a list, header included."""
    return ledger.col_values(LEDGER_COLUMNS.index("hash") + 1)
 
 
def as_text(value):
    """Prefix a value with ' so Google Sheets stores it as plain text.
 
    Without it, Sheets would turn the month "2026-12" into a date, and a
    description starting with "=" into a formula. The ' itself isn't stored.
    """
    return f"'{value}"
 
 
def build_rows(df):
    """Turn categorized transactions into lists of cell values, in A-K order.
 
    >>> df = pd.DataFrame([{"date": "2026-12-01", "account": "Amex BCP", "merchant": "Chipotle",
    ...                     "amount": 12.5, "type": "Expense", "category": "Food", "status": "",
    ...                     "hash": "abc", "raw_description": "CHIPOTLE 2703"}])
    >>> build_rows(df)  # doctest: +NORMALIZE_WHITESPACE
    [['2026-12-01', "'2026-12", 'Amex BCP', "'Chipotle", 12.5, 'Expense', 'Food', '', '',
      "'abc", "'CHIPOTLE 2703"]]
    """
    return [
        [
            row["date"],
            as_text(row["date"][:7]),       # month: "2026-12"
            row["account"],
            as_text(row["merchant"]),
            row["amount"],
            row["type"],
            row["category"],
            row["status"],
            "",                             # notes: yours to fill in
            as_text(row["hash"]),
            as_text(row["raw_description"]),
        ]
        for row in df.to_dict("records")
    ]
 
 
def write_rows(ledger, rows):
    """Write rows below the last used row, in a single call. Never overwrites."""
    # Check both date (A) and hash (J), so a row still counts as used even if
    # one of the two cells was cleared by hand.
    last_used_row = max(len(ledger.col_values(1)), len(read_hash_column(ledger)))
    first_row = last_used_row + 1
    last_row = last_used_row + len(rows)
 
    # Writing past the bottom of the grid is an error, so make room first.
    if last_row > ledger.row_count:
        ledger.add_rows(last_row - ledger.row_count)
 
    ledger.update(
        values=rows,
        range_name=f"A{first_row}:K{last_row}",
        value_input_option="USER_ENTERED",
    )
 
 
# ---------------------------------------------------------------------------
# 5. Command line
# ---------------------------------------------------------------------------
def print_summary(new_rows, duplicate_count):
    """Print what is about to be written."""
    print(f"\nNew rows: {len(new_rows)}   Duplicates skipped: {duplicate_count}")
    if new_rows.empty:
        return
 
    print("\nNew rows per account:")
    print(new_rows["account"].value_counts().to_string(header=False))
 
    print("\nTotal amount by type:")
    for type_name, total in new_rows.groupby("type")["amount"].sum().items():
        print(f"  {type_name:<14}{total:>12,.2f}")
 
    review = new_rows[new_rows["status"] == "REVIEW"]
    print(f"\nNeeds review: {len(review)}")
    for row in review.to_dict("records"):
        print(f"  {row['date']}  {row['amount']:>10,.2f}  {row['type']:<14}"
              f"{row['category']:<15}{row['merchant'][:40]}")
 
 
def archive_files(paths):
    """Move processed CSVs into inputs/archive/.
 
    The current time goes in front of the name, because banks often reuse
    the same filename and an older archived file must not be overwritten.
    """
    ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    for path in paths:
        shutil.move(path, ARCHIVE_DIR / f"{stamp}_{path.name}")
 
 
def confirm(question):
    """Ask a yes/no question. Anything except y or yes counts as no."""
    return input(f"\n{question} [y/n] ").strip().lower() in ("y", "yes")
 
 
def main():
    arg_parser = argparse.ArgumentParser(description="Log bank CSVs to Google Sheets.")
    arg_parser.add_argument("--dry-run", action="store_true",
                            help="preview only: write nothing, move nothing")
    arg_parser.add_argument("--test-auth", action="store_true",
                            help="only check access to the Google Sheet")
    args = arg_parser.parse_args()
 
    if args.test_auth:
        ledger = open_ledger(load_settings())
        print(f"OK: connected to {ledger.title!r}, {len(read_hash_column(ledger)) - 1} rows logged.")
        return
 
    # Parse every recognized CSV. Unrecognized ones stay in inputs/.
    parsed_paths, parsed_files = [], []
    for path in sorted(INPUT_DIR.iterdir()):
        if path.suffix.lower() != ".csv":
            continue
        df = parse_file(path)
        if df is not None:
            print(f"Parsed {path.name}: {len(df)} rows")
            parsed_paths.append(path)
            parsed_files.append(df)
    if not parsed_files:
        print("No bank CSVs to process in inputs/.")
        return
 
    # A dry run reads the Ledger too, so its duplicate count is the real one.
    ledger = open_ledger(load_settings())
    existing_hashes = set(read_hash_column(ledger)[1:])     # [1:] skips the header
 
    new_rows = combine_and_filter(parsed_files, existing_hashes)
    new_rows = add_categories(new_rows).sort_values("date", kind="stable")
    duplicate_count = sum(len(df) for df in parsed_files) - len(new_rows)
    print_summary(new_rows, duplicate_count)
 
    if args.dry_run:
        print("\nDry run: nothing was written or moved.")
        return
 
    if new_rows.empty:
        question = f"Nothing new to write. Move {len(parsed_paths)} CSV file(s) to the archive?"
    else:
        question = f"Write {len(new_rows)} rows to the Ledger?"
    if not confirm(question):
        print("Cancelled: nothing was written or moved.")
        return
 
    # Write first, archive second. If the write fails, the CSVs are still in
    # inputs/, and running again is safe because of the hashes.
    if not new_rows.empty:
        write_rows(ledger, build_rows(new_rows))
        print(f"Wrote {len(new_rows)} rows.")
    archive_files(parsed_paths)
    print(f"Moved {len(parsed_paths)} CSV file(s) to inputs/archive/.")
 
 
if __name__ == "__main__":
    main()
 