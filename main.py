"""expense-logger: parse bank CSVs, dedupe, categorize, append to Google Sheets."""

# ---- Imports ----------------------------------------------
import hashlib, os, shutil, argparse
from datetime import datetime
from pathlib import Path
import pandas as pd
from dotenv import load_dotenv

# ---- Settings & constants ---------------------------------
# load_settings(), INPUT_DIR = Path("inputs"), STANDARD_COLUMNS ...
STANDARD_COLUMNS = ["date", "account", "raw_description", "amount", "direction"]

# ---- 1. Parsing -----------------------------------
# to_iso_date, standardize, the 4 parsers, PARSERS, detect_bank, parse_file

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
      * date      -> use Q1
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
    """BofA Customized Cash Rewards (credit card).

    >>> df = bofa_ccr(SAMPLES["bofa_ccr"])
    >>> len(df)
    3
    >>> df.iloc[0].to_dict()   # doctest: +NORMALIZE_WHITESPACE
    {'date': '2026-10-13', 'account': 'BofA CCR',
     'raw_description': 'PANDA EXPRESS #3487 P olo.com CA', 'amount': 10.0, 'direction': 'debit'}
    >>> list(df["direction"])
    ['debit', 'credit', 'debit']
    """

    df = pd.read_csv(path, thousands=",")
    return standardize(df["Posted Date"], df["Payee"], df["Amount"], "BofA CCR", -1)

def amex_bcp(path):
    """Amex Blue Cash Preferred (credit card).

    >>> df = amex_bcp(SAMPLES["amex_bcp"])
    >>> len(df)                  # multi-line fields must NOT create extra rows
    3
    >>> list(df["direction"])
    ['debit', 'credit', 'debit']
    >>> df.iloc[1]["raw_description"]
    'AUTOPAY PAYMENT - THANK YOU'
    """

    df = pd.read_csv(path, thousands=",")
    return standardize(df["Date"], df["Description"], df["Amount"], "Amex BCP", 1)

def bofa_debit(path):
    """BofA checking account.

    >>> df = bofa_debit(SAMPLES["bofa_debit"])
    >>> len(df)                  # summary block + beginning-balance row gone
    3
    >>> list(df["direction"])
    ['debit', 'credit', 'debit']
    >>> float(df.iloc[2]["amount"])
    1234.56
    """

    header = find_header_line(path, PARSERS["bofa_debit"]["signature"])
    df = pd.read_csv(path, thousands=",", skiprows=header).dropna(subset="Amount")
    return standardize(df["Date"], df["Description"], df["Amount"], "BofA Debit", -1)

def chase_debit(path):
    """Chase checking account.

    >>> df = chase_debit(SAMPLES["chase_debit"])
    >>> len(df)
    3
    >>> list(df["direction"])
    ['credit', 'debit', 'debit']
    >>> df.iloc[0]["date"]
    '2026-10-21'
    """

    df = pd.read_csv(path, thousands=",")
    return standardize(df["Posting Date"], df["Description"], df["Amount"], "Chase Debit", -1)


# Helper for finding header line
def find_header_line(path, signature, max_lines=15):
    """(Given, read it.) Return the 0-based number of the first line that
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


# Parser Dictionary
PARSERS = {
    "bofa_ccr": {"signature": "Posted Date,Reference Number", "parse": bofa_ccr},
    "bofa_debit": {"signature": "Date,Description,Amount,Running Bal.", "parse": bofa_debit},
    "chase_debit": {"signature": "Details,Posting Date,Description", "parse": chase_debit},
    "amex_bcp": {"signature": "Date,Description,Amount,Extended Details", "parse": amex_bcp}
}

# Bank auto-detection
def detect_bank(path):
    """Return the PARSERS key whose signature appears in the file, or None.

    >>> [detect_bank(SAMPLES[k]) for k in ["bofa_ccr", "amex_bcp", "bofa_debit", "chase_debit"]]
    ['bofa_ccr', 'amex_bcp', 'bofa_debit', 'chase_debit']
    >>> detect_bank(SAMPLES["unknown"]) is None
    True
    """

    for bank, entry in PARSERS.items():
        if find_header_line(path, entry["signature"]) is not None:
            return bank
    return None

# Universal Parser
def parse_file(path):
    """Detect the bank and run its parser. Unknown file -> print a warning
    and return None (the brief says skip, don't crash).

    >>> list(parse_file(SAMPLES["chase_debit"]).columns) == STANDARD_COLUMNS
    True
    >>> parse_file(SAMPLES["unknown"]) is None   # doctest: +ELLIPSIS
    WARNING: skipping ... (unrecognized format)
    True
    """

    bank = detect_bank(path)

    if bank is None:
        print(f"WARNING: skipping {path.name} (unrecognized format)")
        return None
    return PARSERS[bank]["parse"](path)

# ---- 2. Deduplication -----------------------------
# GROUP_COLUMNS, make_hash_key, sha256_hex, add_occurrence_index, add_hashes, combine_and_filter

# Use raw_description so that updated cleaner doesn't change existing hashes
def make_hash_key(date, amount, raw_description, account, occurrence_index):
    """Return the text to feed to SHA-256.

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

# Adding occurence_index to string to be hashed so that similar transactions that happen on the same day is considered to be a different transaction that has to be counted separately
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

    Use add_occurrence_index() to add the index, then for each row build the key and
    hash it.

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

# For combine_and_filter, add_hashes first, then pd.concat because if it is the other way around, it would cause overlapped purchases (that are the same) to be considered as multiple occurrences of the same purchase so it will be given different hashes.
def combine_and_filter(parsed_files, existing_hashes):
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

# ---- 3. Cleaning & categorization ------------------

# ---- 4. Google Sheets -------------------------------------

# ---- 5. CLI -----------------------------------------------
def main():
    ...

if __name__ == "__main__":
    main()