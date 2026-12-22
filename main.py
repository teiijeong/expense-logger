"""expense-logger: parse bank CSVs, dedupe, categorize, append to Google Sheets."""

# ---- Imports ----------------------------------------------
import hashlib, os, shutil, argparse
from datetime import datetime
from pathlib import Path
import pandas as pd
from dotenv import load_dotenv

# ---- Settings & constants ---------------------------------
# load_settings(), INPUT_DIR = Path("inputs"), STANDARD_COLUMNS ...

# ---- 1. Parsing -----------------------------------
# to_iso_date, standardize, the 4 parsers, PARSERS, detect_bank, parse_file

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