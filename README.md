# Expense Logger

A Python command-line tool that reads CSV exports from my bank accounts, removes duplicates, categorizes each transaction, and adds the new ones to a Google Sheet.

## Motivation

I built this script to automate my expense tracking process.

I currently use an expense tracker template on Google Spreadsheets and log my expenses manually. I have to log into all three of my banking apps, go through each individual transaction on my credit/debit cards, record the transaction amount and categorize it one by one. Because this is tedious and takes up time, I created a new expense tracking template tailored for this automated process.

## How it works

1. **Parse:** detects which bank each CSV in `inputs/` came from by its header row, and converts it to one standard format.
2. **Deduplicate:** gives every transaction a hash and skips any that are already in the sheet.
3. **Categorize:** cleans up the merchant name and assigns a type and category. Anything uncertain is marked `REVIEW`.
4. **Preview:** prints a summary and asks for confirmation.
5. **Write:** adds the new rows to the sheet and moves the CSVs to `inputs/archive/`.

Supported accounts: Bank of America credit and checking, American Express credit, and Chase checking.

## Design decisions

<!-- TEI: write 2-4 sentences for each, in your own words. The questions are only prompts, so delete them. -->

### Duplicates
<!-- Why hash each transaction? Why include an occurrence number? Why hash each file before combining them? Why use the raw description and not the cleaned merchant name? -->

### Transaction types
<!-- Why aren't Expense and Income enough? What would go wrong if a credit card payment counted as an expense? How do paybacks from friends work? -->

### Review instead of guessing
<!-- Why mark uncertain rows REVIEW? What makes a transaction uncertain? -->

## Setup

Requires Python 3.11 or newer.

1. Clone the repo, then create a virtual environment and install the packages:
   ```bash
   python3 -m venv .venv
   source .venv/bin/activate        # Windows: .venv\Scripts\activate
   pip install -r requirements.txt
   ```
2. In Google Cloud, enable the Google Sheets API, create a service account, and download its JSON key into the project folder as `credentials.json`.
3. [Make a copy of the Google Sheets template](https://docs.google.com/spreadsheets/d/1YBuigTv4P13DM9E5CIw_JquEbx0ewv29t4VhhVduiIg/copy). Share **your copy** as Editor with the `client_email` address from `credentials.json`. Keep the headers in the `Ledger` tab as they are, because the script checks them before writing.
4. Copy `.env.example` to `.env` and fill it in:

   | Variable | Value |
   | --- | --- |
   | `SPREADSHEET_ID` | The part of your copy's URL between `/d/` and `/edit` |
   | `GOOGLE_CREDENTIALS_PATH` | Path to the key file, such as `credentials.json` |
   | `WORKSHEET_NAME` | Name of the tab to write to (optional, defaults to `Ledger`) |

5. Check the connection:
   ```bash
   python main.py --test-auth
   ```

## Usage

Download CSVs from your banks into `inputs/`, then run:

| Command | What it does |
| --- | --- |
| `python main.py --dry-run` | Shows what would be added. Writes nothing and moves nothing. |
| `python main.py` | Shows the same summary, asks `[y/n]`, then writes to the sheet and archives the CSVs. |
| `python main.py --test-auth` | Checks access to the Google Sheet. |

Exports can overlap, because transactions that are already in the sheet are skipped.

To run the tests (no output means they passed):

```bash
python -m doctest main.py
```

## Ledger columns

| Column | Header | Contents |
| --- | --- | --- |
| A | `date` | `YYYY-MM-DD` |
| B | `month` | `YYYY-MM`, stored as text |
| C | `account` | Which account it came from |
| D | `merchant` | Cleaned-up merchant name |
| E | `amount` | Always positive |
| F | `type` | `Expense`, `Reimbursement`, `Income`, `Investment` or `Transfer` |
| G | `category` | Such as `Food` or `Transportation` |
| H | `status` | `REVIEW`, or blank |
| I | `notes` | Left blank for manual notes |
| J | `hash` | Used to detect duplicates. Do not edit. |
| K | `raw_description` | The bank's original text |

The script only adds rows, so manual edits are never overwritten.

## Project structure

```
main.py             all of the code
requirements.txt    Python packages
.env.example        template for .env
inputs/             put bank CSVs here
inputs/archive/     processed CSVs are moved here
```

Bank CSVs, `.env` and `credentials.json` are ignored by git.

## Known limitations

- If two identical purchases on the same day are split across two separate exports, the second one is treated as a duplicate.
- A friend's payback counts in the month it arrives, which may not be the month of the original purchase.
- Pending transactions are only logged once the bank includes them in an export.
<!-- TEI: add anything else you've noticed. -->

## What's next

<!-- TEI: 2-3 bullets, such as learning from your corrections or the credit card optimizer. -->

## Built with

Python, pandas, gspread and the Google Sheets API.

<!-- TEI: one honest line on how you used AI, in your own words. For example: "I wrote the parsing, deduplication and categorization logic. The Google Sheets and command-line code was written with Claude Code." -->
