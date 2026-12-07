# Farmer Extract → Product Catalogue Updater

A reusable Python utility that reads a product catalogue and a farmer delivery extract, identifies likely product matches, updates Sale Price and MRP, and adds Delivered Quantity to existing stock. It creates a separate review workbook for uncertain and unmatched items.

## What it does

- Finds sheets and columns from their headers (the supplied workbook sheet names are also supported).
- Matches farmer product names to catalogue parent product names using token-based fuzzy matching. Word order and extra descriptive words do not have to match exactly.
- Uses pack size and unit to choose the right child/variant row when the catalogue has multiple variants.
- Updates only the three target numeric cells (Sale Price, MRP, Stock) in the product workbook. All other workbook package parts and cell values are left untouched.
- Adds the farmer extract's **Delivered Quantity** to stock; it does not use Ordered Quantity or Count of Pack.
- Does not apply low-confidence, ambiguous, malformed, or conflicting matches. Those entries appear in the report for manual review.
- Separates low-confidence unmatched products from ambiguous products and includes ranked candidate suggestions.
- Accepts an optional CSV to apply human-confirmed row mappings on a later run.

The attached files use an `.xls` filename suffix but are OOXML/Excel 2007+ workbooks internally. The updater detects this and writes the result as a correctly named `.xlsx` file. Genuine old-format binary `.xls` files must first be saved as `.xlsx` in Excel or LibreOffice.

## Tools

- Python 3.10+
- `openpyxl` for workbook/header reading and report generation
- `rapidfuzz` for fuzzy name matching
- Python standard library (`zipfile`, XML and CSV utilities) to update only the target worksheet cells while retaining the rest of the original workbook package

## Setup

From this project folder, create and activate a virtual environment, then install dependencies:

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

On Windows, activate with `.venv\\Scripts\\activate`.

## Run

With the attached files in the project folder:

```sh
python update_catalogue.py
```

Or provide paths and an output folder:

```sh
python update_catalogue.py --product "Product Details XL.xls" --farmer "Farmer Extract XL.xls" --output-dir output
```

The default matching threshold is 85/100 and the top candidate must lead the next candidate by at least 5 points. Adjust these cautiously if needed:

```sh
python update_catalogue.py --name-threshold 88 --ambiguity-margin 7
```

The process writes:

- `output/Updated Product Details.xlsx` — the catalogue with approved price and stock changes.
- `output/Matching Report.xlsx` — tabs for Applied Updates, Manual Review, Unmatched, and ranked Candidates.

A run exits with status 2 when manual review or unmatched rows remain, and status 0 when all farmer rows are applied. This is intentional so scheduled workflows can detect unresolved records.

## Resolve review items

The report uses Excel row numbers. After confirming an ambiguous match, create a CSV with these headers and rows, then rerun the updater with `--overrides confirmed_matches.csv`:

```csv
farmer_row,product_row
10,215
```

`farmer_row` is the row in the farmer worksheet; `product_row` is the chosen row in the catalogue worksheet. An override is an explicit human decision. Conflicting farmer rows targeting the same catalogue row are still held for review.

## Data-safety notes

- Missing/invalid/negative delivered quantities or prices are sent to Manual Review and not applied.
- Blank or nonnumeric existing stock is sent to Manual Review rather than guessed as zero.
- A blank product name or a weak name match is reported as Unmatched.
- Parent-name matches with competing scores, missing variant size, or no close variant size are sent to Manual Review.
- The original input workbook is never overwritten. Keep a backup of inputs and review the report before using the updated catalogue in production.

## GitHub repository contents

This project is intended to be published as a small standalone Python repository. Its root contains the updater, its tests, dependency list, and this README; it does not need `backend/`, `frontend/`, or `data/` folders. Source workbooks, generated reports, virtual environments, and local override mappings are excluded by `.gitignore` and should not be committed because they may contain private business data.

To run a clone, copy the two workbooks into the project folder locally (they remain untracked), create the virtual environment, install dependencies, and run the command above.

Suggested repository name: `farmer-product-catalogue-updater`. Publish it under the GitHub account `Rishimehta0004` by creating a repository with that name on GitHub, then follow GitHub's instructions to add its repository URL as the `origin` remote and push the `main` branch. Do not use the profile URL itself as the Git remote; the remote must be a repository URL, for example `https://github.com/Rishimehta0004/farmer-product-catalogue-updater.git`.
