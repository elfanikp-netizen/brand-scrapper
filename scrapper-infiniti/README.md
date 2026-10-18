# Infiniti Parts MSRP Crawler

Reads Infiniti OEM part numbers from an Excel workbook, searches [InfinitiPartsDeal](https://www.infinitipartsdeal.com/), opens the matching product page, and records the product MSRP, crawl date, and status in a separate workbook. Replacement parts retain the searched OEM in the first column and report the current part in Status.

## Setup

Use Python 3.10 or newer and install Google Chrome. From this folder, install the dependencies:

```powershell
python -m pip install -r requirements.txt
```

## Run

Choose the input column by its header, Excel letters, or 1-based number:

```powershell
python scrape_infiniti.py --input .\parts.xlsx --column "OEM Number"
python scrape_infiniti.py --input .\parts.xlsx --column B --output .\infiniti-prices.xlsx
```

Row 1 is treated as the header by default. Use `--header-row 0` for a headerless worksheet and `--sheet "Sheet1"` to select a worksheet. The default output is `<input>_results.xlsx`, with `OEM Number`, `MSRP`, `Date`, and `Status` columns. Duplicate OEMs are retained as separate rows, and the workbook is saved after each part.

The crawler resumes from an existing output by default. Successful rows (`success` or `success_superseded: ...`) are skipped; use `--start-over` to recrawl every input row. It clicks an exact product suggestion when available, otherwise submits a full search, then verifies the `/parts/` product URL or displayed part number before reading MSRP. Statuses are `success`, `success_superseded: <current OEM>`, `not_found`, `msrp_not_found`, or `error: ...`.

The crawler opens Chrome visibly and attaches through Chrome DevTools. If the site requests human verification, complete it in the browser; the crawler waits for the page to clear and does not attempt to bypass the check. Its dedicated profile is stored in `.chrome-profile`. Pass `--chrome-path` if Chrome is installed elsewhere.

## Tests

```powershell
python -m unittest discover -s tests -v
```