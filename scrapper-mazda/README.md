# Mazda Parts MSRP Crawler

Reads Mazda part numbers from an Excel workbook, searches [mazda.oempartsonline.com](https://mazda.oempartsonline.com/), opens an exact matching result, and writes the OEM number, MSRP, crawl date, and status to a separate workbook.

## Setup

Use Python 3.10 or newer and install Google Chrome. From this folder, install the dependencies:

```powershell
python -m pip install -r requirements.txt
```

## Run

Choose the input column by its header, Excel letters, or 1-based number:

```powershell
python scrape_mazda.py --input .\parts.xlsx --column "OEM Number"
python scrape_mazda.py --input .\parts.xlsx --column B --output .\mazda-prices.xlsx
```

Row 1 is treated as the header by default. Use `--header-row 0` for a headerless worksheet and `--sheet "Sheet1"` to select a worksheet. The default output is `<input>_results.xlsx`, with `OEM Number`, `MSRP`, `Date`, and `Status` columns. The workbook is saved after each part. Resume is enabled by default and skips successful rows; use `--start-over` to crawl every input row again.

The crawler searches Mazda's Part Number/Keywords/VIN field, prefers an exact displayed OEM or product URL match, and reads MSRP from the product detail page. If a search returns multiple related parts without an exact OEM match, it reports `not_found` rather than choosing a possibly incorrect replacement. Status values are `success`, `success_superseded: <current OEM>`, `not_found`, `msrp_not_found`, or `error: ...`.

The crawler opens Chrome visibly and attaches through Chrome DevTools. If the site asks for human verification, complete it in the browser; the crawler waits up to five minutes and leaves the browser open if verification does not clear. It does not bypass verification. The dedicated Chrome profile is stored in `.chrome-profile`. If Chrome is installed elsewhere, pass `--chrome-path` with its executable path.

## Tests

```powershell
python -m unittest discover -s tests -v
```