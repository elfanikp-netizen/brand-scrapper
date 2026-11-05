from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import time
import urllib.request
from datetime import date
from pathlib import Path
from urllib.parse import unquote, urljoin, urlparse

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import column_index_from_string
from playwright.sync_api import Error as PlaywrightError, Locator, Page, Request, TimeoutError as PlaywrightTimeoutError, sync_playwright


SITE_URL = "https://www.infinitipartsdeal.com/"
SEARCH_INPUT_SELECTOR = 'input[placeholder="Search by Part Number, Part Name, or Vehicle"]'
CDP_PORT = 9251
OUTPUT_HEADERS = ("OEM Number", "MSRP", "Date", "Status")
MSRP_PATTERN = re.compile(
    r"\bMSRP\b\s*(?:\([^)]*\))?\s*:?\s*\$?\s*([0-9][0-9,]*(?:\.\d{1,2})?)",
    re.IGNORECASE,
)
PART_NUMBER_PATTERN = re.compile(r"(?i)\bInfiniti\s+#?([A-Z0-9-]*\d[A-Z0-9-]*)")
MANUFACTURER_PART_PATTERN = re.compile(r"(?im)^Manufacturer Part Number\s*\n\s*([A-Z0-9-]+)")
REPLACES_PATTERN = re.compile(r"(?im)^Replaces\s*\n\s*(.+)$")


class HumanVerificationError(RuntimeError):
    pass


def normalize_part_number(value: object) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(value).upper())


def parse_msrp(text: str) -> float | None:
    match = MSRP_PATTERN.search(text)
    return float(match.group(1).replace(",", "")) if match else None


def parse_product_msrp(text: str) -> float | None:
    product_heading = PART_NUMBER_PATTERN.search(text)
    if product_heading is None:
        return None
    product_text = text[product_heading.start() : product_heading.start() + 1_200]
    return parse_msrp(product_text)


def resolve_column(sheet, column: str, header_row: int) -> tuple[int, int]:
    if header_row > 0:
        for index, cell in enumerate(sheet[header_row], start=1):
            if str(cell.value or "").strip().casefold() == column.strip().casefold():
                return index, header_row + 1
    if column.isdecimal():
        column_index = int(column)
        if column_index < 1:
            raise ValueError("A numeric --column value must be 1 or greater.")
    else:
        try:
            column_index = column_index_from_string(column.strip().upper())
        except ValueError as error:
            raise ValueError(
                f"Column {column!r} was not found. Use a header, Excel letters, or a 1-based number."
            ) from error
    return column_index, header_row + 1 if header_row > 0 else 1


def read_oem_values(input_path: Path, sheet_name: str | None, column: str, header_row: int) -> list[object]:
    workbook = load_workbook(input_path, read_only=True, data_only=True)
    try:
        if sheet_name and sheet_name not in workbook.sheetnames:
            raise ValueError(f"Worksheet {sheet_name!r} was not found in {input_path.name}.")
        sheet = workbook[sheet_name] if sheet_name else workbook.active
        column_index, first_data_row = resolve_column(sheet, column, header_row)
        return [
            row[0]
            for row in sheet.iter_rows(min_row=first_data_row, min_col=column_index, max_col=column_index, values_only=True)
            if row[0] is not None and str(row[0]).strip()
        ]
    finally:
        workbook.close()


def find_search_box(page: Page) -> Locator | None:
    box = page.locator(SEARCH_INPUT_SELECTOR)
    if box.count() and box.is_visible() and box.is_enabled():
        return box
    return None


def dismiss_blocking_popups(page: Page, press_escape: bool = True) -> None:
    close_buttons = page.locator(
        'button[aria-label*="close" i], button[title*="close" i], '
        'button[aria-label*="dismiss" i], button:has-text("Close"), '
        'button:has-text("Dismiss"), button:has-text("Not now"), button:has-text("No thanks")'
    )
    for _ in range(10):
        dismissed = False
        for index in range(close_buttons.count()):
            button = close_buttons.nth(index)
            try:
                if button.is_visible() and button.is_enabled():
                    button.click(timeout=1_500)
                    dismissed = True
                    break
            except PlaywrightError:
                continue
        if not dismissed:
            break
    if press_escape:
        try:
            page.keyboard.press("Escape")
        except PlaywrightError:
            pass


def page_needs_human_verification(page: Page) -> bool:
    try:
        title = page.title().casefold()
        body = page.locator("body").inner_text(timeout=5_000).casefold()
    except PlaywrightError:
        return False
    markers = (
        "performing security verification",
        "security verification",
        "verify you are human",
        "checking your browser",
    )
    return "just a moment" in title or any(marker in body for marker in markers)


def is_infiniti_site_url(url: str) -> bool:
    return urlparse(url).hostname == urlparse(SITE_URL).hostname


def wait_for_human_verification(page: Page, challenge_failures: list[str]) -> None:
    if not page_needs_human_verification(page):
        return
    print("Complete the site's human verification in the visible browser; crawling will continue automatically.", flush=True)
    reported_failures = 0
    try:
        while page_needs_human_verification(page):
            while reported_failures < len(challenge_failures):
                print(f"A verification request failed: {challenge_failures[reported_failures]}", flush=True)
                reported_failures += 1
            page.wait_for_timeout(1_000)
    except PlaywrightError as error:
        if page.is_closed():
            raise HumanVerificationError("The browser tab was closed before verification completed.") from error
        raise


def open_site(page: Page, challenge_failures: list[str]) -> None:
    if not is_infiniti_site_url(page.url):
        page.goto(SITE_URL, wait_until="domcontentloaded", timeout=60_000)
    else:
        try:
            page.wait_for_load_state("domcontentloaded", timeout=30_000)
        except PlaywrightTimeoutError:
            pass
    wait_for_human_verification(page, challenge_failures)
    if find_search_box(page) is None:
        excerpt = page.locator("body").inner_text(timeout=15_000).strip().replace("\n", " ")[:300]
        raise RuntimeError(f"InfinitiPartsDeal search was not found on {page.url!r} ({page.title()!r}). Page text: {excerpt!r}")


def detail_url_matches_oem(url: str, oem_number: object) -> bool:
    parsed = urlparse(url)
    expected = normalize_part_number(oem_number)
    if not expected or parsed.hostname != urlparse(SITE_URL).hostname:
        return False
    final_segment = unquote(parsed.path.rstrip("/").rsplit("/", 1)[-1])
    if not parsed.path.startswith("/parts/") or "~" not in final_segment:
        return False
    product_number = re.sub(r"\.html?$", "", final_segment.rsplit("~", 1)[-1], flags=re.IGNORECASE)
    return normalize_part_number(product_number) == expected


def find_matching_result(page: Page, oem_number: object) -> Locator | None:
    expected = normalize_part_number(oem_number)
    if not expected:
        return None
    links = page.locator('a[href*="/parts/"]')
    for index in range(links.count()):
        link = links.nth(index)
        try:
            if not link.is_visible():
                continue
            href = link.get_attribute("href") or ""
            label = link.inner_text().strip()
        except PlaywrightError:
            continue
        if detail_url_matches_oem(urljoin(page.url, href), oem_number):
            return link
        label_numbers = re.findall(r"(?i)\b[A-Z0-9-]*\d[A-Z0-9-]*\b", label)
        if any(normalize_part_number(number) == expected for number in label_numbers):
            return link
    return None


def wait_for_matching_result(page: Page, oem_number: object, timeout_seconds: float = 12) -> Locator | None:
    deadline = time.monotonic() + timeout_seconds
    while True:
        link = find_matching_result(page, oem_number)
        if link is not None:
            return link
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return None
        page.wait_for_timeout(min(500, max(1, int(remaining * 1_000))))


def wait_for_product_suggestion(page: Page, oem_number: object, timeout_seconds: float = 3) -> Locator | None:
    return wait_for_matching_result(page, oem_number, timeout_seconds)


def is_product_detail_page(page: Page) -> bool:
    if not urlparse(page.url).path.startswith("/parts/"):
        return False
    try:
        body = page.locator("body").inner_text(timeout=2_000)
    except PlaywrightError:
        return False
    return bool(PART_NUMBER_PATTERN.search(body) or MANUFACTURER_PART_PATTERN.search(body))


def wait_for_product_detail(page: Page, timeout_seconds: float = 20) -> bool:
    deadline = time.monotonic() + timeout_seconds
    while True:
        if is_product_detail_page(page):
            return True
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return False
        page.wait_for_timeout(min(250, max(1, int(remaining * 1_000))))


def wait_for_product_msrp(page: Page, timeout_seconds: float = 20) -> str:
    body = page.locator("body")
    deadline = time.monotonic() + timeout_seconds
    latest_text = ""
    while True:
        if body.count() and body.is_visible():
            latest_text = body.inner_text(timeout=2_000)
            if parse_product_msrp(latest_text) is not None:
                return latest_text
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return latest_text
        page.wait_for_timeout(min(500, max(1, int(remaining * 1_000))))


def is_matching_detail_page(page: Page, oem_number: object) -> bool:
    expected = normalize_part_number(oem_number)
    if not expected:
        return False
    if detail_url_matches_oem(page.url, oem_number):
        return True
    body = page.locator("body").inner_text(timeout=15_000)
    numbers = PART_NUMBER_PATTERN.findall(body)
    numbers.extend(MANUFACTURER_PART_PATTERN.findall(body))
    if any(normalize_part_number(number) == expected for number in numbers):
        return True
    replaces = REPLACES_PATTERN.search(body)
    if replaces:
        replaced_numbers = re.findall(r"[A-Z0-9]+(?:-[A-Z0-9]+)*", replaces.group(1), re.IGNORECASE)
        return any(normalize_part_number(number) == expected for number in replaced_numbers)
    return False


def detail_status(body_text: str, oem_number: object, msrp: float | None) -> str:
    if msrp is None:
        return "msrp_not_found"
    part_match = PART_NUMBER_PATTERN.search(body_text)
    if part_match is None:
        manufacturer_match = MANUFACTURER_PART_PATTERN.search(body_text)
        current_part = manufacturer_match.group(1) if manufacturer_match else ""
    else:
        current_part = part_match.group(1)
    if current_part and normalize_part_number(current_part) != normalize_part_number(oem_number):
        return f"success_superseded: {current_part}"
    return "success"


def crawl_msrp(page: Page, oem_number: object, challenge_failures: list[str]) -> tuple[float | None, str]:
    dismiss_blocking_popups(page)
    search_box = find_search_box(page)
    if search_box is None:
        if page_needs_human_verification(page):
            wait_for_human_verification(page, challenge_failures)
            search_box = find_search_box(page)
        if search_box is None:
            raise RuntimeError(f"InfinitiPartsDeal search is unavailable on {page.url!r} ({page.title()!r}).")

    search_box.fill(str(oem_number).strip())
    suggestion = wait_for_product_suggestion(page, oem_number)
    if suggestion is not None:
        try:
            suggestion.click(timeout=10_000)
        except PlaywrightTimeoutError:
            print(f"  Exact product suggestion for {oem_number!s} could not be clicked.")
            return None, f"error: suggestion click timed out for {oem_number!s}"
    else:
        print("  No exact suggestion; submitting the full search.", flush=True)
        starting_url = page.url
        search_box.press("Enter")
        try:
            page.wait_for_url(lambda url: url != starting_url, wait_until="domcontentloaded", timeout=20_000)
        except PlaywrightTimeoutError:
            pass
        wait_for_human_verification(page, challenge_failures)

    if not is_product_detail_page(page):
        result = wait_for_matching_result(page, oem_number)
        if result is None:
            print(f"  No Infiniti product result matched OEM {oem_number!s}.")
            return None, "not_found"
        try:
            result.click(timeout=10_000)
            page.wait_for_load_state("domcontentloaded", timeout=30_000)
        except PlaywrightTimeoutError:
            pass

    wait_for_human_verification(page, challenge_failures)
    if not wait_for_product_detail(page):
        print(f"  Product detail did not open after searching {oem_number!s}.")
        return None, f"error: product detail page did not open for {oem_number!s}"
    if not is_matching_detail_page(page, oem_number):
        print(f"  Infiniti product page did not match OEM {oem_number!s}.")
        return None, "not_found"

    dismiss_blocking_popups(page)
    detail_text = wait_for_product_msrp(page)
    price = parse_product_msrp(detail_text)
    if price is None:
        print(f"  Product page opened, but no MSRP label/value was found for {oem_number!s}.")
    else:
        print(f"  MSRP: ${price:,.2f}")
    return price, detail_status(detail_text, oem_number, price)


def save_results(output_path: Path, results: list[tuple[object, float | None, date, str]]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Results"
    sheet.append(OUTPUT_HEADERS)
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for oem_number, msrp, crawled_on, status in results:
        sheet.append((oem_number, msrp, crawled_on, status))
        sheet.cell(sheet.max_row, 2).number_format = '$#,##0.00'
        sheet.cell(sheet.max_row, 3).number_format = "yyyy-mm-dd"
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for column, width in (("A", 22), ("B", 14), ("C", 14), ("D", 32)):
        sheet.column_dimensions[column].width = width
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = output_path.with_name(f"{output_path.stem}.tmp{output_path.suffix}")
    try:
        workbook.save(temporary_path)
        os.replace(temporary_path, output_path)
    finally:
        workbook.close()
        if temporary_path.exists():
            temporary_path.unlink()


def load_results(output_path: Path) -> list[tuple[object, float | None, date, str]]:
    workbook = load_workbook(output_path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        header = [str(value or "").strip().casefold() for value in next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))]
        indexes = {name: header.index(name) for name in ("oem number", "msrp", "date", "status") if name in header}
        if "oem number" not in indexes:
            return []
        loaded = []
        for row in sheet.iter_rows(min_row=2, values_only=True):
            part = row[indexes["oem number"]] if indexes["oem number"] < len(row) else None
            if part is None or not str(part).strip():
                continue
            price = row[indexes["msrp"]] if "msrp" in indexes and indexes["msrp"] < len(row) else None
            crawled_on = row[indexes["date"]] if "date" in indexes and indexes["date"] < len(row) else date.today()
            status = str(row[indexes["status"]] or "").strip() if "status" in indexes and indexes["status"] < len(row) else ""
            if not status:
                status = "success" if price is not None else "error: legacy row has no status or MSRP"
            loaded.append((part, price, crawled_on, status))
        return loaded
    finally:
        workbook.close()


def status_is_complete(status: str) -> bool:
    if status.casefold() == "success":
        return True
    replacement = re.fullmatch(r"success_superseded:\s*([A-Z0-9][A-Z0-9-]*)", status.strip(), re.IGNORECASE)
    return bool(replacement and re.search(r"\d", replacement.group(1)))


def prepare_crawl_rows(
    oem_values: list[object], previous_results: list[tuple[object, float | None, date, str]]
) -> tuple[list[tuple[object, float | None, date, str]], list[tuple[int, object]]]:
    previous_by_oem: dict[str, list[tuple[object, float | None, date, str]]] = {}
    for row in previous_results:
        previous_by_oem.setdefault(normalize_part_number(row[0]), []).append(row)
    results = []
    pending = []
    for row_index, oem_number in enumerate(oem_values):
        prior_rows = previous_by_oem.get(normalize_part_number(oem_number), [])
        prior = prior_rows.pop(0) if prior_rows else None
        if prior is not None and status_is_complete(prior[3]):
            results.append((oem_number, prior[1], prior[2], prior[3]))
        else:
            results.append(prior if prior is not None else (oem_number, None, date.today(), "pending"))
            pending.append((row_index, oem_number))
    pending_by_oem = {}
    for row_index, part in pending:
        pending_by_oem.setdefault(normalize_part_number(part), (row_index, part))
    grouped_pending = []
    seen_oems = set()
    for row_index, oem_number in enumerate(oem_values):
        key = normalize_part_number(oem_number)
        if key in seen_oems:
            continue
        seen_oems.add(key)
        complete = next(
            (results[index] for index, value in enumerate(oem_values)
             if normalize_part_number(value) == key and status_is_complete(results[index][3])),
            None,
        )
        if complete is not None:
            fan_out_result(results, oem_values, oem_number, complete)
        elif key in pending_by_oem:
            grouped_pending.append(pending_by_oem[key])
    return results, grouped_pending


def fan_out_result(
    results: list[tuple[object, float | None, date, str]],
    oem_values: list[object],
    oem_number: object,
    result: tuple[object, float | None, date, str],
) -> None:
    key = normalize_part_number(oem_number)
    for row_index, input_oem in enumerate(oem_values):
        if normalize_part_number(input_oem) == key:
            results[row_index] = (input_oem, result[1], result[2], result[3])


def find_chrome(custom_path: Path | None = None) -> Path | None:
    if custom_path is not None:
        candidate = custom_path.expanduser().resolve()
        return candidate if candidate.is_file() else None
    candidates = [
        Path(os.environ.get("PROGRAMFILES", "C:/Program Files")) / "Google/Chrome/Application/chrome.exe",
        Path(os.environ.get("PROGRAMFILES(X86)", "C:/Program Files (x86)")) / "Google/Chrome/Application/chrome.exe",
        Path(os.environ.get("LOCALAPPDATA", "C:/Users/Default/AppData/Local")) / "Google/Chrome/Application/chrome.exe",
    ]
    return next((candidate for candidate in candidates if candidate.is_file()), None)


def cdp_is_ready() -> bool:
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{CDP_PORT}/json/version", timeout=1):
            return True
    except Exception:
        return False


def start_chrome(chrome_path: Path, profile_path: Path) -> subprocess.Popen | None:
    profile_path.mkdir(parents=True, exist_ok=True)
    if cdp_is_ready():
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{CDP_PORT}/json/list", timeout=2) as response:
                open_pages = json.load(response)
        except Exception as error:
            raise RuntimeError(f"Chrome DevTools port {CDP_PORT} is occupied but its pages could not be inspected.") from error
        if any(entry.get("type") == "page" and is_infiniti_site_url(entry.get("url", "")) for entry in open_pages):
            print(f"Reusing the open Infiniti Chrome session on DevTools port {CDP_PORT}.", flush=True)
            return None
        raise RuntimeError(f"Chrome DevTools port {CDP_PORT} is in use by another page. Close it before starting the crawler.")

    process = subprocess.Popen(
        [str(chrome_path), f"--remote-debugging-port={CDP_PORT}", f"--user-data-dir={profile_path}", "--no-first-run", "--no-default-browser-check", SITE_URL],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    for _ in range(60):
        if cdp_is_ready():
            return process
        if process.poll() is not None:
            raise RuntimeError(f"Chrome exited during startup with code {process.returncode}.")
        time.sleep(0.5)
    process.terminate()
    raise RuntimeError(f"Chrome started but DevTools did not open on port {CDP_PORT}.")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Crawl Infiniti parts MSRP values from an Excel OEM list.")
    parser.add_argument("--input", required=True, type=Path, help="Input .xlsx or .xlsm workbook.")
    parser.add_argument("--column", required=True, help="OEM column header, Excel letters, or 1-based number.")
    parser.add_argument("--output", type=Path, help="Output workbook (default: <input>_results.xlsx).")
    parser.add_argument("--sheet", help="Worksheet name (default: active worksheet).")
    parser.add_argument("--chrome-path", type=Path, help="Path to installed Google Chrome executable.")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--resume", dest="crawl_mode", action="store_const", const="resume", help="Resume existing results (default).")
    mode.add_argument("--start-over", dest="crawl_mode", action="store_const", const="start-over", help="Recrawl all OEM rows.")
    parser.set_defaults(crawl_mode="resume")
    parser.add_argument("--header-row", type=int, default=1, help="Header row number; use 0 for no header.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    input_path = args.input.expanduser().resolve()
    if not input_path.is_file() or input_path.suffix.casefold() not in {".xlsx", ".xlsm"}:
        print("Input must be an existing .xlsx or .xlsm workbook.", file=sys.stderr)
        return 2
    if args.header_row < 0:
        print("--header-row must be 0 or greater.", file=sys.stderr)
        return 2
    output_path = (args.output or input_path.with_name(f"{input_path.stem}_results.xlsx")).expanduser().resolve()
    if output_path == input_path:
        print("Input and output paths must be different.", file=sys.stderr)
        return 2
    try:
        oem_values = read_oem_values(input_path, args.sheet, args.column, args.header_row)
    except (OSError, ValueError, KeyError) as error:
        print(f"Could not read input workbook: {error}", file=sys.stderr)
        return 2
    if not oem_values:
        print("No OEM values were found in the selected column.", file=sys.stderr)
        return 2

    previous = []
    if args.crawl_mode == "resume" and output_path.is_file():
        try:
            previous = load_results(output_path)
        except (OSError, ValueError, KeyError) as error:
            print(f"Could not load existing results for resume: {error}", file=sys.stderr)
            return 2
    results, pending = prepare_crawl_rows(oem_values, previous)
    if not pending:
        print("All input OEM numbers already have completed statuses. Use --start-over to crawl again.")
        return 0
    chrome_path = find_chrome(args.chrome_path)
    if chrome_path is None:
        print("Google Chrome was not found. Install Chrome or pass --chrome-path.", file=sys.stderr)
        return 2

    chrome_process = None
    browser = None
    challenge_failures: list[str] = []
    print(f"Loaded {len(oem_values)} OEM number(s); {len(pending)} to crawl ({args.crawl_mode}).")
    with sync_playwright() as playwright:
        chrome_process = start_chrome(chrome_path, Path(__file__).resolve().parent / ".chrome-profile")
        try:
            browser = playwright.chromium.connect_over_cdp(f"http://127.0.0.1:{CDP_PORT}")
            context = browser.contexts[0] if browser.contexts else browser.new_context()
            pages = context.pages
            page = pages[0] if pages else context.new_page()
            for extra_page in pages[1:]:
                try:
                    extra_page.close()
                except PlaywrightError:
                    pass
            page.set_default_timeout(30_000)

            def record_challenge_failure(request: Request) -> None:
                if "challenges.cloudflare.com" in request.url or "awswaf.com" in request.url:
                    challenge_failures.append(f"{request.url} ({request.failure or 'request failed'})")

            page.on("requestfailed", record_challenge_failure)
            try:
                open_site(page, challenge_failures)
            except HumanVerificationError as error:
                print(f"Crawl stopped: {error}", file=sys.stderr)
                return 1
            for count, (row_index, part) in enumerate(pending, start=1):
                print(f"[{count}/{len(pending)}] Searching {part!s}")
                try:
                    msrp, status = crawl_msrp(page, part, challenge_failures)
                except HumanVerificationError as error:
                    print(f"Crawl stopped: {error}", file=sys.stderr)
                    return 1
                except Exception as error:
                    print(f"  Crawl failed for {part!s}: {error}")
                    msrp, status = None, f"error: {type(error).__name__}: {error}"
                fan_out_result(results, oem_values, part, (part, msrp, date.today(), status))
                save_results(output_path, results)
        finally:
            if browser is not None:
                try:
                    browser.close()
                except Exception:
                    pass
            if chrome_process is not None and chrome_process.poll() is None:
                chrome_process.terminate()
                try:
                    chrome_process.wait(timeout=5)
                except subprocess.TimeoutExpired:
                    chrome_process.kill()
    print(f"Saved {len(results)} row(s) to {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())