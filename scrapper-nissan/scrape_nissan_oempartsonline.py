from __future__ import annotations

import re
import time
from urllib.parse import urljoin, urlparse

import scrape_nissan as shared
from playwright.sync_api import Error as PlaywrightError, Locator, Page


SITE_URL = "https://nissan.oempartsonline.com/"
SEARCH_INPUT_SELECTOR = 'input[placeholder="Keywords, Part Number, or VIN"]'
MSRP_PATTERN = re.compile(r"\bMSRP\b[^$0-9]{0,40}\$?\s*([0-9][0-9,]*(?:\.\d{1,2})?)", re.IGNORECASE)
POPUP_CLOSE_SELECTORS = (
    'button[aria-label*="close" i]',
    'button[title*="close" i]',
    'button[aria-label*="dismiss" i]',
    'button[class*="close" i]',
    'button[class*="dismiss" i]',
    'button:has(svg[aria-label*="close" i])',
    'button:has(svg[class*="close" i])',
    'button:has-text("×")',
)
POPUP_CONTAINER_SELECTOR = '[role="dialog"], [aria-modal="true"], [class*="modal" i], [class*="popup" i]'


def normalize_part_number(value: object) -> str:
    return shared.normalize_part_number(value)


def parse_product_msrp(text: str) -> float | None:
    match = MSRP_PATTERN.search(text)
    if match is None:
        return None
    return float(match.group(1).replace(",", ""))


def find_search_box(page: Page) -> Locator | None:
    search_box = page.locator(SEARCH_INPUT_SELECTOR)
    for index in range(search_box.count()):
        candidate = search_box.nth(index)
        if candidate.is_visible() and candidate.is_enabled():
            return candidate
    return None


def find_search_button(page: Page) -> Locator | None:
    for selector in (
        'button[aria-label*="Search by Keywords, Part Number, or VIN"]',
        'form button[type="submit"]',
    ):
        button = page.locator(selector)
        for index in range(button.count()):
            candidate = button.nth(index)
            if candidate.is_visible() and candidate.is_enabled():
                return candidate
    return None


def dismiss_obstructive_popups(page: Page) -> None:
    shared.dismiss_blocking_popups(page, press_escape=False)
    for selector in POPUP_CLOSE_SELECTORS:
        buttons = page.locator(selector)
        for index in range(buttons.count()):
            button = buttons.nth(index)
            try:
                if button.is_visible() and button.is_enabled():
                    button.click(timeout=1_000)
            except PlaywrightError:
                continue

    containers = page.locator(POPUP_CONTAINER_SELECTOR)
    for index in range(containers.count()):
        container = containers.nth(index)
        try:
            if not container.is_visible():
                continue
            container_box = container.bounding_box()
            if container_box is None:
                continue
            buttons = container.locator("button")
            for button_index in range(buttons.count()):
                button = buttons.nth(button_index)
                if not button.is_visible() or not button.is_enabled():
                    continue
                label = " ".join(
                    filter(
                        None,
                        [button.inner_text(timeout=500), button.get_attribute("aria-label"),
                         button.get_attribute("title"), button.get_attribute("class")],
                    )
                ).casefold()
                if any(word in label for word in ("close", "dismiss", "×", "\u00d7")):
                    button.click(timeout=1_000)
                    break
                button_box = button.bounding_box()
                if (
                    button_box
                    and button_box["x"] + button_box["width"] >= container_box["x"] + container_box["width"] - 80
                    and button_box["y"] <= container_box["y"] + 80
                    and button_box["width"] <= 80
                    and button_box["height"] <= 80
                ):
                    button.click(timeout=1_000)
                    break
        except PlaywrightError:
            continue


def wait_for_matching_result(page: Page, oem_number: object, timeout_seconds: float = 12) -> Locator | None:
    deadline = time.monotonic() + timeout_seconds
    while True:
        dismiss_obstructive_popups(page)
        result_link = find_matching_result(page, oem_number)
        if result_link is not None:
            return result_link
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return None
        page.wait_for_timeout(min(500, int(remaining * 1_000)))


def find_matching_result(page: Page, oem_number: object) -> Locator | None:
    expected = normalize_part_number(oem_number)
    if not expected:
        return None

    links = page.locator('a[href*="/oem-parts/"]')
    for index in range(links.count()):
        link = links.nth(index)
        try:
            text = link.inner_text().strip()
            href = link.get_attribute("href") or ""
        except PlaywrightError:
            continue
        if expected in normalize_part_number(text) or expected in normalize_part_number(href):
            return link
    return None


def find_result_msrp_text(result_link: Locator, oem_number: object) -> str | None:
    expected = normalize_part_number(oem_number)
    for depth in range(1, 9):
        try:
            container = result_link.locator(f"xpath=ancestor::div[{depth}]")
            text = container.inner_text(timeout=1_000)
        except PlaywrightError:
            continue
        if expected in normalize_part_number(text) and parse_product_msrp(text) is not None:
            return text
    return None


def is_product_detail_page(page: Page) -> bool:
    return urlparse(page.url).path.startswith("/oem-parts/")


def wait_for_product_detail(page: Page, timeout_seconds: float = 20) -> bool:
    deadline = time.monotonic() + timeout_seconds
    while True:
        if is_product_detail_page(page):
            return True
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return False
        page.wait_for_timeout(min(250, max(1, int(remaining * 1_000))))


def detail_url_matches_oem(url: str, oem_number: object) -> bool:
    expected = normalize_part_number(oem_number)
    path = urlparse(url).path
    return bool(expected and path.startswith("/oem-parts/") and normalize_part_number(path).endswith(expected))


def is_matching_detail_page(page: Page, oem_number: object) -> bool:
    if detail_url_matches_oem(page.url, oem_number):
        return True
    try:
        body_text = page.locator("body").inner_text(timeout=15_000)
    except PlaywrightError:
        return False
    part_match = re.search(r"(?im)^\s*(?:SKU|MPN)\s*:?\s*\n?\s*([A-Z0-9-]+)", body_text)
    return bool(part_match and normalize_part_number(part_match.group(1)) == normalize_part_number(oem_number))


def wait_for_product_msrp(page: Page, timeout_seconds: float = 10) -> str:
    product = page.locator("body")
    deadline = time.monotonic() + timeout_seconds
    latest_text = ""
    while True:
        dismiss_obstructive_popups(page)
        if product.count() and product.is_visible():
            latest_text = product.inner_text(timeout=2_000)
            if parse_product_msrp(latest_text) is not None:
                return latest_text
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return latest_text
        page.wait_for_timeout(min(500, max(1, int(remaining * 1_000))))


def detail_status(body_text: str, oem_number: object, msrp: float | None) -> str:
    if msrp is None:
        return "msrp_not_found"
    part_match = re.search(r"(?im)^\s*(?:SKU|MPN)\s*:?\s*\n?\s*([A-Z0-9-]+)", body_text)
    current_part = part_match.group(1) if part_match else ""
    if current_part and normalize_part_number(current_part) != normalize_part_number(oem_number):
        return f"success_superseded: {current_part}"
    return "success"


def crawl_msrp(page: Page, oem_number: object, challenge_failures: list[str]) -> tuple[float | None, str]:
    dismiss_obstructive_popups(page)
    search_box = find_search_box(page)
    if search_box is None:
        if shared.page_needs_human_verification(page):
            shared.wait_for_human_verification(page, challenge_failures)
            search_box = find_search_box(page)
        if search_box is None:
            raise RuntimeError(f"Nissan OEM Parts Online search is unavailable on {page.url!r}.")

    search_box.fill(str(oem_number).strip())
    print("  Entering the OEM and submitting the search.", flush=True)
    starting_url = page.url
    search_box.press("Enter")
    try:
        page.wait_for_url(lambda url: url != starting_url, wait_until="domcontentloaded", timeout=20_000)
    except shared.PlaywrightTimeoutError:
        search_button = find_search_button(page)
        if search_button is not None:
            print("  Enter did not navigate; clicking the search button.", flush=True)
            search_button.click(timeout=10_000)
    print("  Search submitted; checking the product page and results.", flush=True)
    shared.wait_for_human_verification(page, challenge_failures)
    dismiss_obstructive_popups(page)

    if not is_product_detail_page(page):
        result_link = wait_for_matching_result(page, oem_number)
        if result_link is None:
            print(f"  No Nissan OEM Parts Online product result matched OEM {oem_number!s}.")
            return None, "not_found"

        dismiss_obstructive_popups(page)
        result_text = find_result_msrp_text(result_link, oem_number)
        if result_text is not None:
            price = parse_product_msrp(result_text)
            print(f"  MSRP: ${price:,.2f}")
            return price, detail_status(result_text, oem_number, price)

        result_href = result_link.get_attribute("href") or ""
        product_url = urljoin(SITE_URL, result_href)
        parsed_product_url = urlparse(product_url)
        if (
            parsed_product_url.hostname != urlparse(SITE_URL).hostname
            or not parsed_product_url.path.startswith("/oem-parts/")
        ):
            return None, "not_found"
        try:
            page.goto(product_url, wait_until="domcontentloaded", timeout=30_000)
            page.wait_for_load_state("domcontentloaded", timeout=30_000)
        except shared.PlaywrightTimeoutError:
            pass

    shared.wait_for_human_verification(page, challenge_failures)
    if not wait_for_product_detail(page):
        print(f"  Product detail did not open after searching {oem_number!s}.")
        return None, f"error: product detail page did not open for {oem_number!s}"
    if not is_matching_detail_page(page, oem_number):
        print(f"  Nissan OEM Parts Online product page did not match OEM {oem_number!s}.")
        return None, "not_found"

    dismiss_obstructive_popups(page)
    detail_text = wait_for_product_msrp(page)
    price = parse_product_msrp(detail_text)
    if price is None:
        print(f"  Detail page opened, but no MSRP label/value was found for {oem_number!s}.")
    else:
        print(f"  MSRP: ${price:,.2f}")
    return price, detail_status(detail_text, oem_number, price)


def open_site(page: Page, challenge_failures: list[str]) -> None:
    if urlparse(page.url).hostname != urlparse(SITE_URL).hostname:
        page.goto(SITE_URL, wait_until="domcontentloaded", timeout=60_000)
    else:
        try:
            page.wait_for_load_state("domcontentloaded", timeout=30_000)
        except shared.PlaywrightTimeoutError:
            pass
    shared.wait_for_human_verification(page, challenge_failures)
    if find_search_box(page) is None:
        page_description = f"Title: {page.title()!r}; URL: {page.url}; "
        body_excerpt = page.locator("body").inner_text(timeout=15_000).strip().replace("\n", " ")[:300]
        raise RuntimeError(
            "The Nissan OEM Parts Online search box was not found after page load. "
            f"{page_description}Page text: {body_excerpt!r}"
        )


def main() -> int:
    shared.SITE_URL = SITE_URL
    shared.SEARCH_INPUT_SELECTOR = SEARCH_INPUT_SELECTOR
    shared.find_search_box = find_search_box
    shared.find_search_button = find_search_button
    shared.find_matching_result = find_matching_result
    shared.wait_for_matching_result = wait_for_matching_result
    shared.is_product_detail_page = is_product_detail_page
    shared.wait_for_product_detail = wait_for_product_detail
    shared.detail_url_matches_oem = detail_url_matches_oem
    shared.is_matching_detail_page = is_matching_detail_page
    shared.wait_for_product_msrp = wait_for_product_msrp
    shared.parse_product_msrp = parse_product_msrp
    shared.detail_status = detail_status
    shared.crawl_msrp = crawl_msrp
    shared.open_site = open_site
    return shared.main()


if __name__ == "__main__":
    raise SystemExit(main())
