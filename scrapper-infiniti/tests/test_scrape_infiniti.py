import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook

from scrape_infiniti import (
    crawl_msrp,
    detail_status,
    detail_url_matches_oem,
    is_infiniti_site_url,
    load_results,
    normalize_part_number,
    parse_msrp,
    parse_product_msrp,
    prepare_crawl_rows,
    read_oem_values,
    resolve_column,
    save_results,
    status_is_complete,
)


class InfinitiCrawlerTests(unittest.TestCase):
    def test_normalize_part_number(self):
        self.assertEqual(normalize_part_number("15208-9E01A"), "152089E01A")

    def test_parse_msrp(self):
        self.assertEqual(parse_msrp("Infiniti 15208-9E01A\nMSRP: $9.67"), 9.67)
        self.assertIsNone(parse_msrp("Price $6.43"))

    def test_parse_product_msrp_uses_product_section(self):
        text = """Infiniti 15208-9E01A Oil Filter
Part Description
Oil Filter
$6.43
MSRP: $9.67
You Save: $3.24
Related Parts
Infiniti 15238-JK20A Bracket
MSRP $99.99"""
        self.assertEqual(parse_product_msrp(text), 9.67)
        self.assertIsNone(parse_product_msrp("MSRP: $9.67"))

    def test_detail_url_matches_infiniti_parts_route(self):
        product_url = "https://www.infinitipartsdeal.com/parts/infiniti-oil-filter~15208-9e01a.html"
        self.assertTrue(detail_url_matches_oem(product_url, "15208-9E01A"))
        self.assertFalse(detail_url_matches_oem(product_url, "15208-9E000"))
        self.assertFalse(detail_url_matches_oem("https://example.com/parts/infiniti-oil-filter~15208-9e01a.html", "15208-9E01A"))

    def test_site_url_recognizes_product_pages(self):
        self.assertTrue(is_infiniti_site_url("https://www.infinitipartsdeal.com/"))
        self.assertTrue(is_infiniti_site_url("https://www.infinitipartsdeal.com/parts/infiniti-oil-filter~15208-9e01a.html"))
        self.assertFalse(is_infiniti_site_url("about:blank"))

    def test_detail_status_reports_superseded_part(self):
        self.assertEqual(
            detail_status("Infiniti 15208-9E01A Oil Filter\nMSRP: $9.67", "15208-31U00", 9.67),
            "success_superseded: 15208-9E01A",
        )

    def test_only_successful_statuses_are_complete(self):
        self.assertTrue(status_is_complete("success"))
        self.assertTrue(status_is_complete("success_superseded: 15208-9E01A"))
        self.assertFalse(status_is_complete("not_found"))
        self.assertFalse(status_is_complete("msrp_not_found"))

    def test_crawl_clicks_exact_suggestion_and_reads_msrp(self):
        page = Mock()
        page.url = "https://www.infinitipartsdeal.com/"
        page.locator.return_value.inner_text.return_value = "Infiniti 15208-9E01A Oil Filter\nMSRP: $9.67"
        search_box = Mock()
        suggestion = Mock()
        with (
            patch("scrape_infiniti.dismiss_blocking_popups"),
            patch("scrape_infiniti.find_search_box", return_value=search_box),
            patch("scrape_infiniti.wait_for_product_suggestion", return_value=suggestion),
            patch("scrape_infiniti.is_product_detail_page", side_effect=[True, True]),
            patch("scrape_infiniti.wait_for_human_verification"),
            patch("scrape_infiniti.is_matching_detail_page", return_value=True),
            patch("scrape_infiniti.wait_for_product_detail", return_value=True),
            patch("scrape_infiniti.wait_for_product_msrp", return_value="Infiniti 15208-9E01A Oil Filter\nMSRP: $9.67"),
        ):
            result = crawl_msrp(page, "15208-9E01A", [])

        self.assertEqual(result, (9.67, "success"))
        search_box.fill.assert_called_once_with("15208-9E01A")
        suggestion.click.assert_called_once_with(timeout=10_000)

    def test_resolve_column_supports_header_and_excel_letter(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(("Description", "OEM Number"))
        sheet.append(("Oil filter", "15208-9E01A"))
        self.assertEqual(resolve_column(sheet, "OEM Number", 1), (2, 2))
        self.assertEqual(resolve_column(sheet, "B", 1), (2, 2))
        workbook.close()

    def test_workbook_read_save_and_duplicate_resume_fans_out_completed_result(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "parts.xlsx"
            workbook = Workbook()
            workbook.active.append(("Description", "OEM Number"))
            workbook.active.append(("Oil filter", "15208-9E01A"))
            workbook.save(path)
            workbook.close()
            self.assertEqual(read_oem_values(path, None, "OEM Number", 1), ["15208-9E01A"])

            saved_rows = [("15208-9E01A", 9.67, date(2026, 10, 15), "success")]
            output = Path(directory) / "results.xlsx"
            save_results(output, saved_rows)
            loaded = load_results(output)
            self.assertEqual(loaded[0][:2], saved_rows[0][:2])
            saved_book = load_workbook(output, data_only=True)
            self.assertEqual(tuple(cell.value for cell in saved_book.active[1]), ("OEM Number", "MSRP", "Date", "Status"))
            saved_book.close()
            results, pending = prepare_crawl_rows(["15208-9E01A", "15208-9E01A"], loaded)
            self.assertEqual(results[0][3], "success")
            self.assertEqual(results[1][1:], results[0][1:])
            self.assertEqual(pending, [])


if __name__ == "__main__":
    unittest.main()