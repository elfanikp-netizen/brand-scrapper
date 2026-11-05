import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook

from scrape_volvo import (
    crawl_msrp,
    detail_status,
    detail_url_matches_oem,
    find_matching_result,
    is_matching_detail_page,
    load_results,
    normalize_part_number,
    parse_msrp,
    prepare_crawl_rows,
    read_oem_values,
    resolve_column,
    save_results,
)


class VolvoCrawlerTests(unittest.TestCase):
    def test_normalize_part_number(self):
        self.assertEqual(normalize_part_number("3065-9531"), "30659531")

    def test_parse_msrp_from_product_detail(self):
        self.assertEqual(parse_msrp("Price $88.89\nMSRP $119.95"), 119.95)
        self.assertIsNone(parse_msrp("Price: $119.95"))

    def test_detail_url_matches_volvo_oem(self):
        self.assertTrue(
            detail_url_matches_oem(
                "https://www.volvopartscounter.com/oem-parts/volvo-vehicle-battery-30659531",
                "30659531",
            )
        )
        self.assertFalse(
            detail_url_matches_oem(
                "https://example.com/oem-parts/volvo-vehicle-battery-30659531",
                "30659531",
            )
        )

    def test_result_match_prefers_exact_displayed_part_number(self):
        partial = Mock()
        partial.is_visible.return_value = True
        partial.inner_text.return_value = "306595310"
        partial.get_attribute.return_value = "/oem-parts/volvo-battery-306595310"
        exact = Mock()
        exact.is_visible.return_value = True
        exact.inner_text.return_value = "30659531"
        exact.get_attribute.return_value = "/oem-parts/volvo-vehicle-battery-30659531"
        links = Mock()
        links.count.return_value = 2
        links.nth.side_effect = lambda index: (partial, exact)[index]
        page = Mock()
        page.locator.return_value = links

        self.assertIs(find_matching_result(page, "30659531"), exact)

    def test_result_match_does_not_accept_prefix_only(self):
        link = Mock()
        link.is_visible.return_value = True
        link.inner_text.return_value = "306595310"
        link.get_attribute.return_value = "/oem-parts/volvo-battery-306595310"
        links = Mock()
        links.count.return_value = 1
        links.nth.return_value = link
        page = Mock()
        page.url = "about:blank"
        page.locator.return_value = links

        self.assertIsNone(find_matching_result(page, "30659531"))

    def test_detail_page_matches_part_number_label(self):
        page = Mock()
        page.url = "https://www.volvopartscounter.com/oem-parts/volvo-vehicle-battery"
        page.locator.return_value.inner_text.return_value = "Vehicle Battery - Volvo\nPart Number: 30659531\nMSRP $119.95"

        self.assertTrue(is_matching_detail_page(page, "30659531"))

    def test_crawl_opens_matching_product_and_reads_msrp(self):
        page = Mock()
        page.url = "https://www.volvopartscounter.com/"
        page.locator.return_value.inner_text.return_value = "Vehicle Battery - Volvo\nPart Number: 30659531\nMSRP $119.95"
        search_box = Mock()
        matching_result = Mock()
        with (
            patch("scrape_volvo.dismiss_blocking_popups"),
            patch("scrape_volvo.find_search_box", return_value=search_box),
            patch("scrape_volvo.wait_for_human_verification"),
            patch("scrape_volvo.is_matching_detail_page", side_effect=[False, True]),
            patch("scrape_volvo.wait_for_matching_result", return_value=matching_result),
        ):
            result = crawl_msrp(page, "30659531", [])

        self.assertEqual(result, (119.95, "success"))
        search_box.fill.assert_called_once_with("30659531")
        matching_result.click.assert_called_once_with(timeout=10_000)

    def test_detail_status_reports_superseded_part(self):
        self.assertEqual(
            detail_status("Part Number: 30659532", "30659531", 119.95),
            "success_superseded: 30659532",
        )

    def test_excel_column_and_result_workbook_round_trip(self):
        with TemporaryDirectory() as directory:
            output = Path(directory) / "results.xlsx"
            workbook = Workbook()
            workbook.active.append(("Description", "OEM Number"))
            workbook.active.append(("Vehicle battery", "30659531"))
            workbook.save(output)
            workbook.close()
            self.assertEqual(read_oem_values(output, None, "OEM Number", 1), ["30659531"])
            source_book = load_workbook(output)
            self.assertEqual(resolve_column(source_book.active, "B", 1), (2, 2))
            source_book.close()

            rows = [("30659531", 119.95, date(2026, 10, 15), "success")]
            result_path = output.with_name("saved.xlsx")
            save_results(result_path, rows)
            loaded = load_results(result_path)
            self.assertEqual(loaded[0][:2], rows[0][:2])
            saved_book = load_workbook(result_path, data_only=True)
            self.assertEqual(tuple(cell.value for cell in saved_book.active[1]), ("OEM Number", "MSRP", "Date", "Status"))
            saved_book.close()

    def test_completed_duplicate_oem_fans_out_without_pending_lookup(self):
        saved = [("30659531", 119.95, date(2026, 10, 15), "success")]
        results, pending = prepare_crawl_rows(["30659531", "30659531"], saved)
        self.assertEqual(results[0][3], "success")
        self.assertEqual(results[1][1:], results[0][1:])
        self.assertEqual(pending, [])


if __name__ == "__main__":
    unittest.main()