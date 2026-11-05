import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook

from scrape_mazda import (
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


class MazdaCrawlerTests(unittest.TestCase):
    def test_normalize_alphanumeric_part_number(self):
        self.assertEqual(normalize_part_number("PE01-14-302"), "PE0114302")

    def test_parse_msrp_from_product_detail(self):
        self.assertEqual(parse_msrp("Price $11.39\nMSRP $15.69"), 15.69)
        self.assertIsNone(parse_msrp("Price: $15.69"))

    def test_detail_url_matches_oem(self):
        self.assertTrue(
            detail_url_matches_oem(
                "https://mazda.oempartsonline.com/oem-parts/mazda-oil-filter-pe0114302",
                "PE01-14-302",
            )
        )
        self.assertFalse(
            detail_url_matches_oem(
                "https://example.com/oem-parts/mazda-oil-filter-pe0114302",
                "PE01-14-302",
            )
        )

    def test_result_match_prefers_exact_oem(self):
        related = Mock()
        related.is_visible.return_value = True
        related.inner_text.return_value = "PE01-14-302CMV"
        related.get_attribute.return_value = "/oem-parts/mazda-oil-filter-pe0114302cmv"
        exact = Mock()
        exact.is_visible.return_value = True
        exact.inner_text.return_value = "PE01-14-302"
        exact.get_attribute.return_value = "/oem-parts/mazda-oil-filter-pe0114302"
        links = Mock()
        links.count.return_value = 2
        links.nth.side_effect = lambda index: (related, exact)[index]
        page = Mock()
        page.locator.return_value = links

        self.assertIs(find_matching_result(page, "PE01-14-302"), exact)

    def test_result_match_rejects_prefix_and_ambiguous_candidates(self):
        first = Mock()
        first.is_visible.return_value = True
        first.inner_text.return_value = "1WPE-14-302"
        first.get_attribute.return_value = "/oem-parts/mazda-oil-filter-1wpe14302"
        second = Mock()
        second.is_visible.return_value = True
        second.inner_text.return_value = "PE01-14-302CMV"
        second.get_attribute.return_value = "/oem-parts/mazda-oil-filter-pe0114302cmv"
        links = Mock()
        links.count.return_value = 2
        links.nth.side_effect = lambda index: (first, second)[index]
        page = Mock()
        page.url = "https://mazda.oempartsonline.com/search?search_str=PE01-14-302"
        page.locator.return_value = links

        self.assertIsNone(find_matching_result(page, "PE01-14-302"))

    def test_detail_page_matches_mpn(self):
        page = Mock()
        page.url = "https://mazda.oempartsonline.com/oem-parts/mazda-oil-filter"
        page.locator.return_value.inner_text.return_value = "Oil Filter\nMPN PE01-14-302\nMSRP $15.69"

        self.assertTrue(is_matching_detail_page(page, "PE01-14-302"))

    def test_crawl_opens_matching_result_and_reads_msrp(self):
        page = Mock()
        page.url = "https://mazda.oempartsonline.com/"
        page.locator.return_value.inner_text.return_value = "Oil Filter\nPart Number: PE01-14-302\nMSRP $15.69"
        search_box = Mock()
        matching_result = Mock()
        with (
            patch("scrape_mazda.dismiss_blocking_popups"),
            patch("scrape_mazda.find_search_box", return_value=search_box),
            patch("scrape_mazda.wait_for_human_verification"),
            patch("scrape_mazda.is_matching_detail_page", side_effect=[False, True]),
            patch("scrape_mazda.wait_for_matching_result", return_value=matching_result),
        ):
            result = crawl_msrp(page, "PE01-14-302", [])

        self.assertEqual(result, (15.69, "success"))
        search_box.fill.assert_called_once_with("PE01-14-302")
        matching_result.click.assert_called_once_with(timeout=10_000)

    def test_detail_status_reports_superseded_part(self):
        self.assertEqual(
            detail_status("MPN PE01-14-302CMV", "PE01-14-302", 15.69),
            "success_superseded: PE01-14-302CMV",
        )

    def test_excel_column_and_result_workbook_round_trip(self):
        with TemporaryDirectory() as directory:
            output = Path(directory) / "results.xlsx"
            workbook = Workbook()
            workbook.active.append(("Description", "OEM Number"))
            workbook.active.append(("Oil filter", "PE01-14-302"))
            workbook.save(output)
            workbook.close()
            self.assertEqual(read_oem_values(output, None, "OEM Number", 1), ["PE01-14-302"])
            source_book = load_workbook(output)
            self.assertEqual(resolve_column(source_book.active, "B", 1), (2, 2))
            source_book.close()

            rows = [("PE01-14-302", 15.69, date(2026, 10, 15), "success")]
            result_path = output.with_name("saved.xlsx")
            save_results(result_path, rows)
            loaded = load_results(result_path)
            self.assertEqual(loaded[0][:2], rows[0][:2])
            saved_book = load_workbook(result_path, data_only=True)
            self.assertEqual(tuple(cell.value for cell in saved_book.active[1]), ("OEM Number", "MSRP", "Date", "Status"))
            saved_book.close()

    def test_completed_duplicate_oem_fans_out_without_pending_lookup(self):
        saved = [("PE01-14-302", 15.69, date(2026, 10, 15), "success")]
        results, pending = prepare_crawl_rows(["PE01-14-302", "PE01-14-302"], saved)
        self.assertEqual(results[0][3], "success")
        self.assertEqual(results[1][1:], results[0][1:])
        self.assertEqual(pending, [])


if __name__ == "__main__":
    unittest.main()