import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import MagicMock, Mock, patch

from openpyxl import Workbook, load_workbook

from scrape_volvo2 import (
    crawl_msrp,
    detail_status,
    detail_url_matches_oem,
    find_search_box,
    find_matching_result,
    is_product_detail_page,
    load_results,
    normalize_part_number,
    parse_msrp,
    parse_product_msrp,
    prepare_crawl_rows,
    read_oem_values,
    resolve_column,
    save_results,
)


class VolvoOEMPartsOnlineCrawlerTests(unittest.TestCase):
    def test_find_search_box_selects_visible_instance(self):
        hidden = Mock()
        hidden.is_visible.return_value = False
        visible = Mock()
        visible.is_visible.return_value = True
        visible.is_enabled.return_value = True
        boxes = Mock()
        boxes.count.return_value = 2
        boxes.nth.side_effect = (hidden, visible)
        page = Mock()
        page.locator.return_value = boxes

        self.assertIs(find_search_box(page), visible)

    def test_normalize_volvo_oem(self):
        self.assertEqual(normalize_part_number("3078-8490"), "30788490")

    def test_parse_msrp_not_sale_price(self):
        self.assertEqual(parse_msrp("$16.26 MSRP: $27.77\nYou Save: $11.51"), 27.77)
        self.assertIsNone(parse_msrp("$16.26 You Save: $11.51"))

    def test_parse_product_msrp_requires_volvo_part_and_scopes_product_text(self):
        self.assertEqual(
            parse_product_msrp("MPN\n30788490\n$16.64 MSRP: $27.77\nRelated Volvo 31338685\nMSRP $99.00"),
            27.77,
        )
        self.assertIsNone(parse_product_msrp("MSRP: $27.77"))

    def test_oem_parts_url_matches_exact_oem(self):
        url = "https://volvo.oempartsonline.com/oem-parts/volvo-oil-filter-ins-30788490"
        self.assertTrue(detail_url_matches_oem(url, "30788490"))
        self.assertFalse(detail_url_matches_oem(url, "3078849"))
        self.assertFalse(detail_url_matches_oem(url, "307884901"))
        self.assertFalse(detail_url_matches_oem("https://example.com/oem-parts/volvo-oil-filter-30788490", "30788490"))

    def test_product_detail_page_uses_oem_parts_route(self):
        page = Mock()
        page.url = "https://volvo.oempartsonline.com/oem-parts/volvo-oil-filter-ins-30788490"
        self.assertTrue(is_product_detail_page(page))

    def test_matching_search_result_requires_exact_oem(self):
        matching_link = Mock()
        matching_link.is_visible.return_value = True
        matching_link.inner_text.return_value = "30788490"
        matching_link.get_attribute.return_value = "/oem-parts/volvo-oil-filter-ins-30788490"
        links = Mock()
        links.count.return_value = 1
        links.nth.return_value = matching_link
        page = Mock()
        page.url = "https://volvo.oempartsonline.com/search?search_str=30788490"
        page.locator.return_value = links

        self.assertIs(find_matching_result(page, "30788490"), matching_link)
        self.assertIsNone(find_matching_result(page, "307884901"))

    def test_status_reports_current_manufacturer_part_number(self):
        self.assertEqual(
            detail_status("MPN\n30788490\nMSRP: $27.77", "3078849", 27.77),
            "success_superseded: 30788490",
        )

    def test_direct_search_extracts_live_style_msrp(self):
        page = MagicMock()
        page.url = "https://volvo.oempartsonline.com/"
        search_box = Mock()
        search_box.press.side_effect = lambda *_: setattr(
            page, "url", "https://volvo.oempartsonline.com/oem-parts/volvo-oil-filter-ins-30788490"
        )
        price_text = "$16.26 MSRP: $27.77\nYou Save: $11.51 (42%)"
        full_text = "Volvo 30788490 Oil Filter Insert\nManufacturer Part Number\n30788490\n" + price_text
        with (
            patch("scrape_volvo2.dismiss_blocking_popups"),
            patch("scrape_volvo2.find_search_box", return_value=search_box),
            patch("scrape_volvo2.wait_for_human_verification"),
            patch("scrape_volvo2.has_vehicle_selection_popup", return_value=False),
            patch("scrape_volvo2.wait_for_product_msrp", return_value=price_text),
        ):
            page.locator.return_value.inner_text.return_value = full_text
            result = crawl_msrp(page, "30788490", [])
        self.assertEqual(result, (27.77, "success"))
        search_box.fill.assert_called_once_with("30788490")
        search_box.press.assert_called_once_with("Enter")
        page.wait_for_url.assert_called_once()

    def test_search_does_not_reuse_previous_product(self):
        page = MagicMock()
        page.url = "https://volvo.oempartsonline.com/oem-parts/volvo-oil-filter-ins-30788490"
        search_box = Mock()
        with (
            patch("scrape_volvo2.dismiss_blocking_popups"),
            patch("scrape_volvo2.find_search_box", return_value=search_box),
            patch("scrape_volvo2.wait_for_human_verification"),
            patch("scrape_volvo2.has_vehicle_selection_popup", return_value=False),
            patch("scrape_volvo2.is_matching_detail_page", return_value=False),
            patch("scrape_volvo2.wait_for_product_msrp") as read_msrp,
        ):
            result = crawl_msrp(page, "400116927", [])

        self.assertEqual(result, (None, "not_found"))
        read_msrp.assert_not_called()

    def test_resolve_column_supports_header_and_letter(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(("Description", "OEM Number"))
        sheet.append(("Oil filter", "30788490"))
        self.assertEqual(resolve_column(sheet, "OEM Number", 1), (2, 2))
        self.assertEqual(resolve_column(sheet, "B", 1), (2, 2))
        workbook.close()

    def test_workbook_read_write_and_duplicate_resume_fans_out_completed_result(self):
        with TemporaryDirectory() as directory:
            input_path = Path(directory) / "parts.xlsx"
            workbook = Workbook()
            workbook.active.append(("Description", "OEM Number"))
            workbook.active.append(("Oil filter", "30788490"))
            workbook.save(input_path)
            workbook.close()
            self.assertEqual(read_oem_values(input_path, None, "OEM Number", 1), ["30788490"])

            output_path = Path(directory) / "results.xlsx"
            rows = [("30788490", 27.77, date(2026, 10, 15), "success")]
            save_results(output_path, rows)
            self.assertEqual(load_results(output_path)[0][:2], rows[0][:2])
            result_book = load_workbook(output_path, data_only=True)
            self.assertEqual(tuple(cell.value for cell in result_book.active[1]), ("OEM Number", "MSRP", "Date", "Status"))
            result_book.close()
            results, pending = prepare_crawl_rows(["30788490", "30788490"], load_results(output_path))
            self.assertEqual(results[0][3], "success")
            self.assertEqual(results[1][1:], results[0][1:])
            self.assertEqual(pending, [])


if __name__ == "__main__":
    unittest.main()