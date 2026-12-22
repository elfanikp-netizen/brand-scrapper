import unittest
from unittest.mock import Mock, patch

import scrape_nissan as shared
from scrape_nissan_oempartsonline import (
    detail_status,
    detail_url_matches_oem,
    dismiss_obstructive_popups,
    crawl_msrp,
    find_matching_result,
    find_result_msrp_text,
    is_product_detail_page,
    parse_product_msrp,
)


class NissanOemPartsOnlineTests(unittest.TestCase):
    def test_parse_product_msrp_from_discount_text(self):
        text = "$282.39\n$138.21 (32%) below MSRP $420.60"

        self.assertEqual(parse_product_msrp(text), 420.60)

    def test_parse_product_msrp_returns_none_when_label_has_no_value(self):
        self.assertIsNone(parse_product_msrp("MSRP varies by dealer"))

    def test_detail_url_matches_hyphenless_oem_suffix(self):
        self.assertTrue(
            detail_url_matches_oem(
                "https://nissan.oempartsonline.com/oem-parts/nissan-air-cleaner-165009tj0a",
                "16500-9TJ0A",
            )
        )
        self.assertFalse(
            detail_url_matches_oem(
                "https://nissan.oempartsonline.com/oem-parts/nissan-air-cleaner-165009tj0a",
                "16500-9TJ0B",
            )
        )

    def test_find_matching_result_matches_part_number(self):
        page = Mock()
        link = Mock()
        link.inner_text.return_value = "16500-9TJ0A"
        link.get_attribute.return_value = "/oem-parts/nissan-air-cleaner-165009tj0a"
        page.locator.return_value.count.return_value = 1
        page.locator.return_value.nth.return_value = link

        self.assertIs(find_matching_result(page, "16500-9TJ0A"), link)

    def test_find_search_box_skips_hidden_duplicate_inputs(self):
        from scrape_nissan_oempartsonline import find_search_box

        page = Mock()
        locator = Mock()
        hidden = Mock()
        visible = Mock()
        hidden.is_visible.return_value = False
        visible.is_visible.return_value = True
        visible.is_enabled.return_value = True
        locator.count.return_value = 2
        locator.nth.side_effect = [hidden, visible]
        page.locator.return_value = locator

        self.assertIs(find_search_box(page), visible)

    def test_dismiss_popup_clicks_icon_only_close_at_dialog_top_right(self):
        from scrape_nissan_oempartsonline import POPUP_CONTAINER_SELECTOR

        page = Mock()
        containers = Mock()
        container = Mock()
        buttons = Mock()
        close_button = Mock()
        page.locator.side_effect = lambda selector: (
            containers if selector == POPUP_CONTAINER_SELECTOR else Mock(count=Mock(return_value=0))
        )
        containers.count.return_value = 1
        containers.nth.return_value = container
        container.is_visible.return_value = True
        container.bounding_box.return_value = {"x": 100, "y": 100, "width": 500, "height": 600}
        container.locator.return_value = buttons
        buttons.count.return_value = 1
        buttons.nth.return_value = close_button
        close_button.is_visible.return_value = True
        close_button.is_enabled.return_value = True
        close_button.inner_text.return_value = ""
        close_button.get_attribute.return_value = None
        close_button.bounding_box.return_value = {"x": 565, "y": 112, "width": 24, "height": 24}

        with patch("scrape_nissan_oempartsonline.shared.dismiss_blocking_popups"):
            dismiss_obstructive_popups(page)

        close_button.click.assert_called_once_with(timeout=1_000)

    def test_result_msrp_comes_from_matching_product_container(self):
        link = Mock()
        container = Mock()
        container.inner_text.return_value = "Air Cleaner\n16500-9TJ0A\n$138.21 below MSRP $420.60"
        link.locator.return_value = container

        self.assertEqual(
            find_result_msrp_text(link, "16500-9TJ0A"),
            "Air Cleaner\n16500-9TJ0A\n$138.21 below MSRP $420.60",
        )

    def test_product_detail_page_uses_oem_parts_route(self):
        page = Mock()
        page.url = "https://nissan.oempartsonline.com/oem-parts/nissan-air-cleaner-165009tj0a"

        self.assertTrue(is_product_detail_page(page))

    def test_status_reports_superseded_mpn(self):
        self.assertEqual(
            detail_status("MPN\n16500-9TJ0B", "16500-9TJ0A", 420.60),
            "success_superseded: 16500-9TJ0B",
        )

    def test_missing_result_card_price_navigates_directly_to_same_site_detail(self):
        page = Mock()
        page.url = "https://nissan.oempartsonline.com/search?search_str=63100EZ40C"
        search_box = Mock()
        result_link = Mock()
        result_link.get_attribute.return_value = "/oem-parts/nissan-fender-63100ez40c"
        detail_text = "Fender Nissan MPN 63100-EZ40C\n$207.14 below MSRP $538.67"
        with (
            patch("scrape_nissan_oempartsonline.dismiss_obstructive_popups"),
            patch("scrape_nissan_oempartsonline.find_search_box", return_value=search_box),
            patch("scrape_nissan_oempartsonline.shared.wait_for_human_verification"),
            patch("scrape_nissan_oempartsonline.wait_for_matching_result", return_value=result_link),
            patch("scrape_nissan_oempartsonline.find_result_msrp_text", return_value=None),
            patch("scrape_nissan_oempartsonline.is_product_detail_page", side_effect=[False, True]),
            patch("scrape_nissan_oempartsonline.wait_for_product_detail", return_value=True),
            patch("scrape_nissan_oempartsonline.is_matching_detail_page", return_value=True),
            patch("scrape_nissan_oempartsonline.wait_for_product_msrp", return_value=detail_text),
        ):
            page.locator.return_value.inner_text.return_value = detail_text
            result = crawl_msrp(page, "63100EZ40C", [])

        self.assertEqual(result, (538.67, "success"))
        page.goto.assert_called_once_with(
            "https://nissan.oempartsonline.com/oem-parts/nissan-fender-63100ez40c",
            wait_until="domcontentloaded",
            timeout=30_000,
        )


if __name__ == "__main__":
    unittest.main()