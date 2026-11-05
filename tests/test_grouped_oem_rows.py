import importlib.util
import sys
import unittest
from datetime import date
from pathlib import Path


SHARED_DIR = Path(__file__).resolve().parents[1] / "scrapper-shared"
sys.path.insert(0, str(SHARED_DIR))

from parts_giant_crawler import fan_out_result, prepare_crawl_rows


CRAWLER_PATHS = [
    Path(__file__).resolve().parents[1] / "scrapper-acura" / "scrape_acura.py",
    Path(__file__).resolve().parents[1] / "scrapper-audi" / "scrape_audi.py",
    Path(__file__).resolve().parents[1] / "scrapper-bmw" / "scrape_bmw.py",
    Path(__file__).resolve().parents[1] / "scrapper-chrysler" / "scrape_chrysler.py",
    Path(__file__).resolve().parents[1] / "scrapper-chrysler" / "scrape_chrysler2.py",
    Path(__file__).resolve().parents[1] / "scrapper-gmc" / "scrape_gmc.py",
    Path(__file__).resolve().parents[1] / "scrapper-honda" / "scrape_honda.py",
    Path(__file__).resolve().parents[1] / "scrapper-hyundai" / "scrape_hyundai.py",
    Path(__file__).resolve().parents[1] / "scrapper-infiniti" / "scrape_infiniti.py",
    Path(__file__).resolve().parents[1] / "scrapper-kia" / "scrape_kia.py",
    Path(__file__).resolve().parents[1] / "scrapper-mazda" / "scrape_mazda.py",
    Path(__file__).resolve().parents[1] / "scrapper-nissan" / "scrape_nissan.py",
    Path(__file__).resolve().parents[1] / "scrapper-porsche" / "scrape_porsche.py",
    Path(__file__).resolve().parents[1] / "scrapper-toyota" / "scrape_toyota.py",
    Path(__file__).resolve().parents[1] / "scrapper-volvo" / "scrape_volvo.py",
    Path(__file__).resolve().parents[1] / "scrapper-volvo" / "scrape_volvo2.py",
    Path(__file__).resolve().parents[1] / "scrapper-vw" / "scrape_vw.py",
]
WRAPPER_PATHS = [
    Path(__file__).resolve().parents[1] / "scrapper-ford" / "scrape_ford.py",
    Path(__file__).resolve().parents[1] / "scrapper-lexus" / "scrape_lexus.py",
    Path(__file__).resolve().parents[1] / "scrapper-subaru" / "scrape_subaru.py",
]


def load_crawler(path: Path):
    spec = importlib.util.spec_from_file_location(path.stem, path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Cannot load crawler module {path}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class GroupedOemRowsTests(unittest.TestCase):
    def test_pending_rows_are_grouped_by_normalized_oem(self) -> None:
        oems = ["AB-123", "ab 123", "ZX-9"]

        results, pending = prepare_crawl_rows(oems, [])

        self.assertEqual(len(results), len(oems))
        self.assertEqual(pending, [(0, "AB-123"), (2, "ZX-9")])

    def test_completed_resume_result_fans_out_without_recrawling(self) -> None:
        crawled_on = date(2026, 11, 4)
        oems = ["AB-123", "ab 123"]

        results, pending = prepare_crawl_rows(
            oems,
            [("AB123", 19.95, crawled_on, "success")],
        )

        self.assertEqual(pending, [])
        self.assertEqual(
            results,
            [
                ("AB-123", 19.95, crawled_on, "success"),
                ("ab 123", 19.95, crawled_on, "success"),
            ],
        )

    def test_crawl_result_fans_out_and_preserves_input_order_and_values(self) -> None:
        oems = ["AB-123", "ZX-9", "ab 123"]
        results = [(oem, None, date.today(), "pending") for oem in oems]
        crawled_on = date(2026, 11, 4)

        fan_out_result(results, oems, "AB123", ("AB123", 19.95, crawled_on, "success"))

        self.assertEqual(
            results,
            [
                ("AB-123", 19.95, crawled_on, "success"),
                ("ZX-9", None, results[1][2], "pending"),
                ("ab 123", 19.95, crawled_on, "success"),
            ],
        )

    def test_all_independent_crawlers_group_resume_and_fan_out(self) -> None:
        oems = ["AB-123", "ab 123", "ZX-9"]
        crawled_on = date(2026, 11, 4)
        for path in CRAWLER_PATHS:
            with self.subTest(crawler=path.name):
                crawler = load_crawler(path)
                results, pending = crawler.prepare_crawl_rows(oems, [])
                self.assertEqual(len(results), len(oems))
                self.assertEqual(pending, [(0, "AB-123"), (2, "ZX-9")])
                crawler.fan_out_result(
                    results,
                    oems,
                    "AB123",
                    ("AB123", 19.95, crawled_on, "success"),
                )
                self.assertEqual(results[0], ("AB-123", 19.95, crawled_on, "success"))
                self.assertEqual(results[1], ("ab 123", 19.95, crawled_on, "success"))
                self.assertEqual(results[2][0], "ZX-9")

                resumed, resume_pending = crawler.prepare_crawl_rows(
                    oems,
                    [("AB123", 19.95, crawled_on, "success")],
                )
                self.assertEqual(resume_pending, [(2, "ZX-9")])
                self.assertEqual(resumed[0][1:], resumed[1][1:])

                crawler.fan_out_result(
                    results,
                    oems,
                    "AB123",
                    ("AB123", None, crawled_on, "error: unavailable"),
                )
                self.assertEqual(results[0], ("AB-123", None, crawled_on, "error: unavailable"))
                self.assertEqual(results[1], ("ab 123", None, crawled_on, "error: unavailable"))

    def test_shared_brand_wrappers_use_the_grouped_crawler(self) -> None:
        for path in WRAPPER_PATHS:
            with self.subTest(wrapper=path.name):
                wrapper = load_crawler(path)
                self.assertIs(wrapper.run, sys.modules["parts_giant_crawler"].run)


if __name__ == "__main__":
    unittest.main()