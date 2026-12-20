import io
import json
import os
import unittest
from contextlib import redirect_stdout
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import openpyxl

import searchdatahouse as scraper


def page(ids, next_url=None, city="Providencia"):
    cards = []
    for number in ids:
        cards.append({
            "id": "POLYCARD",
            "polycard": {
                "metadata": {"id": str(number), "url": f"portalinmobiliario.com/MLC-{number}"},
                "components": [
                    {"type": "headline", "headline": {"text": "Departamento en venta"}},
                    {"type": "price", "price": {"current_price": {"currency": "CLF", "value": 4500}}},
                    {"type": "attributes_list", "attributes_list": {"texts": ["80 m² útiles"]}},
                ],
            },
        })
    state = {
        "results": cards,
        "pagination": {"next_page": {"url": next_url} if next_url else None},
        "sidebar": {"components": [{
            "type": "APPLIED_FILTERS",
            "filters": [{"id": "city", "values": [{"name": city}]}],
        }]},
    }
    return {"appProps": {"pageProps": {"initialState": state}}}


class ListingMenuTest(unittest.TestCase):
    url = "https://www.portalinmobiliario.com/venta/casa/vitacura-metropolitana"

    def setUp(self):
        self.enterContext(patch.dict(os.environ))
        os.environ.pop("LISTING_URL", None)
        self.enterContext(patch.object(scraper.sys.stdin, "isatty", return_value=True))
        self.enterContext(redirect_stdout(io.StringIO()))

    def choose(self, *answers):
        with patch("builtins.input", side_effect=answers) as prompt:
            result = scraper.choose_listing_url(scraper.DEFAULT_LISTING_URL)
            self.assertEqual(prompt.call_count, len(answers))
            return result

    def test_paste_directly_or_after_option_two(self):
        self.assertEqual(self.choose(self.url), self.url)
        self.assertEqual(self.choose("2", self.url), self.url)
        filtered = self.url + "/_Desde_49#applied_filter_name%3DPrecio"
        self.assertEqual(self.choose(f"[Vitacura]({filtered})"), filtered)

    def test_invalid_input_reprompts_and_eof_cancels(self):
        self.assertEqual(self.choose("9", "2", "https://otro.example/venta", self.url), self.url)
        with self.assertRaises(SystemExit):
            self.choose("2", EOFError())

    def test_default_and_automated_runs(self):
        for option in ("1", ""):
            self.assertEqual(self.choose(option), scraper.DEFAULT_LISTING_URL)
        os.environ["LISTING_URL"] = self.url
        self.assertEqual(self.choose(), self.url)
        os.environ["LISTING_URL"] = "https://portalinmobiliario.com.example/venta"
        with self.assertRaises(SystemExit):
            self.choose()


class ScraperTest(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.checkpoint = str(self.folder / "state.json")
        self.output = str(self.folder / "test.xlsx")
        self.url = "https://www.portalinmobiliario.com/venta/departamento/providencia-metropolitana/"
        settings = patch.multiple(
            scraper, CHECKPOINT_FILE=self.checkpoint, UF_CACHE_FILE=str(self.folder / "uf.json"),
            LISTING_URL=self.url, PROPERTY_TYPE="departamento", OUTPUT_XLSX=self.output,
            ROW_DELAY_SECONDS=0, CHECKPOINT_EVERY_N=2, MAX_LISTINGS=5,
        )
        settings.start()
        self.addCleanup(settings.stop)
        self.enterContext(redirect_stdout(io.StringIO()))

    def test_windows_browser_selection(self):
        with patch.object(scraper.sys, "platform", "win32"), \
                patch.object(scraper, "BROWSER_CHANNEL", None), \
                patch.dict(os.environ, {"PROGRAMFILES(X86)": str(self.folder)}, clear=True):
            with self.assertRaisesRegex(SystemExit, "Microsoft Edge"):
                scraper.browser_channel()
            for name, channel in [("Microsoft/Edge/Application/msedge.exe", "msedge"),
                                  ("Google/Chrome/Application/chrome.exe", "chrome")]:
                path = self.folder / name
                path.parent.mkdir(parents=True)
                path.touch()
                self.assertEqual(scraper.browser_channel(), channel)
            with patch.object(scraper, "BROWSER_CHANNEL", "msedge"):
                self.assertEqual(scraper.browser_channel(), "msedge")

    def test_uf_retry_then_daily_cache(self):
        payload = {"codigo": "uf", "serie": [
            {"fecha": "2026-12-15T03:00:00Z", "valor": 42000},
            {"fecha": "2026-12-14T03:00:00Z", "valor": 41542},
        ]}
        day = date(2026, 12, 14)
        with patch.object(scraper, "urlopen", side_effect=[
            TimeoutError(), io.BytesIO(json.dumps(payload).encode())
        ]) as request:
            self.assertEqual(scraper.daily_uf(day), (41542, "MiIndicador", False))
            self.assertEqual(scraper.daily_uf(day), (41542, "MiIndicador", True))
            self.assertEqual(request.call_count, 2)

    def test_sii_fallback_selects_exact_date_and_rejects_yesterdays_cache(self):
        html = b"""
        <div id="mes_enero"><table><tr><th>14</th><td>39.724,15</td></tr></table></div>
        <div id="mes_diciembre"><div><table><tr>
        <th>4</th><td>41.467,45</td><th><strong>14</strong></th><td>41.542,00</td>
        <th>24</th><td>41.622,24</td></tr></table></div></div>"""
        stale = io.BytesIO(b'{"codigo":"uf","serie":[{"fecha":"2026-12-13","valor":40000}]}')
        with patch.object(scraper, "urlopen", side_effect=[stale, TimeoutError(), io.BytesIO(html)]):
            self.assertEqual(scraper.daily_uf(date(2026, 12, 14)), (41542, "SII", False))
        with patch.object(scraper, "urlopen", side_effect=TimeoutError()):
            self.assertIsNone(scraper.daily_uf(date(2026, 12, 15))[0])

    def test_no_rate_and_reexport_when_rate_recovers(self):
        state = scraper.empty_checkpoint_state()
        data = page([1, 2, 3])
        cards = scraper.parse_polycards(data)
        cards[1]["polycard"]["components"][1]["price"]["current_price"] = {
            "currency": "CLP", "value": 192000000,
        }
        cards[2]["polycard"]["components"].pop()
        scraper.collect_page(state, data, set(), None)
        with patch.dict(os.environ, LISTING_URL=self.url, CHECKPOINT_FILE=self.checkpoint,
                        OUTPUT_XLSX=self.output), patch.object(scraper, "sync_playwright") as browser:
            with patch.object(scraper, "urlopen", side_effect=TimeoutError()):
                scraper.main()
            original = Path(self.output).read_bytes()
            with patch.object(scraper, "daily_uf", return_value=(40000, "SII", False)):
                scraper.main()
            browser.assert_not_called()
        self.assertEqual(Path(self.output).read_bytes(), original)
        first = openpyxl.load_workbook(self.output)
        ws = first["Listings"]
        self.assertEqual(ws["J2"].value, 56.25)
        self.assertTrue(ws["J2"].fill.fgColor.rgb.endswith("FFC7CE"))
        self.assertEqual(ws["E3"].value, 192000000)
        self.assertEqual(ws["J3"].value, "Not listed")
        self.assertEqual(ws["J4"].value, "Not listed")
        first.close()
        second = openpyxl.load_workbook(next(self.folder.glob("test_*.xlsx")))
        self.assertEqual(second["Listings"]["J3"].value, 60)
        self.assertFalse(second["Listings"]["J3"].fill.fgColor.rgb.endswith("FFC7CE"))
        self.assertEqual(dict(zip(*second["Session Info"].values))["UF Source"], "SII")
        second.close()

    def test_uf_per_m2_alert_uses_unrounded_ratio_only(self):
        cases = [
            (None, 5999.9, 100, 59.999, True),
            (None, 1932, 32.2, 60, False),
            (None, 6000.1, 100, 60.001, False),
            (239999999, None, 100, 59.99999975, True),
            (240000000, None, 100, 60, False),
            (None, 0, 100, "Not listed", False),
            (None, 4500, 0, "Not listed", False),
        ]
        rows = [scraper.add_price_metrics({
            "Price_CLP": clp, "Price_UF": uf, "Useful_Area_m2": area,
        }, 40000) for clp, uf, area, _, _ in cases]
        scraper.export_excel(self.output, scraper.pd.DataFrame(rows), scraper.pd.DataFrame(), {})
        book = openpyxl.load_workbook(self.output)
        self.addCleanup(book.close)
        sheet = book["Listings"]
        headers = [cell.value for cell in sheet[1]]
        for row, (_, _, _, expected, red) in zip(sheet.iter_rows(min_row=2), cases, strict=True):
            ratio = row[headers.index("Price_UF_per_m2")]
            self.assertEqual(ratio.value, expected)
            if red:
                self.assertIn("UF/m²", ratio.number_format)
            highlights = [cell.column for cell in row if cell.fill.fgColor.rgb.endswith("FFC7CE")]
            self.assertEqual(highlights, [ratio.column] if red else [])

    def test_resume_5_then_50(self):
        first_page = page(range(48), next_url="page2")
        state = scraper.empty_checkpoint_state()
        scraper.collect_page(state, first_page, set(), 40000)
        state = scraper.load_checkpoint()
        self.assertEqual((state["current_url"], state["page_offset"]), (self.url, 5))
        seen = set(state["scraped_urls"])
        with patch.object(scraper, "MAX_LISTINGS", 50):
            scraper.collect_page(state, first_page, seen, 40000)
            self.assertEqual((state["current_url"], state["page_offset"]), ("page2", 0))
            dupes = scraper.collect_page(state, page([47, 48, 49, 50]), seen, 40000)
        state = scraper.load_checkpoint()
        self.assertEqual(dupes, 1)
        self.assertEqual(state["page_offset"], 3)
        self.assertEqual(state["page_number"], 2)
        self.assertEqual([r["Source_URL"].split("-")[-1] for r in state["rows"]],
                         [str(n) for n in range(50)])
        self.assertEqual(state["rows"][0]["Comuna"], "Providencia")

    def test_reordered_and_filtered_cards(self):
        data = page(range(7))
        scraper.parse_polycards(data)[1]["polycard"]["components"][0]["headline"]["text"] = "Casa"
        state = scraper.empty_checkpoint_state()
        scraper.collect_page(state, data, set(), None)
        self.assertEqual(state["page_offset"], 6)
        state = scraper.load_checkpoint()
        with patch.object(scraper, "MAX_LISTINGS", 10):
            scraper.collect_page(state, page([6, 0, 2, 3, 4, 5]), set(state["scraped_urls"]), None)
        self.assertEqual(state["completed_rows"], 6)
        self.assertTrue(state["rows"][-1]["Source_URL"].endswith("MLC-6"))
        self.assertEqual(state["current_url"], "")

    def test_legacy_checkpoint_and_other_search_restart(self):
        scraper.save_checkpoint({"listing_url": self.url, "current_url": "page2"})
        self.assertEqual(scraper.load_checkpoint(), scraper.empty_checkpoint_state())
        state = scraper.empty_checkpoint_state()
        state.update(listing_url="another_search", current_url="page3")
        scraper.save_checkpoint(state)
        self.assertEqual(scraper.load_checkpoint(), scraper.empty_checkpoint_state())

    def test_location_and_useful_area(self):
        self.assertEqual(scraper.build_search_slug(scraper.DEFAULT_LISTING_URL), "properties_casa_las_condes")
        self.assertEqual(scraper.build_search_slug(self.url), "properties_departamento_providencia")
        self.assertEqual(scraper.useful_area_m2(["80,5 m2 útiles", "115 m² totales"]), 80.5)
        self.assertIsNone(scraper.useful_area_m2(["115 m² de terreno"]))
