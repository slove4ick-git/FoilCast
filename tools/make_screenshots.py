"""Screenshots for the README from SYNTHETIC demo data (demo/synthetic_*): the self-contained HTML report.

    python tools/make_screenshots.py   # needs: pip install playwright && python -m playwright install chromium

Writes docs/img/report_<lang>.png. The GUI window is not captured here (needs Windows / a display);
the images show the HTML report the program writes next to the workbook."""
import glob
import os
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from foilcast.engine import run_processing  # noqa: E402

LANGS = {"en": "synthetic_cn_cny", "uk": "synthetic_eu_eur", "zh-CN": "synthetic_cn_cny"}
PROFILE = {"synthetic_cn_cny": "example_cn_cny_sea", "synthetic_eu_eur": "example_eu_eur"}


def main():
    from playwright.sync_api import sync_playwright
    out_dir = os.path.join(ROOT, "docs", "img")
    os.makedirs(out_dir, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="foilcast_shots_")
    empty = os.path.join(tmp, "settings.json")
    with open(empty, "w") as fh:
        fh.write("{}")
    with sync_playwright() as p:
        exe = os.environ.get("FOILCAST_CHROME")             # optional: path to a local Chromium
        browser = p.chromium.launch(executable_path=exe) if exe else p.chromium.launch()
        page = browser.new_page(viewport={"width": 1280, "height": 760}, device_scale_factor=1)
        for lang, demo in LANGS.items():
            d = os.path.join(ROOT, "demo", demo)
            files = {"zalyshky": os.path.join(d, "stock.csv"), "spysano": os.path.join(d, "consumption.csv"),
                     "dovidnyk": os.path.join(d, "items.csv"), "zayavky": os.path.join(d, "orders.csv")}
            res = run_processing(files, os.path.join(tmp, lang), settings_path=empty,
                                 overrides={"input_profile": PROFILE[demo], "zayavky": {"today": "2026-12-01"},
                                            "language": {"report": lang}})
            html = glob.glob(os.path.join(os.path.dirname(res["output_path"]), "*.html"))[0]
            page.goto("file://" + html)
            page.wait_for_timeout(400)
            page.evaluate("window.scrollTo(0, 0)")
            target = os.path.join(out_dir, f"report_{lang}.png")
            page.screenshot(path=target)
            print(target)
            if lang == "en":                                      # second tab (Summary)
                page.locator("button").nth(1).click()
                page.wait_for_timeout(300)
                page.evaluate("window.scrollTo(0, 0)")
                target = os.path.join(out_dir, "report_en_summary.png")
                page.screenshot(path=target)
                print(target)
        browser.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
