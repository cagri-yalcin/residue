"""Uses the page as a person does, in Chromium: examples, a dropped file, a phone, hostile names.

    npm ci && npm run vendor && pip install playwright && playwright install chromium
    python scripts/check_page.py [folder for pictures]
"""

from __future__ import annotations

import functools
import http.server
import json
import sys
import tempfile
import threading
import zipfile
from pathlib import Path

from playwright.sync_api import Page, expect, sync_playwright

ROOT = Path(__file__).resolve().parents[1]
SHOWN = {
    "offer.docx": "If they hesitate we go down to 39,000.",
    "price-list.xlsx": "Ada Yılmaz | 91000",
    "report.pdf": "Selin Arslan",
    "our-year.pptx": "North hospital | 310000",
    "photo.jpg": "41.00820, 28.97837",
}


class Quiet(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *_: object) -> None:
        pass


def main() -> int:
    pictures = Path(sys.argv[1]) if len(sys.argv) > 1 else None
    server = http.server.ThreadingHTTPServer(
        ("127.0.0.1", 0), functools.partial(Quiet, directory=str(ROOT / "site"))
    )
    threading.Thread(target=server.serve_forever, daemon=True).start()
    address = f"http://127.0.0.1:{server.server_port}/"
    complaints: list[str] = []
    with sync_playwright() as p:
        browser = p.chromium.launch()

        def fresh(width: int = 1100) -> Page:
            page = browser.new_page(viewport={"width": width, "height": 900})
            page.on("console", lambda m: complaints.append(m.text) if m.type in ("error", "warning") else None)
            page.on("pageerror", lambda e: complaints.append(str(e)))
            page.on("request", lambda r: complaints.append(f"asked {r.url}")
                    if not r.url.startswith((address, "data:", "blob:")) or r.method != "GET" else None)  # fmt: skip
            page.goto(address)
            return page

        page = fresh()
        for name, secret in SHOWN.items():
            page.click(f'[data-example="{name}"]')
            expect(page.locator(".sheet .name")).to_have_text(name)
            expect(page.locator(".carbon", has_text=secret)).to_be_visible()
            expect(page.locator(".verdict")).to_contain_text("Do not send it yet")
            if pictures:
                page.wait_for_timeout(1000)
                page.screenshot(path=pictures / f"{Path(name).stem}.png", full_page=True)

        # Several at once, and what each of the four answers looks like.
        files = ROOT / "test/files"
        page.set_input_files("#file", [files / "word-deleted.left.docx", files / "pdf-box.clean.pdf",
                                       files / "word-author.left.docx", files / "manifest.json"])  # fmt: skip
        expect(page.locator(".sheet")).to_have_count(4)
        words = [page.locator(".sheet").nth(i).get_attribute("data-verdict") for i in range(4)]
        assert words == ["stop", "clean", "look", "unsure"], words

        # A name or a comment is text, whatever stands in it.
        with tempfile.TemporaryDirectory() as folder:
            evil = Path(folder) / "<img src=x onerror=alert(1)>.docx"
            text = "&lt;img src=x onerror=&quot;document.title='x'&quot;&gt;"
            with zipfile.ZipFile(evil, "w") as archive:
                archive.writestr("word/document.xml", f'<w:document><w:p><w:del w:author="{text}"><w:r><w:delText>{text}'
                                                      "</w:delText></w:r></w:del></w:p></w:document>")  # fmt: skip
            page.set_input_files("#file", evil)
            expect(page.locator(".carbon")).to_contain_text("<img src=x onerror=")
        assert page.locator("#results img").count() == 0

        phone = fresh(360)
        phone.click('[data-example="price-list.xlsx"]')
        expect(phone.locator(".carbon").first).to_be_visible()
        wide = phone.evaluate("document.documentElement.scrollWidth")
        assert wide <= 360, f"wider than the phone: {wide}"
        if pictures:
            phone.wait_for_timeout(1000)
            phone.screenshot(path=pictures / "phone.png", full_page=True)
        phone.keyboard.press("Tab")
        browser.close()
    assert not complaints, json.dumps(complaints, indent=1)
    print("the page works, and asked nobody but itself")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
