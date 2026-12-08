"""Render SmartEdU_IR_Slides.html to 16:9 PDF and PNG slide previews via Playwright."""

from __future__ import annotations

from pathlib import Path
from playwright.sync_api import sync_playwright

COURSEWORK_DIR = Path(__file__).resolve().parent.parent
SLIDES_HTML = COURSEWORK_DIR / "presentation" / "SmartEdU_IR_Slides.html"
SLIDES_PDF = COURSEWORK_DIR / "presentation" / "SmartEdU_IR_Slides.pdf"
PREVIEWS_DIR = COURSEWORK_DIR / "presentation" / "slide_previews"


def main() -> None:
    PREVIEWS_DIR.mkdir(parents=True, exist_ok=True)
    url = SLIDES_HTML.resolve().as_uri() + "?export=1"
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page(viewport={"width": 1280, "height": 720}, device_scale_factor=1.5)
        page.goto(url, wait_until="networkidle")
        page.pdf(
            path=str(SLIDES_PDF),
            width="1280px",
            height="720px",
            print_background=True,
            margin={"top": "0px", "right": "0px", "bottom": "0px", "left": "0px"},
        )
        slides = page.locator("section.slide")
        count = slides.count()
        for i in range(count):
            slides.nth(i).screenshot(path=str(PREVIEWS_DIR / f"slide_{i+1:02d}.png"))
        browser.close()
    print(f"Rendered {count} slides to {SLIDES_PDF} and {PREVIEWS_DIR}")


if __name__ == "__main__":
    main()
