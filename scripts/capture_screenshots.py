"""
Automated Playwright Chromium screenshot capture for the SmartEdU FastAPI portal.

Starts uvicorn on an ephemeral port, waits for /api/stats, captures 5 high-DPI
screenshots into Coursework/figures/screenshots/, and shuts down cleanly.
"""

from __future__ import annotations

import socket
import subprocess
import sys
import time
import urllib.request
from pathlib import Path

from playwright.sync_api import sync_playwright

COURSEWORK_DIR = Path(__file__).resolve().parent.parent
SCREENSHOT_DIR = COURSEWORK_DIR / "figures" / "screenshots"


def _free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def _wait_ready(url: str, timeout_s: float = 45.0) -> None:
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    deadline = time.time() + timeout_s
    while time.time() < deadline:
        try:
            with opener.open(url, timeout=30.0) as resp:
                if resp.status == 200:
                    return
        except Exception:
            time.sleep(0.5)
    raise RuntimeError(f"Server did not become ready at {url} within {timeout_s}s")


def main() -> None:
    SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)
    port = _free_port()
    base_url = f"http://127.0.0.1:{port}"

    proc = subprocess.Popen(
        [sys.executable, "-m", "uvicorn", "src.app:app", "--host", "127.0.0.1", "--port", str(port)],
        cwd=str(COURSEWORK_DIR),
        stdout=subprocess.DEVNULL,
        stderr=subprocess.STDOUT,
    )
    try:
        _wait_ready(f"{base_url}/api/stats", timeout_s=120.0)
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            context = browser.new_context(
                viewport={"width": 1440, "height": 900},
                device_scale_factor=2,
            )
            page = context.new_page()

            # 1. Unified Hybrid Search
            page.goto(base_url, wait_until="networkidle")
            page.wait_for_selector(".result-card", timeout=10000)
            page.screenshot(path=str(SCREENSHOT_DIR / "ui_1_hybrid_search.png"))

            # 2. Structured SIS & XML Explorer (with active XPath prerequisite predicate)
            page.click('button[data-tab="structured"]')
            page.fill("#s-maxgpa", "2.5")
            page.fill("#s-maxatt", "0.75")
            page.click('button:has-text("Query Student Records")')
            page.fill("#x-prereq", "CS204")
            page.click('button:has-text("Execute XPath Query")')
            page.wait_for_selector("#students-tbody tr", timeout=10000)
            page.wait_for_selector("#xml-results .result-card", timeout=10000)
            page.wait_for_timeout(300)
            page.screenshot(path=str(SCREENSHOT_DIR / "ui_2_structured_sis_xml.png"))

            # 3. Side-by-Side Method Comparison
            page.click('button[data-tab="compare"]')
            page.wait_for_selector("#compare-grid .compare-col", timeout=10000)
            page.screenshot(path=str(SCREENSHOT_DIR / "ui_3_method_comparison.png"))

            # 4. Evaluation Analytics
            page.click('button[data-tab="analytics"]')
            page.wait_for_selector("#analytics-tbody tr", timeout=10000)
            page.screenshot(path=str(SCREENSHOT_DIR / "ui_4_student_profile_analytics.png"))

            # 5. 360-degree Student Profile Modal
            page.click('button[data-tab="structured"]')
            page.wait_for_selector("#students-tbody tr .clickable", timeout=10000)
            page.click("#students-tbody tr .clickable")
            page.wait_for_selector("#profile-modal.open #profile-modal-body table", timeout=10000)
            page.screenshot(path=str(SCREENSHOT_DIR / "ui_5_student_profile_modal.png"))

            browser.close()
        print("Captured 5 UI screenshots in", SCREENSHOT_DIR)
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()


if __name__ == "__main__":
    main()
