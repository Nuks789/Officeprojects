"""
India Post Delivery Statistics Scraper

Automates downloading division-level delivery statistics from India Post's
MIS portal and consolidates them into a single Excel workbook.

Usage:
    python delivery_statistics_scraper.py [--download-dir DIR] [--headless] [--timeout SEC]
"""

import argparse
import glob
import logging
import os
import re
import shutil
import sys
import time
from contextlib import contextmanager
from functools import wraps
from pathlib import Path
from typing import Optional

import pandas as pd
from selenium import webdriver
from selenium.common.exceptions import (
    NoSuchElementException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select, WebDriverWait

# ───────────────────────── Logging ─────────────────────────

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

# ───────────────────────── Constants ─────────────────────────

START_URL = "https://app.indiapost.gov.in/misreports/delivery-statistics"
DEFAULT_DOWNLOAD_DIR = Path.home() / "DeliveryStatistics"

LEVEL_DROPDOWN_ID = "FilterOfficeType"
DIVISION_DROPDOWN_ID = "pdnSelection"
LEVEL_VALUE = "PDN"

MAX_RETRIES = 3
RETRY_DELAY_SECONDS = 3
CSV_POLL_INTERVAL = 0.5
CSV_DOWNLOAD_TIMEOUT = 120
DROPDOWN_SETTLE_SECONDS = 2
SUBMIT_SETTLE_SECONDS = 1

SKIP_KEYWORDS = frozenset([
    "supdt of speedpost",
    "supdt of parcel",
])

# ───────────────────────── Utilities ─────────────────────────


def sanitize_filename(name: str) -> str:
    """Remove characters that are illegal in file names."""
    return re.sub(r'[\\/:"*?<>|]+', "_", name).strip()


def js_click(driver: webdriver.Chrome, element) -> None:
    """Click an element via JavaScript to bypass overlay issues."""
    driver.execute_script("arguments[0].click();", element)


def should_skip(division_name: str) -> bool:
    """Return True if the division should be skipped based on keywords."""
    lower = division_name.lower()
    return any(kw in lower for kw in SKIP_KEYWORDS)


def retry(max_attempts: int = MAX_RETRIES, delay: float = RETRY_DELAY_SECONDS):
    """Decorator that retries a function up to *max_attempts* times."""

    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            last_exc = None
            for attempt in range(1, max_attempts + 1):
                try:
                    return func(*args, **kwargs)
                except Exception as exc:
                    last_exc = exc
                    log.warning(
                        "  Attempt %d/%d failed: %s", attempt, max_attempts, exc
                    )
                    if attempt < max_attempts:
                        time.sleep(delay)
            raise last_exc  # type: ignore[misc]

        return wrapper

    return decorator


# ───────────────────────── CSV Download Helpers ─────────────────────────


def _csv_snapshot(directory: Path) -> set[str]:
    return set(glob.glob(str(directory / "*.csv")))


def _wait_for_new_csv(
    directory: Path,
    before: set[str],
    timeout: float = CSV_DOWNLOAD_TIMEOUT,
) -> Optional[str]:
    """Poll *directory* until a new CSV appears that wasn't in *before*."""
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        # Ignore partially-downloaded files (.crdownload / .tmp)
        current = {
            f
            for f in glob.glob(str(directory / "*.csv"))
            if not f.endswith((".crdownload", ".tmp"))
        }
        new_files = current - before
        if new_files:
            return new_files.pop()
        time.sleep(CSV_POLL_INTERVAL)
    return None


# ───────────────────────── Browser Management ─────────────────────────


@contextmanager
def create_driver(download_dir: Path, headless: bool = False):
    """Yield a configured Chrome WebDriver; quit it on exit."""
    opts = Options()
    opts.add_argument("--start-maximized")
    opts.add_experimental_option(
        "prefs",
        {
            "download.default_directory": str(download_dir),
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
        },
    )
    if headless:
        opts.add_argument("--headless=new")

    driver = webdriver.Chrome(options=opts)
    try:
        # Belt-and-suspenders: also set download path via CDP
        driver.execute_cdp_cmd(
            "Page.setDownloadBehavior",
            {"behavior": "allow", "downloadPath": str(download_dir)},
        )
        yield driver
    finally:
        driver.quit()
        log.info("Browser closed.")


# ───────────────────────── Core Logic ─────────────────────────


class DeliveryStatsScraper:
    """Encapsulates the scraping workflow."""

    def __init__(self, driver: webdriver.Chrome, download_dir: Path, timeout: int):
        self.driver = driver
        self.download_dir = download_dir
        self.wait = WebDriverWait(
            driver,
            timeout,
            ignored_exceptions=[StaleElementReferenceException],
        )
        self.failed_divisions: list[str] = []

    # ── helpers ──

    def _select_dropdown(self, element_id: str, value: str) -> None:
        dropdown = Select(self.driver.find_element(By.ID, element_id))
        dropdown.select_by_value(value)

    def _click_submit(self) -> None:
        btn = self.wait.until(
            EC.element_to_be_clickable(
                (By.XPATH, "//button[normalize-space()='Submit']")
            )
        )
        js_click(self.driver, btn)

    def _click_csv_export(self) -> None:
        btn = self.wait.until(
            EC.element_to_be_clickable(
                (By.XPATH, "//button[contains(.,'CSV')] | //a[contains(.,'CSV')]")
            )
        )
        js_click(self.driver, btn)

    # ── download one division ──

    @retry()
    def _download_division(self, value: str, name: str) -> None:
        before = _csv_snapshot(self.download_dir)

        self._select_dropdown(DIVISION_DROPDOWN_ID, value)
        time.sleep(SUBMIT_SETTLE_SECONDS)

        self._click_submit()
        self._click_csv_export()

        new_csv = _wait_for_new_csv(self.download_dir, before)
        if new_csv is None:
            raise TimeoutException(
                f"CSV download timed out after {CSV_DOWNLOAD_TIMEOUT}s for {name}"
            )

        target = self.download_dir / f"{sanitize_filename(name)}.csv"
        target.unlink(missing_ok=True)
        shutil.move(new_csv, str(target))

    # ── main loop ──

    def scrape_all(self) -> None:
        self.driver.get(START_URL)

        input(
            "\n>>> Log in manually, select From-Date & To-Date, then press ENTER..."
        )

        self.wait.until(EC.presence_of_element_located((By.ID, LEVEL_DROPDOWN_ID)))
        time.sleep(DROPDOWN_SETTLE_SECONDS)

        # Select "PDN" level
        self._select_dropdown(LEVEL_DROPDOWN_ID, LEVEL_VALUE)
        time.sleep(DROPDOWN_SETTLE_SECONDS)

        # Collect all divisions
        division_el = Select(self.driver.find_element(By.ID, DIVISION_DROPDOWN_ID))
        divisions = [
            (opt.get_attribute("value"), opt.text.strip())
            for opt in division_el.options
            if opt.get_attribute("value") != "all"
        ]
        log.info("Found %d divisions.", len(divisions))

        for value, name in divisions:
            if should_skip(name):
                log.info("Skipping: %s", name)
                continue

            log.info("Processing: %s", name)
            try:
                self._download_division(value, name)
                log.info("  Saved: %s.csv", sanitize_filename(name))
            except Exception:
                log.exception("  FAILED after %d attempts: %s", MAX_RETRIES, name)
                self.failed_divisions.append(name)

        self._log_failures()

    def _log_failures(self) -> None:
        if not self.failed_divisions:
            return
        failed_log = self.download_dir / "FAILED_DIVISIONS.txt"
        failed_log.write_text(
            "\n".join(self.failed_divisions) + "\n", encoding="utf-8"
        )
        log.warning(
            "%d divisions failed — see %s", len(self.failed_divisions), failed_log
        )


# ───────────────────────── Consolidation ─────────────────────────


def consolidate_csvs(directory: Path) -> Optional[Path]:
    """Read every CSV in *directory*, tag with division name, write one .xlsx."""
    csv_files = sorted(directory.glob("*.csv"))
    if not csv_files:
        log.warning("No CSV files found in %s — nothing to consolidate.", directory)
        return None

    frames: list[pd.DataFrame] = []
    for csv_path in csv_files:
        try:
            df = pd.read_csv(csv_path)
        except Exception:
            log.exception("Failed to read %s, skipping.", csv_path.name)
            continue
        df.insert(0, "Division", csv_path.stem)
        frames.append(df)

    if not frames:
        log.warning("All CSVs failed to parse — no output written.")
        return None

    out = directory / "Delivery_Statistics_Consolidated.xlsx"
    pd.concat(frames, ignore_index=True).to_excel(str(out), index=False)
    log.info("Consolidated %d files -> %s", len(frames), out)
    return out


# ───────────────────────── CLI ─────────────────────────


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Scrape India Post delivery statistics by division."
    )
    parser.add_argument(
        "--download-dir",
        type=Path,
        default=DEFAULT_DOWNLOAD_DIR,
        help="Directory for downloaded CSVs and the consolidated Excel file "
        f"(default: {DEFAULT_DOWNLOAD_DIR})",
    )
    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run Chrome in headless mode (login must be handled separately).",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=60,
        help="Selenium wait timeout in seconds (default: 60).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> None:
    args = parse_args(argv)
    args.download_dir.mkdir(parents=True, exist_ok=True)

    log.info("Download directory: %s", args.download_dir)

    with create_driver(args.download_dir, headless=args.headless) as driver:
        scraper = DeliveryStatsScraper(driver, args.download_dir, args.timeout)
        scraper.scrape_all()
        consolidate_csvs(args.download_dir)

    log.info("Done.")


if __name__ == "__main__":
    main()
