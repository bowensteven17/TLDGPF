#!/usr/bin/env python3
"""
Thailand Government Pension Fund (GPF) Summary Statement Scraper

Scrapes quarterly Summary Statement of Financial Position data from the GPF website.
Navigates via Google Translate (Thai → English) and extracts Total Assets from the
latest available quarterly report.

USAGE:
    python main.py

CONFIGURATION:
    Edit the settings in the GPFScraper class:

    HEADLESS = True               # Set to True for headless mode (no browser window)
    OUTPUT_DIRECTORY = "output"
    TIMEOUT = 60                  # Seconds to wait for page load
    URL = "https://www.gpf.or.th/thai2019/6Result-report/main.php?page=2&menu=summary-statements&lang=th"

DATA EXTRACTED:
    From Summary Statement of Financial Position (latest quarterly report):
        - Total Assets (รวมสินทรัพย์)

REQUIREMENTS:
    pip install undetected-chromedriver selenium pandas openpyxl
"""

import os
import sys
import time
import subprocess
import re
from datetime import datetime
from typing import Optional, Dict, Tuple

try:
    import undetected_chromedriver as uc
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.common.exceptions import TimeoutException
    print("[OK] Selenium and undetected-chromedriver loaded successfully")
except ImportError as e:
    print(f"[ERROR] Required libraries not installed: {e}")
    print("Please run: pip install undetected-chromedriver selenium")
    sys.exit(1)

try:
    import pandas as pd
    print("[OK] pandas loaded successfully")
except ImportError:
    print("[WARNING] pandas not installed")
    pd = None


class GPFScraper:
    """Scraper for Thailand Government Pension Fund quarterly financial data."""

    # ========== CONFIGURATION SECTION ==========
    HEADLESS = True
    OUTPUT_DIRECTORY = "output"
    TIMEOUT = 60
    URL = "https://www.gpf.or.th/thai2019/6Result-report/main.php?page=2&menu=summary-statements&lang=th"
    # ===========================================

    # Column headers for output file (from sample TLDGPF_Q_DATA_20260108.xlsx)
    COLUMN_HEADERS = {
        'codes': [
            None,  # Period column
            'TLDGOVERNMENTPENSIONFUND.TOTAL.LEVEL.NONE.Q.1@TLDGOVERNMENTPENSIONFUNDQ',
        ],
        'descriptions': [
            None,  # Period column
            'TLD Government Pension Fund: Total',
        ]
    }

    def __init__(self):
        self.config = {
            "headless": self.HEADLESS,
            "output_directory": self.OUTPUT_DIRECTORY,
            "timeout": self.TIMEOUT,
            "url": self.URL,
        }
        self.driver = None
        self.output_dir = os.path.abspath(self.config.get('output_directory', 'output'))

        os.makedirs(self.output_dir, exist_ok=True)

        print("\n" + "=" * 70)
        print("CONFIGURATION")
        print("=" * 70)
        print(f"Headless mode: {self.config['headless']}")
        print(f"Output directory: {self.output_dir}")
        print(f"Timeout: {self.config['timeout']}s")
        print(f"URL: {self.config['url']}")
        print("=" * 70)

    def _detect_chrome_version(self) -> Optional[int]:
        """Detect installed Chrome/Chromium version."""
        try:
            chrome_commands = [
                'google-chrome --version',
                'google-chrome-stable --version',
                'chromium --version',
                'chromium-browser --version',
                '/usr/bin/google-chrome --version',
                '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome --version',
                r'C:\Program Files\Google\Chrome\Application\chrome.exe --version',
                r'C:\Program Files (x86)\Google\Chrome\Application\chrome.exe --version',
            ]

            version_output = None
            for cmd in chrome_commands:
                try:
                    if sys.platform == 'win32' and '\\' in cmd:
                        result = subprocess.run(cmd, capture_output=True, text=True, timeout=5, shell=True)
                    else:
                        result = subprocess.run(cmd.split(), capture_output=True, text=True, timeout=5)
                    if result.returncode == 0 and result.stdout:
                        version_output = result.stdout.strip()
                        break
                except (subprocess.SubprocessError, FileNotFoundError, OSError):
                    continue

            if not version_output:
                print("[WARNING] Could not detect Chrome version. Using auto-detection.")
                return None

            match = re.search(r'(\d+)\.(\d+)\.(\d+)\.(\d+)', version_output)
            if match:
                major_version = int(match.group(1))
                print(f"[OK] Detected Chrome version: {match.group(0)} (major: {major_version})")
                return major_version
            return None

        except Exception as e:
            print(f"[WARNING] Error detecting Chrome version: {e}")
            return None

    def _setup_driver(self) -> uc.Chrome:
        """Setup undetected Chrome driver with configuration."""
        print("\n[SETUP] Initializing Chrome driver...")

        chrome_version = self._detect_chrome_version()

        options = uc.ChromeOptions()

        if self.config.get('headless', False):
            print("[INFO] Running in headless mode")
            options.add_argument('--headless=new')
        else:
            print("[INFO] Running in visible mode")

        options.add_argument('--disable-blink-features=AutomationControlled')
        options.add_argument('--disable-dev-shm-usage')
        options.add_argument('--no-sandbox')
        options.add_argument('--disable-gpu')
        options.add_argument('--window-size=1920,1080')
        options.add_argument('--lang=en-US')

        try:
            if chrome_version:
                driver = uc.Chrome(options=options, version_main=chrome_version)
            else:
                driver = uc.Chrome(options=options)
            # Wait up to 3 minutes for the page to load
            driver.set_page_load_timeout(180)
            try:
                driver.command_executor._client_config.timeout = 200
            except Exception:
                pass
            print("[OK] Chrome driver initialized successfully")
            return driver
        except Exception as e:
            print(f"[ERROR] Failed to initialize Chrome driver: {e}")
            raise

    def _navigate_to_page(self, wait: WebDriverWait) -> None:
        """Navigate directly to the GPF Thai page, waiting up to 3 minutes."""
        print("\n[NAVIGATE] Loading GPF page (timeout: 3 minutes)...")
        try:
            self.driver.get(self.config['url'])
        except Exception as e:
            # Background scripts (chat widget, analytics) can prevent readyState=complete.
            # If the page URL matches, the content is available — continue anyway.
            if 'gpf.or.th' in self.driver.current_url:
                print(f"[WARN] Page load timed out but content is available, continuing...")
            else:
                raise
        wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
        time.sleep(5)
        print(f"[OK] Page loaded: {self.driver.title}")

    def _reveal_first_quarterly_data(self) -> bool:
        """
        Force-show the first quarterly report's hidden table via JavaScript.
        The data is already in the DOM inside .hidden-info — no clicking needed.
        """
        print("\n[NAVIGATE] Revealing latest quarterly report data via JS...")
        try:
            result = self.driver.execute_script("""
                var container = document.querySelector('.parent-collapse-law');
                if (!container) return 'no container';
                var ul = container.querySelector('.ul-pdf-law');
                if (!ul) return 'no ul';
                ul.style.display = 'block';
                var hi = ul.querySelector('.hidden-info');
                if (!hi) return 'no hidden-info';
                hi.style.display = 'flex';
                hi.style.visibility = 'visible';
                return 'ok';
            """)
            print(f"[INFO] JS reveal result: {result}")
            time.sleep(1)
            return result == 'ok'
        except Exception as e:
            print(f"[ERROR] Error revealing data: {e}")
            return False

    def _extract_financial_data(self) -> Tuple[Optional[float], Optional[str]]:
        """
        Extract Total Assets value and report period from the expanded quarterly table.

        The table header contains the report date (e.g. '31 December 2025').
        The 'Total Assets' row (รวมสินทรัพย์) holds the key value.
        Only the first data column (current period) is extracted.

        Returns:
            (total_assets, period_str) e.g. (1486649.57, "2025-Q4")
        """
        print("\n[EXTRACT] Extracting financial data from quarterly table...")
        total_assets = None
        period = None

        try:
            time.sleep(1)

            # Get raw innerHTML of the first .hidden-info directly via JS
            html = self.driver.execute_script("""
                var container = document.querySelector('.parent-collapse-law');
                if (!container) return null;
                var hi = container.querySelector('.ul-pdf-law .hidden-info');
                if (!hi) return null;
                return hi.innerHTML;
            """)

            if not html:
                print("[WARN] Could not get hidden-info innerHTML")
                return None, None

            print(f"[INFO] Got innerHTML ({len(html)} chars)")

            # --- Extract period from .statement-date paragraph (Thai Buddhist year) ---
            # Format: "ณ วันที่ 31 ธันวาคม 2568 และ 30 กันยายน 2568"
            thai_date_match = re.search(
                r'(\d{1,2})\s+(ธันวาคม|กันยายน|มิถุนายน|มีนาคม)\s+(\d{4})',
                html
            )
            if thai_date_match:
                thai_month = thai_date_match.group(2)
                buddhist_year = int(thai_date_match.group(3))
                ce_year = buddhist_year - 543
                month_to_quarter = {
                    'มีนาคม': 'Q1', 'มิถุนายน': 'Q2',
                    'กันยายน': 'Q3', 'ธันวาคม': 'Q4',
                }
                quarter = month_to_quarter.get(thai_month)
                if quarter:
                    period = f"{ce_year}-{quarter}"
                    print(f"[OK] Period (Thai date): {period}")

            # --- Extract Total Assets ("รวมสินทรัพย์") value ---
            # The row label is in a <span> inside <td>, value in next <td> inside <p>
            total_match = re.search(
                r'รวมสินทรัพย์[^<]*(?:<[^>]+>)*\s*</td>\s*<td[^>]*>\s*(?:<[^>]+>)*([\d,]+\.?\d*)',
                html, re.DOTALL
            )
            if total_match:
                total_assets = self._parse_financial_value(total_match.group(1))
                print(f"[OK] Total Assets (Thai label): {total_assets}")

            return total_assets, period

        except Exception as e:
            print(f"[ERROR] Extraction error: {e}")
            import traceback
            traceback.print_exc()
            return None, None

    def _parse_period_from_date(self, date_text: str) -> Optional[str]:
        """
        Parse a YYYY-QX period string from a date like '31 December 2025'.

        Handles both English (Google Translated) and Thai date formats.
        Thai Buddhist year is CE + 543, so Thai 2568 = CE 2025.
        Quarter-end months: March→Q1, June→Q2, September→Q3, December→Q4.
        """
        date_text = date_text.strip()

        month_to_quarter = {
            'march': 'Q1',      'มีนาคม': 'Q1',
            'june': 'Q2',       'มิถุนายน': 'Q2',
            'september': 'Q3',  'กันยายน': 'Q3',
            'december': 'Q4',   'ธันวาคม': 'Q4',
        }

        # English: "31 December 2025" or "December 31, 2025"
        eng_match = re.search(
            r'\b(January|February|March|April|May|June|July|August|'
            r'September|October|November|December)\b.*?(\d{4})',
            date_text, re.IGNORECASE
        )
        if eng_match:
            month_name = eng_match.group(1).lower()
            year = int(eng_match.group(2))
            quarter = month_to_quarter.get(month_name)
            if quarter:
                return f"{year}-{quarter}"
            print(f"[WARN] Month '{month_name}' is not a quarter-end month in: '{date_text}'")
            return None

        # Thai: "31 ธันวาคม 2568" (Buddhist year → subtract 543 for CE)
        thai_months = ['ธันวาคม', 'กันยายน', 'มิถุนายน', 'มีนาคม',
                       'มกราคม', 'กุมภาพันธ์', 'เมษายน', 'พฤษภาคม',
                       'กรกฎาคม', 'สิงหาคม', 'ตุลาคม', 'พฤศจิกายน']
        for thai_month in thai_months:
            if thai_month in date_text:
                year_match = re.search(r'(\d{4})', date_text)
                if year_match:
                    buddhist_year = int(year_match.group(1))
                    ce_year = buddhist_year - 543
                    quarter = month_to_quarter.get(thai_month)
                    if quarter:
                        return f"{ce_year}-{quarter}"
                break

        print(f"[WARN] Could not parse period from: '{date_text}'")
        return None

    def _parse_financial_value(self, value_str: str) -> Optional[float]:
        """Parse a financial value like '1,486,649.57' to float."""
        try:
            cleaned = re.sub(r'[^\d.]', '', value_str.replace(',', ''))
            if cleaned:
                return float(cleaned)
            return None
        except (ValueError, AttributeError):
            return None

    def _save_data(self, total_assets: Optional[float], period: str) -> str:
        """Save extracted data to Excel file."""
        print("\n[SAVE] Saving extracted data...")

        if pd is None:
            print("[ERROR] pandas not available - cannot save Excel")
            return ""

        try:
            df_data = [
                self.COLUMN_HEADERS['codes'],
                self.COLUMN_HEADERS['descriptions'],
                [period, total_assets],
            ]

            df = pd.DataFrame(df_data)
            scrape_date = datetime.now().strftime("%Y%m%d")
            excel_path = os.path.join(self.output_dir, f"TLDGPF_Q_DATA_{scrape_date}.xlsx")
            df.to_excel(excel_path, index=False, header=False)
            print(f"[OK] Excel saved: {excel_path}")
            return excel_path

        except Exception as e:
            print(f"[ERROR] Could not save Excel: {e}")
            return ""

    def _save_debug_screenshot(self, filename: str) -> None:
        """Save a screenshot for debugging."""
        try:
            screenshot_path = os.path.join(self.output_dir, filename)
            self.driver.save_screenshot(screenshot_path)
            print(f"[DEBUG] Screenshot saved: {screenshot_path}")
            print(f"[DEBUG] Page title: {self.driver.title}")
            print(f"[DEBUG] Current URL: {self.driver.current_url}")
        except Exception as e:
            print(f"[DEBUG] Could not save screenshot: {e}")

    def scrape_gpf_data(self) -> Tuple[bool, Optional[str]]:
        """
        Main scraping pipeline:

        1. Navigate directly to the GPF Thai page
        2. Force-show the first quarterly report's hidden table via JS
        3. Extract Total Assets and period from raw innerHTML (Thai text)
        4. Save to TLDGPF_Q_DATA_YYYYMMDD.xlsx
        """
        try:
            self.driver = self._setup_driver()
            wait = WebDriverWait(self.driver, self.config.get('timeout', 60))

            # Step 1: Navigate to Thai page
            self._navigate_to_page(wait)

            # Step 2: Force-reveal first quarterly data via JS
            self._reveal_first_quarterly_data()

            # Step 3: Extract data
            total_assets, period = self._extract_financial_data()

            if total_assets is None:
                print("[WARN] Total Assets not extracted")
                self._save_debug_screenshot("debug_no_data.png")

            if period is None:
                print("[WARN] Could not determine report period - using current quarter")
                now = datetime.now()
                quarter = (now.month - 1) // 3 + 1
                period = f"{now.year}-Q{quarter}"
                print(f"[INFO] Fallback period: {period}")

            # Step 5: Save
            output_path = self._save_data(total_assets, period)

            print("\n" + "=" * 70)
            print("EXTRACTION SUMMARY")
            print("=" * 70)
            print(f"Period:       {period}")
            print(f"Total Assets: {total_assets}")
            print("=" * 70)

            return True, output_path

        except Exception as e:
            print(f"\n[ERROR] Scraping failed: {e}")
            import traceback
            traceback.print_exc()
            if self.driver:
                self._save_debug_screenshot("error_exception.png")
            return False, None

        finally:
            if self.driver:
                print("\n[CLEANUP] Closing browser...")
                time.sleep(2)
                self.driver.quit()
                print("[OK] Browser closed")

    def run(self) -> bool:
        """Run the scraper."""
        print("=" * 70)
        print("Thailand Government Pension Fund (GPF) Data Scraper")
        print("=" * 70)

        success, output_path = self.scrape_gpf_data()

        if success:
            print("\n" + "=" * 70)
            print("SCRAPING COMPLETED SUCCESSFULLY")
            print("=" * 70)
            if output_path:
                print(f"Output file: {output_path}")
            return True
        else:
            print("\n" + "=" * 70)
            print("SCRAPING FAILED")
            print("=" * 70)
            return False


def main():
    """Main entry point."""
    scraper = GPFScraper()
    success = scraper.run()
    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
