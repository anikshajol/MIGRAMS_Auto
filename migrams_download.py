from datetime import datetime
import glob
import os
import shutil
import time
import pandas as pd
from playwright.sync_api import sync_playwright

EXCEL_FILE = "passports.xlsx"
OUTPUT_FOLDER = r"C:\MIGRAMS_Auto\Registration_Forms"
WINDOWS_DOWNLOADS = os.path.expanduser(r"~\Downloads")
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# Date From ফাঁকা রাখলে বসানো হবে না; Date To অটোমেটিক আজকের তারিখ নেবে
DATE_FROM = ""
DATE_TO = datetime.now().strftime("%d/%m/%Y")

df = pd.read_excel(EXCEL_FILE, dtype=str)
if "Status" not in df.columns:
    df["Status"] = ""


def set_date_input(locator, date_str):
    locator.click(force=True)
    locator.press("Control+a")
    locator.press("Backspace")
    locator.type(date_str, delay=40)


def close_report_modal(page):
    dialog = page.locator("#rptDialog")
    if dialog.count() > 0:
        close_btns = dialog.locator("button:has-text('Close'), .close, [data-dismiss='modal']")
        if close_btns.count() > 0:
            try:
                close_btns.first.click(force=True, timeout=2000)
                page.wait_for_timeout(400)
            except Exception:
                pass

        try:
            page.evaluate("""
                const dlg = document.getElementById('rptDialog');
                if (dlg) {
                    dlg.classList.remove('in', 'show');
                    dlg.style.display = 'none';
                    dlg.setAttribute('aria-hidden', 'true');
                }
                document.querySelectorAll('.modal-backdrop').forEach(el => el.remove());
                document.body.classList.remove('modal-open');
            """)
            page.wait_for_timeout(300)
        except Exception:
            pass


def get_latest_pdf_in_downloads(after_timestamp):
    deadline = time.time() + 12
    while time.time() < deadline:
        in_progress = glob.glob(os.path.join(WINDOWS_DOWNLOADS, "*.crdownload")) + glob.glob(
            os.path.join(WINDOWS_DOWNLOADS, "*.tmp")
        )
        pdfs = [
            f for f in glob.glob(os.path.join(WINDOWS_DOWNLOADS, "*.pdf"))
            if os.path.getmtime(f) >= after_timestamp - 1
        ]
        if pdfs and not in_progress:
            pdfs.sort(key=os.path.getmtime, reverse=True)
            return pdfs[0]
        time.sleep(0.5)
    return None


with sync_playwright() as p:
    browser = p.chromium.connect_over_cdp("http://localhost:9222")
    context = browser.contexts[0]
    page = context.pages[0]

    for idx, row in df.iterrows():
        passport = str(row.get("Passport No", "")).strip()
        status = str(row.get("Status", "")).strip()

        if not passport or passport == "nan" or status == "DONE":
            continue

        print(f"[{idx+1}] প্রসেস হচ্ছে: {passport} ...")

        try:
            close_report_modal(page)

            passport_input = page.locator("input[name*='passport' i], input[placeholder*='Passport' i]").first
            if passport_input.count() == 0:
                back_btn = page.locator("input[value='Back'], button:has-text('Back')").first
                if back_btn.count() > 0:
                    back_btn.click(force=True)
                    page.wait_for_timeout(1200)
                passport_input = page.locator("input[name*='passport' i], input[placeholder*='Passport' i]").first

            passport_input.wait_for(state="visible", timeout=15000)

            # ১. Registration Date From (থাকলে বসাবে) ও Registration Date To (আজকের তারিখ)
            date_inputs = page.locator("input[placeholder='dd/MM/yyyy']")
            if date_inputs.count() >= 2:
                if DATE_FROM.strip():
                    set_date_input(date_inputs.nth(0), DATE_FROM.strip())
                if DATE_TO.strip():
                    set_date_input(date_inputs.nth(1), DATE_TO.strip())

            # ২. Passport No. বসিয়ে Search চাপা
            passport_input.click()
            passport_input.press("Control+a")
            passport_input.fill(passport)
            page.get_by_role("button", name="Search").click()
            page.wait_for_timeout(1500)

            # ৩. টেবিলের রেজাল্টে পাসপোর্ট নম্বরে ক্লিক করা
            result_row = page.locator(f"table tbody tr:has-text('{passport}')").first
            if result_row.count() == 0:
                print(f" -> পাওয়া যায়নি: {passport}")
                df.at[idx, "Status"] = "NOT FOUND"
                df.to_excel(EXCEL_FILE, index=False)
                continue

            result_row.click()
            page.wait_for_timeout(1500)

            # ৪. Generate Worker Registration Form বাটনে ক্লিক করা
            start_ts = time.time()
            page.get_by_text("Generate Worker Registration Form").click()
            page.wait_for_timeout(2000)

            save_path = os.path.join(OUTPUT_FOLDER, f"{passport}.pdf")
            downloaded_ok = False

            targets = [page] + list(page.frames)
            for target in targets:
                try:
                    dl_locator = target.locator(
                        "button[aria-label*='Download' i], a[download], [title*='Download' i], [aria-label*='download' i]"
                    )
                    if dl_locator.count() > 0:
                        with page.expect_download(timeout=8000) as download_info:
                            dl_locator.last.click(force=True)
                        download = download_info.value
                        download.save_as(save_path)
                        downloaded_ok = True
                        break
                except Exception:
                    continue

            if not downloaded_ok:
                latest_pdf = get_latest_pdf_in_downloads(start_ts)
                if latest_pdf and os.path.getsize(latest_pdf) > 5000:
                    shutil.move(latest_pdf, save_path)
                    downloaded_ok = True

            if not downloaded_ok or not os.path.exists(save_path) or os.path.getsize(save_path) < 5000:
                raise RuntimeError("PDF ডাউনলোড করা যায়নি বা ফাইলের সাইজ খুব ছোট।")

            print(f" -> সেভ হয়েছে: {save_path} ({os.path.getsize(save_path)} bytes)")
            df.at[idx, "Status"] = "DONE"
            df.to_excel(EXCEL_FILE, index=False)

            close_report_modal(page)
            back_btn = page.locator("input[value='Back'], button:has-text('Back')").first
            if back_btn.count() > 0:
                back_btn.click(force=True)
                page.wait_for_timeout(1200)

        except Exception as e:
            print(f" -> এরর ({passport}): {e}")
            df.at[idx, "Status"] = "ERROR"
            df.to_excel(EXCEL_FILE, index=False)

print("সব কাজ শেষ!")