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

# Date From ফাঁকা রাখলে বসানো হবে না; Date To অটোমেটিক আজকের তারিখ (dd/MM/yyyy) নেবে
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


def close_any_modal(page):
    targets = [page] + list(page.frames)
    for target in targets:
        try:
            modals = target.locator(".modal.in, .modal.show, .modal[style*='display: block'], #rptDialog, [role='dialog']")
            m_count = modals.count()
            for i in range(m_count):
                m = modals.nth(i)
                if not m.is_visible():
                    continue
                close_btn = m.locator(
                    "button.close, .close, button:has-text('Close'), button:has-text('OK'), [data-dismiss='modal']"
                ).last
                if close_btn.count() > 0:
                    try:
                        close_btn.click(force=True, timeout=1500)
                        page.wait_for_timeout(300)
                    except Exception:
                        pass

            target.evaluate("""
                () => {
                    document.querySelectorAll(".modal.in, .modal.show, .modal[style*='display: block'], #rptDialog, [role='dialog']").forEach(dlg => {
                        dlg.classList.remove("in", "show");
                        dlg.style.display = "none";
                        dlg.setAttribute("aria-hidden", "true");
                    });
                    document.querySelectorAll(".modal-backdrop").forEach(el => el.remove());
                    document.body.classList.remove("modal-open");
                }
            """)
        except Exception:
            pass


def click_viewer_download(page):
    targets = [page] + list(page.frames)
    for target in targets:
        try:
            btn = target.locator(
                "cr-icon-button#save[aria-label='Download'], cr-icon-button#save, [iron-icon='cr:download']"
            ).last
            if btn.count() > 0:
                btn.scroll_into_view_if_needed(timeout=3000)
                btn.click(force=True, timeout=5000)
                return True
        except Exception:
            pass

        try:
            clicked = target.evaluate("""
                () => {
                    function findInShadow(root) {
                        if (!root) return null;
                        const direct = root.querySelector("cr-icon-button#save, [aria-label='Download'][role='button']");
                        if (direct) return direct;
                        const all = root.querySelectorAll("*");
                        for (const el of all) {
                            if (el.shadowRoot) {
                                const found = findInShadow(el.shadowRoot);
                                if (found) return found;
                            }
                        }
                        return null;
                    }
                    const btn = findInShadow(document);
                    if (btn) {
                        btn.click();
                        return true;
                    }
                    return false;
                }
            """)
            if clicked:
                return True
        except Exception:
            pass

    return False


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
            close_any_modal(page)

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

            # ২. Passport No. বসিয়ে Search চাপা
            passport_input.click()
            passport_input.press("Control+a")
            passport_input.fill(passport)
            page.get_by_role("button", name="Search").click()
            page.wait_for_timeout(1500)

            # ৩. টেবিলের রেজাল্টে পাসপোর্ট নম্বরে ক্লিক করা (না পেলে modal বন্ধ করে NOT FOUND)
            result_row = page.locator(f"table tbody tr:has-text('{passport}')").first
            if result_row.count() == 0:
                print(f" -> পাওয়া যায়নি: {passport}")
                close_any_modal(page)
                df.at[idx, "Status"] = "NOT FOUND"
                df.to_excel(EXCEL_FILE, index=False)
                continue

            result_row.click()
            page.wait_for_timeout(1500)

            # ৪. Generate Worker Registration Form বাটনে ক্লিক করা
            start_ts = time.time()
            page.get_by_text("Generate Worker Registration Form").click()
            page.wait_for_timeout(2000)

            # ৫. ভিউয়ারের #save Download বাটনে ক্লিক করে <PassportNo>.pdf সেভ করা
            save_path = os.path.join(OUTPUT_FOLDER, f"{passport}.pdf")
            downloaded_ok = False

            try:
                with page.expect_download(timeout=10000) as download_info:
                    if not click_viewer_download(page):
                        raise RuntimeError("Shadow DOM-এ Download বাটন (#save) পাওয়া যায়নি।")
                download = download_info.value
                download.save_as(save_path)
                downloaded_ok = True
            except Exception:
                latest_pdf = get_latest_pdf_in_downloads(start_ts)
                if latest_pdf and os.path.getsize(latest_pdf) > 5000:
                    shutil.move(latest_pdf, save_path)
                    downloaded_ok = True

            if not downloaded_ok or not os.path.exists(save_path) or os.path.getsize(save_path) < 5000:
                raise RuntimeError("PDF ডাউনলোড করা যায়নি বা ফাইলের সাইজ খুব ছোট।")

            print(f" -> সেভ হয়েছে: {save_path} ({os.path.getsize(save_path)} bytes)")
            df.at[idx, "Status"] = "DONE"
            df.to_excel(EXCEL_FILE, index=False)

            # ৬. রিপোর্ট পপ-আপ বন্ধ করে Back বাটনে ক্লিক করা
            close_any_modal(page)
            back_btn = page.locator("input[value='Back'], button:has-text('Back')").first
            if back_btn.count() > 0:
                back_btn.click(force=True)
                page.wait_for_timeout(1200)

        except Exception as e:
            print(f" -> এরর ({passport}): {e}")
            close_any_modal(page)
            df.at[idx, "Status"] = "ERROR"
            df.to_excel(EXCEL_FILE, index=False)

print("সব কাজ শেষ!")