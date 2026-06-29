"""
Automation for IGR Maharashtra
Standalone PyCharm Asyncio Engine with Dynamic Polling & Local OCR Hardening.
"""

import asyncio
import re
import os
import easyocr
import openpyxl
from pathlib import Path
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeoutError

# ── Config ─────────────────────────────────────────────────────────────────────
EXCEL_PATH = r"C:\Users\Asus\Desktop\Member List - Gawand Baug Complex - Keshar Upvan_0.5.xlsx"
DOWNLOADS_DIR = str(Path.home() / "Downloads")
WEBSITE_URL = "https://freesearchigrservice.maharashtra.gov.in/wfSearch.aspx?query=16939548437dc71271d04c501547cae0"
DATA_START_ROW = 4

def sro_label(tnn_value: str) -> str:
    """Transforms TNN5 -> Joint S.R. Thane 5"""
    match = re.match(r"TNN(\d+)", str(tnn_value).strip(), re.IGNORECASE)
    if match:
        return f"Joint S.R. Thane {match.group(1)}"
    raise ValueError(f"Unrecognised SRO value: {tnn_value!r}")

def safe_filename(flat_no, owner_name: str) -> str:
    """Creates a clean, OS-safe filename for the PDF download"""
    owner_clean = re.sub(r'[\\/:*?"<>|]', "", owner_name).strip()
    return f"{flat_no}__{owner_clean}__Keshar.pdf"

# ── Robust Excel Processing Layer ──────────────────────────────────────────────
def load_members(excel_path: str) -> list[dict]:
    # data_only=True evaluates Excel formatting and strips raw formulas
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.worksheets[0]
    members = []

    for row in ws.iter_rows(min_row=DATA_START_ROW, values_only=True):
        if not row or not any(v is not None for v in row):
            continue
        try:
            # FIXED: Exactly matched to your physical sheet column positions (7, 8, 9)
            flat_no    = str(row[1] or "").strip()
            owner_name = str(row[2] or "").strip()
            sro        = str(row[7] or "").strip()
            raw_doc_no = row[8]
            raw_year   = row[9]

            if raw_doc_no is None or raw_year is None:
                continue

            # Rigid defensive type safety chains to please strict compilers
            clean_doc  = str(int(float(str(raw_doc_no).strip())))
            clean_year = str(int(float(str(raw_year).strip())))

            members.append({
                "flat_no":    flat_no,
                "owner_name": owner_name,
                "sro":        sro,
                "doc_no":     clean_doc,
                "year":       clean_year,
            })
        except (IndexError, ValueError, TypeError):
            continue

    wb.close()
    return members

# ── Dynamic Async Engine ────────────────────────────────────────────────────────
async def process_row(page, member: dict, downloads_dir: str, ocr_reader) -> bool:
    flat_no    = member["flat_no"]
    owner_name = member["owner_name"]
    sro_text   = sro_label(member["sro"])
    doc_no     = member["doc_no"]
    year       = member["year"]

    print(f"\n{'='*60}")

    print(f"Processing: Flat {flat_no} | {owner_name} | SRO: {sro_text} | Doc: {doc_no} | Year: {year}")

    # 1. Open website
    await page.goto(WEBSITE_URL, wait_until="networkidle", timeout=60000)
    await page.wait_for_timeout(1000)

    # 2. Close popup
    try:
        await page.locator("button.btn-close, input[value='Close'], a:has-text('Close')").first.click(timeout=3000)
    except PlaywrightTimeoutError:
        pass

    # 3. Click "Document Number" tab
    await page.locator("text=दस्त निहाय/Document Number").click(timeout=10000)
    await page.wait_for_timeout(500)

    # 4. Select 'Regular' radio
    try:
        await page.locator("label:has-text('Regular')").first.click(timeout=5000)
    except PlaywrightTimeoutError:
        await page.locator("text=Regular").first.click(timeout=5000)

    # 5. Select District Thane
    await page.wait_for_selector("#ddldistrictfordoc")
    await page.evaluate("""
        const sel = document.querySelector('#ddldistrictfordoc');
        const opt = Array.from(sel.options).find(o => o.text.includes('ठाणे') || o.text.toLowerCase().includes('thane'));
        if (opt) { sel.value = opt.value; sel.dispatchEvent(new Event('change', {bubbles: true})); }
    """)
    await page.wait_for_load_state("networkidle")

    # 6. Select SRO
    await page.wait_for_selector("select[id*='SRO']")
    sro_select = page.locator("select[id*='SRO']").first
    sro_id = await sro_select.get_attribute("id")

    await page.wait_for_function(f"document.querySelector('#{sro_id}').options.length > 1", timeout=15000)
    await page.evaluate(f"""
        const sel = document.querySelector('#{sro_id}');
        const opt = Array.from(sel.options).find(o => o.text.trim().includes('{sro_text}'));
        if (opt) {{ sel.value = opt.value; sel.dispatchEvent(new Event('change', {{bubbles:true}})); }}
    """)
    await page.wait_for_load_state("networkidle")

    # 7. Select Year
    await page.locator("select[id*='Year']").first.select_option(label=year)

    # 8. Enter Doc No
    doc_inputs = await page.locator("input[type='text']:not([placeholder*='captcha' i])").all()
    if doc_inputs:
        await doc_inputs[0].fill(doc_no)

    # 9. Hardened Captcha + Search Loop
    captcha_input = page.locator("input[placeholder*='captcha' i], input[placeholder*='Captcha']").first
    search_btn = page.locator("input[value*='Search'], button:has-text('शोध / Search'), input[value*='शोध']").first

    for attempt in range(1, 5):
        captcha_img = page.locator("img[src*='captcha' i], img[id*='captcha' i]").first
        await captcha_img.wait_for(state="visible", timeout=10000)

        # Self-healing delay: Forces DOM to refresh image buffer on secondary runs
        if attempt > 1:
            await page.wait_for_timeout(1500)

        img_bytes = await captcha_img.screenshot()

        try:
            result = ocr_reader.readtext(img_bytes, detail=0)
            clean_strings = [str(text_slice) for text_slice in result if text_slice]
            combined_raw = "".join(clean_strings)
            captcha_value = re.sub(r'[^A-Za-z0-9]', '', combined_raw)
        except Exception as e:
            print(f"  ✗ OCR Engine error: {repr(e)}")
            return False

        if not captcha_value:
             await search_btn.click()
             await page.wait_for_timeout(2000)
             continue

        await captcha_input.clear()
        await captcha_input.fill(captcha_value)

        try:
            await search_btn.wait_for(state="visible", timeout=15000)
            await search_btn.click(timeout=10000)
        except Exception:
            break

        print(f"  -> Submitted Captcha: '{captcha_value}'. Polling grid arrays (Up to 90 seconds)...")

        is_error = False
        captcha_accepted = False

        # ADVANCED POLLING: 45 iterations * 2 seconds = 90 seconds maximum server response resilience
        for poll_cycle in range(1, 46):
            await page.wait_for_timeout(2000)

            # Context Condition 1: Failed Validation
            if await page.locator("text=Entered Captcha is incorrect").is_visible():
                print(f"  ℹ Server rejected Captcha on attempt {attempt}. Retrying...")
                is_error = True
                break

            # Context Condition 2: Successful Grid Render
            index_btn_check = page.locator("a:has-text('IndexII'), input[value='IndexII'], button:has-text('IndexII')").first
            if await index_btn_check.is_visible():
                print(f"  ✓ Data grid successfully intercepted on poll cycle {poll_cycle}!")
                captcha_accepted = True
                break

            # Context Condition 3: No Records Found Zero State
            if await page.locator("text=No Record Found, text=No Data Found").is_visible():
                print("  ℹ Server processed successfully, but no matching database entries found.")
                captcha_accepted = True
                break

        if is_error:
            continue
        if captcha_accepted:
            break

    # 10. Locate IndexII Button via Pre-Assertion Check
    index_btn = page.locator("a:has-text('IndexII'), input[value='IndexII'], button:has-text('IndexII')").first
    if not await index_btn.is_visible():
        print(f"  ✗ IndexII data block failed to render after full 90-second window. Skipping.")
        return False

    # 11. Intercept Window and Apply Relaxed Load State
    print("  -> Opening document window...")
    try:
        async with page.context.expect_page() as new_page_info:
            await index_btn.click()
        result_page = await new_page_info.value

        # Hardened loading condition to bypass network jitters
        await result_page.wait_for_load_state("domcontentloaded", timeout=60000)
        await result_page.wait_for_timeout(2000)
    except Exception as e:
         print(f"  ✗ Failed to cleanly capture target child tab: {e}")
         return False

    # 12. Save PDF Artifact
    pdf_filename = safe_filename(flat_no, owner_name)
    pdf_path = os.path.join(downloads_dir, pdf_filename)

    try:
        await result_page.emulate_media(media="print")
        await result_page.pdf(
            path=pdf_path,
            format="A4",
            print_background=True,
            margin={"top": "1cm", "bottom": "1cm", "left": "1cm", "right": "1cm"},
        )
        await result_page.close()
        print(f"  ★ Saved: {pdf_filename}")
        return True
    except Exception as e:
        print(f"  ✗ Failed to commit PDF: {e}")
        await result_page.close()
        return False

# ── Main ────────────────────────────────────────────────────────────────────────
async def main():
    print("Initializing EasyOCR Model (This takes a few seconds)...")
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        ocr_reader = easyocr.Reader(['en'], gpu=False, verbose=False)

    members = load_members(EXCEL_PATH)
    print(f"Loaded {len(members)} member(s) from Excel.\n")

    async with async_playwright() as p:
        # Chromium native printing requires headless=True to capture PDF layouts properly
        browser = await p.chromium.launch(headless=True, args=["--start-maximized"])
        context = await browser.new_context(viewport={"width": 1400, "height": 900})
        page = await context.new_page()

        for member in members:
            try:
                await process_row(page, member, DOWNLOADS_DIR, ocr_reader)
            except Exception as e:
                print(f"  ✗ Execution crash for Flat {member.get('flat_no')}: {e}")
            await page.wait_for_timeout(2000)

        await browser.close()
    print("\nProcess Complete!")

if __name__ == "__main__":
    asyncio.run(main())