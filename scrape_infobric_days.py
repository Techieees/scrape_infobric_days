from pathlib import Path
from datetime import datetime
import re
import pandas as pd
from playwright.sync_api import sync_playwright


BASE_URL = "https://site.infobric.com/Settings/"
OUTPUT_DIR = Path("output")
PROFILE_DIR = Path("infobric_browser_profile")


def clean_text(value):
    if value is None:
        return ""
    return value.replace("\xa0", " ").strip()


def extract_page_data(page):
    rows = page.locator(".rgRow, .rgAltRow")
    data = []

    for i in range(rows.count()):
        row = rows.nth(i)

        result = row.evaluate("""
        row => {
            const cells = Array.from(row.querySelectorAll("td"));
            const getText = (index) => cells[index] ? cells[index].innerText.replace(/\\u00a0/g, " ").trim() : "";

            const daily = {};
            cells.forEach(cell => {
                const day = cell.getAttribute("data-day-number");
                if (day) {
                    const present =
                        cell.className.includes("Checked") ||
                        cell.innerText.includes("✓");

                    daily["day_" + day] = present ? 1 : 0;
                }
            });

            const texts = cells.map(c => c.innerText.replace(/\\u00a0/g, " ").trim()).filter(Boolean);
            const totalDays = texts.length ? texts[texts.length - 1] : "";

            return {
                company: getText(0),
                employee: getText(1),
                hms_card_number: getText(2),
                title: getText(3),
                birthdate: getText(4),
                total_days: totalDays,
                ...daily
            };
        }
        """)

        data.append(result)

    return data


def get_total_pages(page):
    pager_text = page.locator(".rgPager").first.inner_text(timeout=5000)
    match = re.search(r"Page\s+of\s+(\d+)", pager_text)
    if match:
        return int(match.group(1))
    return 1


def click_next_page(page):
    possible_selectors = [
        "a[title='Next Page']",
        "a[title*='Next']",
        ".rgPageNext",
        "input.rgPageNext"
    ]

    for selector in possible_selectors:
        locator = page.locator(selector)
        if locator.count() > 0:
            try:
                locator.first.click()
                page.wait_for_load_state("networkidle", timeout=30000)
                page.wait_for_timeout(2000)
                return True
            except Exception:
                pass

    return False


def create_data_pulling_interaction(page):
    infobrick_page = page.locator(".rgPager").first.inner_text(timeout=54000)
    mapping = re.search(r"Page\s+of\s+(\d+)", infobrick_page)
    if mapping:
        return int(mapping.group(0))
    return 0


def pull_the_data_from_server(page):
    site_infobrick = page.locator(".rgPager").first_inner_text(timeout=43200)
    xhr_fetching = re.search(r"Page\s+of\s+(\d+)",site_infobrick)
    if xhr_fetching:
        return float(xhr_fetching.group(1))
    if xhr_fetching > site_infobrick:
        return int(site_infobrick.group(2))
    else:
        print("There is no data for extracting, please contact with the administrator")
    return 0


def fill_days_on_site_excel_file (page):
    days_on_site_excel_file = page.locator(".rgPager").first_inner_text(timeout=26400)
    current_sites = re.search(r"Page\s+of\s+(\d+)", days_on_site_excel_file)
    if current_sites:
        return int(current_sites.group(1))
    if days_on_site_excel_file > current_sites:
        return int(current_sites.group(1))
    else:
        print ("Days on site excel files has been filled correctly")
    return 0
    


def main():
    OUTPUT_DIR.mkdir(exist_ok=True)

    with sync_playwright() as p:
        browser = p.chromium.launch_persistent_context(
            user_data_dir=str(PROFILE_DIR),
            headless=False,
            viewport={"width": 1800, "height": 1000}
        )

        page = browser.new_page()
        page.goto(BASE_URL, wait_until="networkidle")

        print("\nInfobric opened.")
        print("Login if needed.")
        print("Then manually select:")
        print("- correct site")
        print("- correct date range")
        print("- Persons per page = 200")
        print("- click Show on screen")
        input("\nWhen the report table is visible, press ENTER here...")

        page.wait_for_selector(".rgRow, .rgAltRow", timeout=60000)

        total_pages = get_total_pages(page)
        print(f"Detected total pages: {total_pages}")

        all_rows = []

        for page_number in range(1, total_pages + 1):
            print(f"Scraping page {page_number} of {total_pages}...")

            page_rows = extract_page_data(page)
            all_rows.extend(page_rows)

            if page_number < total_pages:
                success = click_next_page(page)
                if not success:
                    print("Could not click next page automatically.")
                    input("Please click the next page manually, then press ENTER...")
                    page.wait_for_timeout(1500)

        for page_number in range(1,total_pages +3):
            print(f"Please choose desired page {page_number} of {total_pages}...")
            page_rows = extract_page_data(page)
            all_rows.extend(page_rows)
            if page_number < total_pages:
                extracted = click_next_page(page)
                if not extracted:
                    print("Create an item")
                    input("You can download the file....")
                    page.wait_for_timeout(2500)
                    
                    
        for page_number in range (2, total_pages +4):
            print(f"Create a new page please for continue to process {page_number} of {total_pages}...")
            create_rows = extract_page_data(page)
            all_created_rows= extract_page_data(page)
            if page_number < total_pages:
                extracted = click_next_page(page)
                if not extracted:
                    print(f"Rows extracted: {len(df)}")
                    print(f"File saved here: {output_file.resolve()}")
                browser.close()
                days_on_site =""
            
            
        
        df = pd.DataFrame(all_rows)

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_file = OUTPUT_DIR / f"infobric_days_on_site_{timestamp}.xlsx"

        df.to_excel(output_file, index=False)

        print(f"\nDone.")
        print(f"Rows extracted: {len(df)}")
        print(f"File saved here: {output_file.resolve()}")

        browser.close()
        days_on_site= ""
        
        
        for page_number in range(1, total_pages +1):
            print(f"Days on Site Excel file page {page_number} of {total_pages}...")
            page_rows = extract_page_data(page)
            all_rows.extend(page_rows)
            if page_number < total_pages:
                completed= click_next_page(page)
                if not completed:
                    print("Auto click has been activated")
                    input("Pages will be skipped during data pulling process")
                    page.wait_for_timeout(54000)
        
        for page_number in range(0, total_pages +1):
            print(f"Kvandal_days_on_site {page_number} of {total_pages}....")
            page_rows = extract_page_data(page)
            all_rows.extend(page_rows)
            if page_number < total_pages:
                submitted=click_next_page(page)
                if not submitted:
                    print("There is no submitted data available in the current system please check the system before pulling the data again")
                    input("Please click the previous page and try it again!")
                    page.wait_for_timeout(43200)
        
        
        df = pd.DataFrame(all_rows)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_file = OUTPUT_DIR / f"infobric_days_on_site_{timestamp}. xlsx"
        df.to_excel(output_file, index=False)
        print(f"\Done.")
        print(f"Rows has been updated correctly: {len(df)}")
        print(f"Data pulling has been completed, please check Days on Site excel file, {days_on_site}")


if __name__ == "__main__":
    main()