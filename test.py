from playwright.sync_api import sync_playwright, TimeoutError
import re
from typing import Optional
from tqdm import tqdm
import pandas as pd

# Global list to store records for Excel
excel_records = []

def write_record_to_excel_list(asin: str, product_name: str, analysis_url: str) -> dict:
    """Add a single record to the Excel list and return the record."""
    global excel_records
    try:
        # Create record dictionary
        record = {
                'ASIN': asin,
                'Product Name': product_name.replace("\n", " ").strip(),
                'Product URL': analysis_url
        }
        
        # Add to Excel records list
        excel_records.append(record)
            
        return record  # Return the record that was added
    except Exception as e:
        print(f"  - ERROR adding record: {e}")
        return None

def save_to_excel():
    """Save the collected records to an Excel file."""
    global excel_records
    if excel_records:
        df = pd.DataFrame(excel_records)
        df.to_excel('result.xlsx', index=False, engine='openpyxl')
        print(f"\nExcel file saved: result.xlsx ({len(excel_records)} records)")
    else:
        print("\nNo records to save to Excel")

def analyze_and_save(new_page, product_container):
    """Analyzes the new page and, if all conditions are met, saves and returns the record line."""
    try:
        # A better wait: wait for the LAST data point we need, which is a better signal
        # that the entire table has loaded.
        # CORRECTED SELECTOR: Removed '.text-center' to be less restrictive.
        # CORRECTED INDEX: The desired percentage is the 7th element (index 6).
        new_page.locator("td.align-middle .text-muted").nth(6).wait_for()

        # --- Condition 1: AMZ % < 15% ---
        amz_text = new_page.locator('div.text-left:has-text("AMZ:")').inner_text(timeout=5000)
        amz_percent = float(re.search(r'AMZ: (\d+\.?\d*)%', amz_text).group(1))
        if amz_percent >= 15:
            return  # Condition failed

        # --- Condition 2: Products, Brand, Sellers all < 80% ---
        # CORRECTED SELECTOR: Find the div that contains "Products:" AND "%"
        products_text = new_page.locator('div.text-left:has-text("Products:"):has-text("%")').inner_text(timeout=5000)
        products_percent = float(re.search(r'Products: (\d+\.?\d*)%', products_text).group(1))
        if products_percent >= 80:
            return

        # CORRECTED SELECTOR: Find the div that contains "Brand:" AND "%"
        brand_text = new_page.locator('div.text-left:has-text("Brand:"):has-text("%")').inner_text(timeout=5000)
        brand_percent = float(re.search(r'Brand: (\d+\.?\d*)%', brand_text).group(1))
        if brand_percent >= 80:
            return

        # CORRECTED SELECTOR: Find the div that contains "Sellers:" AND "%"
        sellers_text = new_page.locator('div.text-left:has-text("Sellers:"):has-text("%")').inner_text(timeout=5000)
        sellers_percent = float(re.search(r'Sellers: (\d+\.?\d*)%', sellers_text).group(1))
        if sellers_percent >= 80:
            return
            
        # --- Condition 3: 7th percentage box > 10% ---
        # The 7th td's muted text (index 6) contains the percentage we want
        # CORRECTED SELECTOR AND INDEX
        sixth_percent_text = new_page.locator("td.align-middle .text-muted").nth(6).inner_text(timeout=5000)
        sixth_percent = float(sixth_percent_text.replace('%', ''))
        if sixth_percent <= 10:
            return

        # --- All conditions met, save ASIN, product name and analysis URL ---
        # Get ASIN from the original product container on the list page
        asin_text = product_container.locator(".mr-1.text-muted.text-truncate").inner_text()
        asin = asin_text.split()[0].strip()

        # Get product name (may contain commas -> will be sanitized in writer)
        product_name = product_container.locator('div.text-truncate span').first.inner_text().strip()

        analysis_url = new_page.url

        # Add record to Excel list and return it
        return write_record_to_excel_list(asin, product_name, analysis_url)

    except Exception as e:
        print(f"  - ERROR: An error occurred during analysis: {e}")
        return None
    finally:
        # Always close the new page
        new_page.close()


def run_market_analysis(user_keyword: str, headless: bool = True, progress_callback=None):
    """Run the Sellersprite market-analysis workflow for *user_keyword*. Returns the list of saved records."""
    global excel_records
    excel_records = []  # Reset the list at the start

    with sync_playwright() as p:
        records = []  # To collect and return

        try:
            browser = p.chromium.launch(headless=headless)
            page = browser.new_page()
            page.goto("https://www.sellersprite.com/w/user/login?callback=/v2/product-research/monthly%3FmarketId%3D1%26station%3DUS%26filterSub%3Dfalse%26order.field%3Dtotal_units%26order.desc%3Dtrue%26type%3Dmonthly%26subCategoriesDtoList%5B0%5D.desc%3Dtrue%26monthName%3Dbsr_sales_nearly%26showMode%3DY%26symbol%3DY%26minSales%3D300%26minTotalUnitsGrowth%3D10%26presetMode%3Drapid-growth")

            # --- LOGIN ---
            page.locator('input[name="email"][placeholder="Email / Sub-Account"]').nth(1).fill("fuqing")
            page.locator('input[name="password_otn"][placeholder="Password"]').nth(1).fill("il666666$")
            page.get_by_role("button", name="SIGN IN").click()

            # --- TABLE SETUP ---
            page.locator('button[data-toggle="dropdown"]:has-text("Results/Page")').click()
            page.get_by_role("link", name="50 Results/Page").click()

            page.wait_for_load_state("domcontentloaded")
            page.locator('input[name="minSales"]').fill("")
            page.locator('input[name="minTotalUnitsGrowth"]').fill("")
            page.locator('input[name="maxReviews"]').fill("300")
            page.locator('input[name="minPrice"]').fill("25")
            page.locator('input[name="maxReviewRating"]').fill("4.3")
            page.locator('select[name="putawayMonth"]').select_option("6")

            # --- SEARCH BY KEYWORD ---
            page.locator('input[name="keywords"]').fill(user_keyword)
            page.locator('input[name="keywords"]').press("Enter")
            page.wait_for_load_state("domcontentloaded")  # wait for reload

            # --- PROCESS PRODUCTS ---
            page.locator(".content-grid-product-box").first.wait_for()
            product_containers = page.locator(".content-grid-product-box")
            total_products = product_containers.count()

            # Update total once known
            if progress_callback:
                progress_callback(0, total_products)

            progress = tqdm(
                total=total_products,
                desc="Processing",
                ncols=80,
                bar_format="{l_bar}{bar}| {n_fmt}/{total_fmt} products processed"
            )

            for i in range(total_products):
                product = product_containers.nth(i)

                more_button = product.locator("span:has(.more-display-operation)")
                more_button.wait_for(state="visible")
                more_button.click(force=True)

                try:
                    page.get_by_role("link", name="Market Analysis").wait_for(state="visible", timeout=2000)
                except TimeoutError:
                    progress.update(1)
                    continue

                try:
                    analyze_button = page.get_by_role("link", name="Market Analysis")
                    analyze_button.wait_for(state="visible", timeout=2000)

                    with page.context.expect_page() as new_page_info:
                        analyze_button.click()

                    new_page = new_page_info.value
                    new_page.wait_for_load_state("domcontentloaded")

                    record = analyze_and_save(new_page, product)
                    if record:
                        records.append(record)

                except TimeoutError:
                    progress.update(1)
                    continue

                progress.update(1)
                if progress_callback:
                    progress_callback(i + 1, total_products)

            progress.close()

            # Final callback to signal completion
            if progress_callback:
                progress_callback(total_products, total_products)

            # Save to Excel after processing all products
            save_to_excel()

        except Exception as e:
            print(f"ERROR in main script: {e}")

        finally:
            # Save to Excel even if there was an error (to save partial results)
            if excel_records:
                save_to_excel()
            return records

# ------------------------------------------------------------------
# Convenience CLI entry-point
# ------------------------------------------------------------------

if __name__ == "__main__":
    keyword = input("Enter keyword to search for: ").strip()
    result_records = run_market_analysis(keyword)
    print(f"\nSaved {len(result_records)} records to Excel")
