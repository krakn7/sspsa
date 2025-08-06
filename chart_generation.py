"""
Module for handling Excel operations related to product sourcing table generation.
This module provides functions to create product sourcing tables based on templates.
"""

import openpyxl
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import os
from datetime import datetime
import shutil
from typing import Dict, Any, Optional, List, Tuple
import requests
from playwright.sync_api import sync_playwright, Page
from playwright_stealth import stealth_sync
import pandas as pd
import tempfile
import re
import threading
import time
import io
import zipfile
import random


class ProductSourcingTableGenerator:
    # Global lock shared by every instance to avoid launching multiple browsers simultaneously
    _global_lock = threading.Lock()
    """
    Handles the generation of product sourcing tables using Excel templates.
    """
    
    def __init__(self, template_path: str = "template.xlsx"):
        """
        Initialize the generator with a template file path.
        
        Args:
            template_path: Path to the Excel template file
        """
        self.template_path = template_path
        self._is_processing = False
        
    def create_sourcing_table(self, asin: str, product_data: Dict[str, Any]) -> str:
        """
        Create a product sourcing table for a given ASIN.
        
        Args:
            asin: The product ASIN
            product_data: Dictionary containing product information
            
        Returns:
            Path to the generated Excel file
        """
        print(f"\n🚀 STARTING create_sourcing_table for ASIN: {asin}")
        
        # Try acquiring the global lock – if another run is active we immediately abort
        lock_acquired = ProductSourcingTableGenerator._global_lock.acquire(blocking=False)
        if not lock_acquired:
            print("⚠️ Another sourcing process is already running. Please wait.")
            raise Exception("System is busy generating another sourcing table. Try again in a moment.")

        self._is_processing = True
        
        try:
            # Validate template exists
            if not os.path.exists(self.template_path):
                raise FileNotFoundError(f"Template file not found: {self.template_path}")
            
            # Create output filename with timestamp
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_filename = f"sourcing_table_{asin}_{timestamp}.xlsx"
            
            # Copy template to new file
            print(f"📋 Copying template from: {self.template_path}")
            print(f"📋 Creating output file: {output_filename}")
            shutil.copy2(self.template_path, output_filename)
            print(f"✅ Template copied successfully")
            
            # Load the workbook
            print("📖 Loading workbook...")
            wb = load_workbook(output_filename)
            print(f"✅ Workbook loaded. Available sheets: {wb.sheetnames}")
            
            # Track filename for saving operations
            current_filename = output_filename
            
            # Fill in the data. If an error occurs, we'll log it but still save the file.
            automation_success = False
            temp_files_to_cleanup = []
            try:
                temp_files_to_cleanup = self._fill_product_data(wb, asin, product_data, current_filename)
                automation_success = True
                print("✅ Web automation completed successfully")
            except Exception as e:
                print(f"❌ An error occurred during the web automation process: {e}")
                temp_files_to_cleanup = []  # Ensure we have an empty list if automation fails
                
                # Check if this is a critical error (browser crash) vs minor error
                error_str = str(e).lower()
                if any(keyword in error_str for keyword in ['target page', 'browser', 'context', 'closed', 'crashed']):
                    print("🚨 Critical browser error detected - automation failed completely")
                    automation_success = False
                else:
                    print("⚠️ Minor error - proceeding with partial data")
                    automation_success = True
            
            # Proceed to save even if automation encountered errors so that partial data is preserved
            if not automation_success:
                print("⚠️ Automation encountered errors, proceeding to save partial data")
            
            # Save the workbook
            print(f"💾 FINAL SAVE - Saving workbook to: {output_filename}")
            try:
                wb.save(output_filename)
                print(f"✅ FINAL SAVE - Workbook saved successfully")
                
                # Verify what was actually saved
                print("\n=== VERIFICATION OF SAVED DATA ===")
                try:
                    temp_wb = load_workbook(output_filename)
                except Exception as e:
                    print(f"⚠️ WARNING: Could not open saved workbook for verification: {e}")
                    # We cannot verify, so we assume there is data and do not delete the file.
                    print("Proceeding without verification - file will be returned.")
                    # Skip the rest of verification
                else:
                    # Check screenshots sheet
                    screenshot_sheet = temp_wb['类目和类目所在数据']
                    image_count = len(screenshot_sheet._images) if hasattr(screenshot_sheet, '_images') else 0
                    print(f"📸 Screenshots in '类目和类目所在数据': {image_count} images")
                    
                    # Check keyword data sheet
                    keyword_sheet = temp_wb['反查关键词']
                    max_row = keyword_sheet.max_row
                    max_col = keyword_sheet.max_column
                    print(f"📋 Keyword data in '反查关键词': {max_row} rows × {max_col} columns")
                    
                    # Check if there's actual data in first few cells
                    sample_data = []
                    for row in range(1, min(4, max_row + 1)):
                        for col in range(1, min(4, max_col + 1)):
                            cell_value = keyword_sheet.cell(row=row, column=col).value
                            if cell_value:
                                sample_data.append(f"Cell {get_column_letter(col)}{row}: {str(cell_value)[:50]}")
                    
                    if sample_data:
                        print("✅ Sample keyword data:")
                        for sample in sample_data[:5]:  # Show first 5 non-empty cells
                            print(f"  {sample}")
                    else:
                        print("⚠️ WARNING: No data found in keyword sheet!")
                    
                    # Check Amazon keyword sheets
                    amazon_rows_total = 0
                    for sheet_name in ['关键词1', '关键词2', '关键词3']:
                        sheet = temp_wb[sheet_name]
                        rows_with_data = sheet.max_row if sheet.max_row > 1 else 0
                        amazon_rows_total += rows_with_data
                        print(f"📊 Data in '{sheet_name}': {rows_with_data} rows")
                    
                    # If nothing at all was collected, we still return the file? But it's empty.
                    # The user wants the option to download even if there's an error, so we do not delete.
                    if image_count == 0 and max_row <= 1 and amazon_rows_total == 0:
                        print("🚨 WARNING: No data was collected – file is empty")
                    else:
                        print(f"✅ Data collected: {image_count} images, {max_row} keyword rows, {amazon_rows_total} Amazon rows")

                    temp_wb.close()

                    print(f"\n🎯 Final file location: {os.path.abspath(output_filename)}")
                    print("=== END VERIFICATION ===\n")
                    
                    # Final success message
                    print("🎉 AUTOMATION COMPLETED - File ready for download! (Note: may contain partial data)")
                
            except Exception as e:
                print(f"❌ Error saving workbook: {e}")
                raise
            finally:
                wb.close()
            
            # Clean up temp files after FINAL SAVE is complete
            if temp_files_to_cleanup:
                print(f"\n🗑️ Cleaning up {len(temp_files_to_cleanup)} temporary image files...")
                cleaned_count = 0
                for temp_file in temp_files_to_cleanup:
                    try:
                        if os.path.exists(temp_file):
                            os.remove(temp_file)
                            cleaned_count += 1
                    except Exception as cleanup_error:
                        print(f"⚠️ Could not remove {temp_file}: {cleanup_error}")
                print(f"✅ Cleaned up {cleaned_count} temporary files")
            
            return output_filename
            
        finally:
            self._is_processing = False
            ProductSourcingTableGenerator._global_lock.release()
            print("🔓 Global processing lock released")
    
    def _fill_product_data(self, workbook: openpyxl.Workbook, asin: str, product_data: Dict[str, Any], current_filename: str) -> list:
        """
        Fill the workbook with product data.
        
        Args:
            workbook: The openpyxl workbook object
            asin: The product ASIN
            product_data: Dictionary containing product information
            current_filename: Path to the current workbook file for saving
            
        Returns:
            List of temporary image file paths that need to be cleaned up after final save
        """
        # Save ASIN as variable
        user_asin = asin.upper()  # Ensure ASIN is uppercase
        
        with sync_playwright() as p:
            # Launch browser with SellerSprite extension
            # Use relative path from project directory
            extension_path = os.path.join(os.path.dirname(__file__), "sellersprite-extension-mv3-v4.7.9")
            
            # Create a unique temporary profile directory for this session to avoid locks/corruption
            user_data_dir = tempfile.mkdtemp(prefix="sellersprite_profile_")
            print(f"🚀 Launching browser with profile: {user_data_dir}")

            context = p.chromium.launch_persistent_context(
                user_data_dir=user_data_dir,
                headless=False,
                args=[
                    f"--disable-extensions-except={extension_path}",
                    f"--load-extension={extension_path}",
                    "--disable-web-security",
                    "--disable-dev-shm-usage",
                    "--no-sandbox",
                ],
                ignore_default_args=["--disable-extensions", "--enable-automation"],  # enable extension & mitigate detection
                chromium_sandbox=False,
                ignore_https_errors=True,
            )
            
            page = context.new_page()
            print("✅ Browser launched successfully")
            
            try:
                # Check browser is still alive before starting
                if page.is_closed():
                    raise Exception("Browser page was closed before automation started")
                
                # Navigate to SellerSprite - will redirect to login page
                print(f"Navigating to SellerSprite for ASIN: {user_asin}")
                page.goto("https://www.sellersprite.com/w/user/login?callback=%2Fv2%2Fcompetitor-lookup")
                page.wait_for_load_state("domcontentloaded")
                
                # Handle login using the same approach as test.py
                print("Logging into SellerSprite...")
                page.locator('input[name="email"][placeholder="Email / Sub-Account"]').nth(1).fill("fuqing")
                page.locator('input[name="password_otn"][placeholder="Password"]').nth(1).fill("il666666$")
                page.get_by_role("button", name="SIGN IN").click()
                
                # Wait for redirect to competitor lookup page after login
                # Instead of networkidle, wait for the ASIN input field to be visible
                print("Waiting for competitor lookup page...")
                try:
                    page.wait_for_url("**/competitor-lookup**", timeout=15000)
                except:
                    # If URL wait fails, just wait a bit for page to settle
                    page.wait_for_timeout(3000)
                
                # Find and fill the ASIN search bar
                asin_input = page.locator('input[name="textareaValue"][placeholder*="ASIN or product link"]')
                asin_input.wait_for(state="visible", timeout=15000)
                print(f"Filling ASIN: {user_asin}")
                asin_input.fill(user_asin)
                asin_input.press("Enter")
                
                # Wait for page to load and save URL
                print("Waiting for search results...")
                if page.is_closed():
                    raise Exception("Browser page closed during ASIN search")
                
                page.wait_for_load_state("domcontentloaded", timeout=30000)
                page.wait_for_timeout(3000)  # Give it some time to load results
                competitor_url = page.url
                print(f"Competitor page URL: {competitor_url}")
                
                # Click on Market Analysis button
                print("Looking for Market Analysis button...")
                if page.is_closed():
                    raise Exception("Browser page closed before Market Analysis")
                
                market_analysis_link = page.locator('a.badge.badge-primary:has-text("Market Analysis")').first
                market_analysis_link.wait_for(state="visible", timeout=15000)
                
                # Handle new page/tab
                with page.context.expect_page() as new_page_info:
                    market_analysis_link.click()
                
                market_page = new_page_info.value
                print("Waiting for market analysis page...")
                market_page.wait_for_load_state("domcontentloaded")
                market_page.wait_for_timeout(2000)  # Give it time to render
                
                # Click on View Market Analysis Report button
                print("Looking for View Market Analysis Report button...")
                report_link = market_page.locator('a[data-prevent="prevent-jump"]:has(span.fa-chart-bar)')
                report_link.wait_for(state="visible", timeout=15000)
                
                # Handle another new page/tab
                with market_page.context.expect_page() as report_page_info:
                    report_link.click()
                
                report_page = report_page_info.value
                print("Waiting for report page to load...")
                report_page.wait_for_load_state("domcontentloaded")
                report_page.wait_for_timeout(5000)  # Give it time to fully render
                
                # Take multiple screenshots while scrolling
                print("Taking screenshots while scrolling...")
                try:
                    screenshots = self._take_scrolling_screenshots(report_page, user_asin)
                    print(f"Successfully took {len(screenshots)} screenshots")
                    
                    # Insert screenshots into Excel vertically
                    print("📸 Inserting screenshots into Excel...")
                    self._insert_multiple_images_to_excel(workbook, screenshots, "类目和类目所在数据")
                    print("✅ Screenshots inserted successfully")
                    
                    # Save immediately after screenshots
                    print("💾 Saving workbook after screenshots...")
                    workbook.save(current_filename)
                    print("✅ Workbook saved after screenshots")
                except Exception as e:
                    print(f"Error with screenshots: {e}")
                    print("Continuing without screenshots...")
                
                # Now handle Reverse ASIN export
                print("Navigating to Reverse ASIN...")
                
                # Go back to the competitor lookup page (first tab)
                page.bring_to_front()
                page.wait_for_timeout(1000)  # Let it settle
                
                # Click on Reverse ASIN button
                reverse_asin_link = page.locator('a.link-primary-bag[href*="keyword-reverse"]').first
                reverse_asin_link.wait_for(state="visible", timeout=15000)
                
                # Handle new page/tab for Reverse ASIN
                with page.context.expect_page() as reverse_page_info:
                    reverse_asin_link.click()
                
                reverse_page = reverse_page_info.value
                print("Waiting for reverse ASIN page...")
                reverse_page.wait_for_load_state("domcontentloaded")
                reverse_page.wait_for_timeout(5000)  # Give it time to load data
                
                # Click the Export button
                print("Looking for Export button...")
                export_button = reverse_page.locator('button.el-button:has(i.icon-download):has(span:has-text("Export"))')
                export_button.wait_for(state="visible", timeout=15000)
                
                # Handle the download
                with reverse_page.expect_download() as download_info:
                    export_button.click()
                
                download = download_info.value
                
                # Save the downloaded file temporarily
                temp_excel_path = f"temp_keywords_{user_asin}.xlsx"
                download.save_as(temp_excel_path)
                print(f"Downloaded keyword file saved as: {temp_excel_path}")
                
                # Copy all content from the downloaded file to the 4th sheet using simpler approach
                try:
                    print("📋 Copying keyword data to Excel...")
                    self._copy_excel_with_select_all(temp_excel_path, workbook, "反查关键词")
                    print("✅ Successfully exported and copied keyword data")
                    
                    # Save immediately after keyword data
                    print("💾 Saving workbook after keyword data...")
                    workbook.save(current_filename)
                    print("✅ Workbook saved after keyword data")
                except Exception as e:
                    print(f"❌ Error copying keyword data: {e}")
                    print("Continuing without keyword data...")
                
                # Now process the first 3 keywords from the keyword sheet
                print("Processing keywords for Amazon search...")
                temp_files_to_cleanup = []
                try:
                    temp_files_to_cleanup = self._process_amazon_keywords(workbook, context, current_filename, user_asin)
                    print("Amazon keyword processing completed")
                except Exception as e:
                    print(f"Error processing Amazon keywords: {e}")
                    print("Continuing without Amazon keyword data...")
                    temp_files_to_cleanup = []
                
                # Store URLs in product_data for potential future use
                product_data['competitor_url'] = competitor_url
                product_data['report_url'] = report_page.url

                # Add a short delay to allow all browser processes to settle before closing
                print("Finalizing operations, waiting a moment before closing browser...")
                page.wait_for_timeout(2000)
                
            except Exception as e:
                print(f"Error during SellerSprite data extraction: {e}")
                # Instead of re-raising, return partial data to the user
                print("⚠️ Returning partial data to user despite error")
            finally:
                try:
                    context.close()
                    print("✅ Browser closed successfully")
                except Exception as e:
                    print(f"Warning: Error closing browser: {e}")

                # Clean up the temporary user data directory
                try:
                    shutil.rmtree(user_data_dir, ignore_errors=True)
                    print("🧹 Removed temporary browser profile")
                except Exception as cleanup_error:
                    print(f"⚠️ Could not remove temp profile: {cleanup_error}")
        
        # Return temp files for cleanup after FINAL SAVE
        return temp_files_to_cleanup
    
    def _insert_image_to_excel(self, workbook: openpyxl.Workbook, image_path: str, 
                              sheet_name: str, cell_ref: str):
        """
        Insert an image into an Excel worksheet.
        
        Args:
            workbook: The openpyxl workbook object
            image_path: Path to the image file
            sheet_name: Name of the worksheet
            cell_ref: Cell reference where to insert the image (e.g., 'A1')
        """
        from openpyxl.drawing.image import Image
        
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"Sheet '{sheet_name}' not found in workbook")
        
        ws = workbook[sheet_name]
        
        # Create image object
        img = Image(image_path)
        
        # Optional: Resize image to fit better in Excel
        # You can adjust these values based on your needs
        img.width = 800  # pixels
        img.height = 600  # pixels
        
        # Add image to worksheet
        ws.add_image(img, cell_ref)
        
        print(f"Image inserted at {cell_ref} in sheet '{sheet_name}'")
    
    def _take_scrolling_screenshots(self, page, asin: str) -> list:
        """
        Take multiple screenshots while scrolling down the page.
        
        Args:
            page: Playwright page object
            asin: ASIN for naming the screenshots
            
        Returns:
            List of screenshot file paths
        """
        screenshots = []
        viewport_height = page.viewport_size['height']
        scroll_position = 0
        screenshot_count = 0
        
        # Get total page height
        total_height = page.evaluate("document.documentElement.scrollHeight")
        
        while scroll_position < total_height:
            # Take screenshot of current view
            screenshot_path = f"temp_screenshot_{asin}_{screenshot_count}.png"
            page.screenshot(path=screenshot_path)
            screenshots.append(screenshot_path)
            screenshot_count += 1
            
            # Scroll down by viewport height
            scroll_position += viewport_height
            page.evaluate(f"window.scrollTo(0, {scroll_position})")
            page.wait_for_timeout(500)  # Wait for scroll to complete
        
        return screenshots
    
    def _insert_multiple_images_to_excel(self, workbook: openpyxl.Workbook, image_paths: list, 
                                       sheet_name: str):
        """
        Insert multiple images vertically in Excel.
        
        Args:
            workbook: The openpyxl workbook object
            image_paths: List of image file paths
            sheet_name: Name of the worksheet
        """
        from openpyxl.drawing.image import Image
        
        print(f"Available sheets: {workbook.sheetnames}")
        print(f"Trying to insert images into sheet: '{sheet_name}'")
        print(f"Number of images to insert: {len(image_paths)}")
        
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"Sheet '{sheet_name}' not found in workbook. Available sheets: {workbook.sheetnames}")
        
        ws = workbook[sheet_name]
        
        current_row = 1
        for idx, image_path in enumerate(image_paths):
            try:
                print(f"Processing image {idx + 1}: {image_path}")
                
                # Check if image file exists
                if not os.path.exists(image_path):
                    print(f"Warning: Image file does not exist: {image_path}")
                    continue
                
                # Create image object
                img = Image(image_path)
                
                # Set image width (height will scale proportionally)
                img.width = 800  # pixels
                
                # Calculate cell reference
                cell_ref = f"A{current_row}"
                
                # Add image to worksheet
                ws.add_image(img, cell_ref)
                
                # Calculate how many rows to skip based on image height
                # Assuming roughly 20 pixels per row in Excel
                rows_to_skip = max(30, int(img.height / 20))  # At least 30 rows
                current_row += rows_to_skip
                
                print(f"Image {idx + 1} inserted at {cell_ref} in sheet '{sheet_name}'")
            except Exception as e:
                print(f"Error inserting image {idx + 1} ({image_path}): {e}")
                continue
    
    def _copy_entire_excel_to_sheet(self, source_file: str, target_workbook: openpyxl.Workbook, 
                                   target_sheet_name: str):
        """
        Copy all content from a source Excel file to a target worksheet.
        
        Args:
            source_file: Path to source Excel file
            target_workbook: Target workbook object
            target_sheet_name: Name of the target worksheet
        """
        # Load source workbook
        source_wb = load_workbook(source_file, data_only=True)
        source_ws = source_wb.active  # Get the first/active sheet
        
        if target_sheet_name not in target_workbook.sheetnames:
            raise ValueError(f"Sheet '{target_sheet_name}' not found in target workbook")
        
        target_ws = target_workbook[target_sheet_name]
        
        # Clear existing content in target sheet (optional)
        # for row in target_ws.iter_rows():
        #     for cell in row:
        #         cell.value = None
        
        # Copy all cells with data
        for row in source_ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    target_cell = target_ws.cell(row=cell.row, column=cell.column)
                    target_cell.value = cell.value
        
        source_wb.close()
        
        print(f"Copied all content to sheet '{target_sheet_name}'")
    
    def _copy_excel_with_select_all(self, source_file: str, target_workbook: openpyxl.Workbook, 
                                   target_sheet_name: str):
        """
        Copy all content from source Excel to target sheet using a simpler approach.
        Reads all data and writes it starting from A1.
        
        Args:
            source_file: Path to source Excel file
            target_workbook: Target workbook object
            target_sheet_name: Name of the target worksheet
        """
        print(f"Copying from source file: {source_file}")
        print(f"Target sheet: '{target_sheet_name}'")
        print(f"Available sheets: {target_workbook.sheetnames}")
        
        # Check if source file exists
        if not os.path.exists(source_file):
            raise FileNotFoundError(f"Source file not found: {source_file}")
        
        try:
            # Read the source file using pandas for easier handling
            df = pd.read_excel(source_file, header=None)
            print(f"Source file loaded successfully. Shape: {df.shape}")
        except Exception as e:
            raise Exception(f"Failed to read source Excel file: {e}")
        
        if target_sheet_name not in target_workbook.sheetnames:
            raise ValueError(f"Sheet '{target_sheet_name}' not found in target workbook. Available sheets: {target_workbook.sheetnames}")
        
        target_ws = target_workbook[target_sheet_name]
        
        # Write the dataframe to the worksheet starting at A1
        cells_written = 0
        for row_idx, row in df.iterrows():
            for col_idx, value in enumerate(row):
                if pd.notna(value):  # Only write non-null values
                    target_ws.cell(row=row_idx + 1, column=col_idx + 1, value=value)
                    cells_written += 1
        
        print(f"Copied {cells_written} cells to sheet '{target_sheet_name}' using select-all approach")
    
    def _process_amazon_keywords(self, workbook: openpyxl.Workbook, context, current_filename: str, asin: str) -> list:
        """
        Process the first 3 keywords from the keyword sheet by searching on Amazon
        and exporting data to sheets 5, 6, and 7.
        
        Args:
            workbook: The workbook being edited
            context: The Playwright browser context
            current_filename: Path to the current workbook file for saving
            asin: The product ASIN for sales prediction processing
            
        Returns:
            List of temporary image file paths that need to be cleaned up after save
        """
        # Read keywords from the 4th sheet (反查关键词)
        keyword_sheet = workbook["反查关键词"]
        
        # Get the first 3 keywords (A3, A4, A5 - assuming 2 header rows)
        keywords = []
        for row in range(3, 6):  # Rows 3, 4, 5
            cell_value = keyword_sheet[f"A{row}"].value
            if cell_value:
                keywords.append(str(cell_value))
                print(f"Found keyword in row {row}: {cell_value}")
        
        if not keywords:
            print("No keywords found in the keyword sheet")
            return []
        
        print(f"Total keywords found: {len(keywords)}")
        
        # Process each keyword
        target_sheets = ["关键词1", "关键词2", "关键词3"]
        all_temp_files = []  # Collect all temp files to clean up at the end
        
        for idx, keyword in enumerate(keywords):
            if idx >= 3:  # Only process first 3 keywords
                break
                
            print(f"Processing keyword {idx + 1}: {keyword}")
            
            try:
                # Open new tab for Amazon
                amazon_page = context.new_page()
                amazon_page.goto("https://www.amazon.com/")
                amazon_page.wait_for_load_state("domcontentloaded")
                amazon_page.reload()
                
                # Search for the keyword
                search_box = amazon_page.locator('#twotabsearchtextbox')
                search_box.wait_for(state="visible", timeout=10000)
                search_box.fill(keyword)
                search_box.press("Enter")
                
                # Wait for results to load
                amazon_page.wait_for_load_state("domcontentloaded")
                amazon_page.wait_for_timeout(5000)  # Wait longer for extension to inject its UI
                
                # Try multiple methods to click the SellerSprite extension icon
                print("Looking for SellerSprite extension icon...")
                
                # Method 1: Try clicking using JavaScript
                try:
                    # First, check if the extension UI is present
                    extension_present = amazon_page.evaluate("""
                        () => {
                            const elements = document.querySelectorAll('svg.ext-icon.font-ss-logo');
                            console.log('Found extension icons:', elements.length);
                            return elements.length > 0;
                        }
                    """)
                    
                    if extension_present:
                        print("Extension UI found, attempting to click...")
                        
                        # Try to click using JavaScript - click parent element since SVG doesn't have click
                        clicked = amazon_page.evaluate("""
                            () => {
                                // Find the clickable parent of the SVG icon
                                const icon = document.querySelector('svg.ext-icon.font-ss-logo[style*="color: rgb(255, 163, 73)"]');
                                if (icon) {
                                    // Click the parent div instead of the SVG
                                    const clickableParent = icon.closest('.ss-logo') || icon.closest('div');
                                    if (clickableParent) {
                                        clickableParent.click();
                                        return true;
                                    }
                                }
                                // Try direct parent element selector
                                const parent = document.querySelector('.ss-logo');
                                if (parent) {
                                    parent.click();
                                    return true;
                                }
                                // Try the wrapper div
                                const wrapper = document.querySelector('div.d-flex.align-items-center[data-v-4fe6a271]');
                                if (wrapper) {
                                    wrapper.click();
                                    return true;
                                }
                                return false;
                            }
                        """)
                        
                        if not clicked:
                            # Try alternative selector
                            amazon_page.locator('.ss-logo').first.click()
                    else:
                        print("Extension UI not found. Extension might not be active on this page.")
                        # Take a screenshot for debugging
                        debug_screenshot = f"debug_extension_{keyword}.png"
                        amazon_page.screenshot(path=debug_screenshot)
                        print(f"Screenshot saved: {debug_screenshot}")
                        raise Exception("SellerSprite extension UI not found")
                    
                except Exception as e:
                    print(f"Failed to click extension icon: {e}")
                    # Try one more time with a different approach
                    try:
                        amazon_page.locator('div.ss-logo').click(force=True)
                    except:
                        raise Exception("Could not click SellerSprite extension")
                
                # Wait for extension panel to load
                print("Waiting for extension panel to fully load...")
                amazon_page.wait_for_timeout(3000)  # Reduced wait time
                
                # For the first keyword only, handle account sync
                if idx == 0:
                    print("Checking for account sync requirement...")
                    
                    try:
                        # Check if sync button is present
                        sync_button = amazon_page.locator('button.btn-ext-primary:has-text("Sync the web account")')
                        if sync_button.count() > 0:
                            print("Account sync required, clicking sync button...")
                            sync_button.click()
                            
                            # Wait a bit to see if login is required
                            amazon_page.wait_for_timeout(2000)
                            
                            # Check if we were redirected to a login page (extension login form)
                            if amazon_page.locator('input[name="email"][placeholder="Email"]').count() > 0:
                                print("Login required for sync, signing in...")
                                # Use the extension's login form selectors
                                amazon_page.locator('input[name="email"][placeholder="Email"]').fill("fuqing")
                                amazon_page.locator('input[name="password_otn"][placeholder="Password"]').fill("il666666$")
                                amazon_page.locator('button.btn-ext-primary[type="submit"]:has-text("Sign In")').click()
                                # Wait for login to complete
                                amazon_page.wait_for_timeout(5000)
                            else:
                                # No login required, just wait for sync
                                amazon_page.wait_for_timeout(3000)
                            
                            print("Account sync completed")
                    except Exception as e:
                        print(f"No sync required or already synced: {e}")
                
                # Load some products by clicking "Load more" until it stays gone for 20 seconds
                print("Loading products...")
                load_more_count = 0
                max_loads = 30  # Increased limit since we're now properly detecting completion
                button_disappeared_time = None
                DISAPPEAR_TIMEOUT = 15  # Wait 20 seconds after button disappears
                
                while load_more_count < max_loads:
                    try:
                        # Check if page is still responsive first
                        if amazon_page.is_closed():
                            print("Page was closed, stopping load more attempts")
                            break
                        
                        # Locate the button with "Load more" text
                        load_more_button = amazon_page.locator('div.center-btn-div:has(span:has-text("Load more"))')
                        
                        # Check if button is currently visible
                        button_count = load_more_button.count()
                        
                        if button_count > 0:
                            # Button is visible, reset the disappear timer and click it
                            button_disappeared_time = None
                            
                            try:
                                # Wait for the button to be visible and click it
                                load_more_button.wait_for(state="visible", timeout=5000)
                                load_more_button.click()
                                load_more_count += 1
                                print(f"Clicked 'Load more' button ({load_more_count} times).")
                                
                                # Wait for page to settle after clicking
                                amazon_page.wait_for_timeout(3000)
                                
                            except Exception as click_error:
                                print(f"Error clicking load more button: {click_error}")
                                # If we can't click it, treat it as if the button disappeared
                                if button_disappeared_time is None:
                                    button_disappeared_time = time.time()
                                    print("Button became unclickable, starting disappear timer...")
                        else:
                            # Button is not visible
                            if button_disappeared_time is None:
                                # First time we notice it's gone, start the timer
                                button_disappeared_time = time.time()
                                print("Load more button disappeared, starting 20-second timer...")
                            else:
                                # Check how long it's been gone
                                time_elapsed = time.time() - button_disappeared_time
                                print(f"Button has been gone for {time_elapsed:.1f} seconds...")
                                
                                if time_elapsed >= DISAPPEAR_TIMEOUT:
                                    print(f"Load more button has been gone for {DISAPPEAR_TIMEOUT} seconds. All products loaded!")
                                    break
                            
                            # Wait a bit before checking again
                            amazon_page.wait_for_timeout(2000)
                        
                    except Exception as e:
                        # If any error occurs, just break and proceed with available products
                        if "closed" in str(e).lower() or "target" in str(e).lower():
                            print(f"Browser/page closed during loading: {e}")
                            raise  # Re-raise browser closure errors
                        else:
                            print(f"Finished loading products after {load_more_count} clicks. Error: {e}")
                        break
                
                # Now proceed with export (need to do it twice due to extension issue)
                print("Looking for Export button...")
                
                # Try to find and click export button
                try:
                    # First, hover over the "more" button to reveal the Export button
                    print("Hovering over more button to reveal Export option...")
                    more_button = amazon_page.locator('div.more-btn:has(svg.ext-icon)')
                    more_button.wait_for(state="visible", timeout=10000)
                    more_button.hover()
                    
                    # Wait a bit longer for the dropdown menu to fully appear
                    amazon_page.wait_for_timeout(2000)
                    
                    # Wait for data to be fully loaded before attempting export
                    print("Waiting for all product data to be fully loaded...")
                    amazon_page.wait_for_timeout(1000)  # Wait 5 seconds for data to load completely
                    
                    # FIRST EXPORT (incomplete data due to extension issue)
                    print("Performing first export (will be incomplete)...")
                    with amazon_page.expect_download(timeout=120000) as download_info_1:
                        # Use JavaScript to click the Export button directly
                        clicked = amazon_page.evaluate("""
                            () => {
                                // Find all buttons
                                const buttons = document.querySelectorAll('button.btn-ext-primary');
                                for (let button of buttons) {
                                    // Look for exact "Export" text (not "Export Sales")
                                    if (button.textContent.trim() === 'Export') {
                                        console.log('Found Export button, clicking...');
                                        button.click();
                                        return true;
                                    }
                                }
                                
                                // Alternative: find by checking span content
                                const spans = document.querySelectorAll('button.btn-ext-primary span');
                                for (let span of spans) {
                                    if (span.textContent.trim() === 'Export') {
                                        console.log('Found Export button via span, clicking...');
                                        span.closest('button').click();
                                        return true;
                                    }
                                }
                                
                                console.log('Export button not found');
                                return false;
                            }
                        """)
                        
                        if not clicked:
                            print("JavaScript click failed, trying force click...")
                            # Fallback: try to force click with Playwright
                            export_button = amazon_page.locator('button.btn-ext-primary').filter(has_text=re.compile(r'^Export$')).first
                            export_button.click(force=True, timeout=5000)
                        
                        print("First export button clicked, waiting for download...")
                    
                    # Get the first download (will be discarded)
                    download_1 = download_info_1.value
                    temp_excel_path_1 = f"temp_amazon_keyword_{idx + 1}_first.xlsx"
                    download_1.save_as(temp_excel_path_1)
                    print("First export completed (incomplete data) - discarding this file")
                    
                    # Wait 5 seconds before second export
                    print("Waiting 10 seconds before second export...")
                    amazon_page.wait_for_timeout(10000)
                    
                    # SECOND EXPORT (complete data)
                    print("Performing second export (complete data)...")
                    
                    # Hover over more button again to ensure dropdown is visible
                    more_button.hover()
                    amazon_page.wait_for_timeout(1000)
                    
                    with amazon_page.expect_download(timeout=120000) as download_info_2:
                        # Click the Export button again
                        clicked = amazon_page.evaluate("""
                            () => {
                                // Find all buttons
                                const buttons = document.querySelectorAll('button.btn-ext-primary');
                                for (let button of buttons) {
                                    // Look for exact "Export" text (not "Export Sales")
                                    if (button.textContent.trim() === 'Export') {
                                        console.log('Found Export button for second click, clicking...');
                                        button.click();
                                        return true;
                                    }
                                }
                                
                                // Alternative: find by checking span content
                                const spans = document.querySelectorAll('button.btn-ext-primary span');
                                for (let span of spans) {
                                    if (span.textContent.trim() === 'Export') {
                                        console.log('Found Export button via span for second click, clicking...');
                                        span.closest('button').click();
                                        return true;
                                    }
                                }
                                
                                console.log('Export button not found for second click');
                                return false;
                            }
                        """)
                        
                        if not clicked:
                            print("Second JavaScript click failed, trying force click...")
                            # Fallback: try to force click with Playwright
                            export_button = amazon_page.locator('button.btn-ext-primary').filter(has_text=re.compile(r'^Export$')).first
                            export_button.click(force=True, timeout=5000)
                        
                        print("Second export button clicked, waiting for download...")
                    
                    # Get the second download (this is the one we'll use)
                    download = download_info_2.value
                    print("Second export completed successfully (complete data)")
                    
                    # Clean up the first (incomplete) file
                    try:
                        os.remove(temp_excel_path_1)
                        print("Removed incomplete first export file")
                    except Exception as cleanup_error:
                        print(f"Warning: Could not remove first export file: {cleanup_error}")
                    
                except Exception as e:
                    print(f"Failed to export data: {e}")
                    raise
                
                # Save the downloaded file temporarily (using the second, complete export)
                temp_excel_path = f"temp_amazon_keyword_{idx + 1}.xlsx"
                download.save_as(temp_excel_path)
                
                # Copy data to the appropriate sheet (5th, 6th, or 7th)
                target_sheet_name = target_sheets[idx]
                temp_image_files = []
                try:
                    print(f"Copying Amazon data to sheet: {target_sheet_name}")
                    temp_image_files = self._copy_amazon_export_to_sheet(temp_excel_path, workbook, target_sheet_name)
                    print(f"✅ Amazon data copied successfully to {target_sheet_name}")
                    
                    # Collect temp files but don't clean them up yet
                    if temp_image_files:
                        all_temp_files.extend(temp_image_files)
                        print(f"📁 Collected {len(temp_image_files)} temp files for later cleanup")
                    
                    # Note: Don't save here - we'll save once at the end after all sheets are processed
                    print(f"⏳ Deferring save until all sheets are processed...")
                        
                except Exception as e:
                    print(f"❌ Error copying Amazon data to {target_sheet_name}: {e}")
                    
                    # Still collect temp files for cleanup even if there was an error
                    if temp_image_files:
                        all_temp_files.extend(temp_image_files)
                    continue
                
                print(f"Successfully processed keyword {idx + 1}")
                
                # Close the Amazon tab
                amazon_page.close()
                
            except Exception as e:
                print(f"Error processing keyword {idx + 1}: {e}")
                if 'amazon_page' in locals():
                    amazon_page.close()
                # Continue with next keyword
                continue
        
        # Save workbook once after all Amazon sheets are processed
        try:
            print(f"\n💾 Saving workbook after all Amazon keyword sheets...")
            workbook.save(current_filename)
            print(f"✅ Workbook saved successfully with all Amazon data")
        except Exception as save_error:
            print(f"❌ Error saving workbook after Amazon processing: {save_error}")
        
        # Return temp files for cleanup after all saves are complete
        print(f"\n📁 Returning {len(all_temp_files)} temp files for later cleanup")
        
        # After processing all keywords, combine data and remove duplicates
        print("\n🔄 Combining data from all keyword sheets and removing duplicates...")
        try:
            self._combine_keyword_sheets_and_remove_duplicates(workbook, current_filename)
            print("✅ Successfully combined keyword data and removed duplicates")
        except Exception as e:
            print(f"❌ Error combining keyword data: {e}")
            print("Continuing without combining data...")
        
        # Process Google Trends data
        print("\n📈 Processing Google Trends data...")
        try:
            trends_temp_files = self._process_google_trends(workbook, context, current_filename)
            if trends_temp_files:
                all_temp_files.extend(trends_temp_files)
                print(f"📁 Added {len(trends_temp_files)} Google Trends temp files for later cleanup")
            print("✅ Successfully processed Google Trends data")
        except Exception as e:
            print(f"❌ Error processing Google Trends data: {e}")
            print("Continuing without Google Trends data...")
        
        # Process sales prediction with SellerSprite market data
        print("\n📊 Processing sales prediction with market data...")
        try:
            self._process_sales_prediction(workbook, context, current_filename, asin)
            print("✅ Successfully processed sales prediction data")
        except Exception as e:
            print(f"❌ Error processing sales prediction data: {e}")
            print("Continuing without sales prediction data...")
        
        # Return temp files list for cleanup after all operations
        return all_temp_files
    
    def _copy_amazon_export_to_sheet(self, source_file: str, target_workbook: openpyxl.Workbook, 
                                    target_sheet_name: str):
        """
        Copy Amazon export data to target sheet, including images and text data.
        
        Args:
            source_file: Path to source Excel file from Amazon export
            target_workbook: Target workbook object
            target_sheet_name: Name of the target worksheet
        """
        if target_sheet_name not in target_workbook.sheetnames:
            raise ValueError(f"Sheet '{target_sheet_name}' not found in target workbook")
        
        target_ws = target_workbook[target_sheet_name]
        
        # Use the original working pandas method for text data first
        print("Copying text data using pandas...")
        df = pd.read_excel(source_file, header=0)  # This treats first row as header
        print(f"Source DataFrame shape: {df.shape}")
        
        # Write the dataframe to the worksheet starting at A2 (preserving template header)
        cells_copied = 0
        for row_idx, row in df.iterrows():
            for col_idx, value in enumerate(row):
                if pd.notna(value):  # Only write non-null values
                    target_ws.cell(row=row_idx + 2, column=col_idx + 1, value=value)
                    cells_copied += 1
        
        print(f"✅ Copied {cells_copied} cells with text data")
        
        # Now try to copy images using a more robust approach
        print("Attempting to copy images...")
        try:
            # Try multiple methods to read images
            temp_files = self._copy_images_robust(source_file, target_ws, target_sheet_name)
            if len(temp_files) > 0:
                print(f"✅ Successfully copied {len(temp_files)} images (temp files will be cleaned up after save)")
                # Return temp files list so they can be cleaned up after workbook save
                return temp_files
            else:
                print("⚠️ No images found or could not copy images")
                return []
            
        except Exception as e:
            print(f"⚠️ Could not copy images (text data still copied): {e}")
            # This is not a fatal error - text data was already copied successfully
            return []
        
        print(f"Copied Amazon data to sheet '{target_sheet_name}'")
        return []  # Return empty list if no images were processed
    
    def _copy_images_robust(self, source_file: str, target_ws, sheet_name: str = "") -> list:
        """
        Extract images from Excel file using zip method and copy to target worksheet.
        
        Args:
            source_file: Path to source Excel file
            target_ws: Target worksheet object
            
        Returns:
            List of temporary file paths that need to be cleaned up after workbook save
        """
        temp_files_created = []
        
        try:
            print("🔍 Extracting images from Excel zip structure...")
            
            with zipfile.ZipFile(source_file, 'r') as zip_ref:
                # Look for image files in the zip
                image_files = [f for f in zip_ref.namelist() if f.startswith('xl/media/') and any(f.endswith(ext) for ext in ['.png', '.jpg', '.jpeg', '.gif', '.bmp'])]
                
                print(f"Found {len(image_files)} image files in zip structure")
                
                if not image_files:
                    print("⚠️ No images found in the Excel file")
                    return []
                
                for idx, img_path in enumerate(image_files):
                    temp_img_path = None
                    try:
                        # Extract image data
                        img_data = zip_ref.read(img_path)
                        
                        # Create a safe temporary file name with sheet name for uniqueness
                        img_extension = os.path.splitext(img_path)[1].lower()
                        if not img_extension:
                            img_extension = '.png'  # Default extension
                        
                        # Use sheet name, index, timestamp, and random number for uniqueness
                        unique_id = f"{sheet_name}_{idx}_{int(time.time() * 1000)}_{random.randint(1000, 9999)}"
                        temp_img_path = f"temp_image_{unique_id}{img_extension}"
                        
                        # Write image data to temporary file
                        with open(temp_img_path, 'wb') as temp_file:
                            temp_file.write(img_data)
                        
                        # Verify file was created
                        if not os.path.exists(temp_img_path):
                            raise Exception(f"Failed to create temporary file: {temp_img_path}")
                        
                        # Create image object from temporary file
                        from openpyxl.drawing.image import Image
                        new_img = Image(temp_img_path)
                        
                        # Set much smaller image size (1/8 of original)
                        new_img.width = 30
                        new_img.height = 30
                        
                        # Position images in column B (second column) with minimal spacing (one per row)
                        anchor_cell = f"B{2 + idx}"
                        new_img.anchor = anchor_cell
                        
                        # Add image to worksheet
                        target_ws.add_image(new_img)
                        temp_files_created.append(temp_img_path)
                        print(f"✅ Copied image {idx + 1} to {anchor_cell} from {img_path} (temp: {temp_img_path})")
                        
                    except Exception as img_error:
                        print(f"⚠️ Failed to process image {img_path}: {img_error}")
                        # If this specific image failed, clean up its temp file immediately
                        if temp_img_path and os.path.exists(temp_img_path):
                            try:
                                os.remove(temp_img_path)
                                print(f"🗑️ Cleaned up failed temp file: {temp_img_path}")
                            except:
                                pass
                        
        except Exception as zip_error:
            print(f"⚠️ Failed to extract images from zip: {zip_error}")
        
        return temp_files_created
    
    def _combine_keyword_sheets_and_remove_duplicates(self, workbook: openpyxl.Workbook, current_filename: str):
        """
        Combine data from the three keyword sheets (5, 6, 7) into the master table (sheet 8)
        and remove duplicate rows based on ASIN column.
        
        Args:
            workbook: The workbook being edited
            current_filename: Path to the current workbook file for saving
        """
        keyword_sheets = ["关键词1", "关键词2", "关键词3"]
        master_sheet_name = "去重母表"
        
        print(f"\n🔍 DEBUG: Available sheets in workbook: {workbook.sheetnames}")
        
        # Check if master sheet exists
        if master_sheet_name not in workbook.sheetnames:
            print(f"Warning: Master sheet '{master_sheet_name}' not found in workbook")
            return
        
        master_sheet = workbook[master_sheet_name]
        print(f"✅ Found master sheet: '{master_sheet_name}'")
        
        # Clear existing data in master sheet (keep header row)
        print("Clearing existing data in master sheet...")
        for row in range(2, master_sheet.max_row + 1):
            for col in range(1, master_sheet.max_column + 1):
                master_sheet.cell(row=row, column=col).value = None
        
        current_master_row = 2  # Start from row 2 (after header)
        total_rows_copied = 0
        
        # Copy data from each keyword sheet
        for sheet_name in keyword_sheets:
            print(f"\n🔍 Processing sheet: '{sheet_name}'")
            
            if sheet_name not in workbook.sheetnames:
                print(f"❌ Sheet '{sheet_name}' not found, skipping...")
                continue
            
            source_sheet = workbook[sheet_name]
            
            # Get the data range (skip header row)
            max_row = source_sheet.max_row
            max_col = source_sheet.max_column
            
            print(f"📊 Sheet '{sheet_name}' dimensions: {max_row} rows × {max_col} columns")
            
            # Debug: Show some sample data
            print("🔍 Sample data from first few cells:")
            for row in range(1, min(4, max_row + 1)):
                sample_row = []
                for col in range(1, min(6, max_col + 1)):
                    cell_value = source_sheet.cell(row=row, column=col).value
                    sample_row.append(str(cell_value)[:20] if cell_value else "None")
                print(f"  Row {row}: {sample_row}")
            
            if max_row <= 1:
                print(f"❌ No data found in sheet '{sheet_name}' (only {max_row} rows), skipping...")
                continue
            
            rows_in_sheet = max_row - 1  # Exclude header row
            print(f"📋 Copying {rows_in_sheet} rows from sheet '{sheet_name}' to master table starting at row {current_master_row}")
            
            # Copy each row from source to master
            rows_copied_this_sheet = 0
            for source_row in range(2, max_row + 1):  # Start from row 2 (skip header)
                row_has_data = False
                # Skip the first column ("#") when copying from keyword sheets to master sheet
                for source_col in range(2, max_col + 1):  # Start from column 2 (skip "#" column)
                    target_col = source_col - 1  # Shift left by 1 position
                    source_value = source_sheet.cell(row=source_row, column=source_col).value
                    if source_value is not None:
                        master_sheet.cell(row=current_master_row, column=target_col, value=source_value)
                        row_has_data = True
                
                if row_has_data:
                    rows_copied_this_sheet += 1
                    current_master_row += 1
                    total_rows_copied += 1
            
            print(f"✅ Copied {rows_copied_this_sheet} rows from '{sheet_name}'")
        
        print(f"✅ Copied {total_rows_copied} total rows to master sheet")
        
        # Save workbook after copying
        print("💾 Saving workbook after combining data...")
        workbook.save(current_filename)
        print("✅ Workbook saved after combining")
        
        # Now remove duplicates based on ASIN column
        print("🔍 Removing duplicate rows based on ASIN column...")
        
        # Find the ASIN column (usually column A, but let's be safe)
        asin_column = None
        header_row = 1
        
        # Look for ASIN column in header row
        for col in range(1, master_sheet.max_column + 1):
            header_value = master_sheet.cell(row=header_row, column=col).value
            if header_value and 'ASIN' in str(header_value).upper():
                asin_column = col
                break
        
        if asin_column is None:
            # Default to column A if ASIN column not found
            asin_column = 1
            print("ASIN column not found in header, assuming column A")
        else:
            print(f"Found ASIN column at column {get_column_letter(asin_column)}")
        
        max_row = master_sheet.max_row
        print(f"🔍 Master sheet has {max_row} rows before duplicate removal")
        
        # First pass: identify which rows to keep (first occurrence of each ASIN)
        seen_asins = set()
        rows_to_delete = []
        
        # Process from top to bottom to keep first occurrence
        for row_num in range(2, max_row + 1):  # Start from row 2 (skip header)
            asin_value = master_sheet.cell(row=row_num, column=asin_column).value
            
            if asin_value is None or str(asin_value).strip() == '':
                # Mark empty rows for deletion
                rows_to_delete.append(row_num)
                continue
            
            asin_str = str(asin_value).strip().upper()
            
            if asin_str in seen_asins:
                # This is a duplicate, mark for deletion
                rows_to_delete.append(row_num)
                print(f"Marking duplicate ASIN '{asin_str}' at row {row_num} for deletion")
            else:
                # First occurrence of this ASIN, keep it
                seen_asins.add(asin_str)
        
        # Second pass: delete rows from bottom to top to avoid index shifting
        duplicates_removed = len(rows_to_delete)
        print(f"🗑️ Deleting {duplicates_removed} duplicate/empty rows...")
        
        for row_num in sorted(rows_to_delete, reverse=True):
            master_sheet.delete_rows(row_num)
        
        unique_rows = len(seen_asins)
        print(f"✅ Removed {duplicates_removed} duplicate/empty rows")
        print(f"✅ Final master table has {unique_rows} unique products")
        
        # Final save after removing duplicates
        print("💾 Final save after removing duplicates...")
        workbook.save(current_filename)
        print("✅ Master table completed and saved")
    
    def write_to_cell(self, workbook: openpyxl.Workbook, sheet_name: str, cell_ref: str, value: Any):
        """
        Write a value to a specific cell in the workbook.
        
        Args:
            workbook: The openpyxl workbook object
            sheet_name: Name of the worksheet
            cell_ref: Cell reference (e.g., 'A1', 'B2')
            value: Value to write to the cell
        """
        if sheet_name in workbook.sheetnames:
            ws = workbook[sheet_name]
            ws[cell_ref] = value
        else:
            raise ValueError(f"Sheet '{sheet_name}' not found in workbook")
    
    def write_to_range(self, workbook: openpyxl.Workbook, sheet_name: str, 
                      start_cell: str, data: list):
        """
        Write a list of data starting from a specific cell.
        
        Args:
            workbook: The openpyxl workbook object
            sheet_name: Name of the worksheet
            start_cell: Starting cell reference (e.g., 'A1')
            data: List of values to write (can be 1D or 2D)
        """
        if sheet_name in workbook.sheetnames:
            ws = workbook[sheet_name]
            
            # Parse start cell to get row and column
            from openpyxl.utils import coordinate_to_tuple
            start_row, start_col = coordinate_to_tuple(start_cell)
            
            # Handle 2D data (list of lists)
            if data and isinstance(data[0], list):
                for row_idx, row_data in enumerate(data):
                    for col_idx, value in enumerate(row_data):
                        ws.cell(row=start_row + row_idx, 
                               column=start_col + col_idx, 
                               value=value)
            # Handle 1D data
            else:
                for idx, value in enumerate(data):
                    ws.cell(row=start_row + idx, column=start_col, value=value)
        else:
            raise ValueError(f"Sheet '{sheet_name}' not found in workbook")
    
    def download_excel_file(self, url: str, save_path: Optional[str] = None) -> str:
        """
        Download an Excel file from a URL.
        
        Args:
            url: URL of the Excel file to download
            save_path: Optional path to save the file. If not provided, saves to temp directory
            
        Returns:
            Path to the downloaded file
        """
        try:
            response = requests.get(url, stream=True)
            response.raise_for_status()
            
            if save_path is None:
                # Create a temporary file
                temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
                save_path = temp_file.name
            
            with open(save_path, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    f.write(chunk)
            
            return save_path
        except Exception as e:
            raise Exception(f"Failed to download Excel file: {str(e)}")
    
    def crawl_data_from_page(self, url: str, selectors: Dict[str, str], headless: bool = True) -> Dict[str, Any]:
        """
        Crawl data from a webpage using Playwright.
        
        Args:
            url: URL to crawl
            selectors: Dictionary mapping data keys to CSS/XPath selectors
            headless: Whether to run browser in headless mode
            
        Returns:
            Dictionary containing crawled data
        """
        data = {}
        
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=headless)
            page = browser.new_page()
            
            try:
                page.goto(url)
                page.wait_for_load_state("domcontentloaded")
                
                # Extract data based on selectors
                for key, selector in selectors.items():
                    try:
                        element = page.locator(selector)
                        if element.count() > 0:
                            data[key] = element.first.inner_text()
                        else:
                            data[key] = None
                    except Exception as e:
                        print(f"Error extracting {key}: {e}")
                        data[key] = None
                
            finally:
                browser.close()
        
        return data
    
    def copy_cells_from_excel(self, source_file: str, 
                             source_sheet: str, 
                             source_range: str,
                             target_workbook: openpyxl.Workbook,
                             target_sheet: str,
                             target_start_cell: str):
        """
        Copy cells from a source Excel file to target workbook.
        
        Args:
            source_file: Path to source Excel file
            source_sheet: Name of source worksheet
            source_range: Range to copy (e.g., 'A1:B10')
            target_workbook: Target workbook object
            target_sheet: Name of target worksheet
            target_start_cell: Starting cell in target (e.g., 'C5')
        """
        # Load source workbook
        source_wb = load_workbook(source_file, data_only=True)
        
        if source_sheet not in source_wb.sheetnames:
            raise ValueError(f"Sheet '{source_sheet}' not found in source file")
        
        source_ws = source_wb[source_sheet]
        
        # Parse range
        from openpyxl.utils import range_boundaries
        min_col, min_row, max_col, max_row = range_boundaries(source_range)
        
        # Get target worksheet
        if target_sheet not in target_workbook.sheetnames:
            raise ValueError(f"Sheet '{target_sheet}' not found in target workbook")
        
        target_ws = target_workbook[target_sheet]
        
        # Parse target start cell
        from openpyxl.utils import coordinate_to_tuple
        target_row, target_col = coordinate_to_tuple(target_start_cell)
        
        # Copy cells
        for row in range(min_row, max_row + 1):
            for col in range(min_col, max_col + 1):
                source_cell = source_ws.cell(row=row, column=col)
                target_cell = target_ws.cell(
                    row=target_row + (row - min_row),
                    column=target_col + (col - min_col)
                )
                target_cell.value = source_cell.value
        
        source_wb.close()
    
    def read_excel_data(self, file_path: str, sheet_name: Optional[str] = None) -> pd.DataFrame:
        """
        Read data from an Excel file using pandas.
        
        Args:
            file_path: Path to Excel file
            sheet_name: Optional sheet name. If not provided, reads the first sheet
            
        Returns:
            Pandas DataFrame containing the Excel data
        """
        return pd.read_excel(file_path, sheet_name=sheet_name)
    
    def crawl_and_download_excel(self, page_url: str, excel_link_selector: str, 
                                 headless: bool = True) -> str:
        """
        Crawl a webpage and download an Excel file from it.
        
        Args:
            page_url: URL of the page containing the Excel download link
            excel_link_selector: CSS selector for the Excel download link
            headless: Whether to run browser in headless mode
            
        Returns:
            Path to the downloaded Excel file
        """
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=headless)
            page = browser.new_page()
            
            try:
                page.goto(page_url)
                page.wait_for_load_state("domcontentloaded")
                
                # Find and get the download link
                link_element = page.locator(excel_link_selector)
                if link_element.count() == 0:
                    raise ValueError(f"No element found with selector: {excel_link_selector}")
                
                # Get the href attribute
                href = link_element.first.get_attribute('href')
                if not href:
                    # Try clicking the link if it triggers a download
                    with page.expect_download() as download_info:
                        link_element.first.click()
                    download = download_info.value
                    
                    # Save the downloaded file
                    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
                    download_path = temp_file.name
                    download.save_as(download_path)
                    
                    return download_path
                else:
                    # If href is relative, make it absolute
                    if not href.startswith('http'):
                        from urllib.parse import urljoin
                        href = urljoin(page_url, href)
                    
                    # Download the file
                    return self.download_excel_file(href)
                    
            finally:
                browser.close()
    
    def _process_google_trends(self, workbook: openpyxl.Workbook, context, current_filename: str):
        """
        Process Google Trends data by searching keywords and downloading CSV files.
        Copy valid data (no zeros in column B) to 谷歌指数 and 销量预测 sheets.
        
        Args:
            workbook: The workbook being edited
            context: The Playwright browser context
            current_filename: Path to the current workbook file for saving
            
        Returns:
            List of temporary image file paths that need to be cleaned up after final save
        """
        # Track temporary files for cleanup after final save
        temp_files_to_cleanup = []
        
        # Read keywords from the 4th sheet (反查关键词)
        keyword_sheet = workbook["反查关键词"]
        
        # Get the first 3 keywords (A3, A4, A5 - assuming 2 header rows)
        keywords = []
        for row in range(3, 6):  # Rows 3, 4, 5
            cell_value = keyword_sheet[f"A{row}"].value
            if cell_value:
                keywords.append(str(cell_value))
                print(f"Found keyword for Google Trends: {cell_value}")
        
        if not keywords:
            print("No keywords found for Google Trends processing")
            return temp_files_to_cleanup
        
        print(f"Processing {len(keywords)} keywords for Google Trends")
        
        # Target sheets for copying the data
        target_sheets = ["谷歌指数", "销量预测"]
        
        # Create downloads folder if it doesn't exist
        downloads_dir = os.path.normpath(os.path.expanduser("~/Downloads"))
        
        # Process each keyword until we find one without zeros
        for idx, keyword in enumerate(keywords):
            print(f"Trying Google Trends for keyword {idx + 1}: {keyword}")
            
            try:
                # Open new tab for Google Trends with stealth mode
                trends_page = context.new_page()
                
                # Set random viewport size to mimic different devices
                viewport_width = random.randint(1200, 1920)
                viewport_height = random.randint(800, 1080)
                trends_page.set_viewport_size({"width": viewport_width, "height": viewport_height})
                print(f"Set viewport size to {viewport_width}x{viewport_height}")
                
                # Apply stealth mode specifically to Google Trends page
                print("Applying stealth mode to Google Trends page...")
                stealth_sync(trends_page)
                
                # Additional stealth measures for Google Trends
                trends_page.add_init_script("""
                    // Override navigator.webdriver
                    Object.defineProperty(navigator, 'webdriver', {
                        get: () => undefined,
                    });
                    
                    // Override plugins array
                    Object.defineProperty(navigator, 'plugins', {
                        get: () => [1, 2, 3, 4, 5]
                    });
                    
                    // Override languages
                    Object.defineProperty(navigator, 'languages', {
                        get: () => ['en-US', 'en']
                    });
                """)
                
                # Set realistic user agent and headers
                trends_page.set_extra_http_headers({
                    'Accept-Language': 'en-US,en;q=0.9',
                    'Accept-Encoding': 'gzip, deflate, br',
                    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
                    'Upgrade-Insecure-Requests': '1',
                    'Sec-Fetch-Dest': 'document',
                    'Sec-Fetch-Mode': 'navigate',
                    'Sec-Fetch-Site': 'none'
                })
                
                print("Navigating to Google Trends with stealth protection...")
                trends_page.goto("https://trends.google.com/trends/explore?date=today%205-y&&geo=US", 
                               wait_until="domcontentloaded", 
                               timeout=30000)
                trends_page.wait_for_load_state("domcontentloaded")
                
                # Add random delay to mimic human behavior
                delay = random.uniform(2, 5)
                print(f"Adding random delay of {delay:.1f} seconds to mimic human behavior...")
                trends_page.wait_for_timeout(int(delay * 1000))
                
                # Wait for the search input to be visible
                print("Looking for Google Trends search input...")
                search_input = trends_page.locator('input[placeholder="Add a search term"]')
                search_input.wait_for(state="visible", timeout=15000)
                
                # Simulate human-like mouse movement before clicking
                print(f"Moving mouse to search input and typing keyword: {keyword}")
                
                # Move mouse to a random position first, then to the search input
                trends_page.mouse.move(random.randint(100, 400), random.randint(100, 300))
                trends_page.wait_for_timeout(random.randint(100, 300))
                
                # Move to search input and click
                search_input.hover()
                trends_page.wait_for_timeout(random.randint(200, 500))
                search_input.click()
                
                # Add small delay after click
                trends_page.wait_for_timeout(random.randint(100, 500))
                
                # Clear existing content
                search_input.fill("")
                trends_page.wait_for_timeout(random.randint(200, 800))
                
                # Type keyword character by character with random delays
                for char in keyword:
                    search_input.type(char)
                    trends_page.wait_for_timeout(random.randint(50, 200))
                
                # Wait a moment before pressing Enter
                trends_page.wait_for_timeout(1000)
                print("Pressing Enter to search...")
                search_input.press("Enter")
                
                # Wait for URL to change (indicating search was executed)
                print("Waiting for search to execute...")
                trends_page.wait_for_timeout(3000)
                
                # Wait for the page to load after search (may redirect)
                print("Waiting for search results page to load...")
                trends_page.wait_for_load_state("domcontentloaded", timeout=10000)
                
                
                # Additional wait for charts to fully render
                trends_page.wait_for_timeout(5000)
                
                print(f"Current URL after search: {trends_page.url}")
                
                # Take screenshot of Google Trends results before CSV export
                print("📸 Taking screenshot of Google Trends results...")
                try:
                    import uuid
                    screenshot_filename = f"google_trends_{keyword.replace(' ', '_')}_{uuid.uuid4().hex[:8]}.png"
                    screenshot_path = os.path.normpath(os.path.join(downloads_dir, screenshot_filename))
                    
                    # Take screenshot of the current viewport
                    trends_page.screenshot(path=screenshot_path)
                    print(f"Screenshot saved: {screenshot_path}")
                    
                    # Insert screenshot into "Google Trends" sheet
                    try:
                        self._insert_multiple_images_to_excel(workbook, [screenshot_path], "Google Trends")
                        print("✅ Screenshot inserted into Google Trends sheet")
                        
                        # Save workbook after screenshot
                        workbook.save(current_filename)
                        print("💾 Workbook saved after Google Trends screenshot")
                        
                    except Exception as img_error:
                        print(f"Warning: Could not insert screenshot into Excel: {img_error}")
                    
                    # Add to temp files list for cleanup after final save
                    temp_files_to_cleanup.append(screenshot_path)
                    print(f"Added screenshot to cleanup list: {screenshot_path}")
                        
                except Exception as screenshot_error:
                    print(f"Warning: Could not take Google Trends screenshot: {screenshot_error}")
                
                # Look for the CSV export button with debugging
                print("Looking for CSV export button...")
                
                # Debug: Check what elements are on the page
                try:
                    all_buttons = trends_page.locator('button').count()
                    print(f"Found {all_buttons} buttons on the page")
                    
                    # Try multiple CSV button selectors (based on actual HTML structure)
                    selectors_to_try = [
                        'button.widget-actions-item.export[title="CSV"]',  # Most specific
                        'button[title="CSV"][ng-click="export()"]',        # Title + click handler
                        'button.widget-actions-item.export',               # Class-based
                        'button[title="CSV"]',                             # Title only
                        'button[ng-click="export()"]',                     # Click handler only
                        '.widget-actions-item.export'                      # Any element with classes
                    ]
                    
                    csv_button = None
                    for selector in selectors_to_try:
                        try:
                            locator = trends_page.locator(selector)
                            count = locator.count()
                            print(f"Selector '{selector}': found {count} elements")
                            if count > 0:
                                csv_button = locator.nth(0)  # Get first element
                                print(f"Using selector: {selector}")
                                break
                        except Exception as sel_error:
                            print(f"Error with selector '{selector}': {sel_error}")
                            continue
                    
                    if csv_button is None:
                        print("No CSV button found with any selector, using default")
                        csv_button = trends_page.locator('button[title="CSV"]').nth(0)
                    
                except Exception as debug_error:
                    print(f"Debug error: {debug_error}")
                    csv_button = trends_page.locator('button[title="CSV"]').nth(0)
                
                # Wait for the button to be visible and clickable
                print("Waiting for CSV button to be visible...")
                csv_button.wait_for(state="visible", timeout=5000)
                
                # Set up download handling and click the button
                print("Setting up download handling...")
                with trends_page.expect_download() as download_info:
                    csv_button.click()
                    print("Clicked CSV export button")
                
                # Wait for download to complete
                download = download_info.value
                print("Download completed")
                
                # Generate a unique filename to avoid conflicts
                import uuid
                unique_filename = f"trends_{keyword.replace(' ', '_')}_{uuid.uuid4().hex[:8]}.csv"
                csv_path = os.path.normpath(os.path.join(downloads_dir, unique_filename))
                
                # Save the downloaded file
                download.save_as(csv_path)
                print(f"Downloaded CSV file: {csv_path}")
                
                # Read and validate the CSV file
                valid_data = self._validate_and_read_trends_csv(csv_path)
                
                if valid_data:
                    print(f"✅ Valid Google Trends data found for keyword: {keyword}")
                    
                    # Copy data to both target sheets
                    for sheet_name in target_sheets:
                        if sheet_name in workbook.sheetnames:
                            self._copy_trends_data_to_sheet(valid_data, workbook[sheet_name])
                            print(f"Copied Google Trends data to sheet: {sheet_name}")
                        else:
                            print(f"Warning: Sheet '{sheet_name}' not found in workbook")
                    
                    # Clean up the CSV file
                    try:
                        os.remove(csv_path)
                        print(f"Cleaned up CSV file: {csv_path}")
                    except:
                        pass
                    
                    # Close the trends page and exit - we found valid data
                    trends_page.close()
                    print("Google Trends processing completed successfully")
                    return temp_files_to_cleanup
                else:
                    print(f"❌ Google Trends data contains zeros for keyword: {keyword}")
                    # Clean up the CSV file
                    try:
                        os.remove(csv_path)
                    except:
                        pass
                
                # Close the page before trying next keyword
                trends_page.close()
                
            except Exception as e:
                print(f"❌ Error processing Google Trends for keyword '{keyword}': {e}")
                print(f"Error type: {type(e).__name__}")
                import traceback
                print(f"Traceback: {traceback.format_exc()}")
                
                # Add a small delay before closing so we can debug
                print("Waiting 3 seconds before closing page for debugging...")
                trends_page.wait_for_timeout(3000)
                
                # Make sure page is closed even if there's an error
                try:
                    print("Closing trends page due to error...")
                    trends_page.close()
                except:
                    pass
                continue
        
        print("❌ No valid Google Trends data found (all keywords contained zeros)")
        return temp_files_to_cleanup
    
    def _validate_and_read_trends_csv(self, csv_path: str) -> Optional[List[List[str]]]:
        """
        Validate the Google Trends CSV file and return data if valid (no zeros in column B).
        
        Args:
            csv_path: Path to the CSV file
            
        Returns:
            List of rows (starting from row 3) if valid, None if contains zeros
        """
        try:
            # Read the CSV file
            import csv
            with open(csv_path, 'r', encoding='utf-8') as file:
                reader = csv.reader(file)
                rows = list(reader)
            
            # Check if we have enough rows (at least 3 for header)
            if len(rows) < 3:
                print("CSV file doesn't have enough rows")
                return None
            
            # Skip first 2 rows, check from row 3 onwards (index 2)
            data_rows = rows[2:]  # Skip first 2 rows
            
            # Check for zeros in column B (index 1)
            for i, row in enumerate(data_rows):
                if len(row) >= 2:  # Make sure row has at least 2 columns
                    try:
                        # Check if column B contains 0 or "0"
                        value = row[1].strip()
                        if value == "0" or value == 0:
                            print(f"Found zero in row {i + 3}, column B: {value}")
                            return None
                    except (ValueError, IndexError):
                        # Skip rows with invalid data
                        continue
            
            # If we get here, no zeros were found
            print(f"CSV validation passed - no zeros found in column B ({len(data_rows)} data rows)")
            return data_rows
            
        except Exception as e:
            print(f"Error validating CSV file: {e}")
            return None
    
    def _copy_trends_data_to_sheet(self, data_rows: List[List[str]], target_sheet):
        """
        Copy Google Trends data to target sheet starting at C1.
        
        Args:
            data_rows: List of data rows from CSV (excluding first 2 rows)
            target_sheet: Target worksheet object
        """
        try:
            # Copy data starting from C1 (columns C and D)
            for row_idx, row_data in enumerate(data_rows):
                if len(row_data) >= 2:  # Make sure we have at least 2 columns
                    # Column C (index 3) - date/text, keep as string
                    target_sheet.cell(row=row_idx + 1, column=3, value=row_data[0])
                    
                    # Column D (index 4) - numeric value, convert to number
                    try:
                        # Try to convert to number
                        numeric_value = float(row_data[1])
                        # If it's a whole number, convert to int
                        if numeric_value == int(numeric_value):
                            numeric_value = int(numeric_value)
                        target_sheet.cell(row=row_idx + 1, column=4, value=numeric_value)
                    except (ValueError, TypeError):
                        # If conversion fails, keep as string
                        target_sheet.cell(row=row_idx + 1, column=4, value=row_data[1])
                        print(f"Warning: Could not convert '{row_data[1]}' to number, keeping as text")
            
            print(f"Copied {len(data_rows)} rows to columns C and D with proper number formatting")
            
        except Exception as e:
            print(f"Error copying trends data to sheet: {e}")
    
    def _extract_amazon_data(self, context, asin: str) -> dict:
        """
        Extract the current price, rating, and review count from an Amazon product page.
        
        Args:
            context: The Playwright browser context
            asin: The product ASIN
            
        Returns:
            Dictionary with 'price', 'rating', and 'review_count' keys, or None values if not found
        """
        try:
            print(f"Extracting data for ASIN: {asin}")
            
            # Create new page for Amazon
            amazon_page = context.new_page()
            
            # Navigate to Amazon product page
            amazon_url = f"https://www.amazon.com/dp/{asin}"
            print(f"Navigating to: {amazon_url}")
            amazon_page.goto(amazon_url)
            amazon_page.wait_for_load_state("domcontentloaded")
            amazon_page.wait_for_timeout(3000)
            
            # Initialize result dictionary
            result = {'price': None, 'rating': None, 'review_count': None}
            
            # Extract price
            price = None
            try:
                # Wait for price container to be visible
                price_container = amazon_page.locator('span.a-price.a-text-price.a-size-medium.apexPriceToPay, span.a-price.a-text-price.a-size-medium.a-color-price, .a-price.a-text-price.a-size-medium')
                price_container.first.wait_for(state="visible", timeout=10000)
                
                # Extract whole and fraction parts
                whole_part = price_container.locator('.a-price-whole').first.inner_text()
                fraction_part = price_container.locator('.a-price-fraction').first.inner_text()
                
                # Clean up the parts and combine
                whole_part = whole_part.replace('.', '').strip()  # Remove the decimal point from whole part
                fraction_part = fraction_part.strip()
                
                price = f"{whole_part}.{fraction_part}"
                print(f"Extracted price: ${price}")
                
            except Exception as e:
                print(f"Failed to extract price using primary selector: {e}")
                
                # Try alternative price selectors
                alternative_selectors = [
                    '.a-price-current .a-price-whole, .a-price-current .a-price-fraction',
                    '.a-offscreen',
                    '#priceblock_dealprice',
                    '#priceblock_ourprice',
                    '.a-price .a-offscreen'
                ]
                
                for selector in alternative_selectors:
                    try:
                        price_text = amazon_page.locator(selector).first.inner_text()
                        # Extract price from text like "$32.99"
                        import re
                        price_match = re.search(r'\$?(\d+\.?\d*)', price_text)
                        if price_match:
                            price = price_match.group(1)
                            print(f"Extracted price using alternative selector: ${price}")
                            break
                    except:
                        continue
                
                if not price:
                    print("Could not extract price using any selector")
            
            result['price'] = price
            
            # Extract rating
            rating = None
            try:
                # Look for rating element: <span aria-hidden="true" class="a-size-small a-color-base"> 4.2 </span>
                rating_element = amazon_page.locator('span.a-size-small.a-color-base[aria-hidden="true"]')
                rating_text = rating_element.first.inner_text().strip()
                
                # Extract rating number (e.g., "4.2" from " 4.2 ")
                rating_match = re.search(r'(\d+\.?\d*)', rating_text)
                if rating_match:
                    rating = rating_match.group(1)
                    print(f"Extracted rating: {rating}")
                else:
                    print(f"Could not parse rating from text: '{rating_text}'")
                    
            except Exception as e:
                print(f"Failed to extract rating: {e}")
                
                # Try alternative rating selectors
                alternative_rating_selectors = [
                    'span[data-hook="rating-out-of-text"]',
                    '.a-icon-alt',
                    'span.a-icon-alt',
                    'i.a-icon.a-icon-star span.a-icon-alt'
                ]
                
                for selector in alternative_rating_selectors:
                    try:
                        rating_text = amazon_page.locator(selector).first.inner_text()
                        rating_match = re.search(r'(\d+\.?\d*)', rating_text)
                        if rating_match:
                            rating = rating_match.group(1)
                            print(f"Extracted rating using alternative selector: {rating}")
                            break
                    except:
                        continue
                        
                if not rating:
                    print("Could not extract rating using any selector")
            
            result['rating'] = rating
            
            # Extract review count
            review_count = None
            try:
                # Look for review count element: <span id="acrCustomerReviewText" aria-label="130 Reviews" class="a-size-small">(130)</span>
                review_element = amazon_page.locator('#acrCustomerReviewText')
                review_text = review_element.inner_text().strip()
                
                # Extract number from text like "(130)"
                review_match = re.search(r'\((\d+(?:,\d+)*)\)', review_text)
                if review_match:
                    review_count_str = review_match.group(1).replace(',', '')  # Remove commas
                    review_count = review_count_str
                    print(f"Extracted review count: {review_count}")
                else:
                    print(f"Could not parse review count from text: '{review_text}'")
                    
            except Exception as e:
                print(f"Failed to extract review count: {e}")
                
                # Try alternative review count selectors
                alternative_review_selectors = [
                    'a[data-hook="see-all-reviews-count-link"]',
                    'span[data-hook="total-review-count"]',
                    'a[href*="#customerReviews"]'
                ]
                
                for selector in alternative_review_selectors:
                    try:
                        review_text = amazon_page.locator(selector).first.inner_text()
                        review_match = re.search(r'(\d+(?:,\d+)*)', review_text)
                        if review_match:
                            review_count = review_match.group(1).replace(',', '')
                            print(f"Extracted review count using alternative selector: {review_count}")
                            break
                    except:
                        continue
                        
                if not review_count:
                    print("Could not extract review count using any selector")
            
            result['review_count'] = review_count
            
            amazon_page.close()
            return result
                
        except Exception as e:
            print(f"Error extracting Amazon data: {e}")
            if 'amazon_page' in locals():
                amazon_page.close()
            return {'price': None, 'rating': None, 'review_count': None}

    def _process_sales_prediction(self, workbook: openpyxl.Workbook, context, current_filename: str, asin: str):
        """
        Process sales prediction by extracting market data from SellerSprite and creating formulas.
        
        Args:
            workbook: The workbook being edited
            context: The Playwright browser context
            current_filename: Path to the current workbook file for saving
            asin: The product ASIN for navigation
        """
        try:
            # Navigate to SellerSprite market analysis page
            print("Navigating to SellerSprite market analysis page...")
            market_page = context.new_page()
            
            # Construct the market analysis URL (using the pattern from the existing code)
            competitor_url = f"https://www.sellersprite.com/v2/competitor-lookup?asin={asin}"
            market_page.goto(competitor_url)
            market_page.wait_for_load_state("domcontentloaded")
            market_page.wait_for_timeout(3000)
            
            # Click on Market Analysis button
            print("Looking for Market Analysis button...")
            market_analysis_link = market_page.locator('a.badge.badge-primary:has-text("Market Analysis")').first
            market_analysis_link.wait_for(state="visible", timeout=15000)
            
            # Handle new page/tab
            with market_page.context.expect_page() as new_page_info:
                market_analysis_link.click()
            
            analysis_page = new_page_info.value
            print("Waiting for market analysis page...")
            analysis_page.wait_for_load_state("domcontentloaded")
            analysis_page.wait_for_timeout(2000)
            
            # Find the third element with class="align-middle text-right" that contains 622
            print("Looking for the third element with class 'align-middle text-right'...")
            elements = analysis_page.locator('td.align-middle.text-right')
            # Wait for the first element to ensure the table has loaded
            elements.first.wait_for(state="attached", timeout=10000)
            
            element_count = elements.count()
            print(f"Found {element_count} elements with class 'align-middle text-right'")
            
            if element_count < 3:
                raise Exception(f"Expected at least 3 elements, but found only {element_count}")
            
            # Get the third element (index 2) - this contains the 622 value
            third_element = elements.nth(2)
            
            # Extract the main number from the div structure
            main_number_div = third_element.locator('div.td div.mr-2.text-center').nth(0)
            main_number_text = main_number_div.inner_text().strip()
            
            # Parse the number (remove commas if any)
            main_number = int(main_number_text.replace(',', ''))
            print(f"Extracted main number (x): {main_number}")
            
            # Get current month
            from datetime import datetime
            current_month = datetime.now().month
            print(f"Current month: {current_month}")
            
            # Define month mappings
            # 谷歌指数 sheet: F=Jan(1), G=Feb(2), H=Mar(3), ..., Q=Dec(12)
            google_trends_columns = {
                1: 'F', 2: 'G', 3: 'H', 4: 'I', 5: 'J', 6: 'K',
                7: 'L', 8: 'M', 9: 'N', 10: 'O', 11: 'P', 12: 'Q'
            }
            
            # 销量预测 sheet: H7=Jan(1), I7=Feb(2), J7=Mar(3), ..., S7=Dec(12)
            sales_prediction_columns = {
                1: 'H', 2: 'I', 3: 'J', 4: 'K', 5: 'L', 6: 'M',
                7: 'N', 8: 'O', 9: 'P', 10: 'Q', 11: 'R', 12: 'S'
            }
            
            # Get column letters for current month
            current_month_google_col = google_trends_columns[current_month]  # y
            current_month_sales_col = sales_prediction_columns[current_month]
            
            print(f"Current month column in 谷歌指数 sheet (y): {current_month_google_col}")
            print(f"Current month column in 销量预测 sheet: {current_month_sales_col}")
            
            # Check if required sheets exist
            if "销量预测" not in workbook.sheetnames:
                print("Warning: Sheet '销量预测' not found in workbook")
                return
            
            if "谷歌指数" not in workbook.sheetnames:
                print("Warning: Sheet '谷歌指数' not found in workbook")
                return
            
            sales_sheet = workbook["销量预测"]
            
            # Fill the current month's cell with the extracted number
            current_month_cell = f"{current_month_sales_col}7"
            sales_sheet[current_month_cell] = main_number
            print(f"Filled {current_month_cell} with {main_number}")
            
            # Fill all other months with the formula
            for month in range(1, 13):
                if month == current_month:
                    continue  # Skip current month as it's already filled
                
                # Get column letters for this month
                sales_col = sales_prediction_columns[month]  # Column in 销量预测
                google_col = google_trends_columns[month]    # Column in 谷歌指数 (z)
                
                # Create the formula: ={x}/谷歌指数!${y}$5*谷歌指数!{z}5
                formula = f"={main_number}/谷歌指数!${current_month_google_col}$5*谷歌指数!{google_col}5"
                
                # Fill the cell
                cell_ref = f"{sales_col}7"
                sales_sheet[cell_ref] = formula
                print(f"Filled {cell_ref} with formula: {formula}")
            
            # Extract Amazon data and fill F2, G2, G7, I2, J2
            print("📈 Extracting Amazon data for the product...")
            try:
                amazon_data = self._extract_amazon_data(context, asin)
                
                # Fill F2 with the ASIN
                sales_sheet['F2'] = asin
                print(f"Filled F2 with ASIN: {asin}")
                
                # Fill G2 and G7 with the price
                if amazon_data['price']:
                    price_float = float(amazon_data['price'])
                    sales_sheet['G2'] = price_float
                    sales_sheet['G7'] = price_float
                    print(f"Filled G2 and G7 with price: ${amazon_data['price']}")
                else:
                    print("⚠️ Could not extract Amazon price, skipping price cells")
                
                # Fill I2 with review count
                if amazon_data['review_count']:
                    review_count_int = int(amazon_data['review_count'])
                    sales_sheet['I2'] = review_count_int
                    print(f"Filled I2 with review count: {amazon_data['review_count']}")
                else:
                    print("⚠️ Could not extract review count, skipping I2 cell")
                
                # Fill J2 with rating
                if amazon_data['rating']:
                    rating_float = float(amazon_data['rating'])
                    sales_sheet['J2'] = rating_float
                    print(f"Filled J2 with rating: {amazon_data['rating']}")
                else:
                    print("⚠️ Could not extract rating, skipping J2 cell")
                    
            except Exception as data_error:
                print(f"❌ Error extracting Amazon data: {data_error}")
                print("Continuing without Amazon data...")
            
            # Save the workbook
            print("💾 Saving workbook after sales prediction processing...")
            workbook.save(current_filename)
            print("✅ Workbook saved after sales prediction")
            
            # Close pages
            analysis_page.close()
            analysis_page.close()
            market_page.close()
            
        except Exception as e:
            print(f"Error in sales prediction processing: {e}")
            # Make sure to close any open pages
            try:
                if 'report_page' in locals():
                    analysis_page.close()
                if 'analysis_page' in locals():
                    analysis_page.close()
                if 'market_page' in locals():
                    market_page.close()
            except:
                pass
            raise


# Example usage function
def generate_sourcing_table_for_asin(asin: str, product_data: Optional[Dict[str, Any]] = None) -> str:
    """
    Convenience function to generate a sourcing table for a given ASIN.
    
    Args:
        asin: The product ASIN
        product_data: Optional product data dictionary
        
    Returns:
        Path to the generated Excel file
    """
    if product_data is None:
        product_data = {}
    
    generator = ProductSourcingTableGenerator()
    return generator.create_sourcing_table(asin, product_data) 