"""
===============================================================================
 AMAZON INDIA BSR TRACKER - MAIN AUTOMATED TRACKER (PLAYWRIGHT CHROMIUM ENGINE)
===============================================================================
 Reads active products from Products.xlsx, fetches live BSR data using
 a headless Chromium browser instance, and appends timestamped records to BSR_History.xlsx.
===============================================================================
"""

import os
import sys
import re
import time
import random
from datetime import datetime
import pandas as pd
import openpyxl
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright

# Ensure UTF-8 output formatting for Windows terminal
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

# Constants
PRODUCTS_FILE = "Products.xlsx"
HISTORY_FILE = "BSR_History.xlsx"
LOGS_DIR = "logs"

def setup_directories():
    """Creates required logs directory if not present."""
    if not os.path.exists(LOGS_DIR):
        os.makedirs(LOGS_DIR, exist_ok=True)

def log_to_file(log_message):
    """Appends execution log messages to a daily log file."""
    setup_directories()
    today_str = datetime.now().strftime("%Y-%m-%d")
    log_file_path = os.path.join(LOGS_DIR, f"bsr_tracker_{today_str}.log")
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(log_file_path, "a", encoding="utf-8") as f:
        f.write(f"[{timestamp}] {log_message}\n")

def extract_bsr_from_html(html):
    """
    Extracts Main BSR, Main Category, Sub BSR, and Sub Category from Amazon HTML.
    Returns: (status, main_bsr, main_category, sub_bsr, sub_category)
    """
    if not html:
        return 'ERROR', None, None, None, None
        
    soup = BeautifulSoup(html, 'html.parser')
    page_title = soup.title.string.strip() if soup.title else ""
    
    # Check for Amazon 404 / Missing Page
    if "Page Not Found" in page_title or "Looking for something?" in html:
        return 'ERROR', None, None, None, None
        
    # Check for Amazon Bot/CAPTCHA block indicators
    if ("Robot Check" in page_title or 
        "CAPTCHA" in page_title or 
        "api-services-support@amazon.com" in html or 
        "errors_pa" in html or
        "Type the characters you see in this image" in html or
        len(html) < 10000):
        return 'BLOCKED', None, None, None, None
        
    text_to_search = ""
    
    # 1. Detail Bullets Section
    detail_bullets = soup.find('div', id=re.compile(r'detailBullets', re.I))
    if detail_bullets:
        text_to_search += "\n" + detail_bullets.get_text(separator=' ')
        
    # 2. Product Details Section / Table
    product_details = (soup.find('div', id=re.compile(r'productDetails', re.I)) or 
                       soup.find('div', id=re.compile(r'prodDetails', re.I)) or
                       soup.find('table', class_=re.compile(r'prodDetTable', re.I)))
    if product_details:
        text_to_search += "\n" + product_details.get_text(separator=' ')
        
    # 3. Targeted tr/li elements containing rank text
    for tag in soup.find_all(['tr', 'li', 'th', 'td', 'span']):
        txt = tag.get_text(separator=' ')
        if ('Best Sellers Rank' in txt or 'Bestsellers Rank' in txt) and len(txt) < 2000:
            text_to_search += "\n" + txt

    # 4. Fallback to full page text
    if not text_to_search.strip():
        text_to_search = soup.get_text(separator=' ')
        
    # Normalize whitespace
    text_to_search = re.sub(r'[\xa0\u200f\u200e\t]+', ' ', text_to_search)
    text_to_search = re.sub(r'\s+', ' ', text_to_search)
    
    # Regex to capture rank and category pairs
    pattern = r'(?:#|Rank\s*:?\s*#?)\s*([\d,]+)\s+in\s+([A-Za-z0-9\s&,–\-\'/]+?)(?=\s*\(|\s*#|\s*$|\s*Rank|\s*Customer|\s*ASIN|\s*Item)'
    
    matches = re.findall(pattern, text_to_search, re.IGNORECASE)
    
    valid_ranks = []
    seen_categories = set()
    
    for rank_str, cat_str in matches:
        try:
            rank_num = int(rank_str.replace(',', '').strip())
            cat_clean = cat_str.strip()
            cat_clean = re.sub(r'\(.*?\)', '', cat_clean).strip()
            cat_clean = re.sub(r'See Top \d+.*', '', cat_clean, flags=re.I).strip()
            cat_clean = re.sub(r'\s+', ' ', cat_clean).strip()
            
            if cat_clean and not cat_clean.isdigit() and len(cat_clean) > 1:
                cat_lower = cat_clean.lower()
                if cat_lower not in seen_categories:
                    seen_categories.add(cat_lower)
                    valid_ranks.append((rank_num, cat_clean))
        except ValueError:
            continue
            
    if not valid_ranks:
        return 'BSR NOT FOUND', None, None, None, None
        
    main_bsr, main_category = valid_ranks[0]
    sub_bsr, sub_category = valid_ranks[1] if len(valid_ranks) > 1 else (None, None)
    
    return 'Success', main_bsr, main_category, sub_bsr, sub_category

def fetch_product_bsr_chromium(browser, url):
    """
    Fetches product page HTML using Playwright Chromium context.
    """
    try:
        context = browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
            viewport={'width': 1920, 'height': 1080},
            locale='en-US'
        )
        page = context.new_page()
        page.goto(url, wait_until="domcontentloaded", timeout=30000)
        page.wait_for_timeout(2000)  # Short pause for DOM rendering
        html_content = page.content()
        context.close()
        
        return extract_bsr_from_html(html_content)
    except Exception as e:
        log_to_file(f"Chromium Exception for {url}: {e}")
        return 'ERROR', None, None, None, None

def save_to_history(records):
    """
    Appends new execution records to BSR_History.xlsx without overwriting existing data.
    """
    columns = [
        "Date", "Time", "ASIN", "Product Name", "Brand", "Amazon URL",
        "Main BSR", "Main Category", "Sub BSR", "Sub Category", "Status"
    ]
    
    new_df = pd.DataFrame(records, columns=columns)
    
    if os.path.exists(HISTORY_FILE):
        try:
            existing_df = pd.read_excel(HISTORY_FILE)
            combined_df = pd.concat([existing_df, new_df], ignore_index=True)
        except PermissionError:
            print(f"\n⚠️ PERMISSION ERROR: '{HISTORY_FILE}' is currently open in Excel!")
            print(f"Please CLOSE '{HISTORY_FILE}' in Microsoft Excel and re-run main.py.\n")
            log_to_file(f"Permission error saving {HISTORY_FILE}. File is open in Excel.")
            return False
        except Exception as e:
            log_to_file(f"Error reading existing history file: {e}. Re-creating file.")
            combined_df = new_df
    else:
        combined_df = new_df
        
    try:
        combined_df.to_excel(HISTORY_FILE, index=False)
        log_to_file(f"Appended {len(records)} records to {HISTORY_FILE}")
        return True
    except PermissionError:
        print(f"\n⚠️ PERMISSION ERROR: '{HISTORY_FILE}' is currently open in Excel!")
        print(f"Please CLOSE '{HISTORY_FILE}' in Microsoft Excel so Python can save your data.\n")
        log_to_file(f"Permission error writing {HISTORY_FILE}. File is open in Excel.")
        return False

def main():
    print("========================================")
    print(" AMAZON INDIA BSR TRACKER (CHROMIUM)")
    print("========================================")
    
    if not os.path.exists(PRODUCTS_FILE):
        print(f"Error: Required file '{PRODUCTS_FILE}' not found!")
        print("Please place Products.xlsx in the current folder.")
        sys.exit(1)
        
    try:
        df_products = pd.read_excel(PRODUCTS_FILE)
    except PermissionError:
        print(f"\n⚠️ PERMISSION ERROR: '{PRODUCTS_FILE}' is currently OPEN in Microsoft Excel!")
        print("Excel locks files when they are open, preventing Python from reading them.")
        print(f"\n👉 Solution: Please CLOSE '{PRODUCTS_FILE}' in Excel and run 'python main.py' again.\n")
        sys.exit(1)
    except Exception as e:
        print(f"Error reading '{PRODUCTS_FILE}': {e}")
        sys.exit(1)
        
    total_loaded = len(df_products)
    
    # Clean status column and filter Active items
    if 'Status' in df_products.columns:
        active_products = df_products[df_products['Status'].astype(str).str.strip().str.lower() == 'active']
    else:
        active_products = df_products
        
    total_active = len(active_products)
    
    print(f"Products loaded: {total_loaded}")
    print(f"Active products: {total_active}\n")
    log_to_file(f"Started run. Total loaded: {total_loaded}, Total active: {total_active}")
    
    if total_active == 0:
        print("No active products found to check.")
        sys.exit(0)
        
    run_now = datetime.now()
    date_str = run_now.strftime("%d-%m-%y")
    time_str = run_now.strftime("%I:%M %p")
    
    results_records = []
    success_count = 0
    fail_count = 0
    
    print("Initializing Playwright Chromium Engine...")
    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=True,
            args=['--disable-blink-features=AutomationControlled', '--no-sandbox']
        )
        
        for idx, (_, row) in enumerate(active_products.iterrows(), start=1):
            asin = str(row.get('ASIN', '')).strip()
            pname = str(row.get('Product Name', '')).strip()
            brand = str(row.get('Brand', '')).strip()
            url = str(row.get('Amazon URL', '')).strip()
            
            print(f"Checking {idx}/{total_active}")
            print(f"ASIN: {asin}")
            print(f"Product: {pname}")
            print("Fetching Amazon page in Chromium...")
            
            status, main_bsr, main_cat, sub_bsr, sub_cat = fetch_product_bsr_chromium(browser, url)
            
            if status == 'Success':
                success_count += 1
                print(f"Main BSR: {main_bsr}")
                print(f"Category: {main_cat}")
                print(f"Sub BSR: {sub_bsr if sub_bsr else 'N/A'}")
                print(f"Sub Category: {sub_cat if sub_cat else 'N/A'}")
                print(f"Status: {status}\n")
            else:
                fail_count += 1
                print(f"Main BSR: N/A")
                print(f"Category: N/A")
                print(f"Sub BSR: N/A")
                print(f"Sub Category: N/A")
                print(f"Status: {status}\n")
                
            record = {
                "Date": date_str,
                "Time": time_str,
                "ASIN": asin,
                "Product Name": pname,
                "Brand": brand,
                "Amazon URL": url,
                "Main BSR": main_bsr if main_bsr is not None else "N/A",
                "Main Category": main_cat if main_cat is not None else "N/A",
                "Sub BSR": sub_bsr if sub_bsr is not None else "N/A",
                "Sub Category": sub_cat if sub_cat is not None else "N/A",
                "Status": status
            }
            results_records.append(record)
            
            # Rate limiting pause between requests (2 to 4 seconds)
            if idx < total_active:
                delay = random.uniform(2.0, 4.0)
                time.sleep(delay)
                
        browser.close()

    # Save to history file
    saved = save_to_history(results_records)
    
    print("========================================")
    print(" RUN COMPLETED")
    print("========================================")
    print(f"Successful: {success_count}")
    print(f"Failed: {fail_count}")
    print(f"Total: {total_active}\n")
    if saved:
        print(f"History saved to:\n{HISTORY_FILE}\n")
    else:
        print(f"⚠️ WARNING: Could not save to {HISTORY_FILE} because the file is open in Excel!\n")
    
    log_to_file(f"Run completed. Successful: {success_count}, Failed: {fail_count}, Total: {total_active}")

if __name__ == "__main__":
    main()
