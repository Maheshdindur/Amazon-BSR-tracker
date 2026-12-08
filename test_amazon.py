"""
===============================================================================
 AMAZON INDIA BSR TRACKER - SINGLE PRODUCT TEST UTILITY (CHROMIUM PLAYWRIGHT)
===============================================================================
 Usage:
   python test_amazon.py
   python test_amazon.py "https://amzn.in/d/0hD2ATM3"
===============================================================================
"""

import sys
import os
import re
import time
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright

# Ensure UTF-8 output formatting for Windows terminal
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

def extract_bsr_from_html(html):
    """
    Parses HTML content from an Amazon India product page to extract:
    Main BSR, Main Category, Sub BSR, Sub Category.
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

def test_single_url(url):
    """
    Launches headless Chromium browser via Playwright and extracts BSR.
    """
    print("========================================")
    print(" AMAZON BSR CHROMIUM SINGLE PRODUCT TEST")
    print("========================================")
    print(f"Target URL: {url}\n")
    
    status, main_bsr, main_cat, sub_bsr, sub_cat = 'ERROR', None, None, None, None
    final_url = url
    
    print("Launching Chromium browser...")
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(
                headless=True,
                args=['--disable-blink-features=AutomationControlled', '--no-sandbox']
            )
            context = browser.new_context(
                user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
                viewport={'width': 1920, 'height': 1080},
                locale='en-US'
            )
            page = context.new_page()
            
            print(f"Fetching Amazon page in Chromium...")
            page.goto(url, wait_until="domcontentloaded", timeout=30000)
            page.wait_for_timeout(2500)  # Wait for dynamic DOM elements
            
            final_url = page.url
            html_content = page.content()
            browser.close()
            
            status, main_bsr, main_cat, sub_bsr, sub_cat = extract_bsr_from_html(html_content)
    except Exception as e:
        print(f"Chromium Browser Error: {e}")
        status = 'ERROR'

    print("\n----------------------------------------")
    print(f"Final Resolved URL: {final_url}")
    print(f"Execution Status: {status}")
    print("----------------------------------------")
    if status == 'Success':
        print(f"Main BSR     : {main_bsr}")
        print(f"Main Category: {main_cat}")
        print(f"Sub BSR      : {sub_bsr if sub_bsr else 'N/A'}")
        print(f"Sub Category : {sub_cat if sub_cat else 'N/A'}")
    else:
        print(f"Result       : {status} (No history modified)")
    print("========================================\n")

if __name__ == "__main__":
    target_url = sys.argv[1] if len(sys.argv) > 1 else "https://amzn.in/d/0hD2ATM3"
    test_single_url(target_url)
