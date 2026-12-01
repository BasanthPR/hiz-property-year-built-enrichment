#!/usr/bin/env python3

import argparse
import pandas as pd
import time
import random
import logging
import re
import json
import os
from datetime import datetime
from urllib.parse import quote_plus
from selenium import webdriver
from selenium.webdriver.firefox.options import Options as FirefoxOptions
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading
from queue import Queue

# Configuration
INFILE = "HIZ UID master document.xlsx"
OUTFILE = f"HIZ_year_built_PARALLEL_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
CACHE_FILE = "hiz_builtyear_cache.json"
NUM_WORKERS = 6  # Using 6 parallel browser instances
SAVE_INTERVAL = 20  # Save progress every 20 seconds

class HIZBuildYearFetcher:
    def __init__(self):
        self.cache = self.load_cache()
        self.cache_lock = threading.Lock()
        self.stats = {
            'processed': 0, 'found': 0, 'cache_hits': 0,
            'browser_resets': 0, 'total_searches': 0
        }
        self.stats_lock = threading.Lock()
        self.results_queue = Queue()
        self.df = None
        self.df_lock = threading.Lock()
        self.last_save_time = time.time()

    def setup_logging(self):
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s | %(levelname)s | %(message)s',
            handlers=[
                logging.FileHandler('hiz_builtyear_parallel.log'),
                logging.StreamHandler()
            ]
        )

    def load_cache(self):
        if os.path.exists(CACHE_FILE):
            with open(CACHE_FILE, 'r') as f:
                return json.load(f)
        return {}

    def save_cache(self):
        with self.cache_lock:
            with open(CACHE_FILE, 'w') as f:
                json.dump(self.cache, f, indent=2)

    def save_progress(self, force=False):
        """Save the Excel file periodically or when forced."""
        current_time = time.time()
        if force or (current_time - self.last_save_time) > SAVE_INTERVAL:
            with self.df_lock:
                if self.df is not None:
                    self.df.to_excel(OUTFILE, index=False)
                    filled_count = self.df["YearBuilt"].notna().sum()
                    logging.info(f"Saved: {OUTFILE} - {filled_count} total built years")
                    self.last_save_time = current_time

    def extract_year_from_text(self, text):
        """Extract year using regex patterns."""
        if not text:
            return None
            
        patterns = [
            # Primary patterns
            r'Built in\s+(\d{4})', r'built\s+in\s+(\d{4})', r'year\s+built:?\s*(\d{4})',
            r'built:?\s*(\d{4})', r'(\d{4})\s+built', r'Built:\s*(\d{4})',
            r'Year Built:\s*(\d{4})', r'"yearBuilt"[:\s]*"?(\d{4})"?',
            r'yearBuilt[:\s]*(\d{4})', r'built\s+(\d{4})', r'(\d{4})\s+year',
            
            # Real estate specific patterns
            r'Construction\s+year:?\s*(\d{4})', r'construction:?\s*(\d{4})',
            r'Date\s+built:?\s*(\d{4})', r'year\s+constructed:?\s*(\d{4})',
            r'Property\s+built:?\s*(\d{4})', r'Home\s+built:?\s*(\d{4})',
            r'House\s+built:?\s*(\d{4})', r'Building\s+year:?\s*(\d{4})',
            
            # JSON patterns for property sites
            r'"date_built"[:\s]*"?(\d{4})"?', r'"construction_year"[:\s]*"?(\d{4})"?',
            r'"year_built"[:\s]*"?(\d{4})"?', r'"built_year"[:\s]*"?(\d{4})"?',
            
            # MLS patterns
            r'MLS.*built.*(\d{4})', r'Yr\s+Blt:?\s*(\d{4})',
            r'Year\s+Blt:?\s*(\d{4})', r'Blt:?\s*(\d{4})',
        ]
        
        for pattern in patterns:
            matches = re.findall(pattern, text, re.IGNORECASE)
            for match in matches:
                try:
                    year = int(match)
                    if 1800 <= year <= 2025:
                        return year
                except ValueError:
                    continue
        return None

    def create_worker_browser(self, worker_id):
        """Create a configured Firefox browser for a worker."""
        try:
            options = FirefoxOptions()
            options.add_argument('--disable-blink-features=AutomationControlled')
            options.add_argument('--headless')
            options.add_argument('--disable-gpu')
            options.add_argument('--no-sandbox')
            options.add_argument('--disable-dev-shm-usage')
            options.set_preference("dom.webdriver.enabled", False)
            options.set_preference("useAutomationExtension", False)
            
            # Rotating user agents
            user_agents = [
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36",
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36",
                "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36",
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_14_6) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/14.1.1 Safari/605.1.15",
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:89.0) Gecko/20100101 Firefox/89.0",
                "Mozilla/5.0 (X11; Ubuntu; Linux x86_64; rv:89.0) Gecko/20100101 Firefox/89.0"
            ]
            options.set_preference("general.useragent.override", user_agents[worker_id % len(user_agents)])
            
            driver = webdriver.Firefox(options=options)
            driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
            driver.set_page_load_timeout(12)
            
            logging.info(f"Worker {worker_id} browser ready")
            return driver
            
        except Exception as e:
            logging.error(f"Worker {worker_id} browser failed: {e}")
            return None

    def parallel_search(self, driver, address, worker_id):
        """Search for year built using multiple strategies per worker."""
        try:
            # Clean and parse address
            cleaned_address = ' '.join(address.split())
            cleaned_address = cleaned_address.replace(', USA', '').strip()
            
            # Parse address components
            addr_parts = cleaned_address.split(',')
            street_addr = addr_parts[0].strip() if addr_parts else cleaned_address
            city_state = ', '.join(addr_parts[1:]).strip() if len(addr_parts) > 1 else ''
            
            # Search strategies per worker
            search_strategies = [
                [  # Worker 0: Zillow focused
                    f"https://search.yahoo.com/search?p={quote_plus(f'site:zillow.com {street_addr} {city_state} year built')}",
                    f"https://www.bing.com/search?q={quote_plus(f'zillow.com {street_addr} {city_state}')}",
                    f"https://duckduckgo.com/?q={quote_plus(f'{street_addr} {city_state} built year')}"
                ],
                [  # Worker 1: Realtor.com focused
                    f"https://www.bing.com/search?q={quote_plus(f'site:realtor.com {street_addr} {city_state} year built')}",
                    f"https://search.yahoo.com/search?p={quote_plus(f'realtor.com {street_addr} {city_state}')}",
                    f"https://duckduckgo.com/?q={quote_plus(f'{street_addr} {city_state} construction year')}"
                ],
                [  # Worker 2: Redfin focused
                    f"https://duckduckgo.com/?q={quote_plus(f'site:redfin.com {street_addr} {city_state} built')}",
                    f"https://search.yahoo.com/search?p={quote_plus(f'redfin.com {street_addr} {city_state}')}",
                    f"https://www.bing.com/search?q={quote_plus(f'{street_addr} {city_state} year constructed')}"
                ],
                [  # Worker 3: Trulia focused
                    f"https://search.yahoo.com/search?p={quote_plus(f'site:trulia.com {street_addr} {city_state} year built')}",
                    f"https://www.bing.com/search?q={quote_plus(f'trulia.com {street_addr} {city_state}')}",
                    f"https://duckduckgo.com/?q={quote_plus(f'{street_addr} {city_state} property built')}"
                ],
                [  # Worker 4: Mixed real estate sites
                    f"https://www.bing.com/search?q={quote_plus(f'{street_addr} {city_state} year built property')}",
                    f"https://search.yahoo.com/search?p={quote_plus(f'{street_addr} {city_state} construction date')}",
                    f"https://duckduckgo.com/?q={quote_plus(f'site:homes.com {street_addr} {city_state}')}"
                ],
                [  # Worker 5: General property search
                    f"https://duckduckgo.com/?q={quote_plus(f'{street_addr} {city_state} built year property info')}",
                    f"https://www.bing.com/search?q={quote_plus(f'{street_addr} {city_state} house built when')}",
                    f"https://search.yahoo.com/search?p={quote_plus(f'{street_addr} {city_state} building year')}"
                ]
            ]
            
            search_urls = search_strategies[worker_id % len(search_strategies)]
            
            for search_url in search_urls:
                try:
                    time.sleep(random.uniform(0.05, 0.2))
                    driver.get(search_url)
                    time.sleep(random.uniform(0.3, 0.8))
                    
                    # Scroll to load dynamic content
                    driver.execute_script(f"window.scrollBy(0, {random.randint(200, 500)});")
                    time.sleep(random.uniform(0.1, 0.3))
                    
                    page_source = driver.page_source
                    
                    if len(page_source) < 1500:
                        continue
                    
                    year = self.extract_year_from_text(page_source)
                    
                    if year:
                        logging.info(f"Worker {worker_id}: Found {year} for {street_addr[:30]}...")
                        return year
                        
                except Exception:
                    continue
            
            return None
            
        except Exception:
            return None

    def worker_process_addresses(self, worker_id, address_batch):
        """Process a batch of addresses with a specific worker."""
        driver = self.create_worker_browser(worker_id)
        if not driver:
            return []
        
        results = []
        addresses_processed = 0
        
        try:
            for idx, address in address_batch:
                # Check cache first
                with self.cache_lock:
                    if address in self.cache and self.cache[address].get('year_built'):
                        year = self.cache[address]['year_built']
                        results.append((idx, address, year, 'cache'))
                        with self.stats_lock:
                            self.stats['cache_hits'] += 1
                        
                        # Update dataframe immediately
                        with self.df_lock:
                            if self.df is not None:
                                self.df.at[idx, "YearBuilt"] = year
                        
                        addresses_processed += 1
                        continue
                
                # Search for year
                year = self.parallel_search(driver, address, worker_id)
                
                # Update cache
                with self.cache_lock:
                    self.cache[address] = {
                        'year_built': year,
                        'source': f"worker_{worker_id}" if year else "none",
                        'timestamp': datetime.now().isoformat()
                    }
                
                # Update dataframe immediately
                with self.df_lock:
                    if self.df is not None and year:
                        self.df.at[idx, "YearBuilt"] = year
                
                results.append((idx, address, year, f'worker_{worker_id}'))
                
                with self.stats_lock:
                    self.stats['processed'] += 1
                    if year:
                        self.stats['found'] += 1
                
                addresses_processed += 1
                
                # Frequent save
                if addresses_processed % 8 == 0:
                    self.save_progress()
                
                time.sleep(random.uniform(0.03, 0.1))
                
        finally:
            driver.quit()
            logging.info(f"Worker {worker_id} completed batch ({len(address_batch)} addresses)")
        
        return results

    def run(self, infile=INFILE):
        """Execute the parallel scraping process."""
        self.setup_logging()
        
        logging.info("-" * 60)
        logging.info("HIZ Built Year Fetcher Started")
        logging.info(f"Parallel Workers: {NUM_WORKERS}")
        logging.info(f"Input: {infile}")
        logging.info(f"Output: {OUTFILE}")
        logging.info("-" * 60)
        
        # Load HIZ UID master document
        try:
            self.df = pd.read_excel(infile)
            logging.info(f"Loaded master document: {self.df.shape}")
            
            # Add YearBuilt column if it doesn't exist
            if "YearBuilt" not in self.df.columns:
                self.df.insert(2, "YearBuilt", None)
                logging.info("Added YearBuilt column")
            
        except Exception as e:
            logging.error(f"Failed to load input file: {e}")
            return
        
        address_column = "Unnamed: 1"
        if address_column not in self.df.columns:
            logging.error(f"Missing address column: {address_column}")
            return

        # Filter valid addresses
        addresses_df = self.df.iloc[1:].copy()
        addresses_df = addresses_df[addresses_df[address_column].notna()]
        addresses_df = addresses_df[addresses_df["YearBuilt"].isna()]
        
        address_list = [(idx, row[address_column]) for idx, row in addresses_df.iterrows()]
        
        batch_size = max(8, len(address_list) // (NUM_WORKERS * 3))
        address_batches = [address_list[i:i + batch_size] for i in range(0, len(address_list), batch_size)]

        logging.info(f"Total rows: {len(self.df)}")
        logging.info(f"Addresses to process: {len(address_list)}")
        logging.info(f"Batch configuration: {len(address_batches)} batches, {batch_size} per batch")
        
        # Initial save
        self.save_progress(force=True)
        if not address_list:
            logging.info(f"No addresses need enrichment. Output file: {OUTFILE}")
            return

        start_time = time.time()
        
        # Process batches
        all_results = []
        completed_batches = 0
        
        with ThreadPoolExecutor(max_workers=NUM_WORKERS) as executor:
            future_to_worker = {
                executor.submit(self.worker_process_addresses, i % NUM_WORKERS, batch): i 
                for i, batch in enumerate(address_batches)
            }
            
            for future in as_completed(future_to_worker):
                try:
                    results = future.result()
                    all_results.extend(results)
                    completed_batches += 1
                    
                    elapsed = time.time() - start_time
                    total_processed = len(all_results)
                    rate = total_processed / elapsed * 60 if elapsed > 0 else 0
                    
                    logging.info(f"Batch {completed_batches}/{len(address_batches)} complete. Progress: {total_processed}/{len(address_list)} ({rate:.1f}/min)")
                    
                    self.save_progress(force=True)
                    
                except Exception as e:
                    logging.error(f"Batch processing error: {e}")
        
        # Final cleanup
        self.save_cache()
        self.save_progress(force=True)
        
        elapsed = (time.time() - start_time) / 60
        final_filled = self.df["YearBuilt"].notna().sum()
        newly_found = sum(1 for _, _, year, _ in all_results if year)
        
        logging.info("-" * 60)
        logging.info("Run Complete")
        logging.info("-" * 60)
        logging.info(f"Newly found: {newly_found}")
        logging.info(f"Total filled: {final_filled}")
        logging.info(f"Success rate: {newly_found/len(address_list)*100:.1f}%")
        logging.info(f"Speed: {len(address_list)/elapsed:.1f} addresses/minute")
        logging.info(f"Output file: {OUTFILE}")
        
        print(f"\nFinal Results:")
        print(f"Addresses processed: {len(address_list)}")
        print(f"Built years found: {newly_found}")
        print(f"Success rate: {newly_found/len(address_list)*100:.1f}%")
        print(f"Total filled: {final_filled}/{len(self.df)}")
        print(f"Speed: {len(address_list)/elapsed:.1f} addresses/minute")
        print(f"File saved: {OUTFILE}")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Fill missing construction years in a HIZ workbook.")
    parser.add_argument("input", nargs="?", default=INFILE, help="Path to the input Excel workbook")
    args = parser.parse_args()
    HIZBuildYearFetcher().run(args.input)

