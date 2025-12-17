# HIZ Built Year Fetcher

start date: 2024-12-16
status: active

## Overview
This script is a high-performance parallel web scraper designed to enrich a dataset of property addresses with their "Year Built" information. It reads an input Excel file, processes addresses concurrently using headless browsers, and employs multiple search strategies to find accurate construction years from various real estate data sources.

## Features
- **Parallel Processing**: Utilizes `ThreadPoolExecutor` to run multiple browser instances (workers) simultaneously for maximum throughput.
- **Headless Browsing**: Uses Selenium with Firefox in headless mode to reduce resource consumption and increase speed.
- **Robust Anti-Detection**: Implements user-agent rotation and random delays to mimic human behavior and avoid blocking by search engines.
- **Multi-Source Strategy**: Each worker employs different search engine queries (Google, Bing, Yahoo, DuckDuckGo) targeting specific real estate platforms (Zillow, Realtor.com, Redfin, Trulia).
- **Intelligent Extraction**: Uses a comprehensive set of Regular Expressions (Regex) to parse page content and identify year-built patterns with high accuracy.
- **Caching**: Local JSON caching mechanism (`hiz_builtyear_cache.json`) to prevent redundant searches and allow resuming from where it left off.
- **Real-Time Data Salvation**: Automatically saves progress to an Excel file at regular intervals to prevent data loss.

## Prerequisites
- **Python 3.x**
- **Firefox Browser** installed on the system.
- **GeckoDriver** (compatible with your Firefox version).
- **Python Dependencies**:
  ```bash
  pip install pandas selenium openpyxl
  ```

## Usage
1.  **Configure Input**: Update the `INFILE` variable in the script to point to your input Excel file path.
    ```python
    INFILE = "/path/to/your/input_file.xlsx"
    ```
2.  **Run the Script**:
    ```bash
    python3 Builtyear_fetcher.py
    ```
3.  **Output**: The script will generate a new Excel file (e.g., `HIZ_year_built_PARALLEL_20241216_....xlsx`) with a populated `YearBuilt` column.

## How It Works

### 1. Initialization
The `HIZBuildYearFetcher` class initializes with a thread-safe cache and statistics tracker. It loads the input Excel file and identifies rows missing the "Year Built" data.

### 2. Parallel Orchestration
The script calculates an optimal batch size based on the number of available workers (default: 6) and the total number of addresses. It then submits these batches to a `ThreadPoolExecutor`.

### 3. Worker Execution (`worker_process_addresses`)
Each worker thread:
- **Spawns a Browser**: detailed configuration of a headless Firefox instance with unique user-agent.
- **Checks Cache**: Before searching, it checks the local cache to see if the address was already processed.
- **Performs Search**: If not cached, it calls `parallel_search`.

### 4. Search Logic (`parallel_search`)
The core search logic involves:
- **Address Parsing**: Cleaning and stripping the address string.
- **Strategy Selection**: Based on the `worker_id`, a specific set of search URLs is chosen to diversify traffic sources (e.g., Worker 1 focuses on Zillow via Yahoo, Worker 2 on Redfin via Bing).
- **Extraction**: The script navigates to the search result, scrolls to trigger lazy loading, and grabs the page source.
- **Regex Parsing**: The `extract_year_from_text` function scans the HTML for patterns like "Built in 1990", "Year Built: 2005", etc., ensuring the year is within a valid range (1800-2025).

### 5. Data Persistence
- **Cache**: Results are immediately written to the JSON cache.
- **Excel**: The Pandas DataFrame is updated, and the file is saved to disk every `SAVE_INTERVAL` (20 seconds) to ensure progress is never lost.

## file Structure
- `Builtyear_fetcher.py`: Main script.
- `hiz_builtyear_cache.json`: Local cache of found data.
- `hiz_builtyear_parallel.log`: Execution logs.
