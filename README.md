# HIZ Property Year-Built Enrichment

This batch tool fills missing construction years in a Home Ignition Zone (HIZ) property workbook. It keeps the existing rows and construction years, writes a separate enriched workbook, and leaves unresolved records blank for review. I built it during my NASA Ames FireSage internship to prepare a property attribute for downstream wildfire research. [FireSage program](https://www.nasa.gov/ames/earth-science/firesage-program/)

## From workbook to review queue

1. **Select rows.** Read the workbook with pandas and openpyxl. The script expects the address column to be named `Unnamed: 1` and skips the first data row, which is reserved for instructions in the source workbook. It adds `YearBuilt` if needed. Only rows with a nonempty address and a missing year enter the queue.
2. **Schedule batches.** A `ThreadPoolExecutor` distributes the queue across up to six concurrent batch workers. Each batch has its own headless Firefox session through Selenium. The code closes browsers when their batches finish and isolates failed batches through the executor's result handling.
3. **Look up and parse.** Workers first check a JSON cache keyed by the original address text. On a miss, a worker searches public property listings and extracts the first four-digit year that matches an ordered regular-expression pattern. It accepts years from 1800 through 2025. It stops at the first plausible match, even if another source might disagree.
4. **Persist progress.** Workers record a year, worker identifier, and timestamp for each lookup and use locks for shared cache, workbook, and counter updates. The script writes an Excel checkpoint at startup and when a batch finishes. Workers also check a 20-second save interval every eight handled rows on the search path. The JSON cache is persisted at the end of the run. A positive cache record can fill a row on a later run, while an unresolved record can be tried again.
5. **Review and hand off.** The workbook is the review artifact. A reviewer can check whether the returned year belongs to the intended property and resolve conflicts against an authoritative assessor or permit record. The public implementation does not persist the source URL or independently confirm agreement across sources. It enriches an attribute for later analysis and does not calculate wildfire risk.

## Metrics and verification

| Measure | What the script records |
| --- | --- |
| Eligible addresses | Nonempty addresses with missing construction years, after skipping the first data row |
| Filled rows | Existing plus newly filled values in the full workbook |
| Newly found and success rate | Returned results with a year, including cache hits, divided by all eligible rows for the rate |
| Cache hits and new lookups | Separate in-memory counters for cached results, processed lookup rows, and lookup results with a year |
| Progress and throughput | Per-batch returned rows per elapsed minute, plus a final rate using eligible rows and elapsed minutes |

I checked the workbook round trip with six synthetic rows and stubbed browser lookups. Three rows were eligible. One returned a valid new year, one was filled from cache, and one remained blank after an out-of-range result. The run preserved the pre-existing year and skipped the instruction and missing-address rows. A separate no-work run verified the command-line input path and export without opening a browser.

Those checks exercise the parser, cache, batch handoff, and workbook output. They provide no estimate of live lookup accuracy or speed. A live evaluation would compare a labeled sample against assessor records and report exact-year agreement, fill rate, unresolved rate, and throughput by source or locality.

## Run locally

Use Python 3, pandas, openpyxl, Selenium, Firefox, and a compatible GeckoDriver. Selenium can use an installed GeckoDriver or manage it in a supported environment. Run the script in a working directory where it can write the workbook, logs, and cache.

```bash
python -m pip install pandas openpyxl selenium
python /path/to/repo/Builtyear_fetcher.py /path/to/property-workbook.xlsx
```

Without an input argument, the script looks for `HIZ UID master document.xlsx` in the working directory. Use an Excel workbook with at least two columns, including `Unnamed: 1`. Reserve the first data row for instructions. A fully populated workbook is exported and the script exits without starting workers.

| Artifact | Purpose |
| --- | --- |
| [Builtyear_fetcher.py](Builtyear_fetcher.py) | CLI, batch execution, extraction rules, and persistence |
| `HIZ_year_built_PARALLEL_<timestamp>.xlsx` | Enriched copy of the input workbook |
| `hiz_builtyear_cache.json` | Local lookup cache for subsequent runs |
| `hiz_builtyear_parallel.log` | Input and output paths, batch progress, and errors |

The workbook, cache, and logs stay local and are excluded by the repository's ignore rules. Live searches send address values to external services, so use workbooks and sources you are authorized to process.
