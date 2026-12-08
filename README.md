# Amazon India BSR Tracker

A local Python tool that reads products from an Excel spreadsheet, checks their Amazon India Best Sellers Ranks (BSR), and saves timestamped results to another spreadsheet.

It uses Playwright and Chromium, with no API key, hosted backend, or model calls required during tracking.

## Features

- Checks products marked as active in `Products.xlsx`.
- Loads product URLs, including short links that redirect to Amazon pages.
- Extracts rank/category pairs and records the first two distinct categories as main and subcategory results.
- Saves results and failure statuses to `BSR_History.xlsx`.
- Writes execution summaries and browser errors to daily log files.

BSR is a product ranking signal. This tool does not measure sales, revenue, or the causal impact of a marketing campaign.

## System design and data flow

```mermaid
flowchart TD
    A[Products.xlsx] --> B[pandas reads the first worksheet]
    B --> C[Filter active product rows]
    C --> D[Launch one headless Chromium browser]
    D --> E[Create a browser context for each product]
    E --> F[Open Amazon URL and capture HTML]
    F --> G[BeautifulSoup and regex extract ranks]
    F --> H[Detect blocked pages or request errors]
    G --> I[Collect product details, ranks, timestamp and status]
    H --> I
    I --> J{More products?}
    J -->|Yes: wait 2 to 4 seconds| E
    J -->|No| K[Read existing history if present]
    K --> L[Combine existing and new rows]
    L --> M[Write BSR_History.xlsx]
    I -.-> N[Terminal output]
    M -.-> O[Daily log file]
    H -.-> O
```

The flow is: **product spreadsheet → browser → HTML parser → result records → history spreadsheet**. Processing and storage happen locally; network access is used to load Amazon pages.

| Component | Responsibility |
| --- | --- |
| `main.py` | Coordinates input loading, filtering, browser requests, extraction, history saving, and logging. |
| Playwright + Chromium | Loads each URL in a fresh browser context within a shared browser instance. |
| BeautifulSoup + regex | Searches product-detail sections for rank/category pairs, normalizes text, and removes repeated categories. |
| pandas + openpyxl | Reads input and history workbooks and writes the combined history. |
| `test_amazon.py` | Runs a separate single-product diagnostic without updating history. |

### Batch processing

1. Read the first worksheet of `Products.xlsx`. If a `Status` column exists, keep rows whose status is `Active`, ignoring case and surrounding whitespace. If the column is absent, process every row.
2. Capture one local date and time for the batch. All records in that run share this timestamp.
3. Process products sequentially. Open each URL with a 30-second navigation timeout, wait two seconds after DOM loading, and capture the HTML.
4. Check for missing pages and blocking indicators, then search product-detail sections for rank/category pairs. Fall back to full page text when no targeted text is available.
5. Store each result in memory and print it. Wait a random two to four seconds before the next product.
6. After the batch finishes, read existing history, combine it with the new records, and write the workbook. Create the history file if it does not exist.

## Project structure

```text
BSR/
├── main.py              # Batch tracker
├── test_amazon.py       # Live single-product diagnostic
├── requirements.txt     # Python dependencies
├── Products.example.csv # Blank input template
├── Products.xlsx        # Local input workbook; not committed
├── BSR_History.xlsx     # Historical results; created if absent
├── run_tracker.bat      # Windows launcher; see scheduling notes
├── README.md
└── logs/                # Created automatically by the batch tracker
```

## Prerequisites

- Git to clone the repository.
- Python 3.10 or newer. The local environment for this project was set up with Python 3.12.
- Internet access for dependency installation and Amazon page requests.
- Excel, LibreOffice Calc, or another spreadsheet editor to manage input and inspect results.

## Clone and install

Clone the repository. The final `BSR` argument sets the local directory name.

```bash
git clone https://github.com/Maheshdindur/Amazon-BSR-tracker.git BSR
cd BSR
```

### Linux or macOS

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python -m playwright install chromium
```

On supported Linux distributions, if Chromium reports missing system libraries, install them with:

```bash
python -m playwright install-deps chromium
```

This system dependency step may require administrator privileges. If creating the virtual environment fails because `venv` is unavailable, install your distribution's Python venv package first.

### Windows PowerShell

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m playwright install chromium
```

If PowerShell blocks activation, use the environment's Python directly:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m playwright install chromium
```

For Command Prompt, activate with `.venv\Scripts\activate.bat` instead.

### Verify installation

With the virtual environment activated:

```bash
python -m pip check
python -c "import pandas, openpyxl, requests, bs4; from playwright.sync_api import sync_playwright; print('Python dependencies ready')"
```

These commands check Python dependencies. The single-product diagnostic below also exercises the browser and network connection.

## Configure the product list

Open `Products.example.csv` in Excel or LibreOffice Calc, add your products, and save it as `Products.xlsx` in the project directory. Choose the Excel workbook (`.xlsx`) format; do not just rename the CSV file. Local product lists, history, and logs are excluded from Git.

Alternatively, create a blank workbook with the correct columns after installing dependencies:

```bash
python -c "from pathlib import Path; import pandas as pd; p = Path('Products.xlsx'); pd.read_csv('Products.example.csv').to_excel(p, index=False) if not p.exists() else print('Products.xlsx already exists; left unchanged')"
```

Use the first worksheet and these exact column names:

| Column | Value |
| --- | --- |
| `ASIN` | Amazon product identifier, stored as text. |
| `Product Name` | A readable name used in output and history. |
| `Brand` | Brand name used in history. |
| `Amazon URL` | A valid Amazon India product URL or a short link that redirects to one. |
| `Status` | `Active` to include the row; `Inactive` to skip it. |

The URL determines which page is fetched. The ASIN, product name, and brand are copied from the input; they are not independently verified against the page.

Keep one row per product unless repeated checks are intentional: the tracker does not deduplicate input rows. Close the workbook before running, especially on Windows where a spreadsheet editor may lock it.

## Run after cloning

Run commands from the project directory. Workbook and log paths are relative to the current working directory.

### 1. Activate the virtual environment

In each new terminal session:

```bash
# Linux or macOS
cd /path/to/BSR
source .venv/bin/activate
```

```powershell
# Windows PowerShell
cd C:\path\to\BSR
.\.venv\Scripts\Activate.ps1
```

### 2. Check one product

Replace the example URL with a product from your spreadsheet:

```bash
python test_amazon.py "https://www.amazon.in/dp/YOUR_ASIN"
```

The diagnostic prints the resolved URL, status, and extracted ranks. It does **not** write to `BSR_History.xlsx`. Despite its filename, this is a live diagnostic script, not an automated unit-test suite.

### 3. Run the batch tracker

```bash
python main.py
```

The tracker prints progress for each active row, followed by successful and failed check counts. After the run, inspect:

- `BSR_History.xlsx` for the new records.
- `logs/bsr_tracker_YYYY-MM-DD.log` for execution summaries and browser errors.

If activation is unavailable, run `.venv/bin/python main.py` on Linux/macOS or `.\.venv\Scripts\python.exe main.py` on Windows.

To leave the activated environment, run `deactivate`.

## Output format

The history workbook contains:

```text
Date, Time, ASIN, Product Name, Brand, Amazon URL,
Main BSR, Main Category, Sub BSR, Sub Category, Status
```

Dates use `DD-MM-YY` and times use `hh:mm AM/PM`, based on the machine's local clock. Unavailable rank/category fields are written as `N/A`.

| Status | Meaning |
| --- | --- |
| `Success` | At least one rank/category pair was extracted. A subcategory is optional. |
| `BLOCKED` | The parser detected a blocking indicator, or the captured HTML was under 10,000 characters. This is a heuristic. |
| `BSR NOT FOUND` | The parser found no usable rank/category pairs. |
| `ERROR` | A browser request failed, HTML was empty, or the parser detected a missing page. |

## Optional scheduling

The script runs once and exits. Repeated runs require an external scheduler and a machine that is awake and online.

### Windows Task Scheduler

Create a task with your chosen triggers and the following action, replacing the paths with your clone location:

- **Program/script:** `C:\path\to\BSR\.venv\Scripts\python.exe`
- **Add arguments:** `main.py`
- **Start in:** `C:\path\to\BSR`

Configure the task not to start another instance while one is running. The included `run_tracker.bat` uses a hard-coded Python path from the original machine; edit it to use your `.venv\Scripts\python.exe` before using that launcher.

### Linux cron

For example, this cron entry runs at 10:00, 14:00, and 18:00 in the scheduler's timezone:

```cron
0 10,14,18 * * * cd /absolute/path/to/BSR && /absolute/path/to/BSR/.venv/bin/python main.py >> /absolute/path/to/BSR/scheduler.log 2>&1
```

Choose an interval longer than a full batch run. The tracker has no locking to prevent overlapping runs.

## Limitations and troubleshooting

- **Amazon blocks requests or changes its page layout:** scraping can fail. Inspect statuses and logs, and compare extracted ranks with the product page when validating results. There is no guaranteed block-free operation or automatic retry logic.
- **Browser executable missing:** run `python -m playwright install chromium` using the same virtual environment as the tracker. On Linux, missing shared libraries may also require the system dependency command above.
- **Package downloads fail:** verify internet access and DNS, then rerun `python -m pip install -r requirements.txt`. Chromium is a separate download.
- **`Products.xlsx` not found:** run from the directory containing the workbook and `main.py`.
- **Permission errors:** close spreadsheets in other applications and check that the project directory is writable.
- **History storage:** the tracker reads the entire history and rewrites the combined workbook after each batch. It does not append directly to the existing file or save each check immediately. An interrupted batch may lose its unsaved results.
- **Unreadable history:** if reading existing history raises an exception other than `PermissionError`, the current code logs the error and writes only the new batch. Keep backups of important history; the write is not atomic and concurrent runs can lose records.
- **Rank interpretation:** “main” and “sub” refer to the first two distinct category matches in page order. The parser does not validate Amazon's category hierarchy.
- **Dependencies:** `requirements.txt` is unpinned, so versions can differ between installations.
