# Website Crawler

This Python script crawls the internal pages of a website and creates an Excel report containing page information and internal content links.

The report includes:

- URL
- Page title
- Meta description
- Canonical URL
- Meta robots value
- First H1
- HTTP status code
- Internal link source, destination, anchor text, and status code


## Version 8: reliable stopping and recovery

Run `python crawl-v8.py` for the same URL and skip-pattern prompts as v7.
Install the dependencies above **plus Playwright** (`python -m pip install playwright`),
and run `python -m playwright install chromium` for sites needing the browser mode.
The crawl rules, random delays, retries, cookie detection, output columns and
optional internal-link filtering are inherited from v7. Internal-link collection
remains disabled by default (`COLLECT_INTERNAL_LINKS = False`).

For agent execution without prompts:

```bash
python -u crawl-v8.py --url 'https://example.com' --skip 'login,admin' --output '/absolute/path/report.xlsx'
```

The process prints its PID, Excel path, and checkpoint path at startup.
Stop with Ctrl+C or `kill -TERM <PID>` (target the Python process).
Signals request a graceful stop; they do not interrupt workbook writing.
An in-flight request may need to finish or time out before export begins.
Do not force-kill the process while waiting. The agent should wait for
`Output saved to ...`, check the process exit code and open the workbook.
A save/export error exits with a nonzero code rather than claiming success.
Successful requested stops exit with zero and explicitly say they were stopped.
If no rows were collected, no Excel file is produced and this is stated explicitly.

Each completed page is committed to `<output>.checkpoint.sqlite3` in a SQLite
transaction. The checkpoint remains after export. An existing checkpoint with the
same output name is refused so separate runs cannot accidentally mix their data.
Use a new output name for a new crawl (default filenames are timestamped).

After a forced kill or failed export, export the committed rows without recrawling:

```bash
python crawl-v8.py --recover '/absolute/path/report.xlsx.checkpoint.sqlite3'
# Optional alternative destination:
python crawl-v8.py --recover '/absolute/path/report.xlsx.checkpoint.sqlite3' --output '/absolute/path/recovered.xlsx'
```

Recovery exports results; it does not resume the crawl queue. SIGKILL and power
loss cannot trigger export; only previously committed pages are recoverable.
Excel is written to a temporary file, reopened to verify sheet row counts, then
atomically replaces the destination. A failed export preserves an earlier report.

Offline regression tests (mocked network/browser responses, real child processes
and signals; no website is crawled):

```bash
python -m unittest discover -s tests -p 'test_crawl_v8.py' -v
```

## Requirements

- Python 3.10 or newer
- Internet access

## Setup on a New System

Open a terminal in this folder and create a virtual environment:

```bash
python -m venv .venv
```

Activate it on Windows:

```powershell
.venv\Scripts\activate
```

Activate it on macOS or Linux:

```bash
source .venv/bin/activate
```

Install all required packages with one command:

```bash
python -m pip install pandas requests beautifulsoup4 tqdm openpyxl lxml
```

## Run

```bash
python crawl-v4.py
```

Enter the full website URL, including `https://`:

```text
https://example.com
```

The script will then ask for comma-separated regular expression patterns to skip. Press Enter to crawl without skip patterns.

Example:

```text
login,admin,/cart/
```

## Output

The Excel report is saved next to the script with a timestamped name similar to:

```text
site_crawl_2026-01-01_12-30-00.xlsx
```

It contains two sheets:

- `crawl data`
- `internal links`

Press `Ctrl+C` to stop the crawl early. The script will save the data collected up to that point.

Only crawl websites you are authorized to access. Large websites can take a long time to finish.
