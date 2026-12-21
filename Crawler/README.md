# Website Crawler v10

[Crawler v10](crawl-v10.py) exports page metadata to Excel. You can restrict the crawl by URL, add a second sheet for internal content links and recover completed pages after an interruption.

## Install once

Open a terminal in the `Crawler` folder. Use Python 3.10 or newer and an internet connection. To isolate the packages, create and activate a virtual environment.

**Windows PowerShell**

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

**macOS or Linux**

```bash
python3 -m venv .venv
source .venv/bin/activate
```

**Install before the first run** on any platform. Run both lines in the same environment.

```sh
python -m pip install -r requirements-v10.txt
python -m playwright install chromium
```

The first command installs the [Python packages](requirements-v10.txt). The second downloads the Chromium browser used when the initial HTTP probe detects a cookie challenge or fails. Browser mode opens a visible window. Normal mode uses Requests.

## Start a crawl

In a new terminal, reactivate the environment first. Run the following command from `Crawler`.

```sh
python crawl-v10.py
```

For example, to audit a magazine section and collect its internal content links, enter these four answers in order.

| Prompt | Example input |
| --- | --- |
| Website URL | `https://example.com/mag/` |
| Include ANY | `/mag/` |
| Exclude ANY | `/mag/tag/, /mag/author/, ?s=, &s=` |
| Collect internal content links | `y` |

Replace the example domain with a site you have permission to crawl. To crawl the entire site, start at its homepage and press Enter at both filter prompts. Enter at the final prompt keeps the report to one sheet.

## URL filters

- The start URL must pass both filters. With `/mag/` as Include, start at `/mag/` with the trailing slash. A homepage outside the filter cannot serve as a starting point.
- Include accepts a match on **any** listed value. Exclude wins if both lists match. Blank lists impose no restriction.
- Separate values with `,`, `،`, `;` or `؛`. Spaces around values are optional.
- Matching uses case-sensitive text anywhere in the normalized URL, including its query string. Fragments such as `#section` are removed first. Prefix a value with `re:` for a regular expression.
- The crawler follows links it discovers on the starting host. It cannot reach a page through a route that requires visiting an excluded page.

| Goal | Include | Exclude |
| --- | --- | --- |
| Allow either section | `/mag/, /blog/` | Leave blank |
| Skip every URL with a query string | Leave blank | `?` |
| Skip search URLs such as `/news?s=sds` and `/news?page=2&s=sds` | Leave blank | `?s=, &s=` |
| Keep only numeric article paths | `re:/mag/[0-9]+/?$` | Leave blank |

## Run without prompts

Supplying `--url` disables the prompts. Internal links default to off. Quote filters so the shell passes special characters such as `&` unchanged.

```sh
python crawl-v10.py --url "https://example.com/mag/" --include "/mag/, /blog/" --exclude "/tag/, ?s=, &s=" --internal-links
```

To choose a workbook name and skip link collection, run the following from `Crawler`.

```sh
python crawl-v10.py --url "https://example.com/" --exclude "?" --no-internal-links --output "outputs/audit.xlsx"
```

You can repeat `--include` and `--exclude`. The legacy `--skip` accepts comma-separated regex patterns. Run `python crawl-v10.py --help` for all options.

## Read the report

By default, v10 creates `outputs/` beside the script on Windows, macOS and Linux. It prints the exact filenames at startup. The repository ignores this folder. Relative paths supplied with `--output` use the terminal's current directory.

```text
Crawler/
  crawl-v10.py
  requirements-v10.txt
  outputs/
    example.com_2026-12-21_10-16-50.xlsx
    example.com_2026-12-21_10-16-50.xlsx.checkpoint.sqlite3
```

**crawl data** contains URL, title, meta description, canonical URL, meta robots, first H1 and status code. A redirect from 301 to 200 is reported as 301.

**internal links** appears only with `y` or `--internal-links`. It contains source, destination, anchor text and destination status code.

- The crawler can discover URLs through menus, headers and footers even when the report excludes those links. The same URL filters apply to report destinations. For example, including only `/mag/` also hides links from magazine articles to `/buy-gold/`.
- The report looks for main content, then known content containers, then articles. If none are found, it starts at the first H1 or uses the body if there is no H1. It filters navigation, sidebars, dialogs and similar elements.
- Image links can use alt text. Identical source, destination and anchor combinations appear once. Different anchors to the same destination remain separate.
- A destination and anchor repeated on at least 60% of parsed pages and at least three distinct pages is treated as a template link. Frequently repeated editorial links can also meet this threshold.
- A normal finish can take extra time to check missing destination statuses. Stopping early can leave some marked `Not checked`.

## Stop and recover

Press **Ctrl+C once** and wait for `Output saved to`. An active request may need to finish or time out. With no collected rows, there is no workbook. Each completed page is committed to SQLite. Keep the checkpoint until you have verified the report.

After a forced stop or failed export, replace the example filename with your actual checkpoint name.

```sh
python crawl-v10.py --recover "outputs/example.com_2026-12-21_10-16-50.xlsx.checkpoint.sqlite3" --output "outputs/recovered.xlsx"
```

Recovery exports committed rows without visiting the site or resuming the queue. It preserves the original sheet selection. Without `--output`, recovery uses the original workbook name in the current script's `outputs/` folder, even after moving the checkpoint between computers. This can replace an existing workbook. Choose a fresh name to keep both copies.

For a new crawl, use a new output name if a matching checkpoint already exists. The crawler refuses to mix two runs in one checkpoint.
