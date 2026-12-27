# eCommerce TV Dashboard

Python generator and GitHub Actions workflow that builds a fixed 16:9 single-screen eCommerce dashboard from Upright Labs / Lister sold-item data and publishes it to GitHub Pages.

## Repository Structure

- `tv_dashboard_generator_4k.py` — Fetches sold-item and product data from the Upright Labs API, computes KPIs and brand/supplier summaries, and generates HTML, JSON, and 1920x1080 PNG outputs.
- `logo.png` — Logo embedded as a base64 data URI in the generated dashboard header.
- `.github/workflows/publish-tv-dashboard.yml` — Runs hourly (`0 * * * *`) and via manual `workflow_dispatch` to regenerate `docs/` and deploy to GitHub Pages.

## Features

- Queries `https://app.uprightlabs.com/api/reports/order_items` (defaulting to the last 3 days) and enriches top featured items via `/v4/products/{product_id}`.
- Filters out cancelled orders, jewelry categories, and the `bulk all the things` supplier, with optional CLI/env filters for channel, category, supplier, and tags.
- Displays KPIs (Sold Items, Revenue, Avg Price, Top Supplier, Highest Featured), Featured Items, Top Suppliers, Top Apparel Brands, and Top Collectibles Brands on a non-scrolling 16:9 screen with automatic page refresh (`--refresh-seconds`, default `300`).
- Outputs:
  - `docs/index.html` (HTML dashboard)
  - `docs/latest.json` (summary and featured-item metadata)
  - `docs/dashboard.png` (1920x1080 screenshot rendered via Playwright Chromium, unless `--no-png` is set)

## Requirements

- Python 3.11+ with `requests`
- Node.js 20+ with `playwright` and Chromium installed (required only when generating the PNG screenshot)

## Local Setup & Usage

```bash
pip install requests
npm install playwright
npx playwright install --with-deps chromium
```

Set `UPRIGHTLABS_API_TOKEN` in your environment (or a local `.env` file) and run:

```bash
python tv_dashboard_generator_4k.py \
  --output docs/index.html \
  --png-output docs/dashboard.png \
  --title "eCommerce Dashboard"
```

Pass `--no-png` to skip Playwright rendering and generate only HTML and JSON outputs. Run `python tv_dashboard_generator_4k.py --help` to see all CLI flags.

## Environment Variables

| Variable | Required | Default | Description |
| --- | --- | --- | --- |
| `UPRIGHTLABS_API_TOKEN` | Yes (or `--token`) | — | API token sent in the `X-Authorization` header |
| `TV_DASHBOARD_START` | No | 3 days ago (UTC) | ISO 8601 start timestamp |
| `TV_DASHBOARD_END` | No | Current UTC time | ISO 8601 end timestamp |
| `TV_DASHBOARD_TOP` | No | `3` | Number of featured items to display |
| `TV_DASHBOARD_SORT` | No | `price` | Featured item sort (`price`, `subtotal`, `paid_at`, `title`) |
| `TV_DASHBOARD_CHANNEL` | No | — | Exact sales channel filter (e.g., `Shopgoodwill`) |
| `TV_DASHBOARD_CATEGORY` | No | — | Substring category filter |
| `TV_DASHBOARD_SUPPLIER` | No | — | Substring supplier filter |
| `TV_DASHBOARD_TAGS` | No | — | Comma-separated tag filter |
| `TV_DASHBOARD_OUTPUT` | No | `docs/index.html` | Output HTML path |
| `TV_DASHBOARD_PNG_OUTPUT` | No | `docs/dashboard.png` | Output PNG path |
| `TV_DASHBOARD_JSON_OUTPUT` | No | `docs/latest.json` | Output JSON metadata path |
| `TV_DASHBOARD_TITLE` | No | `eCommerce Dashboard` | Dashboard heading/title |
| `TV_DASHBOARD_ORGANIZATION` | No | `Goodwill Industries of Greater Cleveland and East Central Ohio, Inc.` | Organization display name in the header |
| `TV_DASHBOARD_IMAGE_MODE` | No | `remote` | Image handling (`remote` or `none`) |

## Hosting & Automation

GitHub Actions (`.github/workflows/publish-tv-dashboard.yml`) uses the `UPRIGHTLABS_API_TOKEN` repository secret to regenerate `docs/` every hour and deploy the `docs` artifact to GitHub Pages (`https://philipgabrielromano.github.io/ecomdashboard/`).
