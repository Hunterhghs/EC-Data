# EC Data - Online Datasheet

Professional-grade online datasheet for the Global Economic Diffusion dataset, optimized for static hosting on Cloudflare Pages.

## Features

- Multi-sheet workbook browser (auto-loads from `Economic_Convergence_Analysis.xlsx`)
- Fast global search across all columns
- Click-to-sort columns
- Pagination for large tables
- KPI summary cards (visible rows, total rows, column count)
- Export filtered view to CSV
- Responsive desktop/mobile layout

## Local preview

Because browsers can block local file fetching from `file://`, run a local server:

```bash
cd "/Users/hunterhughes/EC Data"
python3 -m http.server 8080
```

Then open:

- http://localhost:8080

## Cloudflare Pages deployment

### Build settings

- Framework preset: `None`
- Build command: *(leave empty)*
- Build output directory: `/`

### Deploy from GitHub

1. Push this repository to GitHub.
2. In Cloudflare Pages, create a new project and connect your GitHub repo.
3. Select branch `main`.
4. Deploy.

## Data source

- `Economic_Convergence_Analysis.xlsx`
