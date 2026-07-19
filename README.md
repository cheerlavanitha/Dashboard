# Dataset Dashboard

A browser-based dashboard for CSV / Excel files. Upload a file and it
generates row/column KPIs, missing-data and duplicate-row detection,
histograms, category frequency charts, a correlation matrix, a scatter
plot, per-column numeric/categorical summaries, and a searchable,
sortable data table. Everything runs client-side — no backend, no data
leaves the browser.

## What's new in this version

- **Duplicate rows are clickable.** The "Duplicate rows" stat card opens
  a drill-down panel showing every duplicate set, grouped, with the
  original row indices — instead of just a count.
- **Richer background.** Soft ambient color glows layered under the
  graph-paper grid, fading toward the edges.

## Run it locally

Requires Node.js 18+.

```bash
npm install
npm run dev
```

Then open the local URL Vite prints (usually http://localhost:5173).

## Build for production

```bash
npm run build
npm run preview   # optional: preview the production build locally
```

The build output lands in `dist/` — deploy that folder to any static
host (Netlify, Vercel, GitHub Pages, S3, etc).

## Project structure

```
data-dashboard/
├── index.html          entry HTML
├── package.json
├── vite.config.js
├── README.md
└── src/
    ├── main.jsx         React root
    ├── App.jsx          the entire dashboard (single component)
    └── index.css        font imports + base styles
```

## Notes

- CSV parsing: PapaParse. Excel parsing: SheetJS (xlsx). Charts: Recharts.
- Column types (numeric / categorical / date) are auto-detected per
  column from the parsed values.
- Duplicate detection compares full-row equality (every column must
  match).
- Only the first sheet of a multi-sheet Excel workbook is read —
  extending to multi-sheet support is a natural next step if you need it.
