<div align="center">

# GRID

**Powerful spreadsheets, private by design.**

A fast, modern spreadsheet that runs entirely in your browser.<br>
No account, no server, no tracking.

[**Open the live app**](https://grid-indol-psi.vercel.app) · [Formula guide](docs/COMPATIBILITY.md) · [Report a bug](https://github.com/krishnashahane/grid/issues)

</div>

![GRID showing a sales sheet with filters, data bars and conditional formatting](docs/screenshot.jpg)

## Why GRID

- **Private.** Workbooks stay on your machine. The app has no backend and loads no third-party scripts.
- **Capable.** 200+ functions, dynamic arrays, pivot tables, charts, forecasting and what-if analysis.
- **Fast.** The grid is drawn on canvas, and an edit recalculates only the cells it affects.
- **Ready to use.** It opens to a blank sheet, and your work saves automatically in the browser. To explore with example data, choose **File → Load sample data**.

![A summary sheet with formulas, in-cell trend charts, a doughnut chart and a column chart](docs/summary.png)

## Features

| Area | What you get |
| --- | --- |
| **Formulas** | 200+ functions including `XLOOKUP`, `FILTER`, `SORT`, `UNIQUE`, `SUMIFS`, `LET` and `XIRR`. Spilling arrays, named ranges, cross-sheet references and circular-reference detection. |
| **Editing** | Function autocomplete, argument hints, coloured reference highlighting, fill handle, multi-range selection, find and replace, comments, and undo/redo. |
| **Formatting** | Fonts, colours, borders, custom number formats, conditional formatting, colour scales and data bars. |
| **Analysis** | Pivot tables, goal seek, scenarios, descriptive statistics, correlation, and forecasts with 95% prediction intervals. |
| **Charts** | Column, bar, stacked, line, area, pie, doughnut and scatter, plus in-cell `SPARKLINE` charts. All stay linked to live data. |
| **Data tools** | Filters, multi-column sorting, validation and dropdowns, row and column grouping, subtotals, duplicate removal and text clean-up. |
| **Files** | CSV and TSV import and export, and a native `.grid` workbook format. Drag a file onto the window to open it. |
| **Accessibility** | Screen-reader announcements, visible keyboard focus, and reduced-motion and high-contrast support. Light and dark themes. |

A sheet holds up to 5,000,000 rows × 18,278 columns. GRID does not read or write `.xlsx` files; use CSV to exchange data with other spreadsheet apps.

### Try these formulas

Load the sample data first, then type these into an empty column of the Sales sheet.

```text
=SORT(UNIQUE(B2:B61))                      list each region once, in order
=SUMIFS(G2:G61, B2:B61, "West")            total revenue for one region
=XLOOKUP("Laptop", D2:D61, F2:F61)         look up a price
=SPARKLINE(G2:G61, "column")               draw a chart inside a cell
```

### Useful shortcuts

On Windows and Linux, use `Ctrl` in place of `⌘`.

| Keys | Action |
| --- | --- |
| `⌘K` | Search commands, functions and cell contents |
| `F2` | Edit the active cell |
| `F4` | Cycle `$` anchors while editing a reference |
| `⌘D` / `⌘R` | Fill down / fill right |
| `Alt` `=` | AutoSum |
| `⌘F` / `⌘H` | Find / replace |

The keyboard icon in the top bar shows the full list.

## Run it locally

You need [Node.js](https://nodejs.org) 22.12 or later in the 22 series, or Node.js 24.

```bash
git clone https://github.com/krishnashahane/grid.git
cd grid
npm ci
npm run dev
```

Then open http://localhost:5173.

| Command | What it does |
| --- | --- |
| `npm run dev` | Start the development server |
| `npm test` | Run the engine, feature and performance tests |
| `npm run build` | Type-check and build for production into `dist/` |
| `npm run preview` | Serve the production build with the production security headers |

## How it works

GRID is written in TypeScript with React. The calculation engine is pure TypeScript and does not depend on the UI.

```text
src/
  engine/          parser, evaluator, dependency graph, undo/redo, number formats
    functions/     function library, grouped by category
    features/      filters, pivots, validation, autofill, analysis, CSV
  app/             state, actions and the canvas renderer
    components/    grid, formula editor, toolbar, panels, charts, dialogs
tests/             engine, feature and performance tests
docs/              formula guide and screenshots
```

Formulas are parsed into a syntax tree and never passed to `eval`. A dependency graph decides which cells to recalculate, and in what order.

## Security

- Opened files and the browser autosave are validated before they load.
- Exported CSV neutralises formula-like text, so it cannot run as a formula in another app.
- The live site sends a strict Content Security Policy and other protective headers, all defined in [`vercel.json`](vercel.json).

Browser storage can be cleared, so download a `.grid` copy of anything important.

## License

[MIT](LICENSE)
