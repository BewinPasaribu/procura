# PROCURA — Production Budget & Procurement System

A web application for managing annual budgets, purchasing, stock, and next-year
demand forecasting across two production departments in a manufacturing plant.

**[▶ Live demo](#)** — opens with two years of sample data already loaded.
Everything is editable; nothing leaves your browser.

> The interface is in Indonesian, as the application was designed for a plant
> floor where that is the working language.

---

## What it does

**Budget** — annual budgets per account category, broken down month by month
(calendarized), with configurable warning thresholds that flag categories
approaching their limit. Business travel is budgeted annually and spread evenly
across the year so it lands in the same monthly view as everything else.

**Purchasing** — transactions recorded with PR/PO/RC and goods-receipt numbers,
grouped by month, with a search that reaches into collapsed month groups.

**Stock** — goods enter stock automatically from purchases that have a receipt
number, so there is no separate goods-in step to keep in sync. Supports unit
conversion (bought by the box, issued by the piece), a cut-off date for
pre-existing stock that cannot be traced, reorder-point alerts, and a
dedicated link that shows operators nothing but the withdrawal form.

**Forecast** — predicts next year's purchasing requirement from historical
buying patterns, with a configurable annual price-increase assumption.

**Exports** — Excel following the official budget proposal form, with live
formulas so every figure can be traced back to its source, plus PDF reports.

---

## Two things worth looking at in the code

### 1. Storage is a three-method contract, not a dependency

The application never talks to a database. It reads and writes through
`window.storage`, which is installed once at startup from an adapter:

```js
installStorage(demoAdapter);   // src/main.jsx
```

An adapter implements three async methods — `get`, `set`, `delete` — over a
single key/value table. Moving from one backend to another is a one-line change
in `main.jsx`; not a single line of application code is touched.

This is why the demo you are looking at runs with no backend at all, and why
the production deployment runs on a document database, from identical
application code. `src/storage/contract.js` documents the contract, including
the one rule that is easy to miss: `get()` must *throw* when a key is absent,
because the application uses that as the signal for "no data yet, use
defaults" — an adapter returning `null` would silently overwrite live data.

### 2. Forecasting that is correct on any day of the year

The naive way to annualize a partial year is to divide by months elapsed and
multiply by twelve. That breaks in two directions: it overshoots right after a
large purchase, and it badly undershoots seasonal items bought only in Q1.

This implementation instead compares like with like. It takes the year-to-date
actual up to the last closed month, finds the same year-to-date window in the
previous year, and uses the ratio between them to project the remainder of the
current year:

```
remaining ≈ (previous year's remainder) × (this year's YTD ÷ last year's YTD)
```

The projection is floored at what has already been recorded, so it can never
predict less than what actually happened, and growth is capped to a sane band
so a single outlier month cannot distort the result. A checkbox lets the user
declare the current month complete, which switches the figure from projected to
actual.

The practical effect: the forecast can be pulled on 1 December or on 31
December and the number is sound either way — which matters when it feeds next
year's procurement budget.

Monthly distribution of the forecast uses the largest-remainder method, so the
twelve monthly figures always sum exactly to the annual total — no rounding
drift, which the Excel export verifies with a reconciliation column that must
read zero on every row.

---

## Running it

```bash
npm install
npm run dev
```

Sample data is written on first load, so the app opens populated rather than
empty. The badge in the corner restores it at any time.

```bash
npm run build     # static files in dist/
```

The output is plain static files — no server required.

---

## Rebranding

Application name, logo, colour, department list, form header, and signatory
titles all live in `src/brand.js`. Nothing identifying is embedded in the
application code, so adapting it to another plant means editing one file.

Department `id` values are the exception: they form the prefix of every storage
key (`pharma::budget-2026`), so they are fixed. Labels are free.

---

## Structure

```
src/
  BudgetTracker.jsx     the application
  brand.js              identity: name, logo, departments, form header
  main.jsx              entry point; where the storage adapter is installed
  storage/
    contract.js         storage contract + installStorage()
    browserAdapter.js   localStorage adapter
    demoAdapter.js      localStorage + sample data on first run
    restAdapter.contoh.js   skeleton for a REST backend
  demo/
    seed.js             two years of invented sample data
    DemoBanner.jsx      demo notice and reset control
```

React 18, Vite 5, Tailwind CSS, Recharts, SheetJS, jsPDF, lucide-react.

## Note

This is a generic, public version built for demonstration. All data in it —
item names, vendors, people, prices, sales figures — is invented, and the
budget proposal form is a generic equivalent rather than any organisation's
actual form.
