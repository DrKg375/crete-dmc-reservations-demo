# Crete DMC — Reservations Console (public demo)

A single-file, offline-capable operations console for an incoming tourism
DMC: contracted room inventory, per-operator allotments, sales restrictions,
charter rotations and an interactive property map.

**▶ Live demo: https://drkg375.github.io/crete-dmc-reservations-demo/**

> ### All data here is synthetic
> Every hotel, operator, supplier, contact, phone number, email address and
> remark in this repository is invented. The real console runs on live
> commercial data and is kept in a private repository.
>
> What *is* real is the shape: the same 520-property directory size, 41
> allotment hotels, 196 contracted rooms across 9 tour operators, the same
> 122-day arrival grid and the same relationships between them — so the demo
> exercises the interface at genuine scale.

---

## What it does

| View | Purpose |
| --- | --- |
| **Dashboard** | Season totals, allotment split per operator, quick navigation |
| **Allotment Matrix** | Rooms held per operator per hotel — by operator, by hotel, or as a grid with a row/column crosshair |
| **Hotel Directory** | The full contracted property list, filterable by region, rating, board and search |
| **Operators** | Source markets, distribution channel and contracted volume per partner |
| **Stop Sales** | Rooms sold under a name that differs from the contracted grade |
| **Exclusivities** | Properties committed to a single operator |
| **Flights & Rotations** | Charter timeline per airport, plus a seat calendar |
| **Interactive Map** | Properties by exact coordinate, otherwise clustered by resort |
| **Desk Tools** | Stay-tax, net/gross markup and split-season calculators |

Plus a command palette (<kbd>Ctrl</kbd>+<kbd>K</kbd>), global search across
hotels, operators, room types and remarks, CSV export, print layouts, dark
mode and a spreadsheet importer.

## Design

A deliberately restrained "warm stone and bronze" system: a warm off-white
canvas, ink chrome, a single bronze accent, hairline borders and tight radii,
with a light serif for display figures against a neutral sans for dense data.
Tabular figures throughout, because columns of numbers have to line up.

Motion is present but calm — staggered view entry, counting figures, gauges
drawing from zero, scroll reveal, a sliding segmented indicator — and the
whole layer is disabled under `prefers-reduced-motion`.

## Running it

No build step is required to view it — `docs/index.html` is fully
self-contained (data, styles, scripts and Leaflet are all inlined).

```bash
# serve the built demo
npx serve docs

# or rebuild it from source
node build.js --demo      # data.demo.json -> docs/index.html
```

### Layout

```
app.html           source template: markup, design system, application code
build.js           inlines data + libraries into a single self-contained page
validation.js      referential-integrity checks, run before any data is applied
xlsx_import.js     reads the operations workbook into the console's schema
data.demo.json     synthetic dataset
vendor/            SheetJS (loaded lazily, only when a spreadsheet is dropped)
docs/              the built demo — what GitHub Pages serves
```

`build.js` refuses to produce a demo build from a real data file, so the
publishable output cannot be generated from live data by accident.

## Spreadsheet import

Dropping the season's `.xlsx` on the Import view parses it in the browser,
maps the sheets onto the console's schema, runs full referential validation,
then shows a before/after summary — new rooms, hotels, stop sales, contacts —
and a list of any ambiguous hotel-name matches. Nothing is written until you
confirm. The site-specific lookup tables (column codes, name corrections) live
in the data file rather than the source, which is why this repository names no
real property or trading partner.

## Licence

Application code © the author. Bundled third-party components keep their own
licences: [Leaflet](https://leafletjs.com) (BSD-2-Clause) and
[SheetJS CE](https://sheetjs.com) (Apache-2.0, see `vendor/`).
