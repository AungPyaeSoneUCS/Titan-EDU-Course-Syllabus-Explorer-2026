# Titan EDU Course Syllabus Explorer (2026)

Interactive web syllabus explorer for Titan EDU, with per-level day-by-day lesson details extracted from the Excel syllabus.

## What's Included

- `index.html` — Main interactive Course Explorer / Curriculum Overview web app.
- `levels/` — Per-level day-by-day detail pages (one file per level).
- `Syllabus-update_rev7.xlsx` — Source syllabus spreadsheet.
- `generate_level_pages.py` — Script to regenerate level pages/data from Excel.
- `levels/syllabus-data.json` — Extracted structured syllabus data.

## Levels (All Courses)

| Level | Days | Items | Summary | Web Page | Level README |
|---|---:|---:|---|---|---|
| Junior 1 | 24 | 52 | - | [levels/junior-1.html](levels/junior-1.html) | [levels/junior-1.md](levels/junior-1.md) |
| Junior 2 | 24 | 66 | - | [levels/junior-2.html](levels/junior-2.html) | [levels/junior-2.md](levels/junior-2.md) |
| Junior 3 | 24 | 60 | - | [levels/junior-3.html](levels/junior-3.html) | [levels/junior-3.md](levels/junior-3.md) |
| Junior 4 | 24 | 62 | - | [levels/junior-4.html](levels/junior-4.html) | [levels/junior-4.md](levels/junior-4.md) |
| Senior Foundation | 24 | 41 | - | [levels/senior-foundation.html](levels/senior-foundation.html) | [levels/senior-foundation.md](levels/senior-foundation.md) |
| Special Senior Foundation | 24 | 40 | - | [levels/special-senior-foundation.html](levels/special-senior-foundation.html) | [levels/special-senior-foundation.md](levels/special-senior-foundation.md) |
| Senior 1 | 24 | 56 | - | [levels/senior-1.html](levels/senior-1.html) | [levels/senior-1.md](levels/senior-1.md) |
| Senior 2 | 24 | 39 | - | [levels/senior-2.html](levels/senior-2.html) | [levels/senior-2.md](levels/senior-2.md) |
| Senior 3 | 24 | 44 | - | [levels/senior-3.html](levels/senior-3.html) | [levels/senior-3.md](levels/senior-3.md) |
| Senior 4 | 24 | 44 | - | [levels/senior-4.html](levels/senior-4.html) | [levels/senior-4.md](levels/senior-4.md) |
| Master Foundation | 24 | 49 | - | [levels/master-foundation.html](levels/master-foundation.html) | [levels/master-foundation.md](levels/master-foundation.md) |
| Master 1 | 24 | 42 | - | [levels/master-1.html](levels/master-1.html) | [levels/master-1.md](levels/master-1.md) |
| Master 2 | 24 | 34 | - | [levels/master-2.html](levels/master-2.html) | [levels/master-2.md](levels/master-2.md) |
| Master 3 | 24 | 34 | - | [levels/master-3.html](levels/master-3.html) | [levels/master-3.md](levels/master-3.md) |
| Master 4 | 24 | 30 | - | [levels/master-4.html](levels/master-4.html) | [levels/master-4.md](levels/master-4.md) |
| PreIG | 24 | 0 | - | [levels/preig.html](levels/preig.html) | [levels/preig.md](levels/preig.md) |

## How to Use

1. Open `index.html` for the main Course Explorer.
2. Click **Day Detail Pages** (or open `levels/index.html`) to browse per-level day-by-day pages.
3. Open any `levels/<level>.md` file on GitHub for a markdown view of that level.

## Project Structure

```text
.
├── index.html                  # Main interactive syllabus explorer
├── Syllabus-update_rev7.xlsx   # Excel source data
├── generate_level_pages.py     # Regenerates HTML/Markdown/JSON from Excel
└── levels/
    ├── index.html              # Level detail landing page
    ├── README.md               # Level index (Markdown)
    ├── syllabus-data.json      # Extracted structured data
    ├── <level>.html            # Per-level day-by-day web page
    └── <level>.md              # Per-level day-by-day Markdown README
```

## Regenerate From Excel

When `Syllabus-update_rev7.xlsx` is updated, regenerate the level pages/data:

```powershell
py -3 -m pip install openpyxl
py -3 generate_level_pages.py
```

This regenerates:
- `levels/*.html`
- `levels/*.md`
- `levels/README.md`
- `levels/syllabus-data.json`

## Notes

- Each level is shown as **Day 1–Day 24** (separate sections, no compounded day ranges).
- Some source rows in Excel contain typos/format variations; the generator preserves the source content.
