<div align="center">

![Titan EDU Course Syllabus Explorer](assets/header.svg)

# ✨ Titan EDU Course Syllabus Explorer (2026)

**Interactive syllabus explorer + per-level day-by-day lesson plans**  
*Extracted from Excel · Built for teachers · Easy to browse on Web & GitHub*

<p>
  <img alt="Levels" src="https://img.shields.io/badge/Levels-16-4f46e5?style=for-the-badge" />
  <img alt="Days" src="https://img.shields.io/badge/Days-Day%201--24-0f766e?style=for-the-badge" />
  <img alt="Format" src="https://img.shields.io/badge/Format-Web%20%2B%20Markdown-f59e0b?style=for-the-badge" />
  <img alt="Source" src="https://img.shields.io/badge/Source-Excel-16a34a?style=for-the-badge" />
</p>

<p>
  <a href="index.html"><b>🌐 Open Main Explorer</b></a> ·
  <a href="levels/index.html"><b>📚 Browse Level Pages</b></a> ·
  <a href="levels/README.md"><b>🗂️ Level Index (Markdown)</b></a>
</p>

</div>

---

## 🚀 What's Inside

| | Feature | Description |
|---|---|---|
| 🧭 | **Main Explorer** | `index.html` — interactive Course Explorer + Curriculum Overview |
| 📅 | **Day-by-Day Pages** | One page per level, each showing **Day 1–Day 24** separately |
| 📝 | **Markdown READMEs** | One Markdown syllabus per level for easy reading on GitHub |
| 📊 | **Excel Source** | `Syllabus-update_rev7.xlsx` is the source of truth |
| ⚙️ | **Generator Script** | Regenerates HTML/MD/JSON from Excel in one command |

---

## 🗺️ Levels (All Courses)

> Each level has its own web page and Markdown README with full Day 1–24 details.

| Level | Days | Items | Web Page | Markdown |
|---|---:|---:|---|---|
| Junior 1 | 24 | 52 | [Open](levels/junior-1.html) | [README](levels/junior-1.md) |
| Junior 2 | 24 | 66 | [Open](levels/junior-2.html) | [README](levels/junior-2.md) |
| Junior 3 | 24 | 60 | [Open](levels/junior-3.html) | [README](levels/junior-3.md) |
| Junior 4 | 24 | 62 | [Open](levels/junior-4.html) | [README](levels/junior-4.md) |
| Senior Foundation | 24 | 41 | [Open](levels/senior-foundation.html) | [README](levels/senior-foundation.md) |
| Special Senior Foundation | 24 | 40 | [Open](levels/special-senior-foundation.html) | [README](levels/special-senior-foundation.md) |
| Senior 1 | 24 | 56 | [Open](levels/senior-1.html) | [README](levels/senior-1.md) |
| Senior 2 | 24 | 39 | [Open](levels/senior-2.html) | [README](levels/senior-2.md) |
| Senior 3 | 24 | 44 | [Open](levels/senior-3.html) | [README](levels/senior-3.md) |
| Senior 4 | 24 | 44 | [Open](levels/senior-4.html) | [README](levels/senior-4.md) |
| Master Foundation | 24 | 49 | [Open](levels/master-foundation.html) | [README](levels/master-foundation.md) |
| Master 1 | 24 | 42 | [Open](levels/master-1.html) | [README](levels/master-1.md) |
| Master 2 | 24 | 34 | [Open](levels/master-2.html) | [README](levels/master-2.md) |
| Master 3 | 24 | 34 | [Open](levels/master-3.html) | [README](levels/master-3.md) |
| Master 4 | 24 | 30 | [Open](levels/master-4.html) | [README](levels/master-4.md) |
| PreIG | 24 | 0 | [Open](levels/preig.html) | [README](levels/preig.md) |

---

## 🧩 Project Structure

```text
.
├── index.html                  # Main interactive syllabus explorer
├── Syllabus-update_rev7.xlsx   # Excel source data
├── generate_level_pages.py     # Regenerates HTML/Markdown/JSON from Excel
├── assets/
│   └── header.svg              # Animated README header
└── levels/
    ├── index.html              # Level detail landing page
    ├── README.md               # Level index (Markdown)
    ├── syllabus-data.json      # Extracted structured data
    ├── <level>.html            # Per-level day-by-day web page
    └── <level>.md              # Per-level day-by-day Markdown README
```

---

## ⚙️ Regenerate From Excel

When `Syllabus-update_rev7.xlsx` is updated, regenerate everything:

```powershell
py -3 -m pip install openpyxl
py -3 generate_level_pages.py
```

**This regenerates:**
- `levels/*.html`
- `levels/*.md`
- `levels/README.md`
- `levels/syllabus-data.json`
- `README.md`

---

## 📌 Notes

- Every level is displayed as **Day 1–Day 24** (separate sections, no compounded day ranges).
- Empty days mean no lesson detail was listed for that day in the Excel source.
- The generator preserves the original Excel content (including typos/format variations) for accuracy.

<div align="center">

### 🌟 Built for Titan EDU

*Clear plans. Better classes. One level at a time.*

</div>
