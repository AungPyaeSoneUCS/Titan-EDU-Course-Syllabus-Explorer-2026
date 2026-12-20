"""Generate Titan EDU per-level syllabus pages (HTML + Markdown + JSON) from the Excel source."""

import re, os, html, json
from openpyxl import load_workbook

WB_PATH = "Syllabus-update_rev7.xlsx"
OUT_DIR = "levels"

LEVEL_SHEETS = [
    "Junior 1", "Junior 2", "Junior 3", "Junior 4",
    "Senior Foundation", "Special Senior Foundation",
    "Senior 1", "Senior 2", "Senior 3", "Senior 4",
    "Master Foundation", "Master 1", "Master 2", "Master 3", "Master 4", "PreIG",
]

# Accent colors per level group
def level_accent(name):
    n = name.lower()
    if n.startswith("junior"):
        return {"badge": "bg-amber-100 text-amber-800 border-amber-200", "dot": "bg-amber-400", "hero": "from-amber-500 to-orange-500", "soft": "bg-amber-50", "ring": "ring-amber-200"}
    if "foundation" in n and "senior" in n:
        return {"badge": "bg-rose-100 text-rose-800 border-rose-200", "dot": "bg-rose-400", "hero": "from-rose-500 to-pink-500", "soft": "bg-rose-50", "ring": "ring-rose-200"}
    if n.startswith("senior"):
        return {"badge": "bg-indigo-100 text-indigo-800 border-indigo-200", "dot": "bg-indigo-400", "hero": "from-indigo-500 to-violet-500", "soft": "bg-indigo-50", "ring": "ring-indigo-200"}
    if "master foundation" in n:
        return {"badge": "bg-emerald-100 text-emerald-800 border-emerald-200", "dot": "bg-emerald-400", "hero": "from-emerald-500 to-teal-500", "soft": "bg-emerald-50", "ring": "ring-emerald-200"}
    if n.startswith("master"):
        return {"badge": "bg-sky-100 text-sky-800 border-sky-200", "dot": "bg-sky-400", "hero": "from-sky-500 to-cyan-500", "soft": "bg-sky-50", "ring": "ring-sky-200"}
    if n.lower() == "preig":
        return {"badge": "bg-fuchsia-100 text-fuchsia-800 border-fuchsia-200", "dot": "bg-fuchsia-400", "hero": "from-fuchsia-500 to-purple-500", "soft": "bg-fuchsia-50", "ring": "ring-fuchsia-200"}
    return {"badge": "bg-slate-100 text-slate-800 border-slate-200", "dot": "bg-slate-400", "hero": "from-slate-500 to-slate-600", "soft": "bg-slate-50", "ring": "ring-slate-200"}


def norm(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, int):
        return str(v)
    return str(v).strip()


def is_day_label(s):
    if not s:
        return None
    s2 = s.replace("\u00a0", " ").strip()
    m = re.match(r"^Day\s*(\d+)\s*$", s2, re.IGNORECASE)
    return int(m.group(1)) if m else None


def find_day_in_row(vals):
    for ci, v in enumerate(vals[:8]):
        dn = is_day_label(v)
        if dn is not None:
            return dn, ci
    return None, None


def has_url(s):
    return bool(re.search(r'https?://', s or '', re.IGNORECASE))


def linkify(text):
    if not text:
        return ""
    parts = re.split(r'(https?://[^\s,\)]+)', text)
    out = []
    for p in parts:
        if re.match(r'https?://[^\s,\)]+', p):
            url = p.rstrip('.,;')
            trail = p[len(url):]
            out.append(
                f'<a href="{html.escape(url)}" target="_blank" rel="noopener" '
                f'class="text-indigo-600 hover:text-indigo-800 underline underline-offset-2 break-all">{html.escape(url)}</a>'
                f'{html.escape(trail)}'
            )
        else:
            out.append(html.escape(p))
    return "".join(out)


def slugify(name):
    return re.sub(r'[^a-z0-9]+', '-', name.lower()).strip('-')


def parse_sheet(ws):
    rows = []
    for row in ws.iter_rows(values_only=True):
        rows.append([norm(c) for c in row[:15]])
    if not rows:
        return {"headers": [], "days": ensure_24_days([], total=24), "meta": []}

    headers = rows[0]
    meta = []
    days = []
    current = None
    seen_day = False

    for row in rows[1:]:
        if not any(v for v in row):
            continue
        dn, dcol = find_day_in_row(row)
        if dn is not None:
            seen_day = True
            if current is None or current["day"] != dn:
                current = {"day": dn, "label": f"Day {dn}", "items": [], "notes": []}
                days.append(current)
            # Collect any meaningful content on the day-marker row itself
            extras = []
            for ci, v in enumerate(row):
                if ci == dcol:
                    continue
                if not v or is_day_label(v):
                    continue
                extras.append({"col": ci, "value": v, "header": headers[ci] if ci < len(headers) else ""})
            if extras:
                # If the "title" column (usually col 1) has content, treat as an item
                # Determine title col heuristically
                title_col = guess_title_col(headers)
                title_val = row[title_col] if title_col < len(row) else ""
                if title_val and not is_day_label(title_val):
                    item = build_item(row, headers)
                    if item:
                        current["items"].append(item)
                else:
                    # stash as notes
                    for ex in extras:
                        current["notes"].append(ex)
            continue

        if not seen_day:
            meta.append(row)
            continue

        if current is None:
            current = {"day": 0, "label": "Overview", "items": [], "notes": []}
            days.append(current)
        item = build_item(row, headers)
        if item:
            current["items"].append(item)

    # Ensure Day 1..24 are all present (one card per day, no compounding across days)
    days = ensure_24_days(days)
    return {"headers": headers, "days": days, "meta": meta}


def ensure_24_days(days, total=24):
    by_day = {}
    for d in days:
        if d["day"] <= 0:
            continue
        if d["day"] not in by_day:
            by_day[d["day"]] = {"day": d["day"], "label": f"Day {d['day']}", "items": list(d["items"]), "notes": list(d["notes"])}
        else:
            # same day number encountered again -> keep same day card, append its items (do not create another day)
            by_day[d["day"]]["items"].extend(d["items"])
            by_day[d["day"]]["notes"].extend(d["notes"])
    out = []
    for n in range(1, total + 1):
        if n in by_day:
            out.append(by_day[n])
        else:
            out.append({"day": n, "label": f"Day {n}", "items": [], "notes": []})
    # If source had days beyond total, include them too (preserve data)
    for n in sorted(by_day.keys()):
        if n > total:
            out.append(by_day[n])
    return out


def guess_title_col(headers):
    for i, h in enumerate(headers[:8]):
        hl = (h or "").strip().lower()
        if hl in ("lesson title", "title", "lesson"):
            return i
    # fallback: col 1
    return 1 if len(headers) > 1 else 0


def guess_no_col(headers):
    for i, h in enumerate(headers[:6]):
        hl = (h or "").strip().lower()
        if hl in ("no", "no.", "#", "day"):
            # 'Day' header used in Master sheets actually means no/index, but day markers are handled separately
            # For Master sheets col0 is 'Day' but values are None for items; be careful
            if hl == "day":
                return i
            return i
    return 0


def guess_tool_col(headers):
    for i, h in enumerate(headers[:8]):
        if (h or "").strip().lower() == "tools":
            return i
    return None


def guess_type_col(headers):
    for i, h in enumerate(headers[:8]):
        if (h or "").strip().lower() == "type":
            return i
    return None


def guess_total_col(headers):
    for i, h in enumerate(headers[:10]):
        hl = (h or "").strip().lower()
        if "total" in hl:
            return i
    return None


def build_item(row, headers):
    title_col = guess_title_col(headers)
    no_col = guess_no_col(headers)
    tool_col = guess_tool_col(headers)
    type_col = guess_type_col(headers)
    total_col = guess_total_col(headers)

    # Master 4 special case: headers [ '', '', 'Lesson Title', 'Tools', ... ]
    # title_col will be 2, tool_col 3 which is right.
    # no_col will be 0 (empty header) which is fine.

    title = row[title_col] if title_col < len(row) else ""
    no = row[no_col] if no_col < len(row) else ""
    tool = row[tool_col] if (tool_col is not None and tool_col < len(row)) else ""
    typ = row[type_col] if (type_col is not None and type_col < len(row)) else ""
    total = row[total_col] if (total_col is not None and total_col < len(row)) else ""

    # Collect extras: any other non-empty cells not used above
    used = {title_col}
    if tool_col is not None: used.add(tool_col)
    if type_col is not None: used.add(type_col)
    if total_col is not None: used.add(total_col)
    # don't mark no_col as used for display if it's the same as something else; we'll show it separately
    used.add(no_col)

    extras = []
    for i, v in enumerate(row):
        if i in used: 
            continue
        if not v or is_day_label(v):
            continue
        h = headers[i] if i < len(headers) else ""
        extras.append({"header": h, "value": v})

    # Clean up: if no is actually the same as title or is a day label, ignore
    if is_day_label(no):
        no = ""
    # For Master sheets, 'Day' header col0 is usually empty for items; no is meaningless
    h0 = (headers[0] or "").strip().lower()
    if h0 == "day":
        no = ""  # it's not a lesson number in Master sheets

    # If title is empty but we have other content, promote
    if not title:
        # try to promote from tool/type/total/extras
        for candidate in [tool, typ, total] + [e['value'] for e in extras]:
            if candidate and not is_day_label(candidate):
                title = candidate
                # remove from source
                if title == tool: tool = ""
                elif title == typ: typ = ""
                elif title == total: total = ""
                else:
                    extras = [e for e in extras if e['value'] != title]
                break

    if not title and not tool and not typ and not total and not extras:
        return None

    # Skip header-like repeats
    if title.strip().lower() in ("lesson title", "title"):
        return None

    # Don't show no if it's not numeric-ish or is just noise
    if no and not re.match(r'^[\d]+(\.0)?$', no.strip()):
        # maybe it's meaningful text; keep only if short
        if len(no) > 4:
            # treat as extra
            extras.insert(0, {"header": headers[no_col] if no_col < len(headers) else "", "value": no})
            no = ""

    return {
        "no": no,
        "title": title,
        "tool": tool,
        "type": typ,
        "total": total,
        "extras": extras,
    }


def gather_meta(meta_rows, headers):
    tools, types, totals = [], [], []
    tool_col = guess_tool_col(headers)
    type_col = guess_type_col(headers)
    total_col = guess_total_col(headers)
    # also look at common positions
    for row in meta_rows:
        if tool_col is not None and tool_col < len(row) and row[tool_col]:
            v = row[tool_col]
            if not is_day_label(v) and v.lower() not in ("tools",):
                tools.append(v)
        if type_col is not None and type_col < len(row) and row[type_col]:
            v = row[type_col]
            if not is_day_label(v) and v.lower() not in ("type",):
                types.append(v)
        if total_col is not None and total_col < len(row) and row[total_col]:
            v = row[total_col]
            if not is_day_label(v) and "total" not in v.lower():
                totals.append(v)
        # also scan all cells for type/total-like info when headers are weird
        for i, v in enumerate(row):
            if not v: continue
            h = (headers[i] if i < len(headers) else "").strip().lower()
            if h == "type" and type_col is None:
                types.append(v)
            if "total" in h and total_col is None:
                totals.append(v)

    def uniq(seq):
        out, seen = [], set()
        for x in seq:
            k = x.strip().lower()
            if not k or k in seen: continue
            seen.add(k); out.append(x.strip())
        return out

    return {"tools": uniq(tools), "types": uniq(types), "totals": uniq(totals)}


def render_item(item):
    no = item["no"]
    title = item["title"]
    tool = item["tool"]
    typ = item["type"]
    total = item["total"]
    extras = item["extras"]

    badges = []
    if tool and not is_day_label(tool):
        badges.append(("tool", tool))
    if typ and not is_day_label(typ):
        badges.append(("type", typ))
    if total and not is_day_label(total):
        badges.append(("total", total))
    for ex in extras:
        v = ex["value"]
        if v and not is_day_label(v):
            badges.append(("note", v))

    # dedupe
    seen = set()
    ub = []
    for k, v in badges:
        kk = v.strip().lower()
        if kk in seen: 
            continue
        seen.add(kk)
        ub.append((k, v))

    badge_html = ""
    for k, v in ub:
        if has_url(v):
            inner = linkify(v)
            badge_html += f'<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-sky-50 text-sky-700 text-[11px] font-medium border border-sky-100 mr-1 mb-1 max-w-full">{inner}</span>'
        elif k == "tool":
            badge_html += f'<span class="inline-flex items-center px-2 py-0.5 rounded-md bg-indigo-50 text-indigo-700 text-[11px] font-medium border border-indigo-100 mr-1 mb-1">🔧 {html.escape(v)}</span>'
        elif k == "type":
            badge_html += f'<span class="inline-flex items-center px-2 py-0.5 rounded-md bg-emerald-50 text-emerald-700 text-[11px] font-medium border border-emerald-100 mr-1 mb-1">📘 {html.escape(v)}</span>'
        elif k == "total":
            badge_html += f'<span class="inline-flex items-center px-2 py-0.5 rounded-md bg-amber-50 text-amber-700 text-[11px] font-medium border border-amber-100 mr-1 mb-1">📚 {html.escape(v)}</span>'
        else:
            badge_html += f'<span class="inline-flex items-center px-2 py-0.5 rounded-md bg-slate-100 text-slate-600 text-[11px] font-medium border border-slate-200 mr-1 mb-1">{linkify(v)}</span>'

    if no and re.match(r'^\d+$', no.strip()):
        no_html = f'<span class="w-6 h-6 rounded-full bg-slate-100 text-slate-500 text-[11px] font-semibold flex items-center justify-center shrink-0 mt-0.5">{html.escape(no)}</span>'
    else:
        no_html = '<span class="w-6 h-6 rounded-full bg-slate-50 text-slate-300 text-[10px] flex items-center justify-center shrink-0 mt-0.5">•</span>'

    title_html = linkify(title)
    return f"""
      <li class="flex items-start gap-3 py-2 border-b border-slate-100 last:border-0">
        {no_html}
        <div class="min-w-0 flex-1">
          <div class="text-sm text-slate-800 leading-relaxed">{title_html}</div>
          {f'<div class="mt-1.5 flex flex-wrap">{badge_html}</div>' if badge_html else ''}
        </div>
      </li>"""


def page_html(name, data, prev_name, next_name, all_names):
    accent = level_accent(name)
    days = data["days"]
    meta = gather_meta(data["meta"], data["headers"])
    total_days = len([d for d in days if d["day"] > 0])
    total_items = sum(len(d["items"]) for d in days)

    # nav links
    def nav_link(n, label, direction):
        if not n:
            return '<span></span>'
        slug = slugify(n)
        arrow = "←" if direction == "prev" else "→"
        if direction == "prev":
            return f'<a href="{slug}.html" class="inline-flex items-center gap-2 px-3 py-2 rounded-lg bg-white border border-slate-200 text-sm text-slate-700 hover:border-indigo-300 hover:text-indigo-700 transition-colors"><span>{arrow}</span><span class="hidden sm:inline">{html.escape(n)}</span><span class="sm:hidden">Previous</span></a>'
        return f'<a href="{slug}.html" class="inline-flex items-center gap-2 px-3 py-2 rounded-lg bg-white border border-slate-200 text-sm text-slate-700 hover:border-indigo-300 hover:text-indigo-700 transition-colors"><span class="hidden sm:inline">{html.escape(n)}</span><span class="sm:hidden">Next</span><span>{arrow}</span></a>'

    # day cards
    day_cards = ""
    for d in days:
        items_html = "".join(render_item(it) for it in d["items"])
        notes_html = ""
        if d["notes"]:
            note_parts = []
            for n in d["notes"]:
                note_parts.append(f'<span class="inline-flex items-center px-2 py-0.5 rounded-md bg-slate-100 text-slate-600 text-[11px] font-medium border border-slate-200 mr-1 mb-1">{linkify(n["value"])}</span>')
            notes_html = f'<div class="mb-3 flex flex-wrap">{"".join(note_parts)}</div>'

        if not items_html and not notes_html:
            items_html = '<li class="py-3 text-sm text-slate-400 italic">No lesson details listed for this day.</li>'

        day_cards += f"""
        <section id="day-{d['day']}" class="day-card scroll-mt-28 bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
          <div class="flex items-center justify-between gap-3 px-5 py-4 border-b border-slate-100 bg-slate-50/70">
            <div class="flex items-center gap-3">
              <span class="inline-flex items-center justify-center w-9 h-9 rounded-xl bg-gradient-to-br {accent['hero']} text-white text-sm font-bold shadow-sm">{d['day'] if d['day'] > 0 else '•'}</span>
              <div>
                <h2 class="text-base font-semibold text-slate-900">{html.escape(d['label'])}</h2>
                <p class="text-xs text-slate-500">{len(d['items'])} item{"s" if len(d['items']) != 1 else ""}</p>
              </div>
            </div>
            <span class="text-[11px] font-medium text-slate-400">#{d['day'] if d['day'] > 0 else '-'}</span>
          </div>
          <div class="px-5 py-3">
            {notes_html}
            <ul class="divide-y-0">
              {items_html}
            </ul>
          </div>
        </section>"""

    # quick day jump
    day_links = ""
    for d in days:
        if d["day"] <= 0: continue
        day_links += f'<a href="#day-{d["day"]}" class="day-pill inline-flex items-center justify-center min-w-[2.25rem] h-9 px-2 rounded-lg border border-slate-200 bg-white text-xs font-medium text-slate-600 hover:border-indigo-300 hover:text-indigo-700 hover:bg-indigo-50 transition-colors">{d["day"]}</a>'

    # meta chips
    meta_chips = ""
    for t in meta["types"][:8]:
        meta_chips += f'<span class="inline-flex items-center px-2.5 py-1 rounded-full bg-emerald-50 text-emerald-700 text-xs font-medium border border-emerald-100">📘 {html.escape(t)}</span>'
    for t in meta["tools"][:10]:
        meta_chips += f'<span class="inline-flex items-center px-2.5 py-1 rounded-full bg-indigo-50 text-indigo-700 text-xs font-medium border border-indigo-100">🔧 {html.escape(t)}</span>'
    for t in meta["totals"][:8]:
        meta_chips += f'<span class="inline-flex items-center px-2.5 py-1 rounded-full bg-amber-50 text-amber-700 text-xs font-medium border border-amber-100">📚 {html.escape(t)}</span>'

    # level nav options
    options = ""
    for n in all_names:
        sel = " selected" if n == name else ""
        options += f'<option value="{slugify(n)}.html"{sel}>{html.escape(n)}</option>'

    empty_note = ""
    if total_days == 0 and total_items == 0:
        empty_note = """
        <div class="bg-amber-50 border border-amber-200 rounded-2xl p-6 text-amber-800">
          <p class="font-semibold">No day-by-day content found in this sheet yet.</p>
          <p class="text-sm mt-1">The Excel sheet for this level appears to be empty or uses a layout that needs manual review.</p>
        </div>"""

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>{html.escape(name)} — Titan EDU Syllabus</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap" rel="stylesheet" />
  <script>
    tailwind.config = {{
      theme: {{
        extend: {{
          fontFamily: {{ sans: ['Inter', 'system-ui', 'sans-serif'] }},
        }}
      }}
    }};
  </script>
  <style>
    ::-webkit-scrollbar {{ width: 6px; height: 6px; }}
    ::-webkit-scrollbar-track {{ background: #f1f5f9; }}
    ::-webkit-scrollbar-thumb {{ background: #cbd5e1; border-radius: 9999px; }}
    ::-webkit-scrollbar-thumb:hover {{ background: #94a3b8; }}
    @media print {{
      .no-print {{ display: none !important; }}
      .day-card {{ break-inside: avoid; box-shadow: none !important; }}
      body {{ background: white !important; }}
    }}
  </style>
</head>
<body class="bg-slate-50 text-slate-800 font-sans antialiased min-h-screen">

  <!-- Header -->
  <header class="bg-gradient-to-r from-slate-900 via-indigo-950 to-slate-900 text-white sticky top-0 z-30 shadow-lg no-print">
    <div class="max-w-6xl mx-auto px-4 sm:px-6 py-4">
      <div class="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div class="flex items-center gap-3 min-w-0">
          <a href="../index.html" class="w-9 h-9 rounded-xl bg-white/10 hover:bg-white/20 flex items-center justify-center transition-colors shrink-0" title="Back to Course Explorer">
            <svg class="w-5 h-5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M10 19l-7-7m0 0l7-7m-7 7h18"/></svg>
          </a>
          <div class="min-w-0">
            <div class="flex items-center gap-2 flex-wrap">
              <h1 class="text-lg sm:text-xl font-bold tracking-tight truncate">{html.escape(name)}</h1>
              <span class="text-[11px] font-medium bg-emerald-500/20 text-emerald-300 border border-emerald-400/30 px-2 py-0.5 rounded-full">Day-by-Day Detail</span>
            </div>
            <p class="text-xs text-slate-300">Titan EDU · Syllabus extracted from Excel source</p>
          </div>
        </div>
        <div class="flex items-center gap-2">
          <select onchange="if(this.value) location.href=this.value" class="bg-white/10 border border-white/20 text-white text-sm rounded-lg px-3 py-2 outline-none cursor-pointer max-w-[220px]">
            <option value="" class="text-slate-900">Jump to level...</option>
            {options}
          </select>
          <button onclick="window.print()" class="p-2 rounded-lg bg-white/10 hover:bg-white/20 transition-colors" title="Print">
            <svg class="w-5 h-5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M17 17h2a2 2 0 002-2v-4a2 2 0 00-2-2H5a2 2 0 00-2 2v4a2 2 0 002 2h2m2 4h6a2 2 0 002-2v-4a2 2 0 00-2-2H9a2 2 0 00-2 2v4a2 2 0 002 2zm8-12V5a2 2 0 00-2-2H9a2 2 0 00-2 2v4h10z"/></svg>
          </button>
        </div>
      </div>
    </div>
  </header>

  <main class="max-w-6xl mx-auto px-4 sm:px-6 py-6 space-y-6">

    <!-- Level summary -->
    <section class="bg-white rounded-2xl border border-slate-200 shadow-sm p-5 sm:p-6">
      <div class="flex flex-col sm:flex-row sm:items-start sm:justify-between gap-4">
        <div class="min-w-0">
          <div class="flex items-center gap-2 flex-wrap mb-2">
            <span class="inline-flex items-center px-2.5 py-1 rounded-full text-xs font-semibold border {accent['badge']}">{html.escape(name)}</span>
            <span class="text-xs text-slate-400">Source: Syllabus-update_rev7.xlsx</span>
          </div>
          <p class="text-sm text-slate-600 max-w-3xl">Detailed day-by-day lesson plan for the <span class="font-semibold text-slate-800">{html.escape(name)}</span> level. Each day lists the lesson activities, tools, and materials used in class.</p>
          {f'<div class="mt-3 flex flex-wrap gap-1.5">{meta_chips}</div>' if meta_chips else ''}
        </div>
        <div class="grid grid-cols-3 gap-2 sm:gap-3 shrink-0">
          <div class="bg-slate-50 border border-slate-200 rounded-xl px-3 py-2 text-center">
            <div class="text-lg font-bold text-slate-900">{total_days}</div>
            <div class="text-[10px] uppercase tracking-wide text-slate-500 font-medium">Days</div>
          </div>
          <div class="bg-slate-50 border border-slate-200 rounded-xl px-3 py-2 text-center">
            <div class="text-lg font-bold text-slate-900">{total_items}</div>
            <div class="text-[10px] uppercase tracking-wide text-slate-500 font-medium">Items</div>
          </div>
          <div class="bg-slate-50 border border-slate-200 rounded-xl px-3 py-2 text-center">
            <div class="text-lg font-bold text-emerald-600">✓</div>
            <div class="text-[10px] uppercase tracking-wide text-slate-500 font-medium">Excel</div>
          </div>
        </div>
      </div>
    </section>

    {empty_note}

    <!-- Day jump -->
    {f'''
    <section class="bg-white rounded-2xl border border-slate-200 shadow-sm p-4 no-print">
      <div class="flex items-center justify-between gap-3 mb-3">
        <h2 class="text-sm font-semibold text-slate-800">Jump to day</h2>
        <span class="text-xs text-slate-400">{total_days} day{"" if total_days == 1 else "s"}</span>
      </div>
      <div class="flex flex-wrap gap-2">
        {day_links}
      </div>
    </section>''' if day_links else ''}

    <!-- Day cards -->
    <div class="space-y-4">
      {day_cards}
    </div>

    <!-- Prev/Next -->
    <nav class="flex items-center justify-between gap-3 pt-2 no-print">
      {nav_link(prev_name, "Previous", "prev")}
      <a href="../index.html" class="inline-flex items-center gap-2 px-3 py-2 rounded-lg bg-indigo-600 text-white text-sm font-medium hover:bg-indigo-700 transition-colors shadow-sm">
        <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M3 12l2-2m0 0l7-7 7 7M5 10v10a1 1 0 001 1h3m10-11l2 2m-2-2v10a1 1 0 01-1 1h-3m-6 0a1 1 0 001-1v-4a1 1 0 011-1h2a1 1 0 011 1v4a1 1 0 001 1m-6 0h6"/></svg>
        Main Explorer
      </a>
      {nav_link(next_name, "Next", "next")}
    </nav>
  </main>

  <footer class="max-w-6xl mx-auto px-4 sm:px-6 py-8 text-center text-xs text-slate-400 no-print">
    <p>Titan EDU · {html.escape(name)} · Day-by-day detail page · Generated from Syllabus-update_rev7.xlsx</p>
  </footer>

  <button onclick="window.scrollTo({{top:0,behavior:'smooth'}})" class="no-print fixed bottom-5 right-5 w-11 h-11 rounded-full bg-indigo-600 text-white shadow-lg hover:bg-indigo-700 transition-colors flex items-center justify-center" aria-label="Back to top" title="Back to top">
    <svg class="w-5 h-5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M5 15l7-7 7 7"/></svg>
  </button>

</body>
</html>"""


def index_page(all_levels_info):
    cards = ""
    for info in all_levels_info:
        name = info["name"]
        slug = slugify(name)
        accent = level_accent(name)
        meta = info["meta"]
        chips = ""
        for t in meta["types"][:3]:
            chips += f'<span class="inline-block px-2 py-0.5 rounded-md bg-slate-100 text-slate-600 text-[10px] font-medium mr-1 mb-1">{html.escape(t)}</span>'
        for t in meta["tools"][:3]:
            chips += f'<span class="inline-block px-2 py-0.5 rounded-md bg-indigo-50 text-indigo-600 text-[10px] font-medium mr-1 mb-1">{html.escape(t)}</span>'
        cards += f"""
        <a href="{slug}.html" class="group block bg-white rounded-2xl border border-slate-200 shadow-sm hover:shadow-md hover:border-indigo-300 transition-all overflow-hidden">
          <div class="h-1.5 bg-gradient-to-r {accent['hero']}"></div>
          <div class="p-5">
            <div class="flex items-start justify-between gap-3">
              <div>
                <div class="flex items-center gap-2 mb-1">
                  <span class="w-2.5 h-2.5 rounded-full {accent['dot']}"></span>
                  <h3 class="text-base font-semibold text-slate-900 group-hover:text-indigo-700 transition-colors">{html.escape(name)}</h3>
                </div>
                <p class="text-xs text-slate-500">{info['days']} days · {info['items']} lesson items</p>
              </div>
              <svg class="w-5 h-5 text-slate-300 group-hover:text-indigo-500 transition-colors shrink-0" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M9 5l7 7-7 7"/></svg>
            </div>
            {f'<div class="mt-3 flex flex-wrap">{chips}</div>' if chips else '<p class="mt-3 text-xs text-slate-400 italic">No meta summary</p>'}
          </div>
        </a>"""

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Level Detail Pages — Titan EDU Syllabus</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap" rel="stylesheet" />
  <script>tailwind.config = {{ theme: {{ extend: {{ fontFamily: {{ sans: ['Inter','system-ui','sans-serif'] }} }} }} }};</script>
</head>
<body class="bg-slate-50 text-slate-800 font-sans antialiased min-h-screen">
  <header class="bg-gradient-to-r from-slate-900 via-indigo-950 to-slate-900 text-white shadow-lg">
    <div class="max-w-6xl mx-auto px-4 sm:px-6 py-5">
      <div class="flex items-center gap-3">
        <a href="../index.html" class="w-9 h-9 rounded-xl bg-white/10 hover:bg-white/20 flex items-center justify-center transition-colors" title="Back to main explorer">
          <svg class="w-5 h-5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M10 19l-7-7m0 0l7-7m-7 7h18"/></svg>
        </a>
        <div>
          <h1 class="text-xl sm:text-2xl font-bold tracking-tight">Level Detail Pages</h1>
          <p class="text-sm text-slate-300">Day-by-day syllabus for each level, extracted from the Excel source.</p>
        </div>
      </div>
    </div>
  </header>
  <main class="max-w-6xl mx-auto px-4 sm:px-6 py-8">
    <div class="mb-6">
      <p class="text-sm text-slate-600">Select a level to view its full day-by-day lesson details. Each page is split by level so you can focus on one class at a time.</p>
    </div>
    <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
      {cards}
    </div>
  </main>
  <footer class="max-w-6xl mx-auto px-4 sm:px-6 py-8 text-center text-xs text-slate-400">
    <p>Titan EDU · Generated from Syllabus-update_rev7.xlsx</p>
  </footer>
</body>
</html>"""


def md_linkify(text):
    if not text:
        return ""
    # convert URLs to markdown links
    parts = re.split(r'(https?://[^\s,\)]+)', text)
    out = []
    for p in parts:
        if re.match(r'https?://[^\s,\)]+', p):
            url = p.rstrip('.,;')
            trail = p[len(url):]
            label = url
            if len(label) > 60:
                label = label[:57] + '...'
            out.append(f'[{label}]({url}){trail}')
        else:
            out.append(p)
    return ''.join(out)


def render_item_md(item):
    no = item.get("no", "")
    title = item.get("title", "")
    tool = item.get("tool", "")
    typ = item.get("type", "")
    total = item.get("total", "")
    extras = item.get("extras", [])

    prefix = f"{no}. " if no and re.match(r'^\d+$', str(no).strip()) else "- "
    line = f"{prefix}{md_linkify(title)}"
    details = []
    if tool and not is_day_label(tool):
        details.append(f"Tool: {md_linkify(tool)}")
    if typ and not is_day_label(typ):
        details.append(f"Type: {md_linkify(typ)}")
    if total and not is_day_label(total):
        details.append(f"Total: {md_linkify(total)}")
    for ex in extras:
        v = ex.get("value", "")
        if v and not is_day_label(v):
            details.append(md_linkify(v))
    if details:
        line += "  \n  " + " | ".join(details)
    return line


def level_readme_md(name, data, prev_name, next_name, all_names):
    meta = gather_meta(data["meta"], data["headers"])
    days = data["days"]
    total_days = len([d for d in days if d["day"] > 0])
    total_items = sum(len(d["items"]) for d in days)

    lines = []
    lines.append(f'<div align="center">')
    lines.append("")
    lines.append(f"# ✨ {name}")
    lines.append("")
    lines.append(f"**Titan EDU · Day-by-Day Syllabus**")
    lines.append("")
    lines.append(f"`Day 1–Day 24` · `{total_items} lesson items` · `Excel → Web + Markdown`")
    lines.append("")
    lines.append(f"[🌐 Web Page]({slugify(name)}.html) · [🗂️ All Levels](README.md) · [🏠 Main Explorer](../index.html)")
    lines.append("")
    lines.append("</div>")
    lines.append("")
    lines.append("---")
    lines.append("")
    lines.append("## 📌 Course Snapshot")
    lines.append("")
    lines.append(f"- **Level:** {name}")
    lines.append(f"- **Source:** `Syllabus-update_rev7.xlsx`")
    lines.append(f"- **Days covered:** **{total_days}** (Day 1–Day 24)")
    lines.append(f"- **Lesson items:** **{total_items}**")
    if meta["types"]:
        lines.append("- **Types:** " + ", ".join(meta["types"]))
    if meta["tools"]:
        lines.append("- **Tools:** " + ", ".join(meta["tools"]))
    if meta["totals"]:
        lines.append("- **Total lessons (from source):** " + ", ".join(meta["totals"]))
    lines.append("")
    lines.append("---")
    lines.append("")
    lines.append("## 📅 Day-by-Day Plan")
    lines.append("")
    for d in days:
        lines.append(f"### 🗓️ Day {d['day']}")
        lines.append("")
        if d.get("notes"):
            for n in d["notes"]:
                lines.append(f"> 💡 {md_linkify(n.get('value',''))}")
            lines.append("")
        if d["items"]:
            for it in d["items"]:
                lines.append(render_item_md(it))
            lines.append("")
        else:
            lines.append("- _No lesson details listed in the Excel source for this day._")
            lines.append("")

    lines.append("---")
    lines.append("")
    lines.append("## 🧭 Navigation")
    lines.append("")
    nav = []
    if prev_name:
        nav.append(f"- ⬅️ Previous: [{prev_name}]({slugify(prev_name)}.md)")
    if next_name:
        nav.append(f"- ➡️ Next: [{next_name}]({slugify(next_name)}.md)")
    nav.append("- 🗂️ [All Levels](README.md)")
    nav.append("- 🏠 [Main Course Explorer](../index.html)")
    lines.extend(nav)
    lines.append("")
    return "\n".join(lines)


def levels_index_md(all_levels_info):
    lines = []
    lines.append('<div align="center">')
    lines.append("")
    lines.append("# 📚 Titan EDU Level Syllabi")
    lines.append("")
    lines.append("**Day-by-day syllabus pages for every level**")
    lines.append("")
    lines.append("`16 Levels` · `Day 1–Day 24` · `Web + Markdown`")
    lines.append("")
    lines.append("[🏠 Main Explorer](../index.html) · [📄 Root README](../README.md)")
    lines.append("")
    lines.append("</div>")
    lines.append("")
    lines.append("---")
    lines.append("")
    lines.append("## 🗺️ All Levels")
    lines.append("")
    lines.append("| Level | Days | Items | Summary | Web Page | Markdown |")
    lines.append("|---|---:|---:|---|---|---|")
    for info in all_levels_info:
        name = info["name"]
        slug = slugify(name)
        meta = info["meta"]
        summary_parts = []
        summary_parts.extend(meta.get("types", [])[:2])
        summary_parts.extend(meta.get("tools", [])[:3])
        summary = ", ".join(summary_parts) if summary_parts else "-"
        summary = summary.replace("|", "\\|")
        lines.append(f"| {name} | {info['days']} | {info['items']} | {summary} | [🌐 Open]({slug}.html) | [📝 README]({slug}.md) |")
    lines.append("")
    lines.append("---")
    lines.append("")
    lines.append("## 📌 Notes")
    lines.append("")
    lines.append("- Each level page shows **Day 1–Day 24** as separate sections (no compounded day ranges).")
    lines.append("- Empty days mean no lesson detail was listed for that day in the Excel source.")
    lines.append("- Source of truth: `../Syllabus-update_rev7.xlsx`")
    lines.append("")
    return "\n".join(lines)


def root_readme_md(all_levels_info):
    lines = []
    lines.append('<div align="center">')
    lines.append('')
    lines.append('![Titan EDU Course Syllabus Explorer](assets/header.svg)')
    lines.append('')
    lines.append('# ✨ Titan EDU Course Syllabus Explorer (2026)')
    lines.append('')
    lines.append('**Interactive syllabus explorer + per-level day-by-day lesson plans**  ')
    lines.append('*Extracted from Excel · Built for teachers · Easy to browse on Web & GitHub*')
    lines.append('')
    lines.append('<p>')
    lines.append('  <img alt="Levels" src="https://img.shields.io/badge/Levels-16-4f46e5?style=for-the-badge" />')
    lines.append('  <img alt="Days" src="https://img.shields.io/badge/Days-Day%201--24-0f766e?style=for-the-badge" />')
    lines.append('  <img alt="Format" src="https://img.shields.io/badge/Format-Web%20%2B%20Markdown-f59e0b?style=for-the-badge" />')
    lines.append('  <img alt="Source" src="https://img.shields.io/badge/Source-Excel-16a34a?style=for-the-badge" />')
    lines.append('</p>')
    lines.append('')
    lines.append('<p>')
    lines.append('  <a href="index.html"><b>🌐 Open Main Explorer</b></a> ·')
    lines.append('  <a href="levels/index.html"><b>📚 Browse Level Pages</b></a> ·')
    lines.append('  <a href="levels/README.md"><b>🗂️ Level Index (Markdown)</b></a>')
    lines.append('</p>')
    lines.append('')
    lines.append('</div>')
    lines.append('')
    lines.append('---')
    lines.append('')
    lines.append("## 🚀 What's Inside")
    lines.append('')
    lines.append('| | Feature | Description |')
    lines.append('|---|---|---|')
    lines.append('| 🧭 | **Main Explorer** | `index.html` — interactive Course Explorer + Curriculum Overview |')
    lines.append('| 📅 | **Day-by-Day Pages** | One page per level, each showing **Day 1–Day 24** separately |')
    lines.append('| 📝 | **Markdown READMEs** | One Markdown syllabus per level for easy reading on GitHub |')
    lines.append('| 📊 | **Excel Source** | `Syllabus-update_rev7.xlsx` is the source of truth |')
    lines.append('| ⚙️ | **Generator Script** | Regenerates HTML/MD/JSON from Excel in one command |')
    lines.append('')
    lines.append('---')
    lines.append('')
    lines.append('## 🗺️ Levels (All Courses)')
    lines.append('')
    lines.append('> Each level has its own web page and Markdown README with full Day 1–24 details.')
    lines.append('')
    lines.append('| Level | Days | Items | Web Page | Markdown |')
    lines.append('|---|---:|---:|---|---|')
    for info in all_levels_info:
        name = info["name"]
        slug = slugify(name)
        lines.append(f"| {name} | {info['days']} | {info['items']} | [Open](levels/{slug}.html) | [README](levels/{slug}.md) |")
    lines.append('')
    lines.append('---')
    lines.append('')
    lines.append('## 🧩 Project Structure')
    lines.append('')
    lines.append('```text')
    lines.append('.')
    lines.append('├── index.html                  # Main interactive syllabus explorer')
    lines.append('├── Syllabus-update_rev7.xlsx   # Excel source data')
    lines.append('├── generate_level_pages.py     # Regenerates HTML/Markdown/JSON from Excel')
    lines.append('├── assets/')
    lines.append('│   └── header.svg              # Animated README header')
    lines.append('└── levels/')
    lines.append('    ├── index.html              # Level detail landing page')
    lines.append('    ├── README.md               # Level index (Markdown)')
    lines.append('    ├── syllabus-data.json      # Extracted structured data')
    lines.append('    ├── <level>.html            # Per-level day-by-day web page')
    lines.append('    └── <level>.md              # Per-level day-by-day Markdown README')
    lines.append('```')
    lines.append('')
    lines.append('---')
    lines.append('')
    lines.append('## ⚙️ Regenerate From Excel')
    lines.append('')
    lines.append('When `Syllabus-update_rev7.xlsx` is updated, regenerate everything:')
    lines.append('')
    lines.append('```powershell')
    lines.append('py -3 -m pip install openpyxl')
    lines.append('py -3 generate_level_pages.py')
    lines.append('```')
    lines.append('')
    lines.append('**This regenerates:**')
    lines.append('- `levels/*.html`')
    lines.append('- `levels/*.md`')
    lines.append('- `levels/README.md`')
    lines.append('- `levels/syllabus-data.json`')
    lines.append('- `README.md`')
    lines.append('')
    lines.append('---')
    lines.append('')
    lines.append('## 📌 Notes')
    lines.append('')
    lines.append('- Every level is displayed as **Day 1–Day 24** (separate sections, no compounded day ranges).')
    lines.append('- Empty days mean no lesson detail was listed for that day in the Excel source.')
    lines.append('- The generator preserves the original Excel content (including typos/format variations) for accuracy.')
    lines.append('')
    lines.append('<div align="center">')
    lines.append('')
    lines.append('### 🌟 Built for Titan EDU')
    lines.append('')
    lines.append('*Clear plans. Better classes. One level at a time.*')
    lines.append('')
    lines.append('</div>')
    lines.append('')
    return "\n".join(lines)


def main():
    wb = load_workbook(WB_PATH)
    os.makedirs(OUT_DIR, exist_ok=True)

    available = [n for n in LEVEL_SHEETS if n in wb.sheetnames]
    all_levels_info = []

    # Parse all first
    parsed = {}
    for name in available:
        parsed[name] = parse_sheet(wb[name])

    # Generate per-level pages
    for i, name in enumerate(available):
        prev_name = available[i - 1] if i > 0 else None
        next_name = available[i + 1] if i < len(available) - 1 else None
        data = parsed[name]
        meta = gather_meta(data["meta"], data["headers"])
        html_out = page_html(name, data, prev_name, next_name, available)
        out_path = os.path.join(OUT_DIR, slugify(name) + ".html")
        with open(out_path, "w", encoding="utf-8") as f:
            f.write(html_out)

        # per-level markdown README
        md_out = level_readme_md(name, data, prev_name, next_name, available)
        md_path = os.path.join(OUT_DIR, slugify(name) + ".md")
        with open(md_path, "w", encoding="utf-8") as f:
            f.write(md_out)

        days_count = len([d for d in data["days"] if d["day"] > 0])
        items_count = sum(len(d["items"]) for d in data["days"])
        all_levels_info.append({"name": name, "days": days_count, "items": items_count, "meta": meta})
        print(f"wrote {out_path} ({days_count} days, {items_count} items) + md")

    # Generate index
    idx = index_page(all_levels_info)
    with open(os.path.join(OUT_DIR, "index.html"), "w", encoding="utf-8") as f:
        f.write(idx)
    print(f"wrote {os.path.join(OUT_DIR, 'index.html')}")

    # levels README
    levels_md = levels_index_md(all_levels_info)
    with open(os.path.join(OUT_DIR, "README.md"), "w", encoding="utf-8") as f:
        f.write(levels_md)
    print(f"wrote {os.path.join(OUT_DIR, 'README.md')}")

    # root README
    root_md = root_readme_md(all_levels_info)
    with open("README.md", "w", encoding="utf-8") as f:
        f.write(root_md)
    print("wrote README.md")

    # also write a json dump for reference
    dump = {}
    for name in available:
        dump[name] = parsed[name]
    with open(os.path.join(OUT_DIR, "syllabus-data.json"), "w", encoding="utf-8") as f:
        json.dump(dump, f, ensure_ascii=False, indent=2)
    print(f"wrote {os.path.join(OUT_DIR, 'syllabus-data.json')}")
    print(f"Done: {len(available)} levels, {sum(i['days'] for i in all_levels_info)} day-sections, {sum(i['items'] for i in all_levels_info)} items.")


if __name__ == "__main__":
    main()
