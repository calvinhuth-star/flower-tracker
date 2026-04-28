#!/usr/bin/env python3
"""Build a local static dahlia catalog from the editable Excel tracker.

The workbook is treated strictly as data. This script extracts table rows and
embedded worksheet images, then renders a polished static HTML catalog that can
be opened directly from disk and printed/saved to PDF.
"""

from __future__ import annotations

import json
import re
from datetime import date, datetime, time
from html import escape
from pathlib import Path
from typing import Any

import openpyxl

PROJECT_ROOT = Path(__file__).resolve().parents[1]
SOURCE_WORKBOOK = PROJECT_ROOT / "data" / "source" / "Halle_Dahlia_Flower_Tracker_2026_with_images.xlsx"
PUBLIC_DIR = PROJECT_ROOT / "public"
DATA_DIR = PUBLIC_DIR / "data"
IMAGE_DIR = PUBLIC_DIR / "assets" / "flowers"
JSON_OUT = DATA_DIR / "flowers.json"
HTML_OUT = PUBLIC_DIR / "index.html"
CSS_OUT = PUBLIC_DIR / "styles.css"

# Manually sourced images: row number -> filename in IMAGE_DIR
# These OVERRIDE XLSX-extracted thumbnails. Preserved across rebuilds.
# Add entries here when you source photos outside the workbook.
EXTRA_IMAGES: dict[int, str] = {
    3:  "row-03-penhill-watermelon.jpg",     # Floret library high-res
    6:  "row-06-sandia-pouffe.jpg",           # Floret library high-res
    9:  "row-09-boom-boom-white.jpg",         # Floret library high-res
    11: "row-11-sweet-nathalie.jpg",          # Floret library high-res
    12: "row-12-rocco.jpg",                   # Floret library high-res
    14: "row-14-black-satin.jpg",             # Floret library high-res
    16: "row-16-cafe-au-lait.jpg",            # Floret library high-res
    17: "row-17-cornel-bronze.jpg",           # Floret library high-res
    18: "row-18-fancy-pants.jpg",             # Floret library high-res
    20: "row-20-mexico.jpg",                  # Floret library high-res
    21: "row-21-ferncliff-copper.jpg",        # Floret library high-res
    22: "row-22-after-eight.jpg",             # web reference
    23: "row-23-mystic-spirit.jpg",           # web reference
    24: "row-24-waltzing-matilda.jpg",        # Floret library high-res
    25: "row-25-pooh.jpg",                    # Floret library high-res
}

TRACKER_SHEET = "Flower Tracker"
SUMMARY_SHEET = "Summary"
CARE_SHEET = "Care Calendar"

FIELD_ALIASES = {
    "label": "Tuber Code / Bulb Label",
    "variety": "Variety",
    "tag_name": "PDF / Tag Name",
    "status": "Status",
    "year": "Year",
    "bee_friendly": "Bee Friendly",
    "color": "Color",
    "form": "Form / Type",
    "bloom_size": "Bloom Size",
    "height": "Height",
    "confidence": "Research Confidence",
    "garden_bed": "Garden Bed",
    "planting_date": "Planting Date",
    "sprouted_date": "Sprouted Date",
    "pinched_date": "Pinched Date",
    "first_bloom": "First Bloom",
    "last_bloom": "Last Bloom",
    "stake_needed": "Stake Needed",
    "cut_flower": "Cut Flower",
    "tuber_count_fall": "Tuber Count Fall",
    "keep_divide_cull": "Keep / Divide / Cull",
    "notes": "Notes",
}

APPENDIX_COLUMNS = [
    "Tuber Code / Bulb Label",
    "Variety",
    "Status",
    "Year",
    "Bee Friendly",
    "Color",
    "Form / Type",
    "Bloom Size",
    "Height",
    "Research Confidence",
    "Stake Needed",
    "Cut Flower",
    "Notes",
]


def slugify(value: str) -> str:
    value = value.lower().strip()
    value = re.sub(r"[^a-z0-9]+", "-", value)
    return value.strip("-") or "flower"


def clean_value(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.isoformat(timespec="minutes")
    text = str(value).strip()
    return text if text else None


def text(value: Any, fallback: str = "") -> str:
    value = clean_value(value)
    return fallback if value is None else str(value)


def detect_image_extension(data: bytes) -> str:
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        return ".png"
    if data.startswith(b"\xff\xd8\xff"):
        return ".jpg"
    if data.startswith(b"GIF87a") or data.startswith(b"GIF89a"):
        return ".gif"
    if data.startswith(b"RIFF") and data[8:12] == b"WEBP":
        return ".webp"
    return ".bin"


def worksheet_image_row(image: Any) -> int | None:
    try:
        return int(image.anchor._from.row) + 1
    except Exception:
        return None


def extract_images(ws: Any, row_names: dict[int, str]) -> dict[int, str]:
    IMAGE_DIR.mkdir(parents=True, exist_ok=True)
    preserved = set(EXTRA_IMAGES.values())
    for old_image in IMAGE_DIR.iterdir():
        if old_image.is_file() and old_image.name not in preserved:
            old_image.unlink()

    images_by_row: dict[int, str] = {}
    row_collision_count: dict[int, int] = {}

    for image in getattr(ws, "_images", []):
        row = worksheet_image_row(image)
        if row is None:
            continue
        try:
            data = image._data()
        except Exception:
            continue
        ext = detect_image_extension(data)
        row_collision_count[row] = row_collision_count.get(row, 0) + 1
        suffix = "" if row_collision_count[row] == 1 else f"-{row_collision_count[row]}"
        name_seed = row_names.get(row, f"row-{row:02d}")
        filename = f"row-{row:02d}-{slugify(name_seed)}{suffix}{ext}"
        out_path = IMAGE_DIR / filename
        out_path.write_bytes(data)
        images_by_row.setdefault(row, f"assets/flowers/{filename}")

    # Merge manually sourced images — these OVERRIDE XLSX thumbnails if the file exists.
    for extra_row, extra_filename in EXTRA_IMAGES.items():
        if (IMAGE_DIR / extra_filename).exists():
            images_by_row[extra_row] = f"assets/flowers/{extra_filename}"

    return images_by_row


def load_tracker(wb: Any) -> tuple[list[dict[str, Any]], int]:
    ws = wb[TRACKER_SHEET]
    headers = [text(cell.value, f"Column {idx}") for idx, cell in enumerate(ws[1], start=1)]

    row_names: dict[int, str] = {}
    raw_rows: list[tuple[int, dict[str, Any]]] = []
    for excel_row in range(2, ws.max_row + 1):
        values = [clean_value(ws.cell(excel_row, col).value) for col in range(1, ws.max_column + 1)]
        row = dict(zip(headers, values))
        meaningful_values = [v for key, v in row.items() if key != "Image" and v is not None]
        if not meaningful_values:
            continue
        variety = text(row.get("Variety"), text(row.get("PDF / Tag Name"), text(row.get("Tuber Code / Bulb Label"), f"Row {excel_row}")))
        row_names[excel_row] = variety
        raw_rows.append((excel_row, row))

    images_by_row = extract_images(ws, row_names)

    records: list[dict[str, Any]] = []
    for excel_row, raw in raw_rows:
        record = {
            "row": excel_row,
            "image": images_by_row.get(excel_row),
            "fields": raw,
        }
        for alias, header in FIELD_ALIASES.items():
            record[alias] = raw.get(header)
        records.append(record)

    return records, len(images_by_row)


def load_summary(wb: Any) -> list[dict[str, str]]:
    ws = wb[SUMMARY_SHEET]
    rows: list[dict[str, str]] = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        metric, value = (list(row) + [None, None])[:2]
        if metric is None and value is None:
            continue
        rows.append({"metric": text(metric), "value": text(value)})
    return rows


def load_care_calendar(wb: Any) -> list[dict[str, str]]:
    ws = wb[CARE_SHEET]
    headers = [text(c.value) for c in ws[1]]
    rows: list[dict[str, str]] = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        item = {headers[i]: text(value) for i, value in enumerate(row) if i < len(headers)}
        if any(item.values()):
            rows.append(item)
    return rows


def esc(value: Any, fallback: str = "") -> str:
    return escape(text(value, fallback))


def badge_class(value: Any) -> str:
    return slugify(text(value, "unknown"))


SUMMARY_SKIP_METRICS = {"image source"}


def render_summary(summary: list[dict[str, str]]) -> str:
    cards = []
    for item in summary:
        if item['metric'].strip().lower() in SUMMARY_SKIP_METRICS:
            continue
        cards.append(
            f"""<article class=\"summary-card\">
          <p>{esc(item['metric'])}</p>
          <strong>{esc(item['value'])}</strong>
        </article>"""
        )
    return "\n        ".join(cards)


def render_care_calendar(rows: list[dict[str, str]]) -> str:
    items = []
    for item in rows:
        items.append(
            f"""<article class=\"care-item\">
          <div class=\"care-timing\">{esc(item.get('Season / Timing'))}</div>
          <h3>{esc(item.get('Task'))}</h3>
          <p>{esc(item.get('Notes'))}</p>
        </article>"""
        )
    return "\n        ".join(items)


def render_flower_cards(records: list[dict[str, Any]]) -> str:
    cards = []
    for record in records:
        name = text(record.get("variety"), "Unnamed dahlia")
        image = record.get("image")
        image_html = (
            f'<img src="{esc(image)}" alt="{esc(name)} dahlia photo" loading="lazy">'
            if image
            else '<div class="image-placeholder" aria-label="No photo yet"><span>No photo yet</span></div>'
        )
        bee = text(record.get("bee_friendly"), "Unknown")
        status = text(record.get("status"), "Unknown")
        cards.append(
            f"""<article class=\"flower-card\">
          <div class=\"flower-photo\">{image_html}</div>
          <div class=\"flower-body\">
            <div class=\"flower-kicker\">{esc(record.get('label'), 'Unlabeled')}</div>
            <h3>{esc(name)}</h3>
            <div class=\"badge-row\">
              <span class=\"badge status-{badge_class(status)}\">{esc(status)}</span>
              <span class=\"badge bee-{badge_class(bee)}\">Bee friendly: {esc(bee)}</span>
              <span class=\"badge\">Confidence: {esc(record.get('confidence'), 'Unknown')}</span>
            </div>
            <dl class=\"flower-details\">
              <div><dt>Color</dt><dd>{esc(record.get('color'), 'To verify')}</dd></div>
              <div><dt>Form</dt><dd>{esc(record.get('form'), 'To verify')}</dd></div>
              <div><dt>Bloom</dt><dd>{esc(record.get('bloom_size'), 'To verify')}</dd></div>
              <div><dt>Height</dt><dd>{esc(record.get('height'), 'To verify')}</dd></div>
            </dl>
            <p class=\"notes\">{esc(record.get('notes'), 'No notes yet.')}</p>
          </div>
        </article>"""
        )
    return "\n        ".join(cards)


def render_appendix(records: list[dict[str, Any]]) -> str:
    header_html = "".join(f"<th>{esc(col)}</th>" for col in APPENDIX_COLUMNS)
    rows = []
    for record in records:
        fields = record["fields"]
        cells = "".join(f"<td>{esc(fields.get(col), '—')}</td>" for col in APPENDIX_COLUMNS)
        rows.append(f"<tr>{cells}</tr>")
    return f"""<table>
          <thead><tr>{header_html}</tr></thead>
          <tbody>{''.join(rows)}</tbody>
        </table>"""


def render_catalog_sections(records: list[dict[str, Any]]) -> str:
    owned = [r for r in records if text(r.get("status")).lower() == "owned"]
    wishlist = [r for r in records if text(r.get("status")).lower() == "wishlist"]
    sections = []
    if owned:
        sections.append(
            f"""<section id=\"owned\" class=\"catalog-section\" aria-labelledby=\"owned-title\">
      <div class=\"section-heading\">
        <p class=\"eyebrow\">Photo-forward view</p>
        <h2 id=\"owned-title\">Collection ({len(owned)} varieties)</h2>
      </div>
      <div class=\"flower-grid\">
        {render_flower_cards(owned)}
      </div>
    </section>"""
        )
    if wishlist:
        sections.append(
            f"""<section id=\"wishlist\" class=\"catalog-section wishlist-section\" aria-labelledby=\"wishlist-title\">
      <div class=\"section-heading\">
        <p class=\"eyebrow\">On the radar</p>
        <h2 id=\"wishlist-title\">Wishlist ({len(wishlist)} varieties)</h2>
      </div>
      <div class=\"flower-grid\">
        {render_flower_cards(wishlist)}
      </div>
    </section>"""
        )
    return "\n\n    ".join(sections)


def render_html(records: list[dict[str, Any]], summary: list[dict[str, str]], care_rows: list[dict[str, str]], image_count: int) -> str:
    generated = date.today().strftime("%B %-d, %Y")
    owned = sum(1 for r in records if text(r.get("status")).lower() == "owned")
    wishlist = sum(1 for r in records if text(r.get("status")).lower() == "wishlist")
    return f"""<!doctype html>
<html lang=\"en\">
<head>
  <meta charset=\"utf-8\">
  <meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">
  <title>Flower Tracker — Dahlia Collection 2026</title>
  <link rel=\"stylesheet\" href=\"styles.css\">
</head>
<body>
  <nav class=\"screen-controls\" aria-label=\"Catalog controls\">
    <a href=\"#owned\">Collection</a>
    <a href=\"#wishlist\">Wishlist</a>
    <a href=\"#care\">Care Calendar</a>
    <a href=\"#appendix\">Table Appendix</a>
    <button type=\"button\" onclick=\"window.print()\">Print / Save PDF</button>
  </nav>

  <header class=\"cover\">
    <p class=\"eyebrow\">Dahlia Collection 2026</p>
    <h1>Flower Tracker</h1>
    <p class=\"lede\">A local, printable botanical catalog generated from the editable spreadsheet source of truth.</p>
    <div class=\"cover-meta\">
      <span>Generated {escape(generated)}</span>
      <span>{len(records)} varieties</span>
      <span>{owned} owned · {wishlist} wishlist</span>
      <span>{image_count} photos extracted</span>
    </div>
  </header>

  <main>
    <section class=\"summary-section\" aria-labelledby=\"summary-title\">
      <div class=\"section-heading\">
        <p class=\"eyebrow\">At a glance</p>
        <h2 id=\"summary-title\">Collection Summary</h2>
      </div>
      <div class=\"summary-grid\">
        {render_summary(summary)}
      </div>
    </section>

    {render_catalog_sections(records)}

    <section id=\"care\" class=\"care-section\" aria-labelledby=\"care-title\">
      <div class=\"section-heading\">
        <p class=\"eyebrow\">Growing rhythm</p>
        <h2 id=\"care-title\">Care Calendar</h2>
      </div>
      <div class=\"care-grid\">
        {render_care_calendar(care_rows)}
      </div>
    </section>

    <section id=\"appendix\" class=\"appendix-section\" aria-labelledby=\"appendix-title\">
      <div class=\"section-heading\">
        <p class=\"eyebrow\">Compact reference</p>
        <h2 id=\"appendix-title\">Table Appendix</h2>
      </div>
      <div class=\"table-wrap\">
        {render_appendix(records)}
      </div>
    </section>
  </main>
</body>
</html>
"""


def write_css() -> None:
    CSS_OUT.write_text(
        r""":root {
  --cream: #f8f1e6;
  --paper: #fffaf1;
  --leaf: #1f4a36;
  --leaf-dark: #143326;
  --sage: #9aa98a;
  --sage-soft: #dfe5d4;
  --dahlia: #c8647c;
  --blush: #f0c7c6;
  --clay: #b86548;
  --gold: #c69a3b;
  --ink: #24302a;
  --muted: #69756d;
  --line: rgba(31, 74, 54, 0.18);
  --shadow: 0 24px 70px rgba(20, 51, 38, 0.14);
}

* { box-sizing: border-box; }
html { scroll-behavior: smooth; }
body {
  margin: 0;
  color: var(--ink);
  background:
    radial-gradient(circle at top left, rgba(240, 199, 198, 0.48), transparent 28rem),
    linear-gradient(135deg, var(--cream), #f3e4d0 52%, #e7dcc5);
  font-family: ui-serif, Georgia, Cambria, "Times New Roman", serif;
  line-height: 1.5;
}

body::before {
  content: "";
  position: fixed;
  inset: 0;
  pointer-events: none;
  background-image:
    linear-gradient(rgba(31, 74, 54, 0.045) 1px, transparent 1px),
    linear-gradient(90deg, rgba(31, 74, 54, 0.035) 1px, transparent 1px);
  background-size: 34px 34px;
  mix-blend-mode: multiply;
}

.screen-controls {
  position: sticky;
  top: 0;
  z-index: 10;
  display: flex;
  justify-content: center;
  gap: 0.65rem;
  padding: 0.75rem;
  background: rgba(248, 241, 230, 0.86);
  backdrop-filter: blur(12px);
  border-bottom: 1px solid var(--line);
  font-family: ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
}

.screen-controls a,
.screen-controls button {
  border: 1px solid rgba(31, 74, 54, 0.22);
  border-radius: 999px;
  color: var(--leaf-dark);
  background: rgba(255, 250, 241, 0.86);
  padding: 0.55rem 0.9rem;
  font: inherit;
  text-decoration: none;
  cursor: pointer;
}

.screen-controls button {
  color: white;
  background: var(--leaf);
  border-color: var(--leaf);
}

.cover,
main {
  width: min(1180px, calc(100% - 2rem));
  margin-inline: auto;
}

.cover {
  min-height: 72vh;
  display: grid;
  align-content: center;
  padding: 7rem 0 4rem;
  position: relative;
}

.cover::after {
  content: "✽";
  position: absolute;
  right: 3vw;
  top: 18vh;
  color: rgba(200, 100, 124, 0.18);
  font-size: clamp(9rem, 21vw, 18rem);
  line-height: 1;
}

.eyebrow {
  margin: 0 0 0.8rem;
  color: var(--clay);
  font-family: ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  font-size: 0.78rem;
  font-weight: 750;
  letter-spacing: 0.18em;
  text-transform: uppercase;
}

h1,
h2,
h3,
p { margin-top: 0; }
h1 {
  max-width: 9ch;
  margin-bottom: 1rem;
  color: var(--leaf-dark);
  font-size: clamp(4.6rem, 15vw, 12rem);
  line-height: 0.82;
  letter-spacing: -0.08em;
}

.lede {
  max-width: 44rem;
  color: var(--leaf);
  font-size: clamp(1.15rem, 2.4vw, 1.75rem);
}

.cover-meta {
  display: flex;
  flex-wrap: wrap;
  gap: 0.75rem;
  margin-top: 1.75rem;
  font-family: ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
}

.cover-meta span {
  border: 1px solid var(--line);
  border-radius: 999px;
  background: rgba(255, 250, 241, 0.72);
  padding: 0.58rem 0.85rem;
}

section {
  margin: 0 0 5rem;
  page-break-inside: avoid;
}

.section-heading {
  display: flex;
  justify-content: space-between;
  align-items: end;
  gap: 1rem;
  margin-bottom: 1.4rem;
  border-bottom: 1px solid var(--line);
}

.section-heading h2 {
  margin-bottom: 0.55rem;
  color: var(--leaf-dark);
  font-size: clamp(2rem, 5vw, 4.2rem);
  line-height: 0.95;
  letter-spacing: -0.045em;
}

.summary-grid {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(170px, 1fr));
  gap: 1rem;
}

.summary-card,
.care-item,
.flower-card {
  border: 1px solid var(--line);
  background: rgba(255, 250, 241, 0.78);
  box-shadow: var(--shadow);
}

.summary-card {
  border-radius: 28px;
  padding: 1.15rem;
}

.summary-card p {
  margin-bottom: 0.4rem;
  color: var(--muted);
  font-family: ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  font-size: 0.84rem;
}

.summary-card strong {
  color: var(--leaf-dark);
  font-size: 2.45rem;
  line-height: 1;
}

.flower-grid {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(300px, 1fr));
  gap: 1.35rem;
}

.flower-card {
  display: grid;
  grid-template-rows: 280px 1fr;
  overflow: hidden;
  border-radius: 34px;
  break-inside: avoid;
}

.flower-photo {
  position: relative;
  overflow: hidden;
  background: linear-gradient(135deg, var(--sage-soft), var(--blush));
}

.flower-photo img {
  width: 100%;
  height: 100%;
  display: block;
  object-fit: cover;
}

.image-placeholder {
  height: 100%;
  display: grid;
  place-items: center;
  color: rgba(31, 74, 54, 0.58);
  font-family: ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  font-weight: 700;
  letter-spacing: 0.08em;
  text-transform: uppercase;
}

.flower-body { padding: 1.15rem; }
.flower-kicker {
  color: var(--clay);
  font-family: ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  font-size: 0.76rem;
  font-weight: 800;
  letter-spacing: 0.14em;
  text-transform: uppercase;
}

.flower-card h3 {
  margin: 0.2rem 0 0.75rem;
  color: var(--leaf-dark);
  font-size: 1.8rem;
  line-height: 1;
}

.badge-row {
  display: flex;
  flex-wrap: wrap;
  gap: 0.42rem;
  margin-bottom: 0.95rem;
}

.badge {
  border-radius: 999px;
  background: var(--sage-soft);
  color: var(--leaf-dark);
  padding: 0.28rem 0.52rem;
  font-family: ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  font-size: 0.72rem;
  font-weight: 700;
}

.status-owned { background: #dfead2; }
.status-wishlist { background: #f3d7a3; }
.wishlist-section { border-top: 2px dashed var(--sage); padding-top: 1.5rem; }
.wishlist-section .section-heading h2::after { content: ' ✦'; opacity: 0.4; font-size: 0.7em; }
.bee-yes { background: var(--blush); }
.bee-no { background: #e8e0d2; }
.bee-maybe { background: #fef3c0; color: #78350f; }

.flower-details {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 0.65rem 0.9rem;
  margin: 0 0 1rem;
}

.flower-details div {
  border-top: 1px solid var(--line);
  padding-top: 0.45rem;
}

.flower-details dt {
  color: var(--muted);
  font-family: ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  font-size: 0.7rem;
  font-weight: 800;
  letter-spacing: 0.1em;
  text-transform: uppercase;
}

.flower-details dd {
  margin: 0.12rem 0 0;
  color: var(--ink);
}

.notes {
  margin: 0;
  color: var(--muted);
  font-size: 0.94rem;
}

.care-grid {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
  gap: 1rem;
}

.care-item {
  border-radius: 26px;
  padding: 1.05rem;
  break-inside: avoid;
}

.care-timing {
  color: var(--dahlia);
  font-family: ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  font-size: 0.78rem;
  font-weight: 850;
  letter-spacing: 0.1em;
  text-transform: uppercase;
}

.care-item h3 {
  margin: 0.3rem 0 0.45rem;
  color: var(--leaf-dark);
}

.care-item p { margin-bottom: 0; color: var(--muted); }

.table-wrap {
  overflow-x: auto;
  border: 1px solid var(--line);
  border-radius: 24px;
  background: rgba(255, 250, 241, 0.82);
}

table {
  width: 100%;
  border-collapse: collapse;
  font-family: ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  font-size: 0.84rem;
}

th,
td {
  padding: 0.7rem 0.8rem;
  text-align: left;
  vertical-align: top;
  border-bottom: 1px solid var(--line);
}

th {
  color: white;
  background: var(--leaf);
  font-size: 0.72rem;
  letter-spacing: 0.08em;
  text-transform: uppercase;
}

tbody tr:nth-child(even) { background: rgba(223, 229, 212, 0.36); }

@media (max-width: 720px) {
  .screen-controls { overflow-x: auto; justify-content: start; }
  .cover { min-height: 56vh; padding-top: 4rem; }
  .flower-grid { grid-template-columns: 1fr; }
  .flower-card { grid-template-rows: 240px 1fr; }
  .section-heading { display: block; }
}

@page {
  size: letter;
  margin: 0.5in;
}

@media print {
  :root { --shadow: none; }
  html { scroll-behavior: auto; }
  body {
    background: white;
    color: #1d241f;
    font-size: 10.5pt;
  }
  body::before,
  .screen-controls { display: none !important; }
  .cover,
  main {
    width: 100%;
    margin: 0;
  }
  .cover {
    min-height: auto;
    padding: 0 0 0.35in;
    page-break-after: always;
  }
  .cover::after { display: none; }
  h1 { font-size: 58pt; letter-spacing: -0.06em; }
  .lede { font-size: 14pt; }
  section { margin-bottom: 0.35in; page-break-inside: auto; }
  .summary-grid { grid-template-columns: repeat(4, 1fr); gap: 0.1in; }
  .summary-card,
  .care-item,
  .flower-card,
  .table-wrap {
    background: white;
    border-color: #cfd8cb;
    box-shadow: none;
  }
  .flower-grid { grid-template-columns: repeat(2, 1fr); gap: 0.15in; }
  .flower-card {
    grid-template-rows: 2.45in 1fr;
    border-radius: 14pt;
    page-break-inside: avoid;
    break-inside: avoid;
  }
  .flower-card h3 { font-size: 17pt; }
  .flower-body { padding: 0.12in; }
  .flower-details { gap: 0.06in 0.1in; }
  .notes { font-size: 8.8pt; }
  .care-grid { grid-template-columns: repeat(2, 1fr); gap: 0.12in; }
  .appendix-section { page-break-before: always; }
  .table-wrap { overflow: visible; border-radius: 0; }
  table { font-size: 7.5pt; }
  thead { display: table-header-group; }
  tr { page-break-inside: avoid; }
  th, td { padding: 0.08in; }
  a { color: inherit; text-decoration: none; }
}
""".strip()
        + "\n",
        encoding="utf-8",
    )


def main() -> None:
    if not SOURCE_WORKBOOK.exists():
        raise FileNotFoundError(f"Missing source workbook: {SOURCE_WORKBOOK}")

    DATA_DIR.mkdir(parents=True, exist_ok=True)
    PUBLIC_DIR.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.load_workbook(SOURCE_WORKBOOK, data_only=True)
    for required_sheet in (TRACKER_SHEET, SUMMARY_SHEET, CARE_SHEET):
        if required_sheet not in wb.sheetnames:
            raise ValueError(f"Workbook missing required sheet: {required_sheet}")

    records, image_count = load_tracker(wb)
    summary = load_summary(wb)
    care_rows = load_care_calendar(wb)

    JSON_OUT.write_text(
        json.dumps(
            {
                "generated": date.today().isoformat(),
                "source": str(SOURCE_WORKBOOK.relative_to(PROJECT_ROOT)),
                "record_count": len(records),
                "image_count": image_count,
                "records": records,
                "summary": summary,
                "care_calendar": care_rows,
            },
            indent=2,
            ensure_ascii=False,
        )
        + "\n",
        encoding="utf-8",
    )
    write_css()
    HTML_OUT.write_text(render_html(records, summary, care_rows, image_count), encoding="utf-8")

    print(f"Wrote {JSON_OUT.relative_to(PROJECT_ROOT)} ({len(records)} records)")
    print(f"Extracted {image_count} images to {IMAGE_DIR.relative_to(PROJECT_ROOT)}")
    print(f"Wrote {HTML_OUT.relative_to(PROJECT_ROOT)} and {CSS_OUT.relative_to(PROJECT_ROOT)}")


if __name__ == "__main__":
    main()
