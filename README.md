# Flower Tracker

A local, editable dahlia tracker project for the 2026 collection.

The spreadsheet files in `data/source/` are the source of truth. The static catalog in `public/` is generated from the workbook so it can be browsed, shared as a folder, printed, or saved as a PDF.

## Source files

Copied from the Desktop without modifying the originals:

- `data/source/Halle_Dahlia_Flower_Tracker_2026.xlsx`
- `data/source/Halle_Dahlia_Flower_Tracker_2026.csv`
- `data/source/Halle_Dahlia_Flower_Tracker_2026_with_images.xlsx`

Use `Halle_Dahlia_Flower_Tracker_2026_with_images.xlsx` for rebuilds because it contains the embedded flower photos.

## Rebuild the catalog

From this project folder:

```bash
python3 scripts/build_catalog.py
```

The script uses `openpyxl` plus the Python standard library. It extracts tracker rows to `public/data/flowers.json`, saves embedded photos into `public/assets/flowers/`, and regenerates `public/index.html` plus `public/styles.css`.

## View it

```bash
open public/index.html
```

No web server, package manager, remote fonts, CDN, or network access is required.

## Print or save as PDF

Open `public/index.html`, click **Print / Save PDF**, then choose either a printer or **Save as PDF** from the print dialog.

The print stylesheet is tuned for letter-size pages with half-inch margins, photo cards that avoid page breaks, repeated table headers, and screen controls hidden from print.

## Notes

- Image-to-flower matching is based on the embedded image anchor row in the worksheet.
- If a row has no anchored image, the catalog shows a quiet placeholder and leaves the JSON `image` value as `null`.
- Workbook text is treated as plain data only.
