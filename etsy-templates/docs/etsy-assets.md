# Etsy listing assets (Phase 4)

Everything in `listings/` is generated from the real built files:

```
python src/build.py --no-com          # or full build on Windows
python src/build_bundles.py
python src/listing_assets.py          # images for the 22 templates
python -c "import sys; sys.path.insert(0,'src'); import listing_assets as A, build_bundles as B; [A.bundle_images(k) for k in B.BUNDLES]"
python src/listing_json.py            # listing.json files + listings/overview.csv
```

## Images
- 2700 x 2025 px (4:3), JPG quality 88, sRGB. Shortest side >= 2000 px.
- Templates: 6-7 images (cover, 2-3 captioned screenshots, what's included, compatibility,
  user guide). Bundles: 4-7 images built from the templates' screenshots.
- Kept at 9 or fewer per listing so they fit whether Etsy's current limit is 10 or 20.
  Etsy's help page could not be read from this environment: check the current limit and
  recommended size before uploading.
- Screenshots are real renders of the workbook (LibreOffice). For fidelity with Excel:
  - fonts: Gelasio is installed as the substitute for Georgia (same metrics) and Liberation
    Sans for Arial (`~/.config/fontconfig/fonts.conf`);
  - the intentional `#N/A` chart-helper cells are blanked in the render copy so line
    charts show gaps, as in Excel.
- No mockups or AI-generated imagery. Text overlays (titles, benefits) sit on real screenshots.

## listing.json
- `title` <= 140 chars, keywords first; `tags` exactly 13, <= 20 chars (checked by
  `src/listing_meta.py` and the tests).
- `description` contains `{{AI_DISCLOSURE}}`: Ricardo writes that line before publishing.
- `taxonomy_id`, `who_made`, `when_made` are confirmed against the Etsy Open API v3 in Phase 5.
- `files`: templates upload 4 files (.xlsm, .xlsx, guide, README); bundles upload 1 ZIP.
  Etsy allows 5 files of up to 20 MB per listing.
