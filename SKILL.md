---
name: compile-expense-invoices-to-word
description: Compile Chinese reimbursement materials from a folder of PDF, JPG, JPEG, and PNG files into a clean, paginated Word document. Use when Codex needs to create 发票汇总、报销附件汇编、发票粘贴单 Word 版, or combine railway tickets, electronic invoices, ride-hailing invoices, and itinerary sheets into a legible .docx.
---

# Compile Expense Invoices to Word

Create an A4 Word reimbursement attachment optimized for printing. Prefer two ordinary items per page and four payment screenshots per page.

## Workflow

1. Inspect the input folder and list supported files in natural filename order. Ignore an existing output document and temporary files.
2. Identify duplicates before assembly. Treat visually identical PDF/image content as duplicates even when filenames differ; keep one unless the user asks otherwise.
3. Inspect each itinerary and hotel settlement page, and identify actual payment screenshots. Pass each confirmed payment screenshot by filename with `--payment-screenshot`. For itineraries and hotel settlement sheets with excess space below the last useful content, pass a reviewed crop boundary with `--crop-itinerary`. Build with `scripts/compile_invoices.py`:

   ```bash
   python3 scripts/compile_invoices.py INPUT_FOLDER OUTPUT.docx \
     --payment-screenshot '付款凭证.jpg' --crop-itinerary '通行费行程单.pdf' 1 0.42
   ```

   Use the bundled workspace Python runtime when the system Python lacks `python-docx`, `Pillow`, or `pypdfium2`.
4. Render the resulting DOCX with the available Documents skill and inspect every page. The script is a layout starting point, not a substitute for visual QA.
5. Correct problems and render again:
   - Rotate sideways or upside-down source pages.
   - Check the amount, fine print, seals, verification details and QR codes at actual A4 print size. Inspect every layout, especially four-up screenshots. If an individual source would be illegible, pass its filename with `--single-page` and render again.
   - Apply the same crop review to toll, metro, ride-hailing, and air itineraries. Preserve headings, all detail rows, totals, remarks, stamps, and verification codes. After the last relevant element, leave a small margin and remove only excess whitespace and nonessential running footers. Retain any footer with substantive or verification information. Review each page separately and leave compact pages intact.
   - For hotel settlement sheets (酒店结账单), preserve the stay details, charge and payment totals, remarks, terms, stamps, verification information, and signature field. Leave a small margin after the last relevant element, usually the signature field. Remove the excess below it and any nonessential running footer after reviewing that page. Preserve signed or otherwise substantive material near the bottom.
   - Fit cropped itineraries and hotel settlement sheets before deciding pagination. Prefer two usable items on one A4 page, stacked when that preserves more width. Use a full page when pairing makes fine print hard to read. Verify the last detail row, signature field where present, and bottom edge on every cropped page.
6. Verify that every non-duplicate source page appears exactly once, no item is clipped, and no blank page remains. Keep normal filename order within each group. Place payment screenshots after ordinary items. Verify each centered footer shows current page/total pages (for example, `1/5` through `5/5`) and leaves clear space below the ticket images.
7. Save the final `.docx` beside the source folder unless the user specifies another destination. Do not modify or rename source invoices.

## Script behavior

`scripts/compile_invoices.py` renders PDF pages at 300 DPI by default and trims only pure-white outer PDF margins with a safety buffer. It compares vertical and side-by-side layouts for successive ordinary items and uses the layout with the largest minimum print scale. If either item would fall below 70% of its single-page size, it tries the next pairing after placing the first item alone. This size comparison is a first pass; the rendered print-size review controls the final layout. Payment screenshots use two columns and two rows, with any remainder on the last page. All pages use native Word `PAGE` and `NUMPAGES` fields for the footer. If using a custom template, preserve its geometry and include the same page-number format. Options:

- `--title TEXT` to add a title page heading.
- `--payment-screenshot FILENAME` for each confirmed payment screenshot.
- `--crop-itinerary FILENAME PAGE BOTTOM_FRACTION` to retain the top portion of a reviewed itinerary or hotel settlement page. Repeat as needed. PAGE starts at 1, and the fraction is measured on the full upright source image before outer-margin trimming. Choose a boundary from each actual page. For rotated sources, use an upright derived copy before measuring.
- `--single-page FILENAME` for each source that needs a full page after review.
- `--one-per-page` to force one source page per Word page (`--no-pair-landscape` remains an alias).
- `--dpi NUMBER` to change PDF render resolution.
- `--keep-temp DIR` to preserve rendered page images for diagnosis.

## Judgment rules

- Prefer programmatic PDF rendering and DOCX generation over replaying Finder/Preview/Word clicks.
- Do not embed PDFs as opaque file icons. Render their visible pages into the document.
- Preserve originals. Work only on derived page images and the output document.
- Do not expose personal information found in invoices in summaries or logs.
- If the user provides a Word template, use its page size, margins, headers, and footer rather than the script defaults.
- Ask only when the requested ordering, grouping, or template would materially change the result and cannot be inferred from filenames or an example.
