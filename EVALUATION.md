# Submission-readiness evaluation

Date: 2026-12-11. Version: 1.0.0. This is a local synthetic evaluation, not an official result or base-Agent comparison.

## Methods and actual findings

Executed `python scripts/selfcheck.py --out <evaluation-directory>` with Python 3.12.3, lxml 6.2.1, Pillow 13.0.0, LibreOffice 24.2.7.2, Poppler and Noto Sans CJK SC. The final run completed **30/30 behavioral checks in 10.755 seconds**. This duration measures deterministic local helper execution, not total Agent work, production latency or efficiency gain.

| Check family | Actual evidence |
|---|---|
| Generate | Four native slides, exact count, four native speaker-note bodies, real master/layout/theme parts, editable table and data chart |
| Source and numeric integrity | Original source excerpts found; chart cache equals embedded worksheet cells; incorrect source number and arithmetic rejected |
| Local edit | One selected title changed; exactly `ppt/slides/ebs_slide3.xml` changed; all other package parts identical |
| Rendered edit preservation | Real PNG hashes identical on untouched slides 1, 2 and 4; only slide 3 image changes |
| Adaptation | Actual starting deck mapped slide by slide to target template; required synthetic text preserved; target master/layout/theme bytes unchanged; all four rendered PNGs match the reference content/layout |
| Clone dependencies | Two cloned chart slides receive independent mutable chart and embedded worksheet parts; all relationships resolve |
| Export | Actual LibreOffice PDF, four page PNGs, expected text extracted from correct pages, no final font substitution; additional Chinese/source-image case exported |
| Image and typography | Original source bitmap bytes retained; Chinese caption remains native text and renders; complete four-sided figure border viewed |
| Reproducibility | Rebuilding identical slide plan produces identical PPTX SHA-256, including the embedded spreadsheet |
| Failure behavior | Wrong quote, unknown source, wrong arithmetic, incorrect page count/time sum, omitted adaptation page, wrong edit selector, chart data drift and missing original contract field are detected |

The created deck was inspected at presentation scale on all four pages. The changed title page and Chinese/image page were separately viewed. Final adaptation pages are pixel-identical to the inspected create pages; untouched edit pages are pixel-identical as listed above. The added notes-master relationship was followed by a complete rerun; final preview hashes were compared to the inspected version. No unresolved critical defect was identified in these examples.

## Defects corrected before submission

- Corrected a helper XML argument collision found by executing the minimum example.
- Corrected the DrawingML table graphic-data URI: initial XML existed but the actual PDF showed no table. Re-rendered and visually confirmed all cells.
- Replaced the **self-authored example's** unavailable font with installed Noto Sans CJK SC. Runtime tools still preserve user template fonts and report substitutions instead of silently rewriting them.
- Made embedded spreadsheet ZIP timestamps deterministic for reproducible PPTX hashes.
- Changed PDF text probes to check individual text lines; two-column reading order otherwise produced false missing-text warnings. These probes remain diagnostic, not visual certification.
- Added a real native notes master and theme relationship when the input lacks one.

## Comparison and remaining limits

The research comparison is qualitative, against PPTAgent's reference-schema/edit workflow, AutoPresent's program interfaces/render refinement, assertion-evidence presentation practice and native Office standards. See `references/research.md`. Those papers' scores and our test counts are not comparable. The official model, hidden inputs and baseline runs were unavailable locally; no official quality/efficiency improvement is claimed.

The synthetic materials have straightforward evidence and templates. They do not establish scientific judgement on unseen experimental, review or theoretical papers. Complex equations/SmartArt/animation, unusual chart types, arbitrary templates, OCR quality and proprietary font parity remain dependent on actual inputs and available native tools. Bounds/overflow checks are heuristic; one long title warning was visually checked and fits. A scientific/visual Agent review is still required.

Conclusion: ready for one formal submission within the selected native-slide/evidence/edit scope, with these limitations disclosed. Formal results must be recorded separately after platform evaluation. Do not spend additional attempts without a concrete correction and fresh evaluation.
