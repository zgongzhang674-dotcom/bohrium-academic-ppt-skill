# Interface for Evidence-bound Slides 2.0

Use Python 3.10 or later. Commands resolve scripts against the installed Skill directory. There is no required network service.

## Three commands

```bash
S=/skills/weekly-skill
python "$S/scripts/talk.py" prep
python "$S/scripts/talk.py" run --plan /app/work/brief.json
# Inspect the deck, all renders and source evidence, record actual observations, then
python "$S/scripts/talk.py" finish --status success
```

Each accepts --case /input/case.json --work /app/work --out /app/output. Use distinct case, work and output directories. Use an output folder dedicated to this case. The runner replaces its named reports and slide previews. It archives previous build assets under versions/<deck digest> before a rerun and compares parts and slides. Keep your input brief separate. Use --timeout 120 for individual Office and rasterization subprocesses and --dpi 110 for preview size. A case-specific --fields file on finish supplies overrides such as extra arrays, structured paths or status names. Never change the original identifier. Read the required types. The generic checkpoint cannot predict an arbitrary output schema.

## Short input written by the Agent

Start from the actual work order. SKILL.md gives a one-page syntax illustration. examples/roundtrip.py builds a complete synthetic three-mode example, including review-pending checkpoints.

| Key | Meaning |
|---|---|
| mode, base | create or adapt uses the actual target template. edit uses the actual starting file |
| sources | Object mapping unique ID to file path, or array of objects with id, path, optional sha256 |
| total_slides, duration_seconds | Count including cover. Use seconds on all new pages. For local edits, provide timings for all slides in order |
| layout, style | Default 1-based layout and optional font, ink, accent, second, muted, point_size, body_size, caption_size. Use actual template colors in six hex digits. Supplied template overrides defaults |
| slides | All target pages in order, except local edits which list only the edited pages |
| starting_deck, strict_transfer | For adaptation. Supplying from_slide or take enables strict tracking by default |
| change_reason, previous_map | State why. An optional previous content-map.json in edit mode must match all original slide XML hashes |

Per slide, supply a role, supported title or claim, evidence, seconds and spoken notes. Use a stable id or let the compiler number the pages. Include audience, uncertainty, qualifications and original field names where required. title fills the actual heading placeholder. In a migration, set claim and omit title when copying the original title. Pick layout or clone_slide (1-based) from the inventory. Clones already contain original content. Edit or remove sample objects explicitly. Override title_idx, body_idx or area if there are multiple columns or branding. The area is [left, top, width, height] in inches. An absent idx on a title means 0. Template slots may inherit their geometry. Check the actual result against the source. New slides leave sample date fields blank. Set any mandatory date explicitly. Preserve footers, page counters and other required marks.

For evidence, supply [source ID, one-based physical page, exact locator, short literal excerpt], or an object with source_id, page, locator, quote, kind, figure/cell location, qualification, uncertainty. PDF text normalization handles whitespace, compatibility ligatures and the mathematical minus sign. Spot-check column ordering and original glyphs. Use kind figure, equation, table, image or native_object when a quote is inappropriate. Anchors alone require visual verification.

**Data references.** "1.2" selects decimal token 2 of evidence entry 1 on this page, both one-based. For "Arm 4 18.30 7.60" token 1 is 4 and token 2 is 18.30. Use simple decimal or scientific notation. Do not index thousands separators, compound intervals, decimal commas, ranges or OCR noise without disambiguation. Check the actual selected token in value-bindings.json. A sign attached to a model label can be tokenized too. Match precision using number_format. Percent values already expressed on a 0–100 scale require a plain number format and a % caption, not a second multiplication by 100. Never turn missing into zero. Use explicit calculations with kind difference (a−b), relative_percent (100(a−b)/b) or ratio (a/b), operands as two decimal strings, result and optional tolerance. The calculation checks arithmetic only.

Use points as a short list of strings, or [heading, explanation] pairs. Use one main exhibit where helpful. Caption and speaker notes are distinct. share sets exhibit width as a fraction of the area when points accompany it. Use point_colors sparingly, keyed to the same groups as the illustration. Separate claims when a dense exhibit would force small type.

## Native operations

Use ops when the short input cannot express the requested change. New objects have box in inches, supplied font and colors where required. Select an existing object with exactly one of shape_id, unique name or placeholder_idx.

| op | Fields and checks |
|---|---|
| text | selector, text. Replaces the body using its first paragraph/run style |
| replace | selector, before, after, expected (default 1). Exact phrase across adjacent runs within a paragraph. Keep mixed notation intact |
| cell | table selector, 1-based row and column, exact before and after strings. May use ref for a plain numeric replacement |
| chart_value | selector, 1-based series and point, before and ref or after. Checks a single-sheet embedded vertical value range and both cached and stored values. Refuses formulas, ambiguous shared references and mismatches |
| remove | selector. Only for authorized deletions |
| textbox or shape | box, name, text, font_size, color, optional bold, align, fill, line, geometry. For a simple editable formula, replace text with runs such as [{"text":"x","italic":true},{"text":"i","script":"sub"}]. Use super for superscripts. Rich text is not a full equation editor |
| connector | points [x1,y1,x2,y2], optional color, width, arrow. Verify direction and endpoints |
| image | path for uncropped PNG, JPEG, TIFF or GIF, or crop ["source ID",page,[x0,y0,x1,y1]] in PDF points from top left. Include alt text and matching evidence. Check crop at presentation size |
| table | rectangular rows of strings or {"ref":"1.2","suffix":"%"}, optional widths as positive relative weights, right_cols as 1-based column numbers. Header and row colors can follow the template |
| chart | categories, series array of {name,refs} or {name,values}, chart_type column or line, colors, number_format, optional data_labels, gridlines, show_legend, axis_font_size and label_font_size. point_colors can highlight selected column categories. Keep zero baseline for magnitude comparisons. Preserve unsupported native charts |

Use exhibit for a single chart, table or image without specifying a box. For multiple exhibits use ops with deliberate placement. Provide source_note per exhibit or correction in the long format. The short compiler supplies it from the evidence. Attach a human-readable figure/table number and unit to the slide where allowed.

## Migration and evidence safeguards

One source page to one target is simplest. Supply from_slide with the actual one-based source index. For more control set take to a list, e.g. [{"slide":2,"ids":["3","7"],"boxes":{"7":[1,2,5,3]}}]. Omitted ids means all content objects. A region [x,y,w,h] scales source coordinates into that rectangle. Fit readable type and table rows manually when changing ratios. Transfer connected objects together. Set use_title or use_body false in a take to keep original formatting instead of using the target placeholder. Native charts retain their data dependencies. Original notes are prepended to supplied notes. exact_notes true suppresses extra source lines if exact preservation is mandatory. Old footer, header, date and numbering slots are not treated as body objects. Rebind required source citations to the actual target slots. Verify inherited master artwork, groups, hidden content and transitions separately.

Default strict transfer rejects missing body objects, slides or original note text. If the assignment explicitly allows semantic rewriting, supply strict_transfer false and coverage entries with source_slide, destinations (slide IDs), object details and source-to-target reasoning. An empty destination list requires authorized_omission. Confirm every required fact manually. External chart links, controls, complex animations, linked OLE, some grouped elements and unsupported media may require a native Office workflow. Do not flatten a slide to bypass a limitation.

## Outputs and recovery

A successful run writes actual presentation.pptx, preview/presentation.pdf, per-page slide-*.png, slide-plan.json, page-checks.json, content-map.json, value-bindings.json, change-log.json, structure-checks.json, render report, run.json, visual-review.json and provisional result.json. On a failed export the editable draft remains. Review all warnings. Finish validates page identities and asset digests, records contract-check.json and promotes reviewed results. Arbitrary output types or a nonstandard role taxonomy still require explicit case handling.

If a build fails, inspect work/last-error.json, correct just the faulty page or evidence and rerun. Lower-level fallbacks retain the long plan format, requiring explicit case_id, source array, slide ID, claim, timings, exact operation boxes and full evidence objects.

```bash
python "$S/scripts/deck.py" inspect FILE.pptx --out inventory.json
python "$S/scripts/workflow.py" extract FILE.pdf --out pages.json
python "$S/scripts/workflow.py" check-plan plan.json --out plan-check.json
python "$S/scripts/deck.py" build plan.json --out presentation.pptx
python "$S/scripts/deck.py" audit presentation.pptx --plan plan.json --out structure.json
python "$S/scripts/deck.py" diff before.pptx after.pptx --out diff.json
python "$S/scripts/render.py" presentation.pptx --out-dir preview
python "$S/scripts/workflow.py" check-result --case /input/case.json --result /app/output/result.json
```
