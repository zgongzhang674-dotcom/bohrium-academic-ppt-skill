# Tool interface and plan format

All indices (`slide`, `layout`, `clone_slide`) are **1-based** inventory indices. `placeholder_idx` is the actual OOXML integer key, not an index in a list. `shape_id` is the exact string/number printed by `deck.py inspect`. New object `box` values are `[left, top, width, height]` in inches; inspect the deck dimensions first. No implicit 16:9 conversion is performed. Paths are resolved relative to the plan JSON file. Use absolute runtime paths when convenient.

## Commands

```bash
python scripts/deck.py inspect /input/artifacts/target-template.pptx --out /app/work/template.json
python scripts/workflow.py extract /input/paper.pdf --out /app/work/paper-pages.json
python scripts/workflow.py check-plan /app/output/slide-plan.json --out /app/work/plan-check.json
python scripts/deck.py build /app/output/slide-plan.json --out /app/output/presentation.pptx
python scripts/deck.py audit /app/output/presentation.pptx --plan /app/output/slide-plan.json --out /app/output/structure-checks.json
python scripts/render.py /app/output/presentation.pptx --out-dir /app/output/preview
python scripts/deck.py diff /app/output/versions/v1.pptx /app/output/presentation.pptx --out /app/output/iteration-diff.json
python scripts/workflow.py check-result --case /input/case.json --result /app/output/result.json
```

Resolve `scripts/` against the installed skill directory, not the current working directory. `build` performs mechanical plan and package checks before saving. On failure, it does not overwrite the last valid output. It writes content-map.json, change-log.json and structure-checks.json next to the new PPTX. Use a new version directory when retaining multiple builds.

## Top-level plan

Required: `case_id`, `mode` (`create`, `edit`, `adapt`), `base` (actual PPTX), `total_slides` (original required total), `sources` (`id`, `path`, optional checked `sha256`), `slides`.

Optional: `duration_seconds` (requires each planned slide's `seconds` to sum exactly), `change_reason`, and any task-specific coverage constraints. For adaptation, `base` is the target template; `starting_deck` must point to the actual source deck. `coverage` must include every original slide with `source_slide`, `destinations` and source-object/detail mapping. An empty destination requires `authorized_omission` explaining actual task permission. The helper checks slide-level completeness only; the Agent checks full object/information coverage.

Each slide needs `id`, `role`, `claim`, `evidence`, and `ops`. New/adapted slides also need `notes` and either `layout` (creates real slide placeholders from that layout) or `clone_slide` (duplicates an existing template slide and mutable dependents). New layout slides preserve layout/master graphics through inheritance. Cloned slides retain all original content until explicitly modified/removed. Edit mode uses `slide`; no slide reordering or global rewrite occurs. A local-edit plan can include only targeted slides; deliver a complete content map by merging unchanged source entries separately. Include existing notes verbatim if replacing notes, unless the task authorizes rewriting them.

Evidence entries: `source_id`, `locator`, and preferably a short checked `quote` plus actual PDF/deck `page`. The verifier normalizes whitespace, not wording. A visual source can instead have `kind: figure|image|equation|table|native_object`, crop/shape information and uncertainty; its pixels must be visually verified. Locator-only evidence is not automatically certified.

`calculations` optionally supports `{kind: difference|relative_percent|ratio, operands: ["a", "b"], result: "value", tolerance: "0.005"}` using decimal arithmetic. Difference means a−b; relative percent means 100(a−b)/b. Link operands to the relevant evidence. This check does not decide which comparison is scientifically appropriate.

## Operations

| `op` | Parameters | Result and boundary |
|---|---|---|
| `text` | selector + `text` | Replaces text body, retaining first paragraph/run formatting; unsuitable for mixed mathematical runs |
| `replace` | selector + `before`, `after`, optional `expected` default 1 | Exact phrase replacement, including phrases spanning runs; preserves surrounding run styles; aborts on wrong match count |
| `remove` | selector | Removes exactly one object, only when authorized |
| `textbox`, `shape` | `box`, `text`, optional `name`, `font`, `font_size`, `color`, `bold`, `align`, `fill`, `line`, `geometry` | Native editable text/shape. Explicit formatting only for new shapes; derive style from actual template |
| `image` | `box`, `path`, `source_note`, optional `alt`, `name` | Embeds actual PNG/JPEG/GIF/TIFF, fits entire image without crop; Pillow required |
| `table` | `box`, rectangular `rows`, `source_note`, optional font/style | Native editable table, preserves supplied cell strings; labels/units belong in cells or a caption |
| `chart` | `box`, `categories`, `series: [{name, values}]`, `source_note`, optional `chart_type: column|line`, `colors`, `number_format` | Native chart with embedded XLSX, cache/worksheet audit; actual finite numeric data only. Missing is not zero. Unit belongs in caption/series/title |
| `connector` | `points: [x1,y1,x2,y2]`, optional `arrow`, `color`, `width`, `name` | Native line ending at x2,y2 with arrow; only assert source-supported relationships |

Exactly one selector: `shape_id`, `placeholder_idx`, or unique `name`. The selector must match exactly one object. New objects use unique generated IDs. Existing chart workbook edits, SmartArt, advanced chart types, arbitrary theme migration, equation run generation and animation are outside this helper; preserve original objects or use an installed native tool and verify the result. Do not convert whole slides to pictures.

## Minimum runnable example

```bash
python examples/demo.py --out /tmp/evidence-slides-demo --render
```

This creates its own **synthetic** source and master/layout-based template, then runs the same tools to make four slides with native diagram, chart, table and notes. `result.json` remains honestly partial until actual visual inspection. Expected *illustrative* outputs: presentation.pptx; preview/presentation.pdf; preview/slide-1.png … slide-4.png (zero-padding depends on Poppler); slide-plan.json; content-map.json; change-log.json; structure-checks.json; result.json. These are not submitted formal answers and are never substituted for runtime inputs.
