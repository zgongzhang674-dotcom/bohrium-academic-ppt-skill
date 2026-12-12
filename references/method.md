# Evidence and presentation decisions

## Case contract

Extract mode, audience, exact total count, language, minutes, source coverage, authorized edit region, template constraints, deliverable formats and output types before outlining. Inspect all actual files listed by case.json/material/workorder, even if their subject contradicts metadata. Save filenames and SHA-256 hashes. Do not search for hidden cases, whiteboards, evaluator answers, or replace the original research with an internet summary.

## Evidence ledger and time-aware outline

Create source IDs S1, S2… and claim IDs C1, C2… . A useful claim entry contains source file/hash, human-readable locator, exact short excerpt, displayed statement, original number/string, unit, cohort, condition and uncertainty. A derived quantity additionally records expression and operands. A screenshot locator specifies PDF page and crop coordinates; a deck locator specifies original slide and shape ID. Page means actual PDF page (1-based), with printed page label additionally recorded when different.

Use a question → necessary context → method → strongest results → limits → conclusion arc when the work order leaves structure open. For a theory paper, definitions and assumptions precede theorem/implication; do not invent experiments. For a review, represent the organizing taxonomy and contested evidence; do not treat pooled studies as one controlled experiment. For adaptation, preserve the source's required information even when shortening the spoken story. Plan transitions explaining why the next page is needed.

Choose exhibits by explanatory value, not by figure order. One dense multipart figure may need selected labeled panels, but only when omission is allowed and scientific interpretation remains intact. Put design/implementation details in notes when that satisfies the case; retain on-slide details required by full-source rules. Balance time by content complexity, and ensure the total equals the requested talk duration. Do not prescribe an extra cover beyond a fixed count.

Do not use title claims that exceed the evidence. Write “higher in this cohort” rather than “universally superior”. Distinguish no evidence from evidence of no effect. Exact strings and decimal arithmetic protect transcription, but they cannot certify that the correct population or metric was chosen. An Agent must check the context in the original source.

## Native templates, figures and local editing

Read both OOXML and rendered appearance. A shape's missing local geometry/style may be inherited; don't replace the template with default fonts because a local attribute is absent. Preserve a specified master rather than merely sampling its colors. Use an existing layout that fits the narrative role. A reused template sample slide can be cloned, but remove/replace all irrelevant sample content and stale notes. Inspect chart dependencies, embedded worksheets and figures. Do not alter shared chart/media parts when only one slide should change.

Local text edits use exact before-text plus one shape selector and expected match count. Reject ambiguous targets. Snapshot before mutation. Never rewrite a whole mixed-format equation simply to change one word. Author native tables and charts only from available cell-level data; include units, source and semantic series labels. For a raster-only published figure, preserve its source image and add editable title/caption; disclose that the figure pixels are not editable values. A vector crop is not automatically a native editable chart.

When adapting into a new template, attach a coverage table: every required source slide/object, destination slide/object(s), transformation, and justification. Any omission needs an explicit task permission. Keep new interpretation separate from original facts. Preserve source text/figure snapshots in the work directory for auditing; final output can point to input identifiers instead of duplicating proprietary source documents unless required.

## Layered review

1. **Scientific**: compare each slide claim and all displayed numbers with the original evidence; read titles, captions, axes, symbols, units and notes together. Verify limits and contradictions were retained.
2. **Structural**: exact slide count/order; correct layouts/masters; native editable objects; proper notes; intact media relationships; chart cache and embedded cells agree; object targets lie within the page (intentional background bleeds can be documented).
3. **Visual**: inspect every actual exported page, including inherited logo/footer. Look for clipping, occlusion, low contrast, accidental cropping, tiny text, invalid glyphs, font changes and misleading diagrams.
4. **Iteration**: retain versioned source, old/new page map, specific reason, changed IDs, hash/semantic diff and post-repair export. Check non-target slides and dependencies in scoped edits.
5. **Contract**: verify every original result key and type; every referenced file exists and matches the final version; record status and exceptions truthfully. A tool pass is evidence for its narrow check only.

Stop a failed operation after one diagnosis and one focused retry when budget is tight. Keep available deliverables; report missing input, unsupported feature or renderer error distinctly. An unavailable font may be substituted only if the case permits it, with the mapping and new render reported. Missing image/raw data, template capacity conflict and count conflict must not be silently patched with invented material.
