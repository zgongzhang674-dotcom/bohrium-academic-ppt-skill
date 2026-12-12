# Local evaluation of 2.0.0

Recorded 12 December 2026. The deliverable is a reusable text Skill. No official answers, paper, slide decks, rendered images or hidden inputs are included. The examples are synthetic and reproducible. The scientific talk below was a separate local acceptance test.

## Paired version check

Versions 1.0 and 2.0 received the same seven-page Chinese outline, template, source PDF, image regions, 300-second allocation and lab audience. Both earlier uploads had identical code. The previous builder needed a literal ligature from PDF extraction to match a quote. We restored it before the comparisons. The independently prepared challenge variants used the same literal numeric arrays and reference indices. Version 1.0 ignores those indices.

| Probe | Earlier builder | Current builder |
|---|---|---|
| Edit only the title on slide 4 | 1 page in the resulting map | 7 pages including the 6 unchanged pages |
| Map an adaptation to a nonexistent output page | Accepted the plan | Stopped before writing a deck |
| Supply 25.30 when the bound source row says 25.03 | Wrote consistent but incorrect chart and spreadsheet values | Detected conflict with the cited cell |
| Display four original Table 2 values | Manual reading from bar heights | Four native data labels tied to the underlying series |

These differences reduce specific sources of manual reconciliation. They do not estimate a time saving for a human or a score increase against the platform Agent.

## Actual research talk

Source material was [He et al., CVPR 2016](https://openaccess.thecvf.com/content_cvpr_2016/papers/He_Deep_Residual_Learning_CVPR_2016_paper.pdf). The talk progressed through a question, training degradation, the residual block, ImageNet comparisons, shortcut variants, transfer and limits. The Agent chose claims and prepared the input. Two original figure regions were preserved. Sixteen quantities were bound to cited rows. Native series and tables remained editable. Both absolute changes and the interpretation of best versus mean error were checked.

Compared the rendered output with [the authors' presentation](https://people.csail.mit.edu/kaiming/cvpr16resnet/cvpr2016_deep_residual_learning_kaiminghe.pdf), pages 13–18, and [Stanford CS224N lecture 5](https://web.stanford.edu/class/cs224n/slides_w26/cs224n-2026-lecture05-transformers.pdf), page 30. The first draft preserved the original residual diagram but left a symbol unexplained, used heavy grid lines in tables and separated statistical qualifications from their rows. The revision defined the target function, paired colored variable runs with branch explanations, added aligned numeric columns and labeled each row's reporting convention. Different metrics and language make this a qualitative design comparison. The paper's original diagrams stay images. The accompanying explanation and formulas use editable text.

| Check | Observed on the verified local build |
|---|---|
| Create | 7 pages and 7 speaker notes, planned 300 seconds, 7.834 seconds tool time |
| Scoped correction | Repaired an intentionally transposed title, chart value and table cell. Only two slide parts, one chart and one workbook changed. All seven pages rendered identically to the clean reference. 5.045 seconds |
| New template | 47 content objects mapped, all 7 notes preserved. Title and footer changed on all pages. Target master, layout and theme bytes retained. 4.448 seconds |
| Export | All 21 output pages compared against inspected previews by SHA-256. Final rendered output had zero text-probe warnings. All three public contract checks passed |

Linux, Python 3.12, lxml 6.2, Pillow 13, LibreOffice 24.2.7.2 and Poppler. Elapsed times are individual runs of the build, export and mechanical checks. They exclude research, Agent planning, manual review, retries and queueing. The target template differed in title style, theme color and master footer, at the same aspect ratio. A separate 4:3 template exercised inherited geometry, actual page numbers and removal of a sample date. This does not certify arbitrary theme remapping or font fidelity in proprietary Office.

## Repeatable checks and limitations

Run examples/roundtrip.py and scripts/selfcheck.py as described in README.md. The final runs passed 13/13 and 34/34 local checks. Additional local checks exercised missing renderer, stale reviews, invalid revision rollback, PyMuPDF fallback and a 4:3 template. A prior round-trip changed a body placeholder's spacing, detected by a pixel comparison. The fix uses a matching simple target body placeholder. A missing display font was identified and replaced in the local test outline with an available, visually verified font.

The official cases, comparator, timing and scores belong to the organizer. We have no per-case official logs. None of these checks demonstrate benchmark superiority. Changing the DPI, rasterizer or installed fonts may change pixel comparisons. Recheck scientific fidelity, glyphs and formatting after migration, especially with complex tables, grouped shapes, animations or unusual embedded objects.
