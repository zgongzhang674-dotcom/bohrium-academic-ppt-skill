# Evidence-bound academic slides

A reusable Agent Skill for challenge `ppt-6ad93034`. It turns actual research and supplied PowerPoint templates into editable, traceable talks, and makes local edits without rewriting unrelated slides. **The submission is text-only; real PPTX/PDF/PNG files are produced at runtime.**

## Use

Load `SKILL.md` into the Agent. Example request:

> Use evidence-bound-slides to complete the supplied case.json and slide-workorder.json. Read the original paper, target template and starting deck. Meet the stated audience, total slide count and duration. Deliver presentation.pptx, actual PDF and page previews, native notes, evidence/change records and the original result.json contract under /app/output.

The Agent must perform scientific reading, planning and visual review; scripts do not replace those decisions. The platform installs this directory at `/skills/weekly-skill`. No hardcoded personal file, API key, hosted model, paid service, or internet connection is required at runtime.

1. Read input and resource manifests; inspect original templates/decks with `scripts/deck.py inspect`.
2. Extract actual PDF text with `scripts/workflow.py extract`, render source figures, and create a short evidence ledger and slide plan.
3. Run `check-plan` and `deck.py build`. The latter creates real native objects, inherited layouts, notes, source map and a package-part change log.
4. Run `deck.py audit` and `render.py`. View every generated PNG, correct scientific/visual defects and preserve versions.
5. Fill all original output-contract fields, report exceptions and run `workflow.py check-result`.

Full JSON interface, path rules, supported operations and commands are in [references/interface.md](references/interface.md). Scientific and design decisions are in [references/method.md](references/method.md).

## Dependencies and installation

- Python 3.10 or later, `lxml` 4.9–6.x. Pillow 10–13.x is needed only for original image insertion and the self-check. Install from `requirements.txt` if the runtime lacks these; prefer the provided environment and avoid upgrades during a formal case.
- Real office renderer: LibreOffice Impress (`libreoffice` or `soffice`). Poppler: `pdftotext`, `pdftoppm`, `pdfinfo`. Fontconfig: `fc-match` for substitution reporting. OCR is optional and used only when the actual source requires it.
- Actual template fonts must be present. The self-authored example uses Noto Sans CJK SC. Do not silently replace a required font in a formal case.
- Local validation environment: Python 3.12.3, lxml 6.2.1, Pillow 13.0.0, LibreOffice 24.2.7.2 on Ubuntu 24.04/WSL. These are tested local versions, not a claim about the platform image.

```bash
python -m pip install -r requirements.txt
# Ubuntu only, when missing and installation is allowed:
# apt-get install libreoffice-impress poppler-utils fontconfig fonts-noto-cjk
python examples/demo.py --out /tmp/evidence-demo --render
python scripts/selfcheck.py --out /tmp/evidence-checks
```

The demo and self-check create clearly labeled synthetic material/templates themselves. They are interface examples, not official cases, hidden answers or platform whiteboards. Do not run them in place of the actual task. Run them outside the submission directory so binary outputs never enter the text-only package.

## Results and boundaries

Local validation includes native chart/XLSX consistency, source quotations, arithmetic, slide count, time allocation, exact preservation of non-target parts, real PDF/PNG export, Chinese text, source image preservation and failure cases. See [EVALUATION.md](EVALUATION.md) for measured findings and corrected defects. No matched base-Agent/Skill-Agent gain or official score is claimed.

Supported deterministic changes: native text/shape/connector, table, category column/line chart with embedded data, full-image fitting, native notes, template layout inheritance, clone dependencies, bounded phrase replacement and semantic/package diff. PowerPoint animations, complex SmartArt editing, arbitrary equation generation, every chart type, signed/macro files and perfect cross-renderer parity are not guaranteed. For unsupported original objects, retain them or use the available native Office tools and report limits. Original research figures can remain cited raster images when raw data are unavailable; whole slides must remain editable.

Technical checks are intentionally narrow. Evidence quotes do not establish semantic entailment, object presence does not establish legibility, and successful export does not establish scientific quality. These require original-source and actual-render review by the Agent.

## Provenance and reuse

[Research record](references/research.md) compares six sources and states what was adapted. The scripts and synthetic demonstration are original, licensed under MIT. Third-party tools keep their own licenses; no third-party paper, slide deck, model weight, font binary or source image is redistributed here.
