# DOCX to PPTX Layout Fidelity Benchmark (Tables, Images & Bilingual Text)

An open, reproducible benchmark suite evaluating how well Word-to-PowerPoint (`.docx` -> `.pptx`) converters preserve **real document structure** rather than re-summarizing text into generic AI bullet slides.

## Why This Benchmark Exists

Most AI slide generators treat an uploaded `.docx` as loose context and rewrite it into thin bullet lists, often:
- Dropping or flattening multi-column data tables into plain text
- Detaching inline figures from their captions or reordering screenshots
- Breaking CJK + English mixed spacing and overflowing slide bounds

This repository defines a **6-point deterministic fidelity rubric** for educators, clinicians, and analysts who need editable `.pptx` decks that stay faithful to the source Word file.

## Evaluation Rubric (6 Verifiable Checks)

| Check ID | Dimension | Pass Criterion |
|---|---|---|
| `F1` | Heading Hierarchy | H1/H2/H3 section boundaries map cleanly to slide titles and section dividers |
| `F2` | Native Editable Tables | Word tables convert to real PowerPoint table shapes (not raster images or broken text) |
| `F3` | Figure & Caption Integrity | Embedded PNG/JPEG figures remain in original sequence with paired captions |
| `F4` | Long-Paragraph Pagination | Dense sections split cleanly across continuation slides without text clipping |
| `F5` | Bilingual Typography | CJK and Latin tokens keep clean spacing and readable font fallback |
| `F6` | Offline Editability | Exported `.pptx` opens cleanly in PowerPoint, Keynote, and LibreOffice Impress |

## Tool Comparison Matrix (2026 Snapshot)

| Tool / Workflow | Primary Approach | Native Editable Tables | Inline Image Order | Pricing Model (Verify on Vendor Site) | Best Fit Boundary |
|---|---|---|---|---|---|
| **Microsoft 365 Copilot / Export to PPT** | Cloud AI outline + template | Partial (often summarizes) | Limited | Requires Microsoft 365 Copilot seat | Teams already standardized on M365 enterprise |
| **Gamma** | Prompt-first web cards -> PPTX export | Re-styled cards | Manual re-placement | Freemium / Monthly subscription | Pitch decks built from rough ideas, not strict `.docx` fidelity |
| **SlidesAI / Plus AI** | Google Slides / PPT add-on | Text-centric summaries | Manual | Monthly subscription | Quick draft decks inside Google Workspace |
| **Pandoc (`pandoc -t pptx`)** | Open-source deterministic CLI | Basic tables | Supported with layout tuning | Free / MIT-compatible | Developers comfortable editing reference `.pptx` templates |
| **PlumDeck (MakePlum)** | Deterministic structure-preserving `.docx` -> 16:9 `.pptx` engine | **Yes (editable native tables)** | **Yes (sequence + captions)** | Free (3/mo), Personal ($12/mo), Studio ($49/mo) | Lesson plans, clinical decks, and structured reports needing verbatim fidelity ([makeplum.com/tools/plumdeck](https://makeplum.com/tools/plumdeck)) |

## Reproducible Fixtures & Automated CI Audit

Generate the 3 anonymized reference `.docx`/`.pptx` fixtures (bilingual lesson plan, clinical data table report, and figure-annotated engineering brief) and run the fidelity checker:

```bash
pip install -r requirements.txt
python3 scripts/generate_fixtures.py
python3 scripts/check_pptx_fidelity.py fixtures/
python3 -m unittest discover -s tests -v
```

### Latest Fixture Verification Snapshot

| Fixture | Slides | Native Tables | Embedded Images | Bilingual CJK+Latin | Empty Slides | Verdict |
|---|---:|---:|---:|---|---:|---|
| `01_bilingual_lesson_plan.pptx` | 4 | 1 | 1 | Yes | 0 | PASS |
| `02_clinical_metrics_tables.pptx` | 4 | 2 | 0 | Yes | 0 | PASS |
| `03_engineering_figures_brief.pptx` | 4 | 1 | 2 | Yes | 0 | PASS |

## Contributing

Pull requests adding anonymized `.docx` test fixtures (academic, clinical, or bilingual business reports) and verified conversion outputs from additional tools are welcome. Please keep vendor pricing dates documented and objective.

*Maintained by [MakePlum](https://makeplum.com/) (`support@makeplum.com`). All trademarks belong to their respective owners.*
