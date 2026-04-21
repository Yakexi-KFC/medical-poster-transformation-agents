# medical-poster-transformation-agents
# Poster LBA to CN PPT

Batch-convert English oncology `poster`, `LBA`, and `oral slides` in `PDF/PPTX` into a Chinese editable PowerPoint starter deck.

This project is designed for conference-material localization workflows where:
- the output should read like a Chinese academic presentation rather than a literal page-by-page translation
- tables and flowcharts should remain editable in PowerPoint
- complex figures such as Kaplan-Meier, waterfall, forest, and swimmer plots should be preserved as images
- figure annotations should be overlaid with editable Chinese text boxes instead of being burned into images

## What It Does

The pipeline can:
- batch-scan a folder of `PDF` and `PPTX` files
- normalize `PPTX` to `PDF` on Windows through PowerPoint COM export
- extract page text and render PDF page images
- optionally call the OpenAI Responses API for Chinese rewrite and structured slide planning
- rebuild table, flowchart, and conclusion content as native PowerPoint objects when possible
- add editable overlay text boxes for detectable complex-figure annotation lines such as `Median PFS`, `95% CI`, `HR`, and `P` values
- generate a starter `PPTX` plus JSON artifacts for review and further refinement

## Repository Structure

```text
poster-lba-to-cn-ppt/
├─ README.md
├─ SKILL.md
├─ run-batch-convert.ps1
├─ agents/
│  └─ openai.yaml
├─ references/
│  └─ specification.md
└─ scripts/
   ├─ batch-convert.mjs
   ├─ pptx-to-pdf.ps1
   └─ smoke-test.mjs
```

## Requirements

### Required

- Windows
- Node.js runtime that can load:
  - `pptxgenjs`
  - `pdf-lib`
  - `pdfjs-dist`
  - `@napi-rs/canvas`
  - `jszip`
- PowerPoint installed locally if you want true `PPTX -> PDF` normalization

### Optional

- `OPENAI_API_KEY` if you want model-based Chinese rewrite and structured slide planning

## Recommended Runtime

This project was built and tested in the Codex desktop runtime environment. If you are running it elsewhere, make sure your Node environment can resolve the dependencies above.

If you are running inside Codex, the wrapper script already points to the bundled runtime paths.

## Quick Start

### 1. Prepare input files

Put one or more `PDF` or `PPTX` files into a folder, for example:

```text
input/
├─ poster-01.pdf
├─ poster-02.pdf
└─ lba-01.pptx
```

### 2. Run the batch pipeline

From PowerShell:

```powershell
powershell -ExecutionPolicy Bypass -File .\run-batch-convert.ps1 --input ".\input" --output ".\output" --overwrite
```

### 3. Enable model-based Chinese rewrite

Set your API key first:

```powershell
$env:OPENAI_API_KEY="your_api_key_here"
```

Then run:

```powershell
powershell -ExecutionPolicy Bypass -File .\run-batch-convert.ps1 --input ".\input" --output ".\output" --enable-model --overwrite
```

## Command-Line Options

```text
-i, --input <dir>              Input directory containing PDF/PPTX files
-o, --output <dir>             Output directory for batch artifacts
    --max-slides <n>           Maximum total slides for the generated deck
    --render-scale <n>         PDF render scale for page images
    --overwrite                Replace an existing job directory
    --no-prompts               Skip prompt bundle generation
    --no-pptx                  Skip PPTX generation
    --non-recursive            Only scan the top level of the input directory
    --enable-model             Force OpenAI model planning/rewrite on
    --disable-model            Turn off model planning/rewrite
    --model <id>               OpenAI model to use for rewrite planning
    --api-base <url>           Responses API base URL
    --api-key-env <name>       Environment variable holding the API key
    --max-model-pages <n>      Max pages/slides to send into the model context
    --model-timeout-ms <n>     Timeout for the model request in milliseconds
    --powerpoint-timeout-ms <n> Timeout for PowerPoint PDF export in milliseconds
    --disable-native-rebuild   Skip native table/flowchart/conclusion reconstruction
    --disable-pptx-pdf-render  Skip PPTX -> PDF normalization and fall back to XML text parsing
-h, --help                     Show help
```

## Typical Usage Examples

### Example 1: Local heuristic-only run

No API key required:

```powershell
powershell -ExecutionPolicy Bypass -File .\run-batch-convert.ps1 `
  --input ".\input" `
  --output ".\output" `
  --overwrite
```

### Example 2: Model-assisted run

```powershell
$env:OPENAI_API_KEY="your_api_key_here"

powershell -ExecutionPolicy Bypass -File .\run-batch-convert.ps1 `
  --input ".\input" `
  --output ".\output" `
  --enable-model `
  --model "gpt-4o-mini" `
  --overwrite
```

### Example 3: Skip PowerPoint normalization

Useful if PowerPoint is not available:

```powershell
powershell -ExecutionPolicy Bypass -File .\run-batch-convert.ps1 `
  --input ".\input" `
  --output ".\output" `
  --disable-pptx-pdf-render `
  --overwrite
```

## Output Structure

Each source file gets its own job folder inside the output directory.

Example:

```text
output/
├─ batch-summary.json
├─ poster-01/
│  ├─ deliverables/
│  │  └─ starter-deck.pptx
│  ├─ model/
│  │  ├─ plan.json
│  │  ├─ request.json
│  │  └─ response.json
│  ├─ normalized/
│  │  ├─ document.json
│  │  └─ page-001.txt
│  ├─ plan/
│  │  ├─ final-slide-plan.json
│  │  └─ heuristic-slide-plan.json
│  ├─ prompts/
│  │  ├─ page-parser.md
│  │  ├─ qa-review.md
│  │  ├─ slide-planner.md
│  │  └─ translator.md
│  ├─ qa/
│  │  └─ report.json
│  ├─ rendered/
│  │  ├─ page-001.png
│  │  └─ page-002.png
│  └─ source/
│     └─ poster-01.pdf
└─ lba-01/
   └─ ...
```

## Key Output Files

- `deliverables/starter-deck.pptx`
  - The generated editable PowerPoint starter deck
- `normalized/document.json`
  - Parsed source structure, page text, detected objects, abbreviations, and overlay hints
- `plan/final-slide-plan.json`
  - Final deck plan used for PPT generation
- `qa/report.json`
  - Warnings and review checklist
- `model/plan.json`
  - Structured model output when `--enable-model` is used

## How Complex Figure Overlay Works

For PDF-backed workflows, the pipeline:
- extracts text lines with approximate page coordinates
- detects likely annotation lines such as:
  - `Median PFS`
  - `Median OS`
  - `95% CI`
  - `HR`
  - `P` values
- translates those lines into Chinese
- draws a light editable mask shape in the generated PPT
- adds a separate editable Chinese text box on top

This means the overlay remains editable in PowerPoint rather than becoming part of the image.

## How PPTX Normalization Works

On Windows, if PowerPoint is available and `--disable-pptx-pdf-render` is not set:
- the input `PPTX` is exported to `PDF` through PowerPoint COM
- the pipeline then reuses the same PDF parsing, rendering, and overlay logic as for PDF sources

If PowerPoint export fails:
- the pipeline falls back to text-only `PPTX` XML parsing
- you still get a deck, but page-image evidence and figure-overlay accuracy will be weaker

## Testing

Run the included smoke test:

```powershell
node .\scripts\smoke-test.mjs
```

What it verifies:
- sample `PDF` and `PPTX` inputs are generated
- batch conversion completes successfully
- mock model planning is accepted and parsed
- native table and flowchart reconstruction are written into the PPT
- complex-figure overlay text is written into the generated PPT

## Known Limitations

- Complex figure overlay currently depends on extractable PDF text lines and approximate coordinates.
- Pure scanned posters or heavily rasterized figures may need OCR fallback for stronger coverage.
- Automatic grouping of multiple annotation lines into a single polished block is still basic.
- `PPTX` workflows are strongest when PowerPoint is installed and COM export succeeds.
- The generated deck is intended as a high-quality starter deck, not always a final publication-ready Chinese slide deck without review.

## Recommended Review Checklist

Before final delivery, verify:
- all complex figures that should remain images were preserved
- Chinese overlay notes are editable text boxes
- author names were not translated unintentionally
- key numbers match the source
- tables remain readable
- flowchart text does not overflow
- any KM subpanel with statistical notes was checked individually

## GitHub Upload Tips

Before uploading:
- include this `README.md`
- keep the `scripts/`, `references/`, `agents/`, `SKILL.md`, and wrapper script together
- avoid uploading real source conference materials unless you are allowed to share them
- avoid committing real API keys or private medical files

If you want, you can also add a `.gitignore` like:

```gitignore
tmp/
output/
*.log
```

## License / Usage Note

Please add your preferred license before publishing publicly on GitHub if this repository will be shared outside your own account or team.
