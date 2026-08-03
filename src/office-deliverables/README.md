# office-deliverables

A small, testable Python package for creating, inspecting, validating, rendering, and **safely editing** editable DOCX and PPTX files.

It uses JSON specs for reproducible new deliverables and explicit, transactional edit plans for existing Office files. It does not perform unsafe global OOXML string replacement.

## Supported operations

- Create editable DOCX with named/custom paper sizes, margins, headers/footers, sections, and declarative templates.
- Create editable PPTX with built-in or arbitrary canvas sizes and on-the-fly reusable visual templates.
- Inspect and validate DOCX/PPTX packages.
- Render through LibreOffice and create contact sheets for visual QA.
- Extract and search supported visible text with stable occurrence IDs.
- Apply guarded single-run text replacements to a new copy by default, or atomically in place only with explicit opt-in.
- Apply DOCX page setup to an existing working copy or explicitly in place.

## Setup

```bash
cd src/office-deliverables
uv run office-deliverables --help
```

## DOCX: custom paper and document template

```json
{
  "metadata": {"title": "Example report", "author": "Author"},
  "page": {
    "width_mm": 210,
    "height_mm": 297,
    "margins_mm": {"top": 25, "right": 25, "bottom": 25, "left": 30}
  },
  "document_template": {
    "header": {"text": "Example report", "align": "center"},
    "footer": {"text": "Confidential", "align": "center"}
  },
  "theme": {"fonts": {"body": "Aptos"}},
  "blocks": [
    {"type": "heading", "level": 0, "text": "Example report"},
    {"type": "paragraph", "text": "A justified report paragraph.", "align": "justify"},
    {"type": "section_break", "page": {"preset": "Letter", "orientation": "landscape"}},
    {"type": "paragraph", "text": "This wide section supports a wide table."}
  ]
}
```

`page.preset` accepts `A4`, `A3`, `Letter`, and `Legal`. Alternatively provide positive `width_mm` and `height_mm`; `orientation` may be `portrait` or `landscape`. Existing DOCX templates are safely handled as a source input: write the resized working copy elsewhere rather than modifying an immutable template.

```bash
uv run office-deliverables create-docx --spec document.json --output result.docx
uv run office-deliverables set-docx-page-setup \
  --input institutional-template.docx --page letter-landscape.json \
  --output working-copy.docx
```

Supported DOCX block types: `heading`, `paragraph`, `bullets`, `numbered`, `table`, `image`, `page_break`, and `section_break`.

## PPTX: custom portrait canvas and template

The legacy 16:9 layouts remain the default. Use `canvas.preset` as a shortcut (`widescreen`, `a4_portrait`, `a3_portrait`, `story_portrait`) or define a custom canvas in millimetres.

```json
{
  "canvas": {"width_mm": 210, "height_mm": 297},
  "theme": {
    "primary": "#153B57",
    "accent": "#F58220",
    "fonts": {"heading": "Aptos Display", "body": "Aptos"}
  },
  "templates": {
    "poster": {
      "background": "#F6F9FC",
      "elements": [
        {
          "type": "text",
          "x_mm": 16, "y_mm": 25, "width_mm": 178, "height_mm": 18,
          "text": "{{title}}",
          "style": {"font_size_pt": 26, "bold": true, "color": "#153B57"}
        }
      ]
    }
  },
  "slides": [
    {
      "layout": "custom",
      "template": "poster",
      "bindings": {"title": "Internship Summary"},
      "elements": [
        {
          "type": "card",
          "x_mm": 16, "y_mm": 62, "width_mm": 178, "height_mm": 50,
          "title": "Contribution", "body": "Editable native PowerPoint shapes."
        }
      ]
    }
  ]
}
```

Custom PPTX elements: `text`, `rect`, `line`, `image`, `bullets`, and `card`. Coordinates are in millimetres and are rejected when they exceed the canvas. All output remains native editable PowerPoint text/shapes/images. Preset legacy layouts (`title`, `content`, `two_column`, `cards`, `image_left`, `image_right`, `closing`) intentionally remain widescreen-only.

```bash
uv run office-deliverables create-pptx --spec poster.json --output poster.pptx
```

## Safe text editing

First inspect the editable text locations:

```bash
uv run office-deliverables extract-text --input source.pptx
uv run office-deliverables search-text --input source.pptx --query "Old wording"
```

Create an edit plan using the returned exact occurrence ID and full expected text:

```json
{
  "edits": [
    {
      "id": "slide.0.shape.7.p.0",
      "expected_text": "Old wording in this text box.",
      "find": "Old wording",
      "replace": "New wording"
    }
  ]
}
```

Then write to a new file by default:

```bash
uv run office-deliverables apply-text-edits \
  --input source.pptx --edits edits.json --output edited.pptx
```

`--in-place` is available only as an explicit choice. The source is copied to a temporary package, edited, ZIP/package-validated, and atomically substituted only after success.

```bash
uv run office-deliverables apply-text-edits \
  --input working-copy.docx --edits edits.json --in-place
```

The initial editor deliberately supports visible text in DOCX body paragraphs, tables, headers, and footers; and PPTX text shapes and table cells. It preserves formatting only when the target text occurs exactly once inside one formatted run. Cross-run, field-code, hyperlink, chart, SmartArt, tracked-change, and grouped-object edits refuse safely rather than reconstructing formatting incorrectly.

## Mandatory QA workflow

```bash
uv run office-deliverables validate --input result.pptx
uv run office-deliverables inspect --input result.pptx
uv run office-deliverables render --input result.pptx --output-dir rendered --dpi 150
uv run office-deliverables contact-sheet \
  --image rendered/page-1.jpg --output rendered/contact.jpg --columns 1
```

Render after every canvas/page-size or layout-affecting edit. Package validity is necessary but does not prove no clipping, overflow, unreadable text, or bad margins.

## Hermes installation

After source verification passes:

```bash
uv run office-deliverables install-hermes
```

This installs the runtime beside Hermes and exposes `create_docx`, `create_pptx`, `inspect`, `validate`, `render`, `contact_sheet`, `extract_text`, `search_text`, `apply_text_edits`, and `set_docx_page_setup`. Start a new Hermes session or run `/reset` after installation.

## Verification

```bash
uv run --with pytest pytest
uv run --with ruff ruff check .
```
