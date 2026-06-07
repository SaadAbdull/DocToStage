# DocToStage

> **93% faster slide creation** — from 40 minutes of manual work to under 3 minutes, automatically.

DocToStage was built for a university professor who was spending 40 minutes per topic manually copying course content from Word documents into PowerPoint — formatting text, applying colours, setting up animations, and writing speaker notes by hand, one slide at a time.

This script eliminated that entirely. Drop in a Word document, run one command, get a fully styled and animated presentation in 2–3 minutes.

---

## The problem it solves

The professor had a consistent workflow for every topic:

- Course content already written and structured in Word
- Each topic needed a slide with a title, 5 key points, explanations, and speaker notes
- Every slide had to match the same design — fonts, colours, layout, animations
- Doing this manually took **~40 minutes per document**
- Across an entire course, that adds up to hours of repetitive formatting work

DocToStage automates every step of that process. The professor now runs a single command and the presentation is ready.

**Time saved per document: ~37–38 minutes**
**Time reduction: 93%**

---

## What it does

- Reads a structured Word document and detects each slide's content automatically
- Generates one slide per topic section with consistent styling throughout
- Applies **click-triggered animations** — each element appears one at a time when presenting
- Writes the **Collective Explanation** text directly into speaker notes, formatted and ready to use
- Handles entire course documents with multiple sections in a single run

---

## Word document format

The script reads content structured like this — one block per slide, repeating throughout the document:

```
5.3.1 Section Title Here
Key Points
First key point
Second key point
Third key point
Fourth key point
Fifth key point

Key Point Explanations
1. First explanation title
Body text for the first explanation.

2. Second explanation title
Body text for the second explanation.

...

Collective Explanation
Opening paragraph of the collective explanation.
Continuing sentences in the same paragraph.

Second paragraph after a blank line.

Third paragraph after another blank line.
```

**Key rules:**
- The **section title** is the line immediately before `Key Points`
- `Key Points` and `Key Point Explanations` are the section markers — spelling must match but casing is flexible
- Each explanation is a numbered line (`1.`, `2.`, etc.) with body text on the line below in the same paragraph
- Everything under `Collective Explanation` goes into speaker notes only — it never appears on the slide
- Blank lines inside the Collective Explanation become blank lines in the notes, preserving the original paragraph structure
- A new slide begins at the next `Key Points` heading

---

## Output slide layout

Every slide is generated with identical styling — no manual formatting needed:

| Element | Style | Animated |
|---|---|---|
| Section title (e.g. `5.3.1 ...`) | Red `#ff0000`, 24pt, bold, Verdana | No — always visible |
| `KEY POINTS` | Dark blue `#0000ff`, 18pt, bold | Yes — click 1 |
| `1. First key point` through `5.` | Dark blue, 18pt | Yes — one per click |
| `KEY POINT EXPLANATIONS` | Light blue `#06b0f0`, 18pt, bold | Yes — click after points |
| `1. Explanation title` + body | Light blue title + black body | Yes — title and body appear together per click |

Speaker notes contain a bold **Collective Explanation** heading followed by the full explanation text, with paragraph breaks preserved exactly as written in the Word document.

---

## Requirements

- Python 3.10 or later

```bash
pip install python-docx python-pptx lxml
```

---

## Usage

```bash
python docx_to_pptx.py --input MyDocument.docx --output MyPresentation.pptx
```

| Argument | Short | Default | Description |
|---|---|---|---|
| `--input` | `-i` | `Preview.docx` | Path to the source Word document |
| `--output` | `-o` | `output.pptx` | Path for the generated PowerPoint file |

### Examples

```bash
# Full paths
python docx_to_pptx.py --input lecture_notes.docx --output lecture_slides.pptx

# Short flags
python docx_to_pptx.py -i notes.docx -o slides.pptx

# Using defaults (place Preview.docx in the same folder)
python docx_to_pptx.py
```

---

## Animation behaviour

Animations are triggered by pressing the **next arrow**, **spacebar**, or a **presentation clicker** — nothing plays automatically when the slide opens. Each click reveals the next item in sequence, giving the presenter full control over the pace.

---

## Customisation

All visual settings are at the top of the script and can be changed without touching anything else:

```python
FONT       = "Verdana"
BODY_PT    = Pt(18)
TITLE_PT   = Pt(24)
SPACER_PT  = Pt(11)

RED_TITLE  = RGBColor(0xFF, 0x00, 0x00)   # #ff0000 — section title
DARK_BLUE  = RGBColor(0x00, 0x00, 0xFF)   # #0000ff — Key Points
LIGHT_BLUE = RGBColor(0x06, 0xB0, 0xF0)   # #06b0f0 — Key Point Explanations
```

---

## Troubleshooting

**No slides detected**
Ensure the document contains the exact headings `Key Points` and `Key Point Explanations` as their own paragraphs. These are the markers the parser uses to detect slide boundaries.

**Slide title is empty**
The title must be the paragraph immediately before `Key Points` with no blank line between them.

**Collective Explanation missing from notes**
Check that `Collective Explanation` appears as its own paragraph and that content follows it before the next `Key Points` heading or the end of the document.

**Font doesn't render correctly**
Verdana must be installed on the machine opening the file. Change `FONT = "Verdana"` to any installed font if needed.
