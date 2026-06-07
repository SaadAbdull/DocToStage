"""
docx_to_pptx.py
===============
Converts a structured Word document (.docx) into a formatted PowerPoint (.pptx).
Supports multiple slides in one document.

DOCUMENT STRUCTURE (repeating blocks = one slide each):
  Section Title                     ← red 24pt bold, always visible
  Key Points                        ← section heading (triggers new slide)
  point one
  ...                               ← 5 numbered points, dark blue 18pt
  [blank line]
  Key Point Explanations            ← light blue bold 18pt
  1. Title\nBody                    ← light blue title + black body
  ...
  Collective Explanation            ← goes to speaker notes only
  paragraph text...
  [blank or next title = new slide]

ANIMATION:
  - Section title: always visible, no animation
  - Blank lines: always visible, no animation (11pt after title, 18pt elsewhere)
  - Everything else: Appear on click, one item per click
  - Explanation title+body pairs: appear together on one click

USAGE:
  pip install python-docx python-pptx lxml
  python docx_to_pptx.py --input MyDoc.docx --output MyPresentation.pptx
"""

import argparse
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

try:
    from docx import Document as DocxDocument
except ImportError:
    sys.exit("Missing: pip install python-docx")

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt
    from lxml import etree
except ImportError:
    sys.exit("Missing: pip install python-pptx lxml")


# ─── THEME ─────────────────────────────────────────────────────────────────────
BG_WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
RED_TITLE  = RGBColor(0xFF, 0x00, 0x00)   # #ff0000
DARK_BLUE  = RGBColor(0x00, 0x00, 0xFF)   # #0000ff
LIGHT_BLUE = RGBColor(0x06, 0xB0, 0xF0)   # #06b0f0
BLACK      = RGBColor(0x00, 0x00, 0x00)

SLIDE_W  = Inches(13.33)
SLIDE_H  = Inches(7.5)
FONT     = "Verdana"
BODY_PT  = Pt(18)
TITLE_PT = Pt(24)
SPACER_PT = Pt(11)   # blank line immediately after section title


# ─── DATA MODEL ────────────────────────────────────────────────────────────────

@dataclass
class ExplanationItem:
    title: str
    body:  str

@dataclass
class SlideContent:
    section_title: str
    key_points:    list[str]               = field(default_factory=list)
    explanations:  list[ExplanationItem]   = field(default_factory=list)
    collective_explanation: str            = ""


# ─── PARSING ───────────────────────────────────────────────────────────────────

def parse_docx(path: Path) -> list[SlideContent]:
    """
    Parse a Word doc into a list of SlideContent objects.
    A new slide starts each time a 'Key Points' heading is encountered
    (the title is the paragraph immediately before it).
    """
    doc = DocxDocument(path)
    paragraphs = [p.text for p in doc.paragraphs]

    slides: list[SlideContent] = []
    current: SlideContent | None = None
    MODE_NONE, MODE_KP, MODE_EXP, MODE_COLL = 0, 1, 2, 3
    mode = MODE_NONE
    pending_title = ""
    coll_paras: list[str] = []

    def flush_slide():
        nonlocal current, coll_paras
        if current is not None:
            # Strip trailing blank lines from collective explanation
            while coll_paras and coll_paras[-1] == "":
                coll_paras.pop()
            current.collective_explanation = "\n".join(coll_paras)
            slides.append(current)
        coll_paras = []

    for raw in paragraphs:
        lines = raw.split("\n")
        first = lines[0].strip()
        lower = first.lower()

        # ── Mode switches ──────────────────────────────────────────────────
        if re.match(r'^key\s+points?\s*$', lower):
            # The last non-empty line in coll_paras is actually the next slide's
            # title, not part of the collective explanation — remove it.
            if coll_paras:
                # Remove last non-empty entry (it was captured as pending_title)
                for idx in range(len(coll_paras) - 1, -1, -1):
                    if coll_paras[idx] != "":
                        coll_paras.pop(idx)
                        break
            flush_slide()
            current = SlideContent(section_title=pending_title)
            pending_title = ""
            mode = MODE_KP
            continue

        if re.match(r'^key\s+point\s+explanations?\s*$', lower):
            mode = MODE_EXP
            continue

        if re.match(r'^collective\s+explanation\s*$', lower):
            mode = MODE_COLL
            coll_paras = []
            continue

        # ── Accumulate content by mode ─────────────────────────────────────
        if mode == MODE_NONE:
            # Buffer as potential slide title (last non-empty line before KP)
            if first:
                pending_title = first
            continue

        if mode == MODE_KP:
            if first:
                current.key_points.append(re.sub(r'^\d+[.)]\s*', '', first))
            continue

        if mode == MODE_EXP:
            if not first:
                continue
            m = re.match(r'^(\d+)[.)]\s+(.+)$', first)
            if m:
                body = " ".join(l.strip() for l in lines[1:] if l.strip())
                current.explanations.append(
                    ExplanationItem(title=m.group(2).strip(), body=body)
                )
            continue

        if mode == MODE_COLL:
            para_text = " ".join(l.strip() for l in lines if l.strip())
            if para_text:
                coll_paras.append(para_text)
                pending_title = para_text  # track in case it's next slide's title
            else:
                # Blank paragraph = paragraph separator — record it but stay in COLL
                # (switching to MODE_NONE was causing blanks to be lost)
                coll_paras.append("")
            continue

    flush_slide()
    return slides


# ─── ANIMATION — exact structure reverse-engineered from PowerPoint ────────────
PML = "http://schemas.openxmlformats.org/presentationml/2006/main"
_cid = [100]

def _uid() -> int:
    _cid[0] += 1
    return _cid[0]


def _make_appear_click(spid: int, para_indices: list[int]) -> etree._Element:
    """
    One click group — exact 3-layer structure PowerPoint generates natively.
    Outer layer uses delay="indefinite" which is what forces a manual click.
    """
    a = _uid(); b = _uid(); c = _uid()

    sets_xml = ""
    for pi in para_indices:
        d = _uid(); e = _uid()
        sets_xml += f"""
                        <p:set>
                          <p:cBhvr>
                            <p:cTn id="{d}" dur="1" fill="hold">
                              <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                            </p:cTn>
                            <p:tgtEl>
                              <p:spTgt spid="{spid}">
                                <p:txEl><p:pRg st="{pi}" end="{pi}"/></p:txEl>
                              </p:spTgt>
                            </p:tgtEl>
                            <p:attrNameLst>
                              <p:attrName>style.visibility</p:attrName>
                            </p:attrNameLst>
                          </p:cBhvr>
                          <p:to><p:strVal val="visible"/></p:to>
                        </p:set>"""

    return etree.fromstring(f"""
    <p:par xmlns:p="{PML}">
      <p:cTn id="{a}" fill="hold">
        <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
        <p:childTnLst>
          <p:par>
            <p:cTn id="{b}" fill="hold">
              <p:stCondLst><p:cond delay="0"/></p:stCondLst>
              <p:childTnLst>
                <p:par>
                  <p:cTn id="{c}" presetID="1" presetClass="entr" presetSubtype="0"
                         fill="hold" grpId="0" nodeType="clickEffect">
                    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                    <p:childTnLst>{sets_xml}</p:childTnLst>
                  </p:cTn>
                </p:par>
              </p:childTnLst>
            </p:cTn>
          </p:par>
        </p:childTnLst>
      </p:cTn>
    </p:par>""")


def apply_animations(slide, spid: int, para_groups: list[list[int]]) -> None:
    """Attach click-triggered Appear animations (matches PP native XML exactly)."""
    timing = etree.fromstring(f"""
    <p:timing xmlns:p="{PML}">
      <p:tnLst>
        <p:par>
          <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
            <p:childTnLst>
              <p:seq concurrent="1" nextAc="seek">
                <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                  <p:childTnLst/>
                </p:cTn>
                <p:prevCondLst>
                  <p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>
                </p:prevCondLst>
                <p:nextCondLst>
                  <p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>
                </p:nextCondLst>
              </p:seq>
            </p:childTnLst>
          </p:cTn>
        </p:par>
      </p:tnLst>
      <p:bldLst>
        <p:bldP spid="{spid}" grpId="0" uiExpand="1" build="p"/>
      </p:bldLst>
    </p:timing>""")

    seq_children = timing.find(f".//{{{PML}}}seq/{{{PML}}}cTn/{{{PML}}}childTnLst")
    for group in para_groups:
        seq_children.append(_make_appear_click(spid, group))

    slide._element.append(timing)


# ─── PARAGRAPH BUILDER ─────────────────────────────────────────────────────────

def _add_para(tf, text: str, color: RGBColor, size, bold=False) -> None:
    from lxml import etree
    p = tf.add_paragraph()
    p.alignment = PP_ALIGN.LEFT

    # For blank paragraphs, the run font size is ignored by PowerPoint for
    # line-height purposes. We must also set <a:defRPr sz="..."> on the
    # paragraph properties so the empty line renders at the correct height.
    DML = "http://schemas.openxmlformats.org/drawingml/2006/main"
    pPr = p._pPr if p._pPr is not None else p._p.get_or_add_pPr()
    defRPr = etree.SubElement(pPr, f"{{{DML}}}defRPr")
    defRPr.set("sz", str(int(size / 127)))   # EMU → hundredths of a point

    run = p.add_run()
    run.text = text
    run.font.name  = FONT
    run.font.size  = size
    run.font.bold  = bold
    run.font.color.rgb = color


# ─── SLIDE BUILDER ─────────────────────────────────────────────────────────────

def build_slide(prs: Presentation, content: SlideContent) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = BG_WHITE

    W  = prs.slide_width
    H  = prs.slide_height
    ML = Inches(0.6)
    CW = W - ML * 2

    tb = slide.shapes.add_textbox(ML, Inches(0), CW, H)
    tf = tb.text_frame
    tf.word_wrap = True
    spid = tb.shape_id

    # para_groups: only animated (non-blank) paragraphs
    # blank paragraphs are added to the text box but NOT to para_groups
    para_groups: list[list[int]] = []
    pi = 0  # paragraph index in the text box

    # ── Para 0: Section title — always visible, not animated ───────────────
    # Strip any leading non-alphanumeric symbols (e.g. heading markers from Word)
    clean_title = re.sub(r'^[^A-Za-z0-9]+', '', content.section_title).strip()
    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.LEFT
    r = p0.add_run()
    r.text = clean_title
    r.font.name  = FONT
    r.font.size  = TITLE_PT
    r.font.bold  = True
    r.font.color.rgb = RED_TITLE
    pi += 1  # pi=1

    # ── Para 1: spacer after title — white dot at 11pt forces correct line height
    _add_para(tf, "•", RGBColor(0xFF, 0xFF, 0xFF), SPACER_PT)
    pi += 1  # pi=2

    # ── Para 2: KEY POINTS heading — animated ─────────────────────────────
    _add_para(tf, "KEY POINTS", DARK_BLUE, BODY_PT, bold=True)
    para_groups.append([pi]); pi += 1

    # ── Key points — one click each ────────────────────────────────────────
    for i, kp in enumerate(content.key_points):
        _add_para(tf, f"{i+1}. {kp}", DARK_BLUE, BODY_PT)
        para_groups.append([pi]); pi += 1

    # ── Blank spacer between sections — white dot 11pt, NOT animated ─────────────
    _add_para(tf, "•", RGBColor(0xFF, 0xFF, 0xFF), SPACER_PT)
    pi += 1

    # ── KEY POINT EXPLANATIONS heading — animated ──────────────────────────
    _add_para(tf, "KEY POINT EXPLANATIONS", LIGHT_BLUE, BODY_PT, bold=True)
    para_groups.append([pi]); pi += 1

    # ── Explanation groups — title+body together per click ─────────────────
    for i, exp in enumerate(content.explanations):
        title_pi = pi
        _add_para(tf, f"{i+1}. {exp.title}", LIGHT_BLUE, BODY_PT)
        pi += 1

        body_pi = pi
        _add_para(tf, exp.body, BLACK, BODY_PT)
        pi += 1

        if i < len(content.explanations) - 1:
            # blank gap between groups — white dot 11pt, NOT animated
            _add_para(tf, "•", RGBColor(0xFF, 0xFF, 0xFF), SPACER_PT)
            gap_pi = pi; pi += 1
            para_groups.append([title_pi, body_pi])
            # gap_pi intentionally excluded from para_groups
        else:
            para_groups.append([title_pi, body_pi])

    # ── Speaker notes: match exact structure from sample pptx ─────────────
    # Format: [0] "Collective Explanation" (bold)
    #         [1] first paragraph group (consecutive sentences joined)
    #         [2] "" blank
    #         [3] second paragraph group
    #         [4] "" blank  ...  no trailing blank
    if content.collective_explanation:
        notes_tf = slide.notes_slide.notes_text_frame
        notes_tf.text = "Collective Explanation"
        notes_tf.paragraphs[0].runs[0].font.bold = True

        # Split stored lines on "\n", group consecutive non-empty lines,
        # write each group as one paragraph with blank separators between groups
        raw_lines = content.collective_explanation.split("\n")

        # Build groups: list of strings (each is one joined paragraph block)
        groups = []
        current_group: list[str] = []
        for line in raw_lines:
            if line:
                current_group.append(line)
            else:
                if current_group:
                    groups.append(" ".join(current_group))
                    current_group = []
        if current_group:
            groups.append(" ".join(current_group))

        # Write: paragraph, blank, paragraph, blank... no trailing blank
        for i, group in enumerate(groups):
            if i > 0:
                notes_tf.add_paragraph().text = ""   # blank separator
            notes_tf.add_paragraph().text = group

    # ── Animations ─────────────────────────────────────────────────────────
    try:
        apply_animations(slide, spid, para_groups)
    except Exception as e:
        print(f"  [warning] Animations failed on slide "
              f"'{content.section_title[:40]}': {e}", file=sys.stderr)


# ─── MAIN ──────────────────────────────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(description="Convert structured .docx → .pptx")
    ap.add_argument("--input",  "-i", default="Topic 5_subtopic_5.4.docx")
    ap.add_argument("--output", "-o", default="Topic 5_subtopic_5.4.pptx")
    args = ap.parse_args()

    path = Path(args.input)
    if not path.exists():
        sys.exit(f"File not found: {path}")

    print(f"[1/3] Parsing {path.name} …")
    slides_data = parse_docx(path)
    print(f"      Found {len(slides_data)} slide(s)")
    for i, s in enumerate(slides_data):
        print(f"      Slide {i+1}: '{s.section_title[:50]}' "
              f"| {len(s.key_points)} pts | {len(s.explanations)} exps")

    print("[2/3] Building presentation …")
    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H
    for content in slides_data:
        build_slide(prs, content)

    out = Path(args.output)
    prs.save(out)
    print(f"[3/3] Saved → {out.resolve()}")

if __name__ == "__main__":
    main()
