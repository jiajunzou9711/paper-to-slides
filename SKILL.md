---
name: paper-to-slides
description: "Convert an academic paper (with or without a pre-written slide skeleton) into a polished .pptx presentation with figure placeholders, speaker notes, and click-through animations. Use this skill whenever the user wants to turn a paper, manuscript, or preprint into slides — whether they say 'make slides from this paper', 'build a deck for journal club', 'create a presentation from my skeleton', 'paper to pptx', or provide a slides_skeleton.md file alongside a PDF. Also trigger when users mention 'journal club slides', 'conference talk slides', 'lab meeting presentation', or any request to convert academic content into a slide deck. Works for journal clubs, conference talks, lab meetings, and teaching."
---

# Paper-to-Slides

Convert an academic paper into a presentation with figure placeholders, speaker notes, and appear-on-click animations.

## Workflow Overview

```
User provides skeleton MD and/or paper PDF
        │
        ├─ Has skeleton? ──→ Parse it
        │
        └─ PDF only? ──→ Draft skeleton → User confirms → Parse it
                │
                ▼
        Extract title/authors from PDF → User confirms
                │
                ▼
        Propose slide plan (with splits) → User approves
                │
                ▼
        Ask animation preference (separate vs together clicks)
                │
                ▼
        Build .pptx with python-pptx
                │
                ▼
        Visual QA → auto-fix layout issues
                │
                ▼
        Deliver .pptx (filename from paper title)
```

## Step 1: Understand Inputs

### If user provides a skeleton MD + optional PDF:
1. Read the skeleton MD thoroughly
2. If PDF is provided, read page 1 to extract paper title and authors
3. Show the extracted title/authors to the user and ask them to confirm or correct
4. If no PDF, ask user for paper title, authors, and presentation date/event

### If user provides only a PDF (no skeleton):
1. Read the full PDF
2. Draft a slide skeleton in markdown covering: title, scientific question, methods/task, key results (with figure references), model/computation, learning results, summary, significance, limitations, open questions
3. Present the draft skeleton to the user for review and editing
4. After user confirms the skeleton, ask them to confirm the target slide count
5. Proceed with the confirmed skeleton

## Step 2: Parse the Skeleton

Parse the markdown flexibly — do not require a rigid format. Infer:
- **Slide boundaries**: `#` headings typically mark new slides
- **Figure references**: any mention of "figure X", "fig. X", "Fig X" etc.
- **Speaker notes**: sections labeled "speaker note", "notes", or similar
- **Transition words**: sections labeled "transition", or text at the end describing what comes next
- **On-slide text**: the remaining content meant for the slide itself

For each slide, extract:
- Title
- Figure references (with labels like "Figure 2a", "Fig. 3b")
- On-slide text (key points)
- Speaker notes (preserve verbatim)
- Transition words (will be appended to speaker notes)

## Step 3: Propose Slide Plan

Dense slides need splitting. The rule of thumb:
- **2 figures**: lay out side by side on one slide
- **3 figures**: consider 2+1 layout or split into two slides
- **4+ figures**: split into multiple slides (max 2 figures per slide)

Present the user with a slide plan showing:
- Each slide title
- Which skeleton slides are split, and into how many sub-slides
- Total slide count

Use **original skeleton numbering with sub-numbers** for splits: 5a, 5b, 5c.

Wait for user approval before building.

## Step 4: Ask Animation Preference

Before building, ask the user:

> "For animations, should each figure and its text appear on **separate clicks** (click 1: figure, click 2: text), or should they appear **together on one click**?"

Also mention: "Animations are on by default. Say 'no animations' if you want everything visible immediately."

For **text-only slides** (summary, take-home, limitations, etc.), always use bullet-by-bullet animation (each bullet = one click), regardless of the figure animation choice.

## Step 5: Build the Presentation

Use `python-pptx` to build the .pptx. Install if needed:
```bash
pip install python-pptx --break-system-packages
```

### Default Style (overridable)

If the user specifies style preferences (colors, fonts, etc.), follow those instead.

```
Colors:
  NAVY    = #1E2761   (titles, dark backgrounds)
  BODY    = #2D3748   (body text)
  MUTED   = #64748B   (captions, slide numbers)
  WHITE   = #FFFFFF   (light backgrounds)
  ICE     = #CADCFC   (accent text on dark backgrounds)
  PH_BDR  = #CBD5E1   (placeholder border)

Fonts (system-safe only):
  Title: Georgia (bold)
  Body:  Calibri

Dimensions: 16:9 widescreen (10" x 5.625")
```

If non-Latin text is detected in the skeleton, switch to Unicode-safe fonts (e.g., Arial Unicode MS or system default).

### Slide Layout Patterns

**Title slide**: Dark navy background, white text. Paper title, authors, date/event.

**Figure + text slide** (most common):
```
Title:        y=0.15, h=0.95, font=22pt bold Georgia (always visible)
Figure(s):    y=1.2, dashed outline, transparent fill
Text:         below figures, 12-14pt Calibri
Slide number: bottom-right corner, 10pt muted
```

**Two figures side by side**:
```
Fig left:  x=0.6,  y=1.2, w=4.2
Fig right: x=5.2,  y=1.2, w=4.2
```

**Text-only slide**: Title + bullet points, each bullet is a separate text box for individual animation.

### Figure Placeholders

Always use transparent dashed-outline boxes — never fill with color:
```python
shape.fill.background()  # transparent
shape.line.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)
shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH
shape.line.width = Pt(1.5)
```

Center the figure label text vertically and horizontally inside the box.

### Speaker Notes

Copy speaker notes **verbatim** from the skeleton. Append transition words at the end of each slide's notes, after a blank line.

### Animations (Appear on Click)

Add OOXML animation XML to each slide. The key structure:

```
<p:timing>
  <p:tnLst>
    <p:par>
      <p:cTn nodeType="tmRoot">
        <p:childTnLst>
          <p:seq concurrent="1" nextAc="seek">
            <p:cTn nodeType="mainSeq">
              <p:childTnLst>
                <!-- One <p:par> per click group -->
                <!-- Each click-level par uses delay="indefinite" -->
              </p:childTnLst>
            </p:cTn>
          </p:seq>
        </p:childTnLst>
      </p:cTn>
    </p:par>
  </p:tnLst>
</p:timing>
```

Critical detail: each click-group `<p:par>` in the mainSeq must have `delay="indefinite"` in its `<p:stCondLst>`, not `delay="0"`. Using `delay="0"` causes all animations to fire on a single click.

For shapes that appear simultaneously within the same click:
- First shape: `nodeType="clickEffect"`
- Additional shapes: `nodeType="withEffect"`

Each animated shape uses `presetID="1"` (Appear), `presetClass="entr"`.

Title and slide number shapes are NOT added to any animation group — they remain visible from the start.

### Filename

Auto-generate from the paper title:
- Lowercase, replace spaces with underscores
- Remove special characters
- Example: "The Geometry of Context-Dependent Biased Decisions" → `geometry_context_dependent_biased_decisions.pptx`

## Step 6: Visual QA

After building, convert to images and auto-fix any layout issues:

```bash
python scripts/office/soffice.py --headless --convert-to pdf output.pptx
pdftoppm -jpeg -r 150 output.pdf slide
```

The soffice.py script is from the pptx skill: read it at the pptx skill's `scripts/office/soffice.py` path.

Check rendered slides for:
- Title text overlapping with figures (fix: reduce title font or increase gap)
- Text overflow past slide edges (fix: reduce font size or trim text)
- Elements too close together (fix: adjust spacing)

Auto-fix detected issues and regenerate. Do not show intermediate images to the user unless problems cannot be auto-resolved.

## Step 7: Iterative Editing

After delivery, the user may request changes like "rephrase slide 5" or "make the title smaller." When editing:

- Edit the generated `.pptx` file **in-place** using python-pptx
- Only touch the specific slide/element requested
- Preserve all other content, animations, and any manual edits the user made in PowerPoint
- If the user modified the file externally and you detect changes, warn before overwriting

For edits that affect many slides (e.g., "change all title fonts"), it's acceptable to rebuild from the script, but warn the user that their manual PowerPoint edits will be lost.

## Common Pitfalls

- **Title overlap**: Long titles at large font sizes wrap and overlap figures. Use 22pt max for titles, with the title box ending above y=1.1.
- **Animation delay**: Using `delay="0"` instead of `delay="indefinite"` on click-level pars causes all animations to fire at once.
- **Bullet formatting**: In python-pptx, add bullets via XML (`a:buChar`) on the paragraph's `pPr` element. Set `marL` and `indent` in EMU.
- **Shape fill**: Use `shape.fill.background()` for transparent fill, not `shape.fill.solid()`.
- **Font safety**: Stick to system fonts (Georgia, Calibri, Arial). Custom fonts may not render on other machines.
