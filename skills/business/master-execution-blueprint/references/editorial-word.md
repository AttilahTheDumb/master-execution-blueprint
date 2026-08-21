# Editorial Word Implementation

## Principle

Preserve semantic structure and rendering reliability before adding editorial
devices. A beautiful page that breaks navigation, exposes raw markup or shifts
between Word versions is a failed deliverable.

## Capability Map

| Requirement | Reliable default | Conditional / fallback |
| --- | --- | --- |
| Title and chapter pages | Heading styles, page breaks, centred numeral paragraph | Full-bleed art direction requires a tested template or PDF-first design |
| Mixed italic / regular heading | Use one heading treatment by default | Rich runs in a custom renderer; verify TOC and outline behaviour |
| Drop cap | Large initial run as a restrained approximation | True drop cap needs template or Word XML and rendered verification |
| Three-part header / footer | Three-cell borderless table in a tested template / custom renderer | Basic `docx` helper supports simple header/footer text only |
| Page number / TOC | Word fields via the `docx` skill | Fields may show placeholders until Word/LibreOffice updates them |
| Pull quote | One-cell table, accent rule, italic text | Avoid floating text boxes unless template-tested |
| Callout | One-cell shaded table with label and body | Keep rows unsplit where possible |
| Stat cards | Small fixed table with large value and concise label | Do not shrink text to fit excessive cards |
| Two-column comparison | Two-column table for finite content | Flowing newspaper columns require section XML and careful testing |
| Off-white background | Use off-white surface tints in boxes and title bands | Word page background may not print/export consistently; default paper can stay white |
| Accent colour | One accent plus neutral text / surfaces | Check contrast in PDF and greyscale |

Do not place HTML spans, CSS floats or Markdown-specific extensions into the
source and assume Word will interpret them.

## Recommended Theme

Use available, embeddable-safe or widely installed fonts. A robust default is:

- display / chapter: Georgia or Times New Roman;
- body: Arial, Aptos or Times New Roman;
- body colour: `1C1C1C`;
- secondary text: `595959`;
- one accent: choose one of `722F37`, `2D4A3E`, `1E3A5F`, `B8860B`;
- surface tint: `F0EDE8`;
- rules / borders: a light neutral derived from the surface tint.

Use the brand's actual typefaces only when the files and licensing are
available and the output environment can render them.

## Hierarchy

- Title: 28–38 pt, restrained tracking, no competing subtitle scale.
- Chapter numeral: 24–32 pt in the accent colour.
- Heading 1: 18–22 pt.
- Heading 2: 13–16 pt.
- Body: 10.5–11.5 pt with 1.15–1.3 line spacing.
- Caption / source: 8.5–9.5 pt, never below readable contrast.

Keep chapter titles semantic Heading 1 paragraphs so they appear in the TOC.
Do not replace semantic headings with decorative body paragraphs unless a
custom renderer also sets the Word outline level and this is verified.

## Headers and Footers

A true three-part design should use a borderless three-cell table:

- header left: short document title;
- header centre: current chapter or section;
- header right: version, date or confidentiality marker;
- footer left: section identifier when genuinely useful;
- footer centre: PAGE / NUMPAGES field;
- footer right: project or organisation name.

Use separate Word sections when the centre header must change by chapter.
Disable “link to previous” only where the section content differs. The basic
`docx` helper cannot construct this full pattern; use a tested template or a
small custom python-docx renderer rather than claiming otherwise.

## Editorial Devices

### Pull quote

Use only for a sentence that compresses the chapter's real insight. Render as a
one-cell table with an accent left rule or pale fill. Avoid quotation marks if
the text is synthesis rather than a verbatim quotation.

### Callout

Prefix with a functional label—`Decision`, `Evidence`, `Assumption`, `Risk` or
`Action`. The label should tell the reader why the box exists.

### Stat cards

Each card needs:

- one value or range;
- a short label;
- unit and period; and
- source or assumption marker.

A number without unit, period or provenance is decoration, not information.

### Comparison layouts

Use a two-column table for paired options, SWOT-like contrasts or current vs
future state. Do not use flowing columns for long prose unless a renderer and
PDF inspection confirm page breaks and reading order.

## Rendering Workflow

1. Use the `docx` skill to create the Word file from a JSON spec, or apply a
   supplied `.docx` template through the supported templating workflow.
2. Use semantic headings and supported paragraph/table blocks.
3. Read the file back with the `docx` structure and text tools.
4. Run the package validator.
5. If LibreOffice exists, convert to PDF and inspect every page, including the
   title, TOC, first chapter, widest table, longest callout and final page.
6. Correct widows, orphan headings, clipped text, split decision boxes, weak
   contrast and unexpected blank pages.
7. Update fields in Word/LibreOffice when final page references matter.

## Acceptance Checks

- No raw HTML, CSS or template tokens are visible.
- Heading outline matches the intended chapter hierarchy.
- TOC and page fields exist; any unpopulated field limitation is disclosed.
- Tables fit within margins and remain legible.
- Callouts and stat cards retain labels, units and provenance.
- Headers and footers do not collide with body content.
- Colour remains readable in greyscale and under normal office printing.
- No decorative feature was claimed unless it appears in the inspected output.
