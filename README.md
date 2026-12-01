# Master Execution Blueprint

An evidence-led agent skill for creating decision-grade business blueprints as verified Word documents.

It connects strategy, assumptions, financial drivers, execution ownership and measurable decision triggers. Editorial styling supports comprehension; it does not disguise missing evidence.

## Why this exists

Many AI-generated business plans are long but operationally weak: uncited claims, target-driven forecasts, generic chapters and attractive formatting that cannot survive conversion to Word.

This skill instead requires:

- facts, assumptions, estimates and decisions to remain distinguishable;
- material external claims to be cited or removed;
- forecasts to begin with operational drivers;
- downside, base and upside scenarios;
- profit, cash and founder compensation to remain separate;
- actions to have owners, timing and completion evidence;
- decision triggers to define materially different pass and fail actions; and
- the final DOCX to be read back and validated.

## Repository structure

```text
skills/business/master-execution-blueprint/
├── SKILL.md
├── references/
│   ├── content-and-evidence.md
│   ├── editorial-word.md
│   └── financial-model.md
└── templates/
    └── blueprint-brief.md

examples/fieldnote-studio/
├── example-brief.md
├── build_example.py
├── fieldnote-execution-blueprint.docx
├── fieldnote-financial-model.xlsx
└── verification.json
```

## Install in Hermes Agent

### Direct install

```bash
hermes skills install https://raw.githubusercontent.com/AttilahTheDumb/master-execution-blueprint/main/skills/business/master-execution-blueprint/SKILL.md
```

Hermes installs the linked files under `references/` and `templates/` with the skill.

### Add as a skill tap

```bash
hermes skills tap add AttilahTheDumb/master-execution-blueprint
hermes skills install master-execution-blueprint
```

Start a new session or run `/reload-skills`, then load it with:

```text
/skill master-execution-blueprint
```

## Use with other agents

Copy `skills/business/master-execution-blueprint/` into the skills directory used by an Agent Skills-compatible client. `SKILL.md` is the entry point; its references and brief template are loaded only when needed.

## Example request

```text
Create a Master Execution Blueprint for a UK productised research service.
The decision is whether to run a 60-day founder-led pilot at £3,500 per sprint.
Use GBP, show downside/base/upside economics, separate founder compensation
expense from cash paid, and deliver a verified DOCX plus financial workbook.
```

The worked Fieldnote Studio example is fictional. It deliberately treats price, demand, capacity, delivery cost and collection timing as assumptions rather than invented market facts.

### Example base case

| Driver / output | Value |
| --- | ---: |
| Price per sprint | £3,500 |
| Completed sprints | 28 |
| Revenue | £98,000 |
| Direct cost | £19,200 |
| Contribution margin | 80.4% |
| Founder compensation expense | £48,000 |
| Founder cash paid | £24,000 |
| Operating profit | £9,500 |
| Closing cash | £58,500 |

The example includes an executive decision summary, assumption register, operating model, financial scenarios, 90-day roadmap and testable decision triggers.

## Rebuild the example

```bash
python -m venv .venv
. .venv/bin/activate
pip install -r requirements.txt
python examples/fieldnote-studio/build_example.py
pytest -q
```

The generator independently reconciles the financial scenarios before writing the workbook and DOCX.

## Word rendering boundaries

Reliable defaults include semantic headings, TOC/page fields, restrained colour, tables, callouts, stat cards and three-part headers/footers created by the example renderer.

True magazine art direction—full-bleed pages, floating sidebars, complex columns and font-dependent compositions—requires a tested Word template or dedicated renderer. The skill does not claim that HTML or CSS will survive generic Markdown-to-Word conversion.

Word and Excel may need to update fields and formula caches when the example files are opened. The generated packages are structurally validated, but this repository does not substitute for legal, tax, accounting or investment advice.

## Development

```bash
pip install -r requirements.txt
pytest -q
```

The tests validate frontmatter, linked files, financial reconciliation, workbook structure and DOCX structure.

## Licence

MIT. See [LICENSE](LICENSE).

## Maintenance

This repository is the canonical source for the skill. Release from a reviewed commit after regenerating the example and running pytest. The annual unit price is revenue divided by completed projects. Founder compensation deferred during the year reconciles economic profit to cash flow in this fictional model. Regenerate the pinned dependency file with `uv pip compile --generate-hashes requirements.in -o requirements.txt`.
