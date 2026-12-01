---
name: master-execution-blueprint
description: Create evidence-led business blueprints as Word documents.
version: 0.1.1
author: Joseph Calcao, Hermes Agent
license: MIT
platforms: [linux, macos, windows]
metadata:
  hermes:
    tags: [business-planning, strategy, execution, finance, docx]
    related_skills: [docx, xlsx, grounded-citations]
---

# Master Execution Blueprint Skill

Create decision-grade business blueprints that connect evidence, choices,
economics and execution. Content integrity comes first; editorial styling
makes the result easier to use but must never disguise missing evidence or
unsupported projections.

## When to Use

- A founder or team needs one source of truth from premise through execution.
- A launch plan must connect market evidence, offer design, operations,
  economics, milestones and decision triggers.
- A strategic plan needs a polished, navigable Word deliverable.
- An investor or internal operating document needs explicit assumptions and
  auditable calculations.
- Don't use for: a short memo, a pitch deck, a pure brand book, or a financial
  model with no strategic narrative.

## Prerequisites

- Load `docx` before producing the Word artefact.
- Load `xlsx` when the plan contains multi-period projections, scenarios,
  headcount modelling or working-capital logic.
- Load `grounded-citations` and use live research when current market,
  competitor, regulatory or benchmark claims materially affect decisions.
- Establish the brief using `templates/blueprint-brief.md`. Ask only for
  missing answers that would materially change the blueprint; otherwise state
  a conservative assumption and proceed.

## Output Contract

The default deliverable is a verified `.docx`. Add a separate `.xlsx` when the
financial model is too material or complex to audit safely inside Word.
Retain a structured source file (`.md` or the JSON spec used by `docx`) when it
will make revision easier.

Every blueprint must:

1. distinguish **fact**, **assumption**, **estimate** and **decision**;
2. state its evidence cut-off date and operating geography;
3. connect strategic choices to owners, dates, metrics and dependencies;
4. show the drivers behind every material financial output;
5. include a downside case and cash implications, not only an upside story;
6. omit unsupported sections rather than fill them with generic prose; and
7. expose unresolved questions in an assumption and evidence register.

## Procedure

### 1. Frame the decision

Complete the brief before drafting. Identify the document's audience, decision
it must enable, business model, stage, geography, currency, time horizon,
constraints and definition of done.

**Completion criterion:** one primary decision and no unresolved ambiguity that
would change the modelling method or chapter selection.

### 2. Build the evidence base

Collect supplied materials first, then research only the gaps that matter.
Record each material claim with source, date, geography and confidence. Use the
claim classes and source rules in `references/content-and-evidence.md`.

Do not present a benchmark as a fact about the venture. If current evidence is
unavailable, label the value as an assumption and show how the plan changes
when it is wrong.

**Completion criterion:** every externally checkable claim that affects a
choice or forecast is cited, labelled as an assumption, or removed.

### 3. Select chapters, do not force them

Use the core sequence below, adapting titles and emphasis to the actual
venture:

1. Executive Decision Summary
2. Purpose, Premise & Strategic Thesis
3. Market Evidence & Audience
4. Offer, Product or Service Architecture
5. Positioning, Brand & Commercial Model
6. Go-to-Market System
7. Operating Model, Team & Governance
8. Financial Model, Funding & Cash
9. Execution Roadmap
10. Risks, Contingencies & Decision Triggers

Add technology architecture, impact, investment ask, regulatory, supply-chain
or data-governance modules only when material. Merge thin chapters. Omit any
module that would otherwise be filler. See the module rules in
`references/content-and-evidence.md`.

**Completion criterion:** each selected chapter answers a live decision or
supplies evidence required by another selected chapter.

### 4. Model the economics from drivers

Follow `references/financial-model.md`. Start with operational drivers, not a
revenue target. Build base, downside and upside cases. Show price × quantity,
headcount × loaded cost, gross margin, cash burn, runway and funding need.

Treat founder compensation explicitly, but distinguish:

- compensation expense;
- cash actually paid;
- any deferred or accrued amount; and
- the trigger and authority for changing compensation.

Never prescribe legal, tax or accounting treatment without jurisdiction-
specific professional review.

**Completion criterion:** the model reconciles arithmetically, scenario changes
flow from driver changes, and the closing cash balance can be reproduced.

### 5. Write decision-first chapters

For every chapter:

- open with the conclusion, not scene-setting;
- present evidence and assumptions before recommendations;
- explain the rejected alternative when the trade-off is material;
- end with decisions, actions, owner, deadline and dependency;
- cross-reference another chapter only when the dependency is real; and
- use a pull quote, callout or stat card only when it improves comprehension.

Do not impose decorative quotas. One strong visual device in the right place is
better than a mandatory box in every chapter.

**Completion criterion:** a reader can identify what changes, who owns it and
how success will be judged without rereading the chapter.

### 6. Define unambiguous decision triggers

Avoid YES/NO wording whose meaning can invert. Use this form:

```text
Decision: [choice that may change]
Metric: [single measurable signal and evidence source]
Evaluation window: [dates or rolling period]
Pass condition: [operator + threshold]
If pass: [specific action, owner and budget/capacity change]
If fail: [specific corrective action, pivot or stop condition]
Decision owner: [named role]
Decision deadline: [date or time from threshold breach]
```

Cover at minimum the venture's critical demand, unit-economics, cash/runway and
execution-capacity triggers. Add funding, product-market-fit, inventory,
regulatory or hiring triggers only where relevant.

**Completion criterion:** each trigger is testable from a named data source and
both branches specify a materially different action.

### 7. Write the executive summary last

Summarise the thesis, evidence, decisive choices, economics, next 90 days,
capital requirement, top risks and immediate decision. Keep it to the shortest
length that preserves the decision logic; do not force an arbitrary page count.

**Completion criterion:** the summary can stand alone without contradicting the
body or introducing a new number.

### 8. Render honestly in Word

Use the `docx` skill's supported JSON-spec workflow. Do not claim that styled
Markdown, HTML spans or CSS will survive Word conversion. Apply the reliable
editorial mappings in `references/editorial-word.md`.

Use semantic heading styles for navigation and the TOC. Prefer stable Word
constructs—paragraph styles, tables, section breaks, fields and restrained
colour—over fragile layout tricks. If the user requires true magazine art
direction, use a supplied Word template or create a PDF-first layout and state
that it is a different deliverable.

**Completion criterion:** the document opens, its heading hierarchy is intact,
and no requested visual feature is represented by raw HTML or unevaluated CSS.

### 9. Verify content, model and artefact

1. Recalculate all totals and ratios programmatically or in the `.xlsx`.
2. Check that every number in the executive summary matches its source table.
3. Check citations, assumption labels, owners, dates and cross-references.
4. Run the `docx` skill's structure/text readback and package validator.
5. If LibreOffice is available, convert the `.docx` to PDF, inspect every page,
   and fix overflow, orphan headings, split tables and low-contrast text.
6. Note that TOC and page-number fields may require Word/LibreOffice to update.

**Completion criterion:** arithmetic, narrative and rendered artefact agree;
known rendering limitations are disclosed rather than hidden.

### 10. Deliver for use

Return the exact path to the `.docx`, the `.xlsx` when used, the evidence cut-
off date, material assumptions and the next decision due. Do not describe a
source draft or unrendered PDF as the final deliverable.

## Editorial Direction

- **Hierarchy:** one display face and one body face; semantic styles throughout.
- **Colour:** charcoal body text, one accent colour, neutral surface tints.
- **Rhythm:** generous but controlled spacing; chapter starts on new pages.
- **Visuals:** tables for finite comparisons, callouts for warnings, stat cards
  for decision-critical numbers, pull quotes for genuine synthesis.
- **Restraint:** decoration never outranks the decision, evidence or model.

The implementation and fallbacks are defined in
`references/editorial-word.md`.

## Pitfalls

- **Template theatre:** a long document can still be strategically empty.
  Remove any section that does not change a decision or execution path.
- **Static benchmark drift:** geography, stage and sector matter more than a
  generic range. Research current figures or label them as assumptions.
- **False precision:** do not use monthly or annual point forecasts where the
  underlying drivers are uncertain; show scenarios and sensitivities.
- **Revenue without capacity:** reconcile demand with sales cycle, delivery
  capacity, hiring lead time, inventory and working capital.
- **Deferred salary confusion:** deferred cash pay may still create an expense,
  liability, tax or employment issue. Separate the concepts and seek advice.
- **Visual promises the renderer cannot keep:** use documented fallbacks instead
  of HTML/CSS that appears in the final Word file.
- **Decorative repetition:** mandatory pull quotes and boxes create noise.
- **Inverted triggers:** define pass/fail conditions explicitly; never rely on
  an ambiguous YES branch.

## Verification Checklist

- [ ] Audience, decision, geography, currency, stage and evidence date stated
- [ ] Facts, assumptions, estimates and decisions are distinguishable
- [ ] Current material claims are cited or removed
- [ ] Chapters are selected for relevance; no placeholder appendix exists
- [ ] Revenue, payroll, margins, cash and runway reconcile
- [ ] Base, downside and upside cases use explicit drivers
- [ ] Founder compensation separates expense, cash and deferral
- [ ] Every action has an owner and timing
- [ ] Every trigger has a metric, window, pass/fail branch and decision owner
- [ ] Executive summary introduces no unsupported number
- [ ] Word heading structure, tables, headers/footers and fields read back
- [ ] DOCX package validates; rendered pages are inspected when conversion exists
