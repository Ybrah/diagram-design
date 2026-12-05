# Diagram-type advisor

Pick the diagram that makes the reader understand the point fastest, propose it, and let the user confirm. The 54 types and their layout rules live in diagram-design ([`../../diagram-design/SKILL.md`](../../diagram-design/SKILL.md) §3); this file is the decision procedure that sits in front of that table.

**Always ask** unless the user already named the type ("a swimlane of…", "an org chart"). A named type skips the question; still warn if it fights the content (see *Push back* below).

---

## 1. Read the context

Collect, in this order, before choosing anything:

1. **The user's words**: what they want the diagram to *show* and to whom.
2. **The target spot**: the slide's title and body text, or the document section around the insertion point. For an existing file, read it: `slide_text.py` from the pptx skill if installed, else `python-pptx`; for Word, the paragraphs around `--after-text`.
3. **The data**: lists, steps, actors, numbers, dates. Count the items: the count limits the choice.
4. **The medium and box** from `office_theme.py inspect`: slide or page, and the box's shape (wide, square, tall).

Write the takeaway as one sentence ("Orders go through three services before payment"). If you cannot, ask the user what the reader should conclude: the diagram cannot be chosen without it.

## 2. Should this be a diagram at all?

| Content | Better as |
|---|---|
| Items with attributes, no relationships | Table |
| 3–5 parallel points with no order or links | Bullets or icon rows |
| One number that matters | A large stat callout |
| A relationship that one sentence states | The sentence |

If one of these fits better, say so and offer it alongside the closest diagram. Don't draw a diagram just because one was asked for.

## 3. Classify the question the reader asks

Find the reader's question, then shortlist from its row. Type names link to their reference in diagram-design.

| The reader asks… | Signals in the content | Shortlist (first is usually best) |
|---|---|---|
| **What are the parts and how do they connect?** | components, services, systems, "talks to", "calls", "stores" | Architecture · Deployment (where it runs) · Data flow (who does what with data) · Dependency graph |
| **What happens, in what order?** | steps, "then", "after", numbered stages | Steps (≤7 linear stages) · Process (several actors with handoffs) · Flowchart (decisions/branches) · Swimlane (who owns each step) |
| **Who talks to whom over time?** | requests, responses, actors exchanging messages | Sequence |
| **What states can it be in?** | status, lifecycle, "moves to", retries, cancelled | State machine (lifecycle phase map pattern) |
| **How is it organised / who reports to whom?** | hierarchy, parent/child, teams, owners | Org chart (people, escalation) · Tree (decomposition) · Nested (containment, scope) · Layer stack (abstraction levels) |
| **When does it happen?** | dates, quarters, milestones, phases | Timeline (events) · Gantt (tasks with durations) · Story map (releases) |
| **How do options compare?** | 2 criteria → positions; 3–5 scores per option | Quadrant (2 axes) · Radar (3–5 criteria, ≤4 entities) |
| **How much, and how does it change?** | numbers per category or over time | Bar · Line · Waterfall (bridge from A to B) · Treemap (part of whole) · Heatmap (grid of values) · Sankey (flows splitting and merging) · Scatter |
| **What overlaps or narrows?** | shared traits; drop-off between stages | Venn (2–3 sets) · Pyramid / funnel |
| **What causes the problem?** | root cause, contributing factors | Fishbone |
| **What did the experience feel like?** | customer stages, emotions, touchpoints | User journey · Service blueprint (with backstage) |
| **What changed?** | before/after topology | Architecture delta |
| **What keeps reinforcing itself?** | flywheel, loop, "which feeds" | Loop |

When behavior (queues, enforcement, trust boundaries, retries) carries the meaning, check diagram-design's `references/semantic-patterns.md` first, as its SKILL.md §3 says.

**Numbers:** since diagrams go in as pictures, diagram-design's charts are fine. If the user later wants to edit the data in Office, a native Office chart (the pptx skill's `addChart`) is the better tool: mention it in one line when the content is mostly a chart.

## 4. Fit the medium and the box

| Constraint | Rule |
|---|---|
| **Slide** | One message per slide. Aim for 4–7 nodes; above 9, split across two slides or pick a coarser grouping. Labels of 1–4 words. |
| **Document** | More detail is fine (up to ~12 nodes), but the box is narrow: ~6–6.5in at the recommended viewBox. Sublabels carry what a slide would say aloud. |
| **Wide, short box** (ratio ≥ 2:1, e.g. under a title slide) | Horizontal grammars: Steps, Timeline, Process, Sequence (few actors). |
| **Square or tall box** (two-content layouts, a doc column) | Vertical grammars: Tree, Org chart, Layer stack, Pyramid, vertical Steps, Flowchart top-to-bottom. |
| **Item count beyond the type's budget** | Check diagram-design's `references/layout-budget.md`; if over, split or group first. |

Drop shortlist entries the box cannot hold before proposing.

## 5. Propose and ask

Use AskUserQuestion with **one question, 2–3 options**, the recommended one first with "(Recommended)" in its label. Each option has:

- **label**: the type name
- **description**: one line: why it fits *this* content, and the trade-off
- **preview**: a small ASCII sketch of *this* content in that layout (real labels, not placeholders), no wider than ~50 characters

Example for "show how a customer order flows through our systems" on a 16:9 slide:

```
Option 1, Data flow (Recommended):  fits the takeaway "data moves through 3 systems"
  [Web shop] ──order──▶ [Order API] ──event──▶ [Payments]
                              │
                              └──▶ [(Orders DB)]

Option 2, Swimlane: use it if the point is who owns each step
  Customer │ place order ─┐
  Sales    │              └▶ confirm ─┐
  Finance  │                          └▶ charge card

Option 3, Sequence: use it if the timing of request and response matters
  Shop      API      Payments
   │─order──▶│          │
   │         │─charge──▶│
   │◀──ok────│◀──ok─────│
```

If the user picks "Other", take their answer and confirm the type in one line before drawing.

## 6. Push back (named type, wrong fit)

If the user names a type that fights the content, draw what they asked, but say why in one line first and offer the better type. For example, a pie-like part-of-whole asked as a Venn, or 15 steps asked for one slide. Never refuse.

## 7. Batch requests

For "add diagrams to this deck/report", read the whole file first, list the candidate spots (slide or section, takeaway, proposed type), and ask once with that list, not once per diagram. Use AskUserQuestion with multiSelect when the user should choose which spots get a diagram.
