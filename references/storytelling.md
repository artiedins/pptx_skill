# Storytelling & Executive Structure

Strong slides fail when the storyline is weak. Plan the argument before touching coordinates, fonts, or colors.

## 1. Core Principles

- **Pyramid Principle (BLUF)**: Lead with the governing recommendation or bottom-line answer on Slide 2, then group supporting arguments underneath, and put raw evidence underneath each argument. Never make executives wait until Slide 12 to learn the point.
- **SCQA / SCR Opening**: Frame the executive summary cleanly:
  - **Situation**: Agreed baseline context in one sentence.
  - **Complication**: What changed, broke, or created urgency right now.
  - **Question / Resolution**: The explicit decision or action required.
- **MECE Grouping**: Every list of pillars, drivers, options, or risks must be Mutually Exclusive (no overlap between buckets) and Collectively Exhaustive (no obvious gap left unaddressed).
- **One Clear Message Per Slide**: If a slide tries to prove two unrelated points, split it.

## 2. Assertion Titles & The Title-Reading Test

Never use topic labels as slide titles. State the takeaway directly so a busy leader can grasp the deck in 30 seconds.

| Weak Topic Label | Strong Assertion Title |
| --- | --- |
| Budget Overview | Infrastructure spend settles near $48M under three zero-sum trade-offs |
| Competitive Landscape | Regional consolidation gives established platform providers pricing leverage |
| Q1 Roadmap | Complete regional cutover by March 2026 to clear the six-month peak traffic window |
| Recommendations | Three Q1 leadership decisions lock in launch readiness against four execution risks |

**Rules for titles**:
- Keep titles concise (1 to 2 lines max, roughly 10 to 16 words).
- Omit trailing periods on slide titles (except standard abbreviations like `U.S.` or `Inc.`).
- **Title-Reading Test**: Run `pptx_tool.py inspect deck.pptx` and read only the slide titles in order. If the sequence of titles reads like a coherent executive summary, the storyline is sound. If titles sound like folder names, rewrite them.

## 3. Presented vs. Self-Study Decks

Decide the consumption mode before drafting copy:

| Dimension | Presented (Live Talk) | Self-Study (Read-Ahead / Memo Deck) |
| --- | --- | --- |
| Primary job | Visual anchor while speaker talks | Stand-alone executive document |
| Words per slide | 40 to 90 words | 110 to 210 words (structured, scannable) |
| Visual density | High whitespace, big KPIs, minimal labels | Structured matrices, callout takeaways, compact tables |
| Speaker notes | Full verbal narrative and transitions | Executive talking points, Q&A backups, sources |
| Forbidden trap | Reading dense bullet paragraphs verbatim | Dumping prose walls without scannable headers |

Even in self-study executive decks, never dump walls of prose. Use bold lead-in phrases (3 to 5 words), short parallel items, KPI anchors, and explicit decision/action tables so a reader can skim any slide in under 10 seconds.

## 4. Storyline Archetypes

Pick the structure that matches the decision:
1. **Executive Decision Brief**: Cover -> Executive Summary (BLUF + 3-4 KPIs) -> Trigger/Context -> Market/Budget Reality -> Evidence/Data (2-3 slides) -> Strategic Alignment -> Timeline/Window -> Priority Actions -> Decisions & Risks.
2. **Proposal / Pitch**: Cover -> Problem & Stakes -> Proposed Solution -> Proof / Economics -> Implementation Plan -> Team & Next Steps.
3. **Status / Program Review**: Cover -> Rag Status Dashboard -> Milestones Hit -> Blockers & Mitigations -> Upcoming Decisions -> Resource Needs.
4. **Technical / Architecture Review**: Cover -> Design Goal & Constraints -> System Architecture -> Trade-off Matrix -> Benchmark Results -> Rollout Plan.

## 5. Copy Densification Checklist

Before finalizing slide text, cut every word that does not carry evidence or action:
- Replace vague adjectives ("significant growth", "major risk") with exact numbers, dates, dollar figures, and named owners.
- Keep parallel grammatical form across bullets, cards, and table rows (start all action items with verbs: "Lock", "Submit", "Qualify").
- Put provenance on every data slide (`Source: Quarterly Platform Capacity Report, Q4 2026`) in a crisp bottom footer.
- Write substantive speaker notes on every slide so the deck carries both the visual argument and the spoken context.
