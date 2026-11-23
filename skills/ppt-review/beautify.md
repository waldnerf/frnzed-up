# Beautify

Layout and graphic-element suggestions, matched to the user's liked reference slides (`examples/ref-NN.png`, mapped in `style-reference.md`). Suggest only: beautify never changes a slide. Runs by default in `light` and `heavy` (skip with `no-beautify`), or alone with `/ppt-review beautify`.

## Procedure

1. Skip title and divider slides, and slides that already follow a matching pattern.
2. For each content slide, work out what the content is (see the map below). Match only when the pattern clearly fits.
3. Open the matching `examples/ref-NN.png` and look at it before writing the suggestion.
4. Write at most 2 suggestions per slide, strongest first. Nothing is better than a forced suggestion.
5. Each suggestion states: what the slide holds now, the pattern and the reference (`ref-NN`), and concrete how-to steps in the deck's own theme fonts and theme colours: where things go, what gets bold, which element becomes a pill, bracket, icon or panel. One accent colour plus grey. No new colours, no new fonts.
6. Output item: `{slide, part:"beautify", rule:"ref-NN", severity:"Polish", text:"<holds now>. Suggest: <pattern and steps>"}`.

## Pattern map

| Slide content | Suggest | Ref |
|---|---|---|
| 3 to 6 parallel points as plain bullets | Numbered list: large coloured serif numerals as markers, bold lead-in per item, key figures oversized in one palette colour, body in sans | 01 |
| A takeaway or summary sitting in the body text | Grey right panel titled "Key takeaways", bold labels, title alone in the left column or above | 01, 09, 10 |
| Comparison of 3 or more options, concepts or archetypes | Repeated column pattern: bold header, dot connector, description, bullets, same structure in every column | 02 |
| A table or list with groups and values | Text table with hairline row dividers and bold headers; navy side band grouping rows; values as pill badges; bracket spanning rows to one shared value | 03 |
| Categories with descriptions, each with an icon opportunity | Coloured category label left, bullets right, hairline between groups, one icon under each label | 04 |
| Items placed on two dimensions | 2x2 with numbered bubbles, bubble size as a third variable, legend top right, numbered key at right | 05 |
| Several parallel workstreams or modules | Three-column page, each column with a header and a right-aligned icon, KPI pills, a gauge or Harvey balls for assessment | 06 |
| Applicability or coverage across items (yes/no matrix) | Check-mark matrix, one light teal highlight column or row explained by a legend chip, faint column guides | 07 |
| Row labels with the same attributes per option | Row-labelled table: bold row labels left, column headers with a rule beneath, an arrow spanning columns where content is shared, no borders or fills | 08 |
| Tiers, levels or governance | Tier diagram with numbered circles matching the text, grey takeaway panel at right | 09, 10 |
| A process or phased plan | Chevron header row with icons, bullets below, timeline of dots under each column | 11 |
| Levels of proficiency, maturity or coverage | Harvey balls with a legend; check icons for applicability; rounded frame grouping columns under one label | 12 |
| A sequence over time | Vertical timeline: dot, label left, description right; highlight the key step in light teal | 13 |
| Items with a status | Status icons (done, under way, not started) with a legend top right; row hierarchy group, sub-element, activity, status, next steps | 14 |
| A header band over structured rows | Navy header band with white bold labels and icons, numbered badge per row, bullets with bold key phrases, hairline separators | 15 |
| One key caveat or message buried in text | Dark callout box with a pointer to the element it qualifies | 06 |
| A point that continues on another page | Light teal highlight with a "deep dive ahead" chip top right, and signal the appendix page | 13 |

## Never suggest

- A blue italic accent phrase in titles, dense or small-text layouts, or the decorative pyramid with numbered circles (the user rejected them).
- Teal as the only colour for oversized figures: use any theme palette colour.
- Anything that needs content the slide doesn't have (new numbers, new claims). Layout and graphic form only; storyline and wording stay out of scope.
