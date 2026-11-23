# ppt-review rules

Columns: **Bucket** is `Edit` (applied in heavy mode, logged as "Done:") or `Sticky` (suggestion only, always). **By** is who detects it: `script` (`check`) or `me` (judgment from the inspect dump and renders). Severity: Must, Should, Polish.

## Hygiene

| ID | Rule | Bucket | Sev | By |
|---|---|---|---|---|
| H1 | No placeholder text (TBD, XX, lorem), no empty placeholders | Sticky | Must | script |
| H2 | No text overflow, no overlapping text boxes, nothing off the slide or outside the margins | Sticky | Must | script |
| H3 | No hidden slides, leftover comments, stray speaker notes, animations or transitions | Sticky | Should | script |
| H4 | Pictures not blurry, stretched or badly cropped | Sticky | Should | me |

## Layout

| ID | Rule | Bucket | Sev | By |
|---|---|---|---|---|
| L1 | One master across the deck | Edit | Must | script |
| L2 | Title, footer, date and page-number placeholders sit at the master positions | Edit | Must | script |
| L3 | Objects within the tolerance of the master left margin or body top snap to it. Further off: sticky via H2 | Edit | Should | script |
| L4 | Fonts outside the master theme (major or minor) are replaced with the master font. Sizes untouched. Symbol fonts allowed | Edit | Should | script |
| L5 | Text boxes have no border | Edit | Should | script |
| L6 | Page number on (not on the title slide) | Edit | Should | script |

## Page anatomy

| ID | Rule | Bucket | Sev | By |
|---|---|---|---|---|
| A1 | Title: an action title (full sentence stating the conclusion), at most 2 lines | Sticky | Must | script (missing, over 2 lines), me (topic vs conclusion) |
| A2 | One message per slide | Sticky | Should | me |
| A3 | One main exhibit (a second only when two findings are inseparable) | Sticky | Should | me |
| A4 | Exhibit slides carry a source line (missing = sticky). Footnotes are numbered inline in one paragraph, separated by "; " (e.g. "1. ...; 2. ...; 3. ..."), 9pt, spanning the page width, unless the page is split in two background colours, then the width of the left part (format = edit) | Edit format, sticky if missing | Must | script |
| A5 | Status tag (Preliminary, Illustrative, Draft, Backup, Deep dive, For discussion) sits under the title, left, 10pt bold underlined (format = edit; a missing or wrong tag = sticky) | Edit format | Should | script |
| A6 | With more than one non-grey colour on a slide, a legend or caption sits top right under the title | Sticky | Should | script (candidate), me (confirm) |
| A7 | Not crowded: generous white space | Sticky | Should | me |
| A8 | Minimum body text 12pt (footnotes excluded). Overflow is never solved by shrinking the font | Sticky | Should | script |

## Tables

| ID | Rule | Bucket | Sev | By |
|---|---|---|---|---|
| T1 | Tables are text boxes with hairline row dividers, never table objects or borders. Simple tables (up to 8 columns x 15 rows, no merges, no mixed formatting in a cell) are converted; others get a sticky saying why | Edit, else sticky | Should | script |
| T2 | Row and column headers present and bold (bolding is part of the T1 conversion; a missing header = sticky) | Edit bolding, sticky if missing | Must | me |

## Exhibits

| ID | Rule | Bucket | Sev | By |
|---|---|---|---|---|
| E1 | Native charts: data labels on; redundant legend dropped on single-series charts | Edit | Polish | script |
| E2 | Axes, units and time period present | Sticky | Must | me |
| E3 | Number formats, decimals, units and date formats consistent | Sticky | Should | me |
| E4 | Flat: no 3D, gradients or shadows | Sticky | Polish | me |
| E5 | The element that proves the title is highlighted, the rest grey | Sticky | Should | me |
| E6 | Category order consistent across charts; bars sorted where sensible | Sticky | Polish | me |

## Colour and icons

| ID | Rule | Bucket | Sev | By |
|---|---|---|---|---|
| C1 | Palette is the master theme colours. Off-theme RGB flagged with the nearest theme colour | Sticky | Should | script |
| C2 | One accent plus grey. More than 4 distinct non-grey fills flagged | Sticky | Should | script |
| C3 | Colour is never the only cue (red vs green needs a second cue) | Sticky | Should | me |
| I1 | One icon family: same style, stroke and colour across the deck | Sticky | Should | me |
| I2 | Icons on a slide share one size (resized to the most common height) | Edit | Polish | script |
| I3 | Icons used sparingly, always with a text label. No clip art or emoji | Sticky | Polish | me |

## Wording form and emphasis

| ID | Rule | Bucket | Sev | By |
|---|---|---|---|---|
| W1 | Parallel wording in bullet lists, table headers and labels: same grammatical form, tense and similar length. The sticky gives the parallel rewrite | Sticky | Should | me |
| W2 | Number style consistent across the slide (digits for counts in body text) | Sticky | Polish | me |
| B1 | Bold only: table headers, the key figure or phrase that proves the title, bullet lead-ins (first 1 to 3 words, when bullets are parallel), callout text on the main finding. Not whole sentences (about 10 to 15% of body text at most), not more than one bold run per bullet, not in footnotes or inside titles, no stacked emphasis, underline reserved for the status tag, no italics for emphasis. The sticky says what to bold or unbold | Sticky | Should | script (over 30% bold), me (what to bold) |

## Spelling and dubious elements

Spell check uses Word's proofing engine (English US) on a private hidden Word instance, over every text in the deck including table cells. It never touches the user's own Word.

| ID | Rule | Bucket | Sev | By |
|---|---|---|---|---|
| S1 | Spelling. **Obvious** = an all-lowercase word whose top Word suggestion is one edit away (insert, delete, substitute or swap), e.g. recieve to receive: corrected in place (formatting kept), logged as "Done: Corrected spelling: ...". Everything else (capitalised words and names, no or distant suggestion, unknown terms) = sticky listing the word and the closest options. If over 30% of words look misspelled the deck is probably in another language: auto-fix is skipped and a deck-level note says so | Edit obvious, sticky the rest | Should | script |
| S2 | Dubious elements, sticky only: acronyms of 2 to 6 capitals that are not in the common-acronym list, not defined in the deck as "Long form (ABC)" or "ABC (long form)", and not in the ignore list (suggest spelling out on first use or a glossary); repeated words ("the the") | Sticky | Should | script |

`scripts/spell_ignore.txt` holds the user's own terms, names and acronyms that must never be flagged (one per line). Known limits: Word's dictionary accepts a capitalised "Teh", and spelling is English only.

## Deep dives and dividers

| ID | Rule | Bucket | Sev | By |
|---|---|---|---|---|
| D1 | A deep dive is signalled on the parent page: callout text tied by a line or arrow to the element, or a bracket spanning categories, or a colour marked in the legend; text says "deep dive in appendix" and may name the page. Flag unsignalled deep dives and deep dives nothing refers to | Sticky | Should | me |
| D2 | Divider slide in a deck under 15 slides: consider removing | Sticky | Polish | script |

## Exemptions and notes

- Title and divider slides are exempt from A, T, E, C, I, W and B rules. Hygiene and L rules apply to all slides.
- Review stickies (`[review] ...`) are never checked or edited.
- The rule text above is the spec; `scripts/ppt_com.py` implements the `script` column.
