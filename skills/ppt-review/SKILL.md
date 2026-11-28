---
name: ppt-review
description: Review a PowerPoint deck like an MBB partner for layout, exhibits and page anatomy (never storyline), with yellow review stickies on each slide and optional direct fixes. Use when the user runs /ppt-review (or /frnzed-up:ppt-review), or asks to review, QA, polish or "partner-review" a .pptx deck's layout, formatting, tables, charts, fonts, colours, icons or page structure. Modes - light (stickies only), heavy (also applies the mechanical edits), clean (strips the stickies), beautify (layout suggestions from the reference slides; on by default in light and heavy, off with no-beautify). Not for judging the argument or rewriting content; use storyline for that.
---

# ppt-review

Reviews the deck open in PowerPoint, drives it through COM (`scripts/ppt_com.py`; Windows, PowerPoint and pywin32 required; run it with a Python 3 that has pywin32 installed (`pip install pywin32`), using that interpreter's full path if the bare `python` on your PATH is a different one). Scope is **layout, exhibits, page anatomy**. It never judges the storyline and never rewrites content: wording findings (parallel wording, bold) are suggestions on a sticky only.

## Invocation

As a plugin skill the full name is `/frnzed-up:ppt-review`; the short `/ppt-review` forms below work where the name is unambiguous.

| Command | Effect |
|---|---|
| `/ppt-review light` (default, also bare `/ppt-review`) | No slide content changed. Adds review stickies and a chat summary. |
| `/ppt-review heavy` | Applies the direct edits in `rules.md` (including obvious spelling corrections), then adds stickies (a "Done:" line per edit) for everything else. |
| `/ppt-review clean` | Deletes every `[review]` sticky and nothing else. |
| `/ppt-review beautify` | Beautify only: skips the defect review and adds layout and graphic-element suggestions (see `beautify.md`) as stickies. Never changes the slides. |
| `... no-beautify` (e.g. `/ppt-review light no-beautify`) | Turns the beautify suggestions off for that run. |

**Beautify is on by default** in `light` and `heavy`: every review also adds the beautify suggestions to the same sticky. Add `no-beautify` to skip them.

The path is the deck the user names, or the one open in PowerPoint (ask if more than one is open). If it is not open the script opens it in a window.

## Hard rules

- **Never save.** The skill edits the live deck in the PowerPoint window. The user reviews it, then saves or closes without saving. Say this at the end of every run.
- **Rollback is PowerPoint's own Undo (Ctrl+Z).** Tested on scratch decks opened fresh from disk: a whole `heavy` run reverses in one Undo and restores the deck exactly (fonts, borders, table conversion, grid snaps, page numbers, footnote and status-tag format, master merge, chart labels, icon sizes). Stickies are a separate Undo step. After undoing spelling corrections the text is identical but PowerPoint may keep the text split into more runs (formatting unchanged). If the user already made edits in that window before the run, Undo order still applies: tell them to Undo straight after reviewing if they want it gone. After saving there is no way back.
- No storyline critique. No content rewriting. No auto-added content (sources, titles, captions): those are stickies.
- Close or touch only the deck being reviewed. Never close other open presentations.

## Workflow

1. **Understand and confirm the target:** deck path, mode. State one line back if anything is ambiguous.
2. **Facts:** `ppt_com.py inspect <deck>` (theme fonts and colours, master grid, per-slide shapes, bold ratio, fonts, sizes). Read the slide classification: title, divider, content. Title and divider slides are exempt from exhibit, source and footnote rules.
3. **Render before:** `ppt_com.py render <deck> --out <scratchpad>/render --tag before`. Look at the PNGs; the script cannot see everything (blur, crowding, visual balance).
4. **Mechanical findings:** `ppt_com.py check <deck> > <scratchpad>/findings.json`.
5. **Judgment findings:** read the inspect dump and the renders against `rules.md` and `style-reference.md`; append items to `findings.json` for the rules the script cannot detect (A1 topic titles, A2, A3, A7, E2 to E6, C2 and C3 intent, I1, I3, W1 parallel wording, B1 what to bold, D1 deep-dive signalling, H4 pictures). Spelling (S1) and unusual acronyms or repeated words (S2) are script-detected: read them for false alarms, and if a flagged word is a real client term, tell the user to add it to `scripts/spell_ignore.txt` (do not edit that file yourself unless asked). Each item: `{slide, part:"review", rule, severity, text, suggestion}`. Every suggestion is explicit and to the point ("Title is a topic. Suggest: '...'"). Use slide 0 for deck-level items (summary only, no sticky).
6. **Heavy only:** `ppt_com.py fix <deck>` (optionally `--only L4,L5`). Take its JSON "Done" list, then re-run `check` so the remaining findings reflect the fixed deck; merge the Done items (`part:"layout"`) with the new findings.
6b. **Re-check after fixes.** Render the fixed slide and look for problems the fixes created (font swaps reflow text: check gutters, overflow, bottom margin). When a rule fires on one element, apply it to every element of the same kind on the slide (all bullets, all callouts, all labels), not just the first one found.
6c. **Polish pass (separate from defects).** List as Polish items: emphasis consistency across parallel items, italics used as emphasis, number style (digits vs words, rule W2), gutters under about 18pt, isolated statements that need a visual anchor (rule, box), empty bands in panels. Runs on every review, light or heavy.
6d. **Beautify (on by default; skipped only with `no-beautify`).** Follow `beautify.md`: classify each content slide, pick the matching reference pattern, look at that `examples/ref-NN.png`, and append at most 2 items per slide as `{slide, part:"beautify", rule:"ref-NN", severity:"Polish", text:"<what the slide holds. Suggest: the pattern and how, with theme fonts and colours>"}`. For `/ppt-review beautify` alone, do steps 1 to 3, then 6d, 7 and 9 (skip the defect checks).
7. **Stickies:** `ppt_com.py annotate <deck> --findings findings.json` (Must and Should take up to 4 items; extras roll into "+N more"; Polish and Beautify never do, see Sticky format).
8. **Render after and compare** (`--tag after`, then `compare`). A slide whose changed % is unexpectedly high gets reported in the summary.
9. **Summarise in chat:** counts by severity, recurring issues across the deck, slides with the most Must items, anything it could not check, and the reminder: not saved, Ctrl+Z to undo, `/ppt-review clean` to strip stickies.

## Sticky format

One yellow sticky per slide with findings, named `[review] slide N`, placed just to the right of the slide (off-canvas, so it never appears in slideshow, PDF export or renders). Parts:

- **Layout:** `Done:` lines (heavy mode) and layout observations needing no decision.
- **Needs review:** numbered items, each `[Severity - Rule] what is wrong. Suggest: what to do.`
- **Polish:** one line, `Polish: item - fix; item - fix.`
- **Beautify:** up to 2 pattern suggestions, each naming its reference image (omitted with `no-beautify`).

Must and Should items take the four slots first. Polish items always appear on the note, briefly, on one "Polish:" line, never hidden inside "+N more". Severity: Must, Should, Polish (see `rules.md`). Slides with nothing to report get no sticky.

## Defaults (change on request)

Snap tolerance 6pt (`--tol`). Minimum body text 12pt, footnote 9pt, status tag 10pt bold underlined. Table auto-conversion limit 8 columns x 15 rows, no merges, no mixed formatting inside a cell. Divider-slide sticky only when the deck is under 15 slides. Sticky cap 4 per part (`--cap`).

## Style reference

`examples/ref-01..15.png` are the user's own liked slides; they ship with the plugin. `style-reference.md` maps each liked pattern to its image. Use them to calibrate judgment calls (density, legend placement, callout look); the written rules win on any conflict.
