# frnzed-up

Franz's personal Claude Code plugin. It bundles three skills that were written for his own work and are loaded together: structured consulting problem solving, his writing voice, and partner-style PowerPoint layout review.

Skills run as `/frnzed-up:<skill>`, for example `/frnzed-up:ppt-review light`.

## What is inside

| Skill | What it does | How it runs |
|---|---|---|
| [problem-solve](skills/problem-solve/SKILL.md) | MBB-style problem solving: frameworks, issue trees, market sizing, profitability, market entry, M&A and due diligence cases. Backed by 113 reference files. | Only when you ask for consulting-style analysis. It does not trigger for storylines, slide copy or paper summaries. |
| [voice](skills/voice/SKILL.md) | Franz's writing voice: claim first, no em dashes, no contrastive negation, a banned-word list, rules for slide and exhibit titles. | When drafting text on his behalf: posts, reports, articles, emails, slide copy. |
| [ppt-review](skills/ppt-review/SKILL.md) | Reviews the deck open in PowerPoint for layout, exhibits and page anatomy, with yellow review stickies per slide. Never judges the storyline and never saves the deck. | `/frnzed-up:ppt-review light`, `heavy`, `clean`, `beautify`. |

## Requirements

- Claude Code.
- `ppt-review` only: Windows, desktop PowerPoint, Python with `pywin32`. The skill expects `C:\Users\franc\anaconda3\python.exe`. Change the path in `skills/ppt-review/SKILL.md` if yours differs.
- `problem-solve` and `voice` need nothing else.

## Install

Load the folder directly from disk:

```bash
claude --plugin-dir C:\Users\franc\Claude\Projects\frnzed-up
```

Then check that the skills appear under the `frnzed-up` namespace. There is no `marketplace.json` yet, so installing from GitHub with `/plugin marketplace add` does not work until one is added.

## Using each skill

### problem-solve

Ask for consulting-style analysis in plain words ("build an issue tree for this margin problem", "size this market", "run a market entry case"). The skill follows a five-step flow (frame, structure, analyse, synthesise, deliver) and reads only the reference files the problem needs.

- `skills/problem-solve/SKILL.md` holds the workflow and the index of when to read which reference.
- `skills/problem-solve/references/` holds the 113 reference files: frameworks, industry guides, functional deep dives, communication and delivery craft.
- `skills/problem-solve/_docs/` holds the original project documents: `README.md`, `FRAMEWORKS.md`, `CASE-STUDIES.md`, `CONTRIBUTING.md` and a `LICENSE`. They were written for a public project, so read them as background, not as instructions for this plugin.

### voice

Invoke it before writing any copy in Franz's voice. The skill changes, so reload it each time instead of working from a remembered list of its rules.

- Em dashes and en dashes are banned in all output.
- Titles follow one rule: a single subject-led declarative sentence, hedged only when the claim is uncertain.

### ppt-review

Reviews layout, exhibits and page anatomy. It never reviews the argument and never rewrites content.

| Command | Effect |
|---|---|
| `/frnzed-up:ppt-review light` (also bare) | Changes no slide content. Adds review stickies and a chat summary. |
| `heavy` | Applies the direct edits listed in `rules.md`, including obvious spelling corrections, then adds stickies for everything else. |
| `clean` | Deletes every `[review]` sticky and nothing else. |
| `beautify` | Skips the defect review and adds layout suggestions drawn from the reference slides. |
| `... no-beautify` | Turns the beautify suggestions off for that run. |

Hard rules the skill follows:

- It edits the live deck in the PowerPoint window and never saves. Review the result, then save or close without saving.
- Rollback is PowerPoint's own Undo (Ctrl+Z). A whole `heavy` run reverses in one Undo.
- It touches only the deck being reviewed.

Files:

- `SKILL.md`: the workflow, sticky format and defaults.
- `rules.md`: the review rules, each marked as an applied edit or a suggestion only.
- `beautify.md` and `style-reference.md`: how reference slides map to layout suggestions.
- `scripts/ppt_com.py`: drives PowerPoint through COM. Commands: `inspect`, `check`, `fix`, `annotate`, `clean`, `render`, `compare`.
- `scripts/spell_ignore.txt`: client terms the spell check should leave alone.

## Repository layout

```
frnzed-up/
├── .claude-plugin/plugin.json      plugin manifest (name, description, version 0.1.0)
├── .gitignore                      keeps the local-only reference slides out of git
└── skills/
    ├── problem-solve/              SKILL.md, references/ (113 files), _docs/
    ├── voice/                      SKILL.md
    └── ppt-review/                 SKILL.md, rules.md, beautify.md, style-reference.md,
                                    scripts/, examples/ (local only, see below)
```

## Local-only files

`skills/ppt-review/examples/` holds 15 slides (`ref-01.png` to `ref-15.png`) that Franz rated as good layouts. They are client material, so the folder is in `.gitignore` and is never committed or shared. A fresh clone has no such folder. In that case `ppt-review` still runs, but `beautify` has no reference images to calibrate against. To restore it, add your own images with the same names and update the mapping in `style-reference.md`.

## Use from other projects

The `signal2insight` research pipeline uses the voice skill through a distilled copy, `voice-card.md`, in its `deck-builder` skill. When `skills/voice/SKILL.md` changes, re-derive that card there.

## Licence and authorship

- All three skills are Franz's own work.
- The repository has no licence yet, so all rights are reserved until one is chosen.
- `skills/problem-solve/_docs/LICENSE` is an MIT licence file with no copyright holder named. It covers only that folder's documents as shipped. Decide whether to keep it, fill in the holder, or remove it when the repository gets a licence.

## Known gaps

- The plugin has not been load-tested from this location since the move. After the first launch with `--plugin-dir`, confirm the three skills are listed.
- `skills/problem-solve/_docs/README.md` says 111 reference files. The folder has 113.
- No `marketplace.json`, so no one-line install from GitHub.

## History

On 2026-11-23 the plugin was moved here from `plugins/frnzed-up/` inside the `signal2insight` repository. Only one of its files had been staged there, so no earlier history comes with it.
