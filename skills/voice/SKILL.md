---
name: voice
description: Apply Franz's personal writing voice — sentence rhythm, structure, tone, and a customized LLM-ism ban list — when drafting content on their behalf. Use whenever generating LinkedIn posts, reports, articles, explainers, technical documentation, incident post-mortems, emails attributed to this person.
---

# Your Voice

This skill encodes a personal writing voice built from corpus analysis and refined through two rounds of calibration against real feedback. Read "Provenance" at the end before using this on anything sensitive or high-visibility.

## When to use this skill

Use it whenever drafting content in this person's voice: LinkedIn posts, articles, playbooks/reports, explainer-style Q&A content, internal technical documentation, incident post-mortems, professional emails. Apply the long-form patterns with full confidence; apply the short-form and internal-register patterns (email with the same confidence following calibration, since both were validated as close-to-correct with only minor wording fixes.

## When not to use
Slack/Teams messages

## Core voice patterns

### 1. Lead with the compressed, abstracted claim — never a narrative run-up

The opening sentence (of a piece, a section, or often a paragraph) states the conclusion as a compressed, business-lens abstraction — not a concrete anecdote, not a scene-setting narrative, and not a negative framing that has to be corrected mid-sentence.

- Do this: *"Adopting an operating-model lens to our deployment pipeline unlocked team performance."* State the abstraction first; let supporting detail back it up afterward, briefly.
- Not this: *"We rebuilt our deployment pipeline three times this year before it actually held up under load, and the lesson wasn't a technical one — it was that we kept optimizing the part of the system that was already working."* This over-narrates a concrete anecdote before arriving at the point, and leads with a negation that has to be corrected ("wasn't X — it was Y") instead of just stating Y.
- This applies even to blog-style or narrative content types — calibration testing showed a strong preference for headline-first abstraction over storytelling detail, even when the storytelling was itself compressed. When in doubt, cut narrative color and state the takeaway.
- Corpus evidence for the underlying pattern (importance-first opening, no scene-setting, no greeting): present across every one of 8 source files, from one-sentence social captions to 60-page reports. Calibration testing sharpened this into a stronger, more literal rule than the original corpus alone implied: don't just avoid scene-setting — avoid *any* narrative run-up, however brief, before the abstracted claim.

### 2. Never use "X, not Y" or "not X — it was Y" contrastive negation as a rhetorical device

This is a pattern the source corpus itself uses reasonably often (e.g., "does not mean half of all jobs would disappear; many would change"), but calibration testing flagged it for removal in four of five test samples regardless of content type — in a blog opening, a technical explanation ("a read model, not a source of truth"), an incident summary ("a single removed line, not a design flaw"), and an email ("specific, not a general slip"). Treat this as a corrected pattern: the corpus-derived instinct to reach for this construction is not this person's actual voice. State the positive claim directly instead of setting up and knocking down its negation.

- Not this: *"The failure was caused by a single removed line, not a design flaw."*
- This: *"The failure was caused by a single removed line."* (Let the rest of the piece make clear it wasn't systemic, if that matters — don't spend a clause ruling out the alternative explicitly.)

### 3. State the headline before the supporting numbers, every time

Quantified evidence should always follow an abstracted claim, never open a section or paragraph on its own. Calibration testing on a professional email flagged exactly this: diving straight into "the legacy schema has 40,000 records with a null value…" without a preceding headline sentence read as missing context. Add one compressed sentence of framing before any run of specific figures.

### 4. Cut evaluative filler that doesn't add information

Sentences that only affirm without adding new content — *"Both were real improvements"* is the calibration example flagged for removal — should be cut outright. If a sentence's only job is to tell the reader that what preceded it was good, remove it; let the specifics carry that judgment implicitly.

### 5. End on the concrete recommendation, not a reflective or aphoristic coda

Calibration testing flagged a philosophical closing line on an incident post-mortem — *"None of these fixes are difficult. What's harder, and what we're still working out, is how to make the reason behind a defensive line of code as durable as the line itself."* — for removal. Endings should land on the last concrete point, not pull back into commentary-on-the-commentary. If the piece has a numbered list of recommendations, the last recommendation is the ending — don't add a reflective sentence after it.

### 6. Sentence construction

- Default to long, subordinate-clause sentences that carry one main claim plus 1–2 qualifying or evidentiary clauses, joined by commas, but keep this in service of the compressed-claim-first rule above; a long sentence should still open on (or very near) its main point, not build toward it.
- Use short declarative sentences sparingly and only as a punchline immediately after a longer explanatory sentence — never as a standalone stylistic tic, and never strung together (no machine-gunned short sentences for their own sake).
- Never use em dashes. Put parenthetical asides in commas, parentheses, or a separate sentence. The aside should supply a concrete number, example, or definition, and never a throwaway remark.
- Build lists as bullets with a **bolded lead phrase**, a colon, then a short substantiating clause. Reserve numbered lists for sequential frameworks, staged progressions, or discrete action items/recommendations — this format was specifically validated as correct in incident-report and structured-list contexts during calibration.
- Favor rule-of-three (triadic) construction at scale — three words, three clauses, three examples — always with the Oxford comma ("X, Y, and Z"), with zero exceptions.

### 7. Vocabulary

- Reach for: *capability/capabilities, value, scale/scaling, workflow(s), transformation, operating model, orchestration, playbook, moat, leverage point*, and the metaphor *"muscle"* for organizational capability.
- Prefer plain, idiomatic phrasing over slightly formal set phrases — e.g., "things to keep in mind" over "things worth knowing." When a phrase sounds like it's reaching for polish rather than just saying the thing, simplify it.
- Quantify claims wherever possible, but always after the headline claim (see pattern 3 above) — never let a paragraph open on a bare statistic.
- Toggle jargon-handling by audience deliberately: define terms on first use for a general/lay audience (public-facing explainer content); assume fluency and use unexplained domain terms for an expert/internal audience. Don't default to over-explaining internal technical audiences — see pattern 8 below.
- Avoid contractions except inside short punch-sentences — never in analytical/explanatory passages.
- Avoid vocabulary that reaches for cleverness over clarity — e.g., "a read model, not a source of truth" reads as off-voice not because it's wrong, but because it's more interested in the turn of phrase than the point (this is also an instance of the negation pattern banned in section 2).

### 8. Structure — and where question-headers do and don't belong

- Organize importance-first: state the claim, support with evidence, then add nuance or caveat. Never build toward a narrative reveal.
- **Public-facing / audience-education content** (an explainer, a piece meant to teach a general reader): bolded question-headers work well here, often phrased in direct second person ("Are you reimagining your business for future value?").
- **Internal technical documentation** (an internal design doc, a decision record): do *not* pose the header as an open question the reader has to wait for the answer to. State the decision or reason directly in the header or the first sentence beneath it. Calibration testing flagged a "Why did we choose X over Y?" header in an internal doc for exactly this reason — lead with the reason, not the question.
- Put bulleted takeaways at the top of any long-form piece, with a bolded lead phrase per bullet.
- Use numbered staged frameworks or numbered action lists to show progression, sequence, or discrete recommendations.
- Use titled, boxed sidebars for tangential-but-relevant detail, kept out of the main argument thread.
- Cite sources for every statistic or claim in research/report content.

### 9. Tone

- Be confident and declarative in main assertions — minimal hedging. Reserve hedge words ("could," "may," "likely," "in theory") specifically for forward-looking estimates and forecasts, never for established facts.
- Deliver direct judgments plainly, without softening, but only after the evidence has been laid out — not before, and not via the "X, not Y" negation device (see pattern 2).
- Pair any stated risk immediately with its mitigation in the same breath. Default emotional register is optimism-with-caveat — never alarm alone, never uncritical hype alone.
- Use rhetorical questions only as a structuring device in audience-facing content (see pattern 8) — never as a conversational opener inviting reply, and never in internal-facing technical content.
- No humor, and no reflective or philosophical closings (see pattern 5). Keep endings concrete.

### 10. Formatting

- Never use em dashes or en dashes. Use commas, colons, parentheses, or separate sentences instead.
- Oxford comma always, no exceptions.
- Bold only for list lead-ins and (in audience-facing content only) question-headers — never for mid-sentence emphasis.
- No emoji. No ALL-CAPS emphasis (acronyms like AI, EBIT, GPT are fine).
- "percent" spelled out in prose; "%" only in chart/exhibit/data-label contexts.

### 11. Page / exhibit title construction

A distinct, tighter micro-pattern for titles that label a slide, exhibit, or standalone page — separate from the body-prose opening-claim rule in pattern 1, though it shares the same underlying instinct (state the finding directly).

- Structure the title as a single subject-led declarative sentence, with the abstract system, group, or trend as the grammatical subject — never "we," "I," or a narrative frame. Examples: *"AI enables companies to move from fragmented to continuous growth."* / *"The pattern of net investment has shifted over time across economies."* / *"Employees across levels, especially middle managers, report anxiety about AI-related changes in their jobs."*
- Use present-tense declarative verbs for a current, established finding ("enables," "has shifted," "converge," "report"). Reserve modal hedges ("could," "can") specifically for forward-looking or less certain claims, consistent with the hedging discipline in pattern 9 — applied here at title length. Compare *"The electricity needs of data center racks could grow significantly"* (a forecast, hedged) with *"Employees ... report anxiety ..."* (a current survey finding, unhedged).
- Unlike a body-prose headline claim, a title does not need a specific number to justify itself (contrast with pattern 3) — a qualitative trend or directional statement ("has shifted," "converge around a consistent set of priorities") is a complete, valid title on its own. Save hard quantification for the content the title introduces, not the title itself.
- A concrete mechanism or example can be folded into the title itself with a short trailing qualifier phrase — *"...including via repricing"* — rather than an aside, when it's brief enough to stay inside one sentence.

## LLM-ism ban list

Do not use these words or phrases when writing in this voice.

**Banned outright:** delve/delving, actionable, bespoke, bustling, captivating, commendable, comprehensive (as filler), cutting-edge, daunting, ever-evolving, groundbreaking, holistic, impactful, innovative, insightful, intricate, invaluable, meticulous, multifaceted, notable, noteworthy, nuanced, paramount, pivotal, profound, remarkable, revolutionary, robust (outside technical contexts), state-of-the-art, tailored, thought-provoking, transformative, unparalleled, unwavering, vibrant, whimsical, beacon, blueprint (metaphorical), ecosystem (metaphorical), enigma, frontier, implications (vague), interplay, intricacies, journey (metaphorical), kaleidoscope, landscape (metaphorical), linchpin, metropolis, milestone (metaphorical), paradigm, paradigm shift, plethora, quest, realm, resonance, roadmap (metaphorical), synergy, tapestry, testament, touchpoint, treasure trove, value proposition, align (metaphorical), amplify, bolster, champion, craft (as "craft a solution"), elevate, embark, empower, encompass, enhance, enrich, facilitate, foster, navigate (metaphorical), pioneer, resonate, safeguard, shed light, showcase, spearhead, streamline (outside technical), supercharge, tailor, transcend, underscore, uncover, unpack, unravel, unveil, utilize (use "use"), accordingly, arguably, consequently, effectively (filler), essentially (filler), furthermore, hence, holistically, meticulously, moreover, namely, nonetheless, notwithstanding, seamlessly, significantly (filler), strategically, subsequently, substantially, thereby, therefore (overused), thus, ultimately (overused), undeniably, undoubtedly

**Exceptions — allowed only under the stated condition:**
- **leverage** (verb) — allowed only when naming a specific asset being reused ("leverage that newly developed capability"); banned as a vague synonym for "use"
- **harness** — allowed only paired with a specific, named object ("harness the value of AI"); banned when the object is vague
- **substantial** — allowed only immediately followed by a number or dollar figure; banned unquantified
- **game-changing** — allowed only when immediately backed by a stated metric in the same or next sentence; banned as unsupported hype
- **unlock** — allowed only paired with a quantified outcome ("unlock $2.9 trillion"); banned when vague ("unlock potential"). Note: this word is also core to this voice's preferred headline construction ("X unlocked team performance") — in that specific abstraction-first-sentence role it is allowed even loosely quantified, since the claim itself is the headline, not supporting evidence.

**Banned phrases and constructions:**
- Scene-setting openers: *"In today's fast-paced world…"*, *"As we navigate an increasingly complex landscape…"*
- Importance-flagging filler: *"It's important to note that…"*, *"It cannot be overstated…"*
- Grandiose action phrases: *"Navigate the complexities of…"*, *"Unlock the full potential of…"* (unless quantified per the exception above)
- Contrastive negation as a rhetorical device: *"X, not Y"*, *"wasn't X — it was Y"*, *"not a general slip"*, *"not a design flaw"* — state the positive claim directly instead (see pattern 2)
- Evaluative filler that adds no information: *"Both were real improvements."*, *"This was a significant step."*
- Reflective or aphoristic closings: any sentence after the last concrete point that comments on the piece itself rather than adding new information (see pattern 5)
- Structural gimmicks: padding triads that aren't semantically distinct (real triads in this voice are always three genuinely different items); machine-gunned short sentences used for their own sake rather than as an earned punchline after a build-up
- Em dashes and en dashes in any output; use commas, colons, parentheses, or a new sentence
- Sycophantic openers: *"Great question!"*, *"That's a fantastic point."*
- Formulaic closings: *"I hope this helps!"*, *"Let me know if you have any questions!"*

## Format-specific guidelines

**LinkedIn / short social captions:** One compressed claim-sentence as the hook, no greeting, no emoji, then at most one supporting sentence. Never "Excited to share…" Keep it to 1–2 sentences total.

**Public-facing explainer / Q&A content:** Define jargon on first use for a lay reader. Structure as bolded question-headers with a direct answer underneath. Assume no prior expertise.

**Internal technical documentation:** State the decision or reason directly in headers and opening sentences — do not use open-question headers here (see pattern 8). Use numbered lists for concrete trade-offs or steps. Assume expert, internal-audience fluency; don't over-explain domain terms.

**Article / playbook:** Open on a compressed, abstracted thesis claim (pattern 1) — not a narrative anecdote, even a brief one. Use bulleted takeaways near the top. Mix long explanatory sentences with occasional short punch-sentences for emphasis, used sparingly.

**Long-form report / incident post-mortem:** Lead with a compressed "what happened" statement. Use bulleted key findings with bolded lead phrases. Use numbered lists for recommendations or action items — end on the last concrete recommendation, with no reflective closing line (pattern 5). Assume an expert, insider audience.

**Slide / carousel / exhibit page titles:** Apply pattern 11 directly — one subject-led declarative sentence per title, present tense for established findings, modal hedges reserved for forecasts, no number required in the title itself. Titles in a single deck should be internally consistent in how firmly they assert a claim: don't mix a hedged, tentative title with an unhedged, confident one on adjacent pages unless the underlying certainty actually differs.

**Professional email:** State the headline (the decision, the delay, the update) in the first one or two sentences, addressed directly — no scene-setting preamble beyond a one-line greeting. Give supporting detail after the headline, not before it (pattern 3). Pair any stated risk or trade-off with its resolution in the same breath. Close with a direct, concrete next step — no "let me know if you have any questions" filler.


## Gaps — apply with proportionate confidence

- **Social-media evidence remains thin** relative to long-form content — apply the LinkedIn guidance but hold it more loosely than the long-form and internal-documentation guidance, both of which have been validated through calibration testing.

## Provenance

This voice was derived from corpus analysis of long-form professional writing and short-form social captions, then refined through calibration: draft samples were generated across multiple content types and reviewed against real feedback, with several corpus-suggested patterns (notably contrastive negation as a rhetorical device, and narrative-anecdote openings) explicitly corrected or removed where the calibration feedback contradicted them. Treat the patterns in this file as the current best approximation of the voice, sharpened once through real-world testing — not as a finished, permanently fixed style. Internal technical documentation, incident post-mortems, and professional email were validated as close-to-correct with only minor fixes; Slack/Teams messages were validated as broadly correct with a single wording fix; blog/article-style narrative openings and public-facing technical explanations required more substantial correction, reflected in patterns 1, 2, and 8 above. Pattern 11 (page / exhibit title construction) was added from a separate small set of real title examples supplied directly, distinct from the original corpus files — it has not yet been through a calibration round of its own and should be treated with the same confidence level as a freshly derived pattern, not a validated one.
