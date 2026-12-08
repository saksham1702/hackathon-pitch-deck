---
name: hackathon-pitch-deck
description: Use when making, rebuilding or revising a pitch deck for a hackathon, demo day, accelerator or any judged competition, including its pitch script, demo videos inside slides and judge Q&A prep, or when slides need Morph transitions and self-playing animations built from code.
---

# Hackathon pitch deck

## Overview

A winning deck is a story the judges can repeat, proof they can check, and a product they
can see. Build it from code, so each round of feedback is an exact, cheap edit, and look
at every rendered slide before calling anything done.

Everything here is theme-free: the colours and fonts come from the team's own product.

## The working folder

```
pitch/
  figures.py       computes every figure on the slides from the team's data; prints a table
  deck_v1.py       all copy + speaker notes in COPY, one function per slide (start from scripts/example_deck.py)
  assets/          logo, screenshots, screen recordings
  out/             <Product> - pitch v1.pptx / .pdf, <Product> - script v1.txt, <Product> - judge QA v1.txt
```

Scripts in this skill are run through their interpreter, with this skill's `scripts/` on the path:
`python <skill>/scripts/example_deck.py`, `bash <skill>/scripts/render.sh deck.pptx`,
`python <skill>/scripts/check_deck.py deck.pptx`. Needs: `pip install python-pptx pillow`,
LibreOffice and poppler (`pdftoppm`) to render, ffmpeg for video slides.

## Phases

Work in this order. Each phase ends at its "done when".

| # | Phase | Do | Done when |
|---|---|---|---|
| 1 | Brief | Read everything given: problem statement, judging criteria and weights, time limit, organisers' feedback (keep it verbatim), product URL, data, recordings. | You can name the criteria, the time limit, and what the organisers asked to see. |
| 2 | Research | 2-3 web searches: past winners of this or similar competitions, judges' or organisers' published advice, what the host cares about. | 3-5 bullets of "what wins here", each with its source. |
| 3 | Numbers | Write `figures.py` (not `numbers.py`: that name shadows a Python module and breaks `import statistics`): every figure computed from the data, printed with source, method and caveat. When the data can't prove the claim (it records what happened, not what the product prevented), present the figure as a ceiling ("up to") and say why on the slide and in the Q&A. | Each number you will say has a line in its output. |
| 4 | Story | Read [story.md](story.md). Write the two-line elevator pitch, then the slide list with seconds per slide and the judging criterion each slide serves. | Seconds add up to the time limit; every criterion has a slide. |
| 5 | Theme | Take tokens from the product: its UI colours, logo, fonts. One accent, one second colour. Dark or light to match the product. | `Theme(...)` filled in, and the fonts render as themselves (see Look). |
| 6 | Build | Copy `scripts/example_deck.py` to `deck_v1.py`, replace COPY and slides. Show the product: screenshots or recordings, real ones. With none, draw a mock-up from deckkit shapes filled with real rows from the data, label it "MOCK-UP" on the slide, and list the real screenshots to capture. | Builds with 0 issues; `label()` raised no overflow. |
| 7 | Look | `bash render.sh out/deck.pptx`, read `sheet.png`, then every new or changed slide full size (`DPI=160`). Go down the Look checklist. Fix, rebuild, look again. | Every checklist line is true on every slide. |
| 8 | Deliver | Write the script and the judge Q&A ([story.md](story.md) has both formats), copy the deck and PDF to `out/` with the same version number. | Four files, one version, numbers identical across slide, notes, script and Q&A. |

Ask the team only for what changes the story and cannot be found: time limit, criteria,
real data, recordings. Anything else, assume and say the assumption in one line.

## Every round of feedback after that

1. Copy `deck_vN.py` to `deck_vN+1.py`. Earlier versions and their files stay untouched,
   so the team can compare.
2. Make each change as an asserted replace (`assert text.count(old) == 1`), never a silent one.
3. Rebuild, render, and look at the changed slides full size before reporting.
4. Feedback names slides by the numbers on `sheet.png` ("merge 17-19", "move 9 to the end"):
   send the new sheet with every report so the numbers stay shared.
5. When an idea is open ("what could the business slide be?"), build two mock slides and
   show them before changing the deck.
6. Before copying over a deck that may be open, check for PowerPoint's lock file
   (`~$<name>.pptx` in the same folder). If it exists, write the next version number instead.
7. A changed number changes everywhere: `figures.py`, the slide, its speaker note, the script, the Q&A.

## Look checklist

Read each rendered slide against every line. "Looks clean" is not a check.

- **Fonts are real.** If deckkit printed `font "X" not found`, or the render shows a serif
  fallback, install the brand font (most are free on Google Fonts) into `~/Library/Fonts` on
  macOS or `~/.local/share/fonts` on Linux (`fc-cache -f` after), with the team's OK, then
  rebuild: deckkit and LibreOffice both find it there. The presenting laptop needs it too.
  If it can't be installed, pick an installed font close to it. Never ship a fallback.
- **Readable from the back row.** Body text 18 pt or more, captions 12 pt or more, nothing
  under 10 pt.
- **No dead space.** No card or panel more than about a third empty; no half-empty slide
  except title and close. Grow the type or the visual, or cut the box.
- **One idea per slide,** at most about 25 words on it besides labels.
- **Nothing collides.** Legends and keys clear of the data, text clear of edges, left
  edges of eyebrow, title and body aligned.
- **Every number carries its source** in a small line on the slide.
- **The product is on screen** by the middle of the deck: screenshots, a recording, or both.
- **Video posters show content,** not a blank first frame.
- **Private details are blurred** in screenshots: links, emails, phone numbers, IDs.

## deckkit quick reference

`import deckkit as K`. Sizes are inches on a 13.333 x 7.5 slide; colours are theme token
names (`'accent'`, `'muted'`) or hex.

| Need | Call |
|---|---|
| Deck in a theme | `prs = K.new_deck(K.Theme(bg=..., text=..., accent=..., sans='Inter', dark=False))` |
| Slide with notes and Morph in | `s = K.add_slide(prs, notes='...', morph_ms=900)` |
| Eyebrow and title | `K.eyebrow(s, 'PROOF · PILOT')`, `K.title(s, 'Warned before most stockouts')` |
| Text that must fit | `K.label(s, name, x, y, w, h, text, size, color)`; raises on overflow |
| Mixed sizes in one line | `K.rich(s, name, x, y, w, h, [K.para([K.run('41', 110, 'accent'), K.run(' of 52', 54)])])` |
| Box, card, pill | `K.sp(s, name, x, y, w, h, geom=K.rrect(w, h, r), fill='panel', line='hair')` |
| Lines, arrows, curves | `K.hline`, `K.vline`, `K.arrow`, `K.path_shape(s, name, [('M', p), ('C', c1, c2, p)])` |
| Dot grids for counts | `K.dot(s, name, cx, cy, d, fill)` |
| Screenshot | `K.picture(s, name, file, x, y, h=5.6)` (rounded, hairline edge) |
| Self-playing recording | `K.video(s, name, file, x, y, w, h, poster_at=2.0)` |
| Things appearing in order | `K.animate(s, [(name, delay_ms, dur_ms, 'fade' or 'wipe'), ...])`, once per slide |
| Measure text | `K.text_w(text, size)`, `K.lines_needed(text, size, width)` |
| Save and check | `K.save(prs, path)` (prints integrity issues) |

Motion across slides (Morph) works by giving shapes the same name on consecutive slides:
read [motion.md](motion.md) before building any multi-slide build-up.

## Common mistakes

| Mistake | What happens | Instead |
|---|---|---|
| Generic arc: problem, solution, results, team | Judges forget it by the next team | A persona and the questions they face (story.md) |
| A number nobody can trace | The first judge question sinks the pitch | `figures.py` line plus source on the slide |
| A rounded-up or invented figure | Caught in Q&A, credibility gone | Say it exactly: "41 of 52", "a median 2.8 days" |
| Stating "looks clean" after one glance | Tiny text, empty cards and overlaps ship | Look checklist, line by line, full size |
| Fallback font in the render | The real deck looks different on stage | Installed fonts only |
| No product on screen | The prototype score has nothing to judge | Screenshots or a recording by mid-deck |
| Overwriting the deck after each change | Can't compare, can't roll back | New version number per round |
| Overwriting a deck that is open in PowerPoint | Its owner saves over your changes | Check `~$` lock file, write a new version |
| Duplicate shape names on a slide | Morph and animations pick the wrong shape | Unique names; `check_deck.py` flags them |
| Video poster grabbed at 0 s | A black rectangle in the PDF | `poster_at=` a second with content on screen |
| Sending only the big PPTX | Embedded video makes 50-100 MB | Also a PDF; offer a light PDF without video slides |
