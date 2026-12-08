# hackathon-pitch-deck

A Claude Code skill for making pitch decks for hackathons, demo days and other judged
competitions. It carries over the way a winning deck gets made, not a template look:

- **Story first.** A persona, the problem as the questions your user faces, proof, a business slide in the judges' own numbers, then the demo.
- **Every number traced.** A `figures.py` computes each figure from your data, and each slide carries its source.
- **Built from code.** python-pptx with Morph build-ups, entrances that play by themselves, and screen recordings that autoplay. Each round of feedback is an exact, cheap edit.
- **Rendered and looked at.** LibreOffice renders a numbered contact sheet. Claude then checks each slide for real fonts, readable sizes, dead space and overlaps.
- **Everything for the stage.** The pitch script with timestamps and `[CLICK]` cues, judge Q&A prep, and versioned files so you can compare rounds.

Colours and fonts come from your product, set once in a `Theme`. The same slide code
renders light or dark:

![Example deck, light](docs/example-light.png)
![Example deck, dark](docs/example-dark.png)

## Install

In Claude Code:

```
/plugin marketplace add saksham1702/hackathon-pitch-deck
/plugin install hackathon-pitch-deck@hackathon-pitch-deck
```

Or copy the skill folder by hand:

```
git clone https://github.com/saksham1702/hackathon-pitch-deck
cp -r hackathon-pitch-deck/skills/hackathon-pitch-deck ~/.claude/skills/
```

## Needs

- Python 3.9+ with `pip install python-pptx pillow`
- LibreOffice and poppler (`pdftoppm`) to render slides for checking
- ffmpeg, only for video slides

## Use

Give Claude your brief and point it at your material:

> Make our pitch deck for the final. Brief, judging criteria and pilot data are in ./brief,
> the app is at https://our-app.example, screen recordings are in ./recordings. 5 minutes on stage.

Then iterate by slide number, the way judges' feedback usually comes:

> Merge 6 and 7, move the cost slide after the close, and the proof should say 41 of 52.

Each round writes a new version (`deck_v2.py`, `<Product> - pitch v2.pptx`, script and Q&A v2)
and leaves the earlier ones alone.

## What's inside

```
skills/hackathon-pitch-deck/
  SKILL.md                 the method: phases, the feedback loop, the look checklist
  story.md                 the arc, slide patterns, script and judge Q&A formats
  motion.md                Morph, entrances and video, and how to check them
  scripts/deckkit.py       the engine (shapes, text fit, Morph, animation, video, theme)
  scripts/example_deck.py  a complete example deck; copy it to start yours
  scripts/render.sh        pptx to PDF, slide PNGs and a numbered contact sheet
  scripts/check_deck.py    integrity checks PowerPoint would otherwise fail on silently
```

Try the example: `python skills/hackathon-pitch-deck/scripts/example_deck.py demo.pptx --dark`,
then `bash skills/hackathon-pitch-deck/scripts/render.sh demo.pptx`.

## License

MIT
