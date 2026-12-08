# Story, slide patterns, script and Q&A

## Write these two things first

1. **The elevator pitch, two lines at most.** The product, and what changes for its user, in
   words a judge could repeat at dinner. It becomes the title slide line and the close.
2. **The slide list with a time budget.** One row per slide: what it shows, seconds on it, the
   judging criterion it serves. Talk runs about 140 words a minute; videos count at their length.
   Seconds must add up to the time limit with 10% spare, and every weighted criterion needs a slide.

## The arc

Not every deck needs every beat. Keep the order.

| Beat | Pattern | Why it works |
|---|---|---|
| Title | Product name, the elevator line, the event line | Judges know what to listen for |
| Persona | One named person in the real user's job, surrounded by everything they'd need to know; their narrow view moves source by source (one click each, Morph); then "what if" and it all lights up as the product. In a slot of 5 minutes or less, keep the named person on one slide (no build-up) and make the next slide their questions | Judges feel the grunt work before hearing the solution |
| Problem as questions | The 2-3 questions the user must answer every day ("Who? When? How?"), cards showing only the short answer | Frames the product as answers, not features |
| How it works | At most three layers (data, decisions, action), zooming into one at a time | Feasibility without a wall of architecture |
| Workflow | The same cycle twice: today, every step by hand; with the product, the share it takes over highlighted ("80% done for them") | The value is visible, not claimed |
| Proof | At most two numbers, each with a dot grid or bar and its source line. Best: a replay on real history, using only what was known at the time. Add a "when not to act" number if the product filters noise | Answers "does it work?" before it is asked |
| Business | The organisers' or judges' own baseline, the same team with the product, the result: "20 deals today → 23 with us", one stretched line, the formula in the notes | Judges trust their own numbers |
| Demo | Screen recordings, desktop then phone, no title, as large as the slide allows, playing by themselves, sound off; talk over them | The prototype is judged on what they see |
| Evidence | Real screenshots: customer replies, meetings booked, sign-ups. Same height, side by side, private details blurred | Outside proof that someone wants it |
| Close | Name, the elevator line, the URL | The last thing on screen during Q&A |
| Backup | After the close: cost, the pilot ask, data volumes, anything for Q&A | Ready answers without slowing the pitch |

## Writing rules for slides

- **Titles are claims, not topics.** "Warned before most stockouts", not "Results".
- **The eyebrow above the title** names the kind of slide and its scope: "PROOF · ONE PILOT STORE, 60 DAYS".
- **Plain words.** Drop "AI-powered", "leverage", "seamless", "revolutionary".
- **Numbers are said exactly.** Write "41 of 52" and "a median 2.8 days". Don't round 79% up to "80%+".
- **Label projections as projections.** Base them on the judges' own figures where the brief gives any.
- **Show "what it doesn't do yet" honestly** in a backup slide or the Q&A file, not on the main slides.
- **When the brief or the feedback names something** ("show it works on real data", "say what it is worth"),
  one slide answers it in the brief's own words.

## Pitch script format (`<Product> - script vN.txt`)

```
<PRODUCT> - PITCH SCRIPT vN (one line on what changed from vN-1)
<Event, round>
<Total time>: about X minutes of talk and Y of video. Backup slides after the close.
Deck: <Product> - pitch vN.pptx (N slides).
[CLICK] means next slide. Lines in brackets are stage notes, don't say them.

New in vN:
- <slide numbers and what changed>

0:00  SLIDE 1 - TITLE
------------------------------------------------------------
We're Tally. Tally tells a small shop what will run out, three days before it does.
[CLICK]

0:15  SLIDES 2-4 - PRIYA  (two clicks: one source, then everything)
------------------------------------------------------------
[slide 2] This is Priya ...
[CLICK - slide 3, the light falls on SUPPLIER EMAILS]
...
```

Timestamps are cumulative and must land inside the limit. Every slide's speaker notes say the
same words as its script section.

## Judge Q&A file (`<Product> - judge QA vN.txt`)

```
<PRODUCT> - JUDGE Q&A PREP (goes with pitch vN)
Rule: answer in two sentences, then stop. If they want more, they will ask.

PART 1 - THE NUMBERS, SAID EXACTLY
- <each figure, its source, method, and the caveat a sharp judge will raise>

PART 2 - THE DATA BEHIND THE HEADLINE
<the table the headline number comes from, so any row can be named>

PART 3 - LIKELY QUESTIONS
Q: <question>
A: <two sentences>
  (grouped: does it work / feasibility for the user / data and privacy / business model /
   competitors / what is not built yet)
```

Each answer that uses a number takes it from `figures.py` output, never from memory.
