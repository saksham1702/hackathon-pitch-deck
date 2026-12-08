# Motion: Morph, entrances and video

## Morph across slides (build-ups)

A build-up is a series of slides, one click each, with Morph into each one (`add_slide`
sets it, `morph_ms=900` by default). PowerPoint pairs shapes across the two slides and
animates position, size, colour and text between them.

- **Pair shapes by name.** Give a shape the same name on both slides. Prefix it with `!!`
  (`'!!glow'`, `'!!persona-name'`) for anything whose geometry or text changes: Microsoft's rule
  is that `!!` names always pair, while plain names pair only when PowerPoint finds them similar.
- **Names are unique on a slide.** A duplicate makes Morph and animations guess. `check_deck.py` flags it.
- A shape only on the new slide fades in; a shape only on the old slide fades out.
- **Grow a line out of a point:** draw it with `path_shape(..., collapse_at=(x, y))` on slide N
  and at full size, same name, on slide N+1.
- **Move a highlight:** one shape (a `glow` on an ellipse) placed over a different item on each
  slide. The persona slides in `example_deck.py` do exactly this.
- Use 900 ms for ordinary moves and 1400-1800 ms for a big reveal. Each slide has only one transition.
- Give every slide a solid background in the theme colour (`add_slide` does). Morph flashes
  the master background through anything that stops short of the edge.

## Entrances on one slide

`animate(s, [(name, delay_ms, dur_ms, 'fade' | 'wipe')])` makes shapes appear by themselves
once the slide lands (after the Morph), with no extra clicks. Use it for:
- cards one after another (stagger about 400 ms)
- dots in a grid (about 35 ms apart)
- a long arrow drawing left to right (`'wipe'`), then its head, then the result

Call it once per slide, after every shape exists. A slide with a video gets the video's
autoplay in the same call, and `save()` adds it if you left the slide alone.

## Video

`video(s, name, file, x, y, w, h, poster_at=2.0)` embeds the file as it is, with no re-encode,
so quality stays. It plays by itself when the slide starts.

- Give the recording the whole slide. Leave out the title and put only an eyebrow above it.
  A 16:9 video at 6.25 in tall fits.
- **Pick `poster_at` at a second where the screen already shows something.** The poster is
  what the PDF and the pre-play frame show.
- Keep sound off in the recording, or narrate live over it.
- Embedded video makes a big file. LibreOffice also puts it in the PDF, so the PDF ends up
  50-100 MB. Send a light PDF without the video slides as well.

## What you can and can't check here

- **The LibreOffice render (`render.sh`) shows each slide's final state.** That means no Morph, every entrance
  already visible, and each video as its poster. It is the right check for layout, not for motion.
- **Check motion by reasoning about the slide pairs:** same names, the right `!!` prefixes, and the
  order of `animate` steps. `check_deck.py` catches broken references.
- **If PowerPoint is installed and the user agrees,** open a copy of the deck once:
  - A repair prompt, or a window titled "[Repaired]", means the XML is wrong.
  - On macOS, open it: `osascript -e 'tell application "Microsoft PowerPoint" to open POSIX file "/abs/copy.pptx"'`
  - Check the name: `osascript -e 'tell application "Microsoft PowerPoint" to get name of presentations'`
  - Count each slide's animations (it should match your `animate` steps, plus 1 for a video):
    `count of effects of main sequence of timeline of slide N of presentation "copy.pptx"`
  - Close it without saving.
- **Never screen-record the user's screen to watch a slideshow.** They may be using it.
