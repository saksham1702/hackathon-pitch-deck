"""A small, complete example deck: every deckkit pattern on one fictional product.

    python example_deck.py [out.pptx] [--dark]

Copy and speaker notes live in COPY; each slide is one function. Swap the Theme for the
team's own colours and this file is the skeleton of a real deck. All numbers here are
made up and marked EXAMPLE: a real deck traces each one to its source.
"""
import math
import os
import shutil
import subprocess
import sys

from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import deckkit as K  # noqa: E402
from deckkit import MX, SW  # noqa: E402

OUT = next((a for a in sys.argv[1:] if a.endswith('.pptx')), 'example_deck.pptx')
DARK = '--dark' in sys.argv
LIGHT_THEME = K.Theme(bg='FFFFFF', panel='F4F5F7', text='14171F', muted='5F6673', dim='A3A9B4', hair='E4E6EA',
                      edge='D3D7DE', accent='2F6BFF', second='12A37F', sans='Arial')
DARK_THEME = K.Theme(bg='0D0F12', panel='16191E', text='ECEDEF', muted='8D939D', dim='4C525C', hair='262A31',
                     edge='3A3F48', accent='4C8DFF', second='2BC29A', sans='Arial', dark=True)
ASSETS = os.path.join(os.getcwd(), 'example-assets')

# ---------------------------------------------------------------- copy (all words and notes in one place)
COPY = {
    'title': dict(wordmark='Tally', line='Every stockout, three days early.',
                  event='EXAMPLE HACKATHON 2026 · FINAL ROUND',
                  notes="We're Tally. Tally tells a small shop what will run out, three days before it does."),
    'persona': dict(eyebrow='MEET PRIYA', name='Priya', role='runs a 3-person grocery',
                    sources=['Supplier emails', 'Till receipts', 'Shelf gaps', 'Weather', 'School holidays',
                             'Promotions', 'Delivery slots', 'Spoilage'],
                    notes=["This is Priya. She runs a three-person grocery, and everything she needs to order "
                           "well is around her: supplier emails, the till, the shelves, the weather.",
                           "But she can only look at one thing at a time. Today it's supplier emails. "
                           "Tomorrow the shelf is empty and the customer has gone.",
                           "What if all of it was read for her, every day? That's Tally."]),
    'questions': dict(eyebrow='THE PROBLEM, AS THREE QUESTIONS', title='What every small shop has to answer',
                      cards=[('What?', 'runs out next'), ('When?', 'before the shelf is empty'),
                             ('How much?', 'to order, today')],
                      notes="Every small shop has to answer three questions every day: what runs out next, "
                            "when, and how much to order. Today they answer them from memory."),
    'proof': dict(eyebrow='PROOF · ONE PILOT STORE, 60 DAYS', title='Warned before most stockouts',
                  big='41', of=' of 52', hit=41, total=52, cap='stockouts flagged a median 2.8 days ahead',
                  src='EXAMPLE DATA · REPLACE WITH YOUR SOURCE AND METHOD',
                  notes="Does it work? In a 60-day pilot, Tally flagged 41 of 52 stockouts before they "
                        "happened, a median 2.8 days ahead."),
    'money': dict(eyebrow='WHAT IT MEANS FOR ONE SHOP · YOUR OWN NUMBERS', left=('20 sales', 'lost a week today'),
                  right=('6 sales', 'lost with Tally'),
                  notes="Take the organisers' own number: twenty lost sales a week. Tally warns on four in five "
                        "of them, so about six are still lost. Same shop, same staff."),
    'demo': dict(eyebrow='THE PRODUCT · PHONE', notes="Here it is on the phone: snap the shelf, see the warning, "
                                                      "approve the order."),
    'evidence': dict(eyebrow='WHAT WE HEARD', notes="We asked shop owners. Two of them said this."),
    'close': dict(wordmark='Tally', line='Every stockout, three days early.', url='tally.example.app',
                  notes="Tally: every stockout, three days early. Try it at tally.example.app. Thank you."),
}


# ---------------------------------------------------------------- slides
def s_title(s, c):
    K.eyebrow(s, c['event'], y=2.2)
    K.label(s, '!!wordmark', MX, 2.6, 8, 1.4, c['wordmark'], 88, 'text', bold=True)
    K.label(s, '!!line', MX, 4.15, 9, 0.7, c['line'], 30, 'muted')
    K.sp(s, '!!accent-bar', MX, 5.1, 1.2, 0.08, fill='accent')


def s_persona(s, c, step):
    """One persona, three Morph steps: 0 everything dim, 1 one source lit, 2 all lit."""
    K.eyebrow(s, c['eyebrow'])
    cx, cy, rx, ry = SW / 2, 4.1, 4.6, 2.35
    n = len(c['sources'])
    if step < 2:
        K.dot(s, '!!persona', cx, cy, 1.1, 'panel', line='edge')
        K.label(s, '!!persona-name', cx - 2, cy + 0.7, 4, 0.45, c['name'], 22, 'text', bold=True, align='ctr')
        K.label(s, '!!persona-role', cx - 2, cy + 1.12, 4, 0.35, c['role'], 14, 'muted', align='ctr')
    else:   # the persona becomes the product: same names, so Morph turns one into the other
        K.dot(s, '!!persona', cx, cy, 1.5, 'accent')
        K.label(s, '!!persona-name', cx - 2, cy + 0.9, 4, 0.45, 'Tally', 22, 'accent', bold=True, align='ctr')
        K.label(s, '!!persona-role', cx - 2, cy + 1.32, 4, 0.35, 'reads all of it, every day', 14, 'muted',
                align='ctr')
    for i, src in enumerate(c['sources']):
        th = -math.pi / 2 + 2 * math.pi * i / n
        x, y = cx + rx * math.cos(th), cy + ry * math.sin(th)
        lit = step == 2 or (step == 1 and i == 0)
        w = K.text_w(src, 14) + 0.5
        K.sp(s, f'!!chip{i}', x - w / 2, y - 0.25, w, 0.5, geom=K.rrect(w, 0.5, 0.25),
             fill='panel', line='accent' if lit else 'hair', lw=1.25 if lit else 0.75,
             paras=[K.para([K.run(src, 14, 'text' if lit else 'dim')], 'ctr')], anchor='ctr')
    # the "sight": a soft glow that Morph slides from source to source
    gx, gy = (cx + rx * math.cos(-math.pi / 2), cy + ry * math.sin(-math.pi / 2)) if step == 1 else (cx, cy)
    d = {0: 0.2, 1: 2.4, 2: 9.0}[step]
    K.sp(s, '!!glow', gx - d / 2, gy - d / 2, d, d, geom=K.prst('ellipse'), fill=K.glow('accent', 22 if step else 0))


def s_questions(s, c):
    K.eyebrow(s, c['eyebrow'])
    K.title(s, c['title'])
    gap, y, h = 0.35, 2.55, 2.6
    w = (SW - 2 * MX - 2 * gap) / 3
    for i, (q, a) in enumerate(c['cards']):
        x = MX + i * (w + gap)
        K.sp(s, f'card{i}', x, y, w, h, geom=K.rrect(w, h, 0.18), fill='panel', line='hair')
        K.label(s, f'q{i}', x + 0.35, y + 0.5, w - 0.7, 1.0, q, 38, 'accent', bold=True)
        K.label(s, f'a{i}', x + 0.35, y + 1.45, w - 0.7, 0.9, a, 24, 'text')
    K.animate(s, [(f'{k}{i}', 300 + i * 450, 450, 'fade') for i in range(3) for k in ('card', 'q', 'a')])


def s_proof(s, c):
    K.eyebrow(s, c['eyebrow'])
    K.title(s, c['title'])
    K.rich(s, 'big', MX, 1.9, 8, 1.7, [K.para([K.run(c['big'], 110, 'accent', bold=True),
                                              K.run(c['of'], 54, 'text')])], anchor='b')
    K.label(s, 'cap', MX, 3.75, 9, 0.5, c['cap'], 22, 'muted')
    d, gap = 0.27, 0.07
    per = 26
    for i in range(c['total']):
        x, y = MX + (i % per) * (d + gap) + d / 2, 4.6 + (i // per) * (d + gap) + d / 2
        hit = i < c['hit']
        K.dot(s, f'dot{i}', x, y, d, 'accent' if hit else None, line=None if hit else 'dim', lw=1)
    K.label(s, 'src', MX, 6.6, 11, 0.32, c['src'], 11, 'muted', K.T.mono, spc=100)
    K.animate(s, [(f'dot{i}', 400 + i * 35, 200, 'fade') for i in range(c['total'])])


def s_money(s, c):
    K.eyebrow(s, c['eyebrow'], y=2.3)
    y, (l1, l2), (r1, r2) = 3.0, c['left'], c['right']
    lw_ = K.text_w(l1, 60, bold=True) + 0.2
    rw_ = K.text_w(r1, 60, bold=True) + 0.2
    K.label(s, 'l-big', MX, y, lw_, 1.1, l1, 60, 'muted', bold=True)
    K.label(s, 'l-cap', MX, y + 1.15, 4, 0.45, l2, 20, 'muted')
    K.label(s, 'r-big', SW - MX - rw_, y, rw_, 1.1, r1, 60, 'accent', bold=True, align='r')
    K.label(s, 'r-cap', SW - MX - 4, y + 1.15, 4, 0.45, r2, 20, 'text', align='r')
    K.arrow(s, 'arrow', MX + lw_ + 0.4, SW - MX - rw_ - 0.4, y + 0.62, 'muted', 1.5)
    K.animate(s, [('arrow', 600, 800, 'wipe'), ('arrow-head', 1350, 200, 'fade'),
                  ('r-big', 1500, 500, 'fade'), ('r-cap', 1500, 500, 'fade')])


def _demo_video():
    """A 6-second test clip so the example shows the video pattern; a real deck uses the team's recording."""
    path = os.path.join(ASSETS, 'demo.mp4')
    if not os.path.exists(path) and shutil.which('ffmpeg'):
        os.makedirs(ASSETS, exist_ok=True)
        subprocess.run(['ffmpeg', '-v', 'error', '-y', '-f', 'lavfi', '-i', 'testsrc2=size=1280x720:rate=30',
                        '-t', '6', '-pix_fmt', 'yuv420p', path], check=True)
    return path if os.path.exists(path) else None


def s_demo(s, c, path):
    K.eyebrow(s, c['eyebrow'], x=(SW - 6.25 * 16 / 9) / 2)
    h = 6.25   # no title: the recording takes the space
    w = h * 16 / 9
    K.video(s, 'video', path, (SW - w) / 2, 1.0, w, h, poster_at=2.0)


def _screens():
    """Two stand-in screenshots; a real deck uses real ones, with private details blurred."""
    os.makedirs(ASSETS, exist_ok=True)
    out = []
    for i, (wpx, hpx, line) in enumerate([(720, 1440, '"I order from memory."'), (1000, 760, '"Sunday is guesswork."')]):
        p = os.path.join(ASSETS, f'screen{i}.png')
        im = Image.new('RGB', (wpx, hpx), '#FAFAFA')
        dr = ImageDraw.Draw(im)
        try:
            font = ImageFont.load_default(size=wpx // 18)
        except TypeError:
            font = ImageFont.load_default()
        dr.rounded_rectangle((40, 60, wpx - 40, 60 + wpx // 5), 24, fill='#DCE6FF')
        dr.text((70, 60 + wpx // 14), line, fill='#14171F', font=font)
        for k in range(4):
            y0 = 120 + wpx // 5 + k * 110
            dr.rounded_rectangle((40, y0, wpx - 160, y0 + 80), 18, fill='#E9ECF1')
        im.save(p)
        out.append(p)
    return out


def s_evidence(s, c):
    K.eyebrow(s, c['eyebrow'])
    files = _screens()
    ars = [Image.open(f).size[0] / Image.open(f).size[1] for f in files]
    gap = 0.4
    h = min(5.6, (SW - 2 * MX - gap * (len(files) - 1)) / sum(ars))   # one height for all, centred
    x = (SW - h * sum(ars) - gap * (len(files) - 1)) / 2
    for i, (f, ar) in enumerate(zip(files, ars)):
        K.picture(s, f'shot{i}', f, x, 1.15, h=h)
        x += h * ar + gap


def s_close(s, c):
    K.label(s, '!!wordmark', MX, 2.4, 8, 1.4, c['wordmark'], 88, 'text', bold=True)
    K.label(s, '!!line', MX, 3.95, 9, 0.7, c['line'], 30, 'muted')
    K.label(s, 'url', MX, 4.9, 8, 0.5, c['url'], 22, 'accent', K.T.mono)
    K.sp(s, '!!accent-bar', MX, 5.6, 1.2, 0.08, fill='accent')


# ---------------------------------------------------------------- build
def build():
    prs = K.new_deck(DARK_THEME if DARK else LIGHT_THEME)
    C = COPY

    def one(key, fn, notes=None, ms=900):
        s = K.add_slide(prs, notes=notes or C[key]['notes'], morph_ms=ms)
        fn(s, C[key])
        return s

    one('title', s_title)
    for step in range(3):
        one('persona', lambda s, c, st=step: s_persona(s, c, st), notes=C['persona']['notes'][step],
            ms=[900, 1400, 1600][step])
    one('questions', s_questions)
    one('proof', s_proof)
    one('money', s_money)
    video = _demo_video()
    if video:
        one('demo', lambda s, c: s_demo(s, c, video))
    one('evidence', s_evidence)
    one('close', s_close, ms=1200)
    return K.save(prs, OUT)


if __name__ == '__main__':
    sys.exit(1 if build() else 0)
