"""deckkit: build a pitch deck from code with python-pptx.

Shapes are written as raw DrawingML so that names (which Morph matches on), alpha,
curves, transitions and animations are fully under our control. All colours come
from one Theme, so the same slide code works for any team's look.

    import deckkit as K
    prs = K.new_deck(K.Theme(bg='FFFFFF', text='0B1F1C', accent='0F766E', ...))
    s = K.add_slide(prs, notes='What I say on this slide.')
    K.label(s, 'title', K.MX, 0.9, 11, 0.8, 'Stockouts, seen three days early', 36)
    K.save(prs, 'deck_v1.pptx')

Sizes are in inches on a 13.333 x 7.5 slide, font sizes in points.
"""
import os
import re
import shutil
import subprocess
from dataclasses import dataclass, fields
from xml.sax.saxutils import escape

from PIL import ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Emu

SW, SH = 13.333, 7.5      # 16:9 slide, inches
MX = 0.75                 # side margin
EMU = 914400
NS = ('xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"')
A_NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'


# ---------------------------------------------------------------- theme
@dataclass
class Theme:
    """Colour tokens as hex without '#'. Take them from the team's product, not from this file."""
    bg: str = 'FFFFFF'        # slide background
    panel: str = 'F3F4F6'     # cards and strips
    text: str = '111827'      # main text
    muted: str = '6B7280'     # secondary text
    dim: str = '9CA3AF'       # tertiary text, inactive marks
    hair: str = 'E5E7EB'      # hairlines and grid
    edge: str = 'D1D5DB'      # card and picture borders
    accent: str = '2563EB'    # the one colour that means "this matters"
    second: str = '16A34A'    # a second series, used sparingly
    sans: str = 'Arial'       # body font: must be installed on the laptop that presents
    mono: str = ''            # labels/eyebrows; empty = use sans
    dark: bool = False        # True when bg is dark (sets the master colour map)


T = Theme()   # the active theme, set by new_deck()


def col(v):
    """A theme token name ('accent') or a hex string ('2F6BFF')."""
    if v is None:
        return None
    return getattr(T, v) if v in {f.name for f in fields(Theme)} and isinstance(getattr(T, v), str) else v


def E(v):
    return int(round(v * EMU))


# ---------------------------------------------------------------- fonts and text fit
_FONT_DIRS = ['/System/Library/Fonts', '/System/Library/Fonts/Supplemental', '/Library/Fonts',
              '~/Library/Fonts', '/usr/share/fonts', '/usr/local/share/fonts', '~/.fonts',
              '~/.local/share/fonts', 'C:/Windows/Fonts', '~/AppData/Local/Microsoft/Windows/Fonts']
_font_files = None
_font_cache = {}
_warned = set()


def _norm(s):
    return re.sub(r'[^a-z0-9]', '', s.lower())


def _find_font(family, bold):
    """(path, index) of an installed font file for this family, or None."""
    global _font_files
    if _font_files is None:
        _font_files = []
        for d in _FONT_DIRS:
            for root, _, names in os.walk(os.path.expanduser(d)):
                _font_files += [os.path.join(root, n) for n in names if n.lower().endswith(('.ttf', '.otf', '.ttc'))]
    fam = _norm(family)
    want = [fam + 'bold', fam + 'bd'] if bold else [fam, fam + 'regular', fam + 'roman']
    for path in _font_files:
        stem = _norm(os.path.splitext(os.path.basename(path))[0])
        if stem in want:
            return path, 0
        if stem == fam and path.lower().endswith('.ttc'):   # a collection: pick the face by its style name
            for i in range(8):
                try:
                    style = ImageFont.truetype(path, 10, index=i).font.style.lower()
                except OSError:
                    break
                if ('bold' in style) == bold and 'italic' not in style and 'oblique' not in style:
                    return path, i
    return None


def _font(family, bold):
    key = (family, bold)
    if key not in _font_cache:
        hit = _find_font(family, bold) or (_find_font(family, False) if bold else None)
        _font_cache[key] = ImageFont.truetype(hit[0], 100, index=hit[1]) if hit else None
        if not hit and family not in _warned:
            _warned.add(family)
            print(f'deckkit: font "{family}" not found, text widths are estimates. Install it or pick another.')
    return _font_cache[key]


def text_w(t, size, font=None, bold=False, spc=0):
    """Rendered width of one line in inches. spc is letter spacing in 1/100 pt, as in label()."""
    f = _font(font or T.sans, bold)
    w = f.getlength(t) / 100 * size / 72 if f else len(t) * size * 0.52 / 72
    return w + len(t) * spc / 100 / 72


def lines_needed(t, size, width, font=None, bold=False, spc=0):
    """Greedy word-wrap line count, as PowerPoint wraps. Raises if one word is wider than the box."""
    n = 0
    for p in t.split('\n'):
        n += 1
        line = ''
        for word in p.split():
            if text_w(word, size, font, bold, spc) > width:
                raise ValueError(f'"{word}" alone is wider than {width:.2f} in at {size} pt')
            trial = f'{line} {word}'.strip()
            if line and text_w(trial, size, font, bold, spc) > width:
                n += 1
                line = word
            else:
                line = trial
    return n


def fits(t, size, w, h, font=None, bold=False, spc=0, lnspc=None):
    """True when the text wraps inside w and its lines fit in h (single spacing is ~1.2 x size)."""
    n = lines_needed(t, size, w, font, bold, spc)
    return n * size * 1.2 * (lnspc or 100) / 100 / 72 <= h * 1.1


# ---------------------------------------------------------------- xml pieces
def solid(color, alpha=None):
    a = f'<a:alpha val="{int(alpha * 1000)}"/>' if alpha is not None and alpha < 100 else ''
    return f'<a:solidFill><a:srgbClr val="{col(color)}">{a}</a:srgbClr></a:solidFill>'


def glow(color, a0):
    """Radial fill that fades to nothing well inside the shape, so no edge shows. Use on an ellipse."""
    c = col(color)
    return (f'<a:gradFill rotWithShape="1"><a:gsLst>'
            f'<a:gs pos="0"><a:srgbClr val="{c}"><a:alpha val="{a0 * 1000}"/></a:srgbClr></a:gs>'
            f'<a:gs pos="62000"><a:srgbClr val="{c}"><a:alpha val="0"/></a:srgbClr></a:gs>'
            f'<a:gs pos="100000"><a:srgbClr val="{c}"><a:alpha val="0"/></a:srgbClr></a:gs>'
            f'</a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/>'
            f'</a:path></a:gradFill>')


def ln_xml(color, w=0.75, alpha=None, dash=None):
    if color is None:
        return '<a:ln><a:noFill/></a:ln>'
    d = f'<a:prstDash val="{dash}"/>' if dash else ''
    return f'<a:ln w="{int(w * 12700)}" cap="rnd">{solid(color, alpha)}{d}<a:round/></a:ln>'


def prst(name, adj=None):
    av = ''.join(f'<a:gd name="{k}" fmla="val {int(v)}"/>' for k, v in (adj or {}).items())
    return f'<a:prstGeom prst="{name}"><a:avLst>{av}</a:avLst></a:prstGeom>'


def rrect(w, h, r):
    """Rounded rectangle geometry with corner radius r inches."""
    return prst('roundRect', {'adj': min(50000, r / min(w, h) * 100000)})


def run(t, size, color='text', font=None, bold=False, alpha=None, spc=0):
    font = font or T.sans
    b = ' b="1"' if bold else ''
    s = f' spc="{int(spc)}"' if spc else ''
    return (f'<a:r><a:rPr lang="en-US" sz="{int(round(size * 100))}"{b}{s} dirty="0">{solid(color, alpha)}'
            f'<a:latin typeface="{font}"/><a:cs typeface="{font}"/></a:rPr><a:t>{escape(t)}</a:t></a:r>')


def para(runs, align='l', lnspc=None, after=0):
    if isinstance(runs, str):
        runs = [runs]
    ls = f'<a:lnSpc><a:spcPct val="{int(lnspc * 1000)}"/></a:lnSpc>' if lnspc else ''
    sa = f'<a:spcAft><a:spcPts val="{int(after * 100)}"/></a:spcAft>' if after else ''
    return f'<a:p><a:pPr algn="{align}">{ls}{sa}<a:buNone/></a:pPr>{"".join(runs)}</a:p>'


# ---------------------------------------------------------------- shapes
def sp(s, name, x, y, w, h, geom=None, fill=None, fa=None, line=None, lw=0.75, la=None, dash=None,
       paras=None, anchor='t', ins=(0, 0, 0, 0), txbox=False, wrap=True):
    """Any shape. name must be unique on the slide; give a shape the same name on the next slide to Morph it."""
    nid = s._nid
    s._nid += 1
    geom = geom or prst('rect')
    fillx = '<a:noFill/>' if fill is None else fill if fill.startswith('<') else solid(fill, fa)
    tx = ''
    if paras is not None:
        l, t, r, b = (E(v) for v in ins)
        tx = (f'<p:txBody><a:bodyPr wrap="{"square" if wrap else "none"}" lIns="{l}" tIns="{t}" rIns="{r}" '
              f'bIns="{b}" anchor="{anchor}" rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
              f'{"".join(paras)}</p:txBody>')
    tb = ' txBox="1"' if txbox else ''
    xml = (f'<p:sp {NS}><p:nvSpPr><p:cNvPr id="{nid}" name="{escape(name)}"/><p:cNvSpPr{tb}/><p:nvPr/>'
           f'</p:nvSpPr><p:spPr><a:xfrm><a:off x="{E(x)}" y="{E(y)}"/>'
           f'<a:ext cx="{max(E(w), 1)}" cy="{max(E(h), 1)}"/></a:xfrm>{geom}{fillx}'
           f'{ln_xml(col(line), lw, la, dash)}</p:spPr>{tx}</p:sp>')
    s.shapes._spTree.append(parse_xml(xml))


def label(s, name, x, y, w, h, t, size, color='text', font=None, bold=False, align='l', anchor='t',
          spc=0, alpha=None, lnspc=None, after=0, check=True):
    """A text box. With check=True the build fails if the text does not fit the box."""
    if check and not fits(t, size, w, h, font, bold, spc, lnspc):
        n = lines_needed(t, size, w, font, bold, spc)
        raise ValueError(f'"{name}" overflows: {n} lines at {size} pt need more than {w:.2f} x {h:.2f} in: {t[:60]!r}')
    paras = [para([run(ln, size, color, font, bold, alpha, spc)], align, lnspc, after) for ln in t.split('\n')]
    sp(s, name, x, y, w, h, paras=paras, anchor=anchor, txbox=True)


def rich(s, name, x, y, w, h, paras, anchor='t'):
    """A text box from para([run(...), run(...)]) pieces, for mixed sizes or colours in one line."""
    sp(s, name, x, y, w, h, paras=paras, anchor=anchor, txbox=True)


def path_shape(s, name, segs, closed=False, fill=None, fa=None, line='muted', lw=0.75, la=None,
               collapse_at=None, dash=None):
    """Freeform from absolute inch points. segs: ('M',p) ('L',p) ('C',c1,c2,p) ('Z',).

    collapse_at: draw the same path shrunk to ~0 around that point, so a Morph to the
    full-size twin on the next slide grows the line out of that point.
    """
    pts = [p for c in segs for p in c[1:]]
    minx, maxx = min(p[0] for p in pts), max(p[0] for p in pts)
    miny, maxy = min(p[1] for p in pts), max(p[1] for p in pts)
    w, h = max(maxx - minx, 0.01), max(maxy - miny, 0.01)

    def P(p):
        return f'<a:pt x="{E(p[0] - minx)}" y="{E(p[1] - miny)}"/>'

    body = ''
    for c in segs:
        body += {'M': lambda: f'<a:moveTo>{P(c[1])}</a:moveTo>', 'L': lambda: f'<a:lnTo>{P(c[1])}</a:lnTo>',
                 'C': lambda: f'<a:cubicBezTo>{P(c[1])}{P(c[2])}{P(c[3])}</a:cubicBezTo>',
                 'Z': lambda: '<a:close/>'}[c[0]]()
    nofill = '' if closed else ' fill="none"'
    geom = (f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
            f'<a:pathLst><a:path w="{E(w)}" h="{E(h)}"{nofill}>{body}'
            f'</a:path></a:pathLst></a:custGeom>')
    x, y = minx, miny
    if collapse_at is not None:
        f = 0.02
        x, y = collapse_at[0] - (collapse_at[0] - minx) * f, collapse_at[1] - (collapse_at[1] - miny) * f
        w, h = w * f, h * f
    sp(s, name, x, y, w, h, geom=geom, fill=fill, fa=fa, line=line, lw=lw, la=la, dash=dash)


def hline(s, name, x0, x1, y, color='hair', lw=0.75, la=None, dash=None):
    path_shape(s, name, [('M', (x0, y)), ('L', (x1, y))], line=color, lw=lw, la=la, dash=dash)


def vline(s, name, x, y0, y1, color='hair', lw=0.75, la=None, dash=None):
    path_shape(s, name, [('M', (x, y0)), ('L', (x, y1))], line=color, lw=lw, la=la, dash=dash)


def arrow(s, name, x0, x1, y, color='muted', lw=1.25, head=0.13):
    """A long horizontal arrow: the line and an open head (names: name, name + '-head')."""
    hline(s, name, x0, x1, y, color, lw)
    path_shape(s, name + '-head', [('M', (x1 - head, y - head * 0.6)), ('L', (x1, y)),
                                   ('L', (x1 - head, y + head * 0.6))], line=color, lw=lw)


def dot(s, name, cx, cy, d, fill, fa=None, line=None, lw=0.75):
    sp(s, name, cx - d / 2, cy - d / 2, d, d, geom=prst('ellipse'), fill=fill, fa=fa, line=line, lw=lw)


def _frame(shape, radius_in, w, h, edge='edge'):
    """Round the corners of a picture or video and give it a hairline edge."""
    sppr = shape._element.spPr
    geom = sppr.find(qn('a:prstGeom'))
    geom.set('prst', 'roundRect')
    for old in geom.findall(qn('a:avLst')):
        geom.remove(old)
    geom.append(parse_xml(f'<a:avLst {A_NS}><a:gd name="adj" fmla="val {int(min(50000, radius_in / min(w, h) * 100000))}"/>'
                          '</a:avLst>'))
    if edge:
        sppr.append(parse_xml(f'<a:ln {A_NS} w="9525"><a:solidFill><a:srgbClr val="{col(edge)}"/></a:solidFill></a:ln>'))


def picture(s, name, file, x, y, w=None, h=None, radius=0.12, edge='edge'):
    """An image at its own aspect ratio (give w or h, or both to force). Returns (w, h) used."""
    from PIL import Image
    iw, ih = Image.open(file).size
    if w is None and h is None:
        raise ValueError('give w or h')
    w = w if w is not None else h * iw / ih
    h = h if h is not None else w * ih / iw
    pic = s.shapes.add_picture(file, Emu(E(x)), Emu(E(y)), Emu(E(w)), Emu(E(h)))
    pic.name = name
    s._nid = max(s._nid, pic.shape_id + 1)
    _frame(pic, radius, w, h, edge)
    return w, h


def _media_ms(file):
    out = subprocess.run(['ffprobe', '-v', 'error', '-show_entries', 'format=duration', '-of', 'csv=p=0', file],
                         capture_output=True, text=True, check=True).stdout
    return int(float(out.strip()) * 1000)


def video(s, name, file, x, y, w, h, poster_at=2.0, poster=None, radius=0.1, edge='edge'):
    """Embed a recording as is (no re-encode) that plays by itself when the slide starts.

    The poster is the still shown before play and in the PDF: pick a second where the
    screen already shows something (a frame at 0.5 s is often blank).
    """
    if poster is None:
        if not shutil.which('ffmpeg'):
            raise RuntimeError('ffmpeg is needed for the poster frame (or pass poster=)')
        cache = os.path.join(os.getcwd(), '.deckkit')
        os.makedirs(cache, exist_ok=True)
        poster = os.path.join(cache, f'{os.path.splitext(os.path.basename(file))[0]}-{poster_at}s.png')
        if not os.path.exists(poster):
            subprocess.run(['ffmpeg', '-v', 'error', '-y', '-ss', str(poster_at), '-i', file, '-frames:v', '1', poster],
                           check=True)
    mv = s.shapes.add_movie(file, Emu(E(x)), Emu(E(y)), Emu(E(w)), Emu(E(h)),
                            poster_frame_image=poster, mime_type='video/mp4')
    mv.name = name
    s._nid = max(s._nid, mv.shape_id + 1)
    _frame(mv, radius, w, h, edge)
    # ponytail: python-pptx adds a click-to-play timing tree; drop it, animate() writes autoplay instead
    timing = s._element.find(qn('p:timing'))
    if timing is not None:
        timing.getparent().remove(timing)
    s._video = (mv.shape_id, _media_ms(file) if shutil.which('ffprobe') else 60000)


# ---------------------------------------------------------------- motion
def set_morph(s, ms=900):
    """Morph into this slide; shapes with the same name on both slides move, resize and recolour."""
    xml = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
           '<mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">'
           '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
           'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" '
           f'spd="slow" p14:dur="{ms}"><p159:morph option="byObject"/></p:transition></mc:Choice>'
           '<mc:Fallback><p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
           'spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>')
    s._element.find(qn('p:clrMapOvr')).addnext(parse_xml(xml))


def animate(s, steps=()):
    """Entrances that play by themselves once the slide lands (after the Morph), plus the slide's video.

    steps: (shape name, delay ms from slide start, duration ms, 'fade' | 'wipe').
    Call once per slide, after every shape exists. save() calls it for video slides you left alone.
    """
    if s._element.find(qn('p:timing')) is not None:
        raise RuntimeError('animate() already ran on this slide: pass all steps in one call')
    ids = {el.get('name'): el.get('id') for el in s._element.iter(qn('p:cNvPr'))}
    nid = [2]

    def tid():
        nid[0] += 1
        return nid[0]

    pars = []
    video = getattr(s, '_video', None)
    if video:
        spid, ms = video
        pars.append(f'<p:par><p:cTn id="{tid()}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" '
                    'nodeType="withEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
                    f'<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="{tid()}" dur="{ms}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>')
    for name, delay, dur, kind in steps:
        if name not in ids:
            raise KeyError(f'animate: no shape named {name!r} on this slide')
        spid = ids[name]
        preset, sub, flt = (10, 0, 'fade') if kind == 'fade' else (22, 8, 'wipe(left)')
        pars.append(
            f'<p:par><p:cTn id="{tid()}" presetID="{preset}" presetClass="entr" presetSubtype="{sub}" fill="hold" '
            f'nodeType="withEffect"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>'
            f'<p:set><p:cBhvr><p:cTn id="{tid()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f'</p:cTn><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility'
            f'</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
            f'<p:animEffect transition="in" filter="{flt}"><p:cBhvr><p:cTn id="{tid()}" dur="{dur}"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
            f'</p:childTnLst></p:cTn></p:par>')
    if not pars:
        return
    a, b = tid(), tid()
    media = ''
    if video:
        media = (f'<p:video><p:cMediaNode vol="80000"><p:cTn id="{tid()}" fill="hold" display="0"><p:stCondLst>'
                 f'<p:cond delay="indefinite"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{video[0]}"/>'
                 '</p:tgtEl></p:cMediaNode></p:video>')
    xml = ('<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tnLst><p:par>'
           '<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
           '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
           f'<p:par><p:cTn id="{a}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>'
           '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
           f'<p:par><p:cTn id="{b}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
           + ''.join(pars) +
           '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
           '</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl>'
           '</p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl>'
           '</p:cond></p:nextCondLst></p:seq>' + media +
           '</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>')
    # ponytail: schema order is clrMapOvr, transition (inside mc:AlternateContent), timing, extLst
    anchor = s._element.find(qn('p:clrMapOvr'))
    nxt = anchor.getnext()
    if nxt is not None and (nxt.tag.endswith('AlternateContent') or nxt.tag == qn('p:transition')):
        anchor = nxt
    anchor.addnext(parse_xml(xml))


# ---------------------------------------------------------------- deck
def _apply_theme(prs):
    master = prs.slide_master
    master.background.fill.solid()
    master.background.fill.fore_color.rgb = RGBColor.from_string(T.bg)
    if T.dark:   # dark slides: background maps to dk1, text to lt1
        clr = master._element.find(qn('p:clrMap'))
        for k, v in dict(bg1='dk1', tx1='lt1', bg2='dk2', tx2='lt2').items():
            clr.set(k, v)
    dk, lt = (T.bg, T.text) if T.dark else (T.text, T.bg)
    theme = master.part.part_related_by(RT.THEME)
    xml = theme.blob.decode('utf-8')
    for tag, val in dict(dk1=dk, lt1=lt, dk2=T.panel if T.dark else T.muted, lt2=T.muted if T.dark else T.panel,
                         accent1=T.accent, accent2=T.second).items():
        xml, n = re.subn(rf'<a:{tag}>.*?</a:{tag}>', f'<a:{tag}><a:srgbClr val="{val}"/></a:{tag}>', xml, flags=re.S)
        assert n == 1, tag
    for f in ('majorFont', 'minorFont'):
        xml, n = re.subn(rf'(<a:{f}>\s*<a:latin typeface=")[^"]*"', rf'\g<1>{T.sans}"', xml)
        assert n == 1, f
    theme._blob = xml.encode('utf-8')


def new_deck(theme):
    """A blank 16:9 deck in this theme. Sets the active theme used by every helper."""
    global T
    T = theme
    if not T.mono:
        T.mono = T.sans
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(E(SW)), Emu(E(SH))
    _apply_theme(prs)
    return prs


def add_slide(prs, notes='', morph_ms=900):
    """A blank slide with the theme background, speaker notes and a Morph transition (None: no transition)."""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s._nid = 2
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = RGBColor.from_string(T.bg)
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    if morph_ms:
        set_morph(s, morph_ms)
    return s


def eyebrow(s, text, x=MX, y=0.55, name='eyebrow'):
    """The small spaced caps line above a title, e.g. 'PROOF · PILOT STORE, 60 DAYS'."""
    label(s, name, x, y, SW - x - MX, 0.34, text.upper(), 12, 'muted', T.mono, spc=150)


def title(s, text, size=36, y=0.88, name='title'):
    label(s, name, MX, y, SW - 2 * MX, 0.62 * size / 36 * (text.count('\n') + 1) + 0.15, text, size)


def save(prs, path):
    """Autoplay any video slide that has no timing yet, save, then run the integrity check."""
    for s in prs.slides:
        if getattr(s, '_video', None) and s._element.find(qn('p:timing')) is None:
            animate(s)
    prs.save(path)
    import check_deck
    issues = check_deck.check(path)
    print(f'wrote {path}: {len(prs.slides)} slides, {len(issues)} issues')
    for i in issues:
        print('  ', i)
    return issues
