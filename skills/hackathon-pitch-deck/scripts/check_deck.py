"""Integrity check for a built deck: things that break silently in PowerPoint.

    python check_deck.py deck_v3.pptx

Per slide: duplicate shape names (Morph pairs shapes by name, so a duplicate makes it
guess), animation targets that point at no shape, repeated animation node ids, and
missing speaker notes. Also flags a deck heavy enough to be awkward to send.
"""
import os
import re
import sys
import zipfile


def check(path):
    issues = []
    z = zipfile.ZipFile(path)
    slides = sorted((n for n in z.namelist() if re.match(r'ppt/slides/slide\d+\.xml$', n)),
                    key=lambda n: int(re.findall(r'\d+', n)[0]))
    for n in slides:
        k = int(re.findall(r'\d+', n)[0])
        x = z.read(n).decode('utf-8')
        names = re.findall(r'<p:cNvPr id="(\d+)" name="([^"]*)"', x)
        ids = [i for i, _ in names]
        nm = [m for _, m in names]
        dup = sorted({m for m in nm if nm.count(m) > 1})
        if dup:
            issues.append(f'slide {k}: duplicate shape names {dup[:5]} (Morph and animations need unique names)')
        if len(ids) != len(set(ids)):
            issues.append(f'slide {k}: duplicate shape ids')
        miss = set(re.findall(r'spTgt spid="(\d+)"', x)) - set(ids)
        if miss:
            issues.append(f'slide {k}: animation targets missing shapes {sorted(miss)}')
        ctn = re.findall(r'<p:cTn id="(\d+)"', x)
        if '="None"' in x:
            issues.append(f'slide {k}: an attribute is "None" (a Python None in the XML; PowerPoint will repair the file)')
        if len(ctn) != len(set(ctn)):
            issues.append(f'slide {k}: repeated animation node ids')
        rels = z.read(n.replace('slides/', 'slides/_rels/') + '.rels').decode('utf-8')
        note = re.search(r'Target="\.\./notesSlides/(notesSlide\d+\.xml)"', rels)
        text = ''.join(re.findall(r'<a:t>([^<]*)</a:t>', z.read('ppt/notesSlides/' + note.group(1)).decode('utf-8'))) \
            if note else ''
        if not re.sub(r'\d+', '', text).strip():
            issues.append(f'slide {k}: no speaker notes')
    mb = os.path.getsize(path) / 1e6
    if mb > 50:
        issues.append(f'deck is {mb:.0f} MB: embedded videos; also send a light PDF without them')
    return issues


if __name__ == '__main__':
    found = check(sys.argv[1])
    for i in found:
        print(i)
    print(f'{len(found)} issues')
    sys.exit(1 if found else 0)
