#!/usr/bin/env bash
# Render a deck to PDF, one PNG per slide and a numbered contact sheet, to look at.
#   bash render.sh deck_v3.pptx [out_dir]      DPI=160 bash render.sh ...  for close checks
# Needs LibreOffice (soffice) and poppler (pdftoppm). Python with Pillow for the sheet (PY=...).
# LibreOffice shows each slide's final state: no Morph, no entrances, video as its poster.
set -euo pipefail
DECK=$(cd "$(dirname "$1")" && pwd)/$(basename "$1")
NAME=$(basename "${DECK%.*}")
OUT=${2:-$(dirname "$DECK")/render-$NAME}
PY=${PY:-python3}
SOFFICE=$(command -v soffice || command -v libreoffice || true)
for c in /Applications/LibreOffice.app/Contents/MacOS/soffice /opt/homebrew/bin/soffice; do
  [ -z "$SOFFICE" ] && [ -x "$c" ] && SOFFICE=$c
done
[ -z "$SOFFICE" ] && { echo "LibreOffice not found: install it to render"; exit 1; }
mkdir -p "$OUT"
rm -f "$OUT"/s-*.png
# a private profile, so a running LibreOffice or a first-run dialog cannot block the export
"$SOFFICE" -env:UserInstallation=file://"$OUT"/.lo-profile --headless --convert-to pdf --outdir "$OUT" "$DECK" >/dev/null 2>&1
pdftoppm -png -r "${DPI:-80}" "$OUT/$NAME.pdf" "$OUT/s"
"$PY" - "$OUT" <<'EOF'
import glob, sys
from PIL import Image, ImageDraw, ImageFont
out = sys.argv[1]
fs = sorted(glob.glob(f'{out}/s-*.png'))
w, h, cols, pad, cap = 480, 270, 4, 12, 30
rows = (len(fs) + cols - 1) // cols
sheet = Image.new('RGB', (cols * (w + pad) + pad, rows * (h + cap + pad) + pad), '#3a3a3a')
d = ImageDraw.Draw(sheet)
try:
    font = ImageFont.load_default(size=20)
except TypeError:   # Pillow < 10.1
    font = ImageFont.load_default()
for i, f in enumerate(fs):   # the numbers are how slides are named in feedback: "move 7 after 9"
    x, y = pad + (i % cols) * (w + pad), pad + (i // cols) * (h + cap + pad)
    d.text((x, y + 3), str(i + 1), fill='#ffffff', font=font)
    sheet.paste(Image.open(f).convert('RGB').resize((w, h)), (x, y + cap))
sheet.save(f'{out}/sheet.png')
print(f'{len(fs)} slides: {out}/sheet.png (numbered), {out}/s-*.png, {out}/*.pdf')
EOF
