# diagrams/system_architecture.png (from diagrams/system.drawio) names the MIAT GRAFCETs. The LLM-only
# report shows the same hardware, so this replaces those three labels -> diagrams/system_architecture_llm.png
#   uv run --no-project --with pillow python tools/make_llm_architecture.py
import glob, os, re
from PIL import Image, ImageDraw, ImageFont

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'diagrams')
KAI = glob.glob('/System/Library/AssetsV2/com_apple_MobileAsset_Font8/*/AssetData/BiauKai.ttc')[0]   # macOS 標楷體
TIMES = '/System/Library/Fonts/Supplemental/Times New Roman.ttf'
SIZE = 37
kai, times = ImageFont.truetype(KAI, SIZE), ImageFont.truetype(TIMES, SIZE)
# (box to clear, new text), pixels of the 3542 x 1642 image
LABELS = [((190, 402, 640, 450), '拍照、找罐子'),
          ((190, 922, 640, 970), '拍照、找罐子'),
          ((1400, 615, 1840, 664), '狀態機 G0、手機網頁')]

im = Image.open(os.path.join(ROOT, 'system_architecture.png')).convert('RGB')
assert im.size == (3542, 1642), im.size
d = ImageDraw.Draw(im)
for (x0, y0, x1, y1), text in LABELS:
    d.rectangle((x0, y0, x1, y1), fill='white')
    runs = [(r, times if r.isascii() else kai) for r in re.findall(r'[\x00-\x7f]+|[^\x00-\x7f]+', text)]
    x = (x0 + x1 - sum(f.getlength(r) for r, f in runs)) / 2
    for r, f in runs:
        d.text((x, (y0 + y1) / 2 + 13), r, font=f, fill='black', anchor='ls')
        x += f.getlength(r)
im.save(os.path.join(ROOT, 'system_architecture_llm.png'), optimize=True)
