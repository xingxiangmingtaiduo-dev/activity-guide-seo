from pathlib import Path
from PIL import Image, ImageOps, ImageDraw

root = Path('outputs/2026-12-01/steal-an-egg-update-15-tundra-guide/_qa')
for folder in root.iterdir():
    if not folder.is_dir():
        continue
    pages = sorted(folder.glob('page-*.png'), key=lambda p: int(p.stem.split('-')[-1]))
    thumbs = []
    for page in pages:
        with Image.open(page) as im:
            im.thumbnail((480, 620))
            thumbs.append(im.copy().convert('RGB'))
    canvas = Image.new('RGB', (2 * 500, ((len(thumbs) + 1) // 2) * 660), 'white')
    draw = ImageDraw.Draw(canvas)
    for n, im in enumerate(thumbs):
        x, y = (n % 2) * 500, (n // 2) * 660
        canvas.paste(im, (x, y + 25))
        draw.text((x + 5, y + 5), f'{folder.name} page {n+1}', fill='black')
    canvas.save(root / f'{folder.name}-contact.png')
