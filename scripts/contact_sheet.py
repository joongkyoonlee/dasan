"""Create numbered preview sheets from native PowerPoint slide renders."""
import argparse
from pathlib import Path
from PIL import Image, ImageDraw


def build(folder, columns=3, batch=12):
    files = sorted(folder.glob('slide-*.png'))
    if not files:
        raise ValueError(f'No slide PNGs in {folder}')
    for start in range(0, len(files), batch):
        group = files[start:start + batch]
        sheet = Image.new('RGB', (columns * 480, ((len(group) + columns - 1) // columns) * 300), '#d1d5db')
        draw = ImageDraw.Draw(sheet)
        for i, file in enumerate(group):
            with Image.open(file) as im:
                im.thumbnail((464, 261))
                x, y = i % columns * 480 + 8, i // columns * 300 + 25
                sheet.paste(im.convert('RGB'), (x, y))
            draw.text((x, y - 19), file.stem, fill='black')
        dest = folder / f'contact-{start // batch + 1:02d}.jpg'
        sheet.save(dest, quality=90)
        print(dest)


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('folder', type=Path)
    args = ap.parse_args()
    build(args.folder)
