"""Generate layout signatures from the original PDF examples using PyMuPDF."""
from pathlib import Path
import base64
import json
import sys
import zlib

import pymupdf

def signature(page):
    width, height = (64, 48) if page.rect.width > page.rect.height else (48, 64)
    sx = width * 16 / page.rect.width
    sy = height * 16 / page.rect.height
    raster = page.get_pixmap(matrix=pymupdf.Matrix(sx, sy), colorspace=pymupdf.csRGB)
    pixels = raster.samples
    # Average ink in each grid cell. Positions and color are both significant.
    result = bytearray()
    for y in range(height):
        for x in range(width):
            start = y * 16 * raster.stride + x * 48
            chunk = b''.join(pixels[k:k+48] for k in range(start, start+16*raster.stride, raster.stride))
            for channel in range(3):
                result.append(255 - round(sum(chunk[channel::3])/256))
    return dict(width=width, ratio=page.rect.width/page.rect.height,
                ink=base64.b64encode(zlib.compress(result,9)[2:-4]).decode())

def pages(path):
    with pymupdf.open(path) as doc:
        return [signature(page) for page in doc]

if __name__ == '__main__':
    base = Path(__file__).resolve().parent
    root = Path(sys.argv[1]) if len(sys.argv)>1 else base.parents[1]/'MosTrainer/Exams/mos-2016'
    for n in [8,13,19,24,26,32,41,54,60,63]:
        directory = root/'word/practice'/f'project-{n:02}'/'Resources'
        ref, = [p for p in directory.glob('*.pdf') if p.stem.endswith(('Output','Result','KetQua'))]
        path = base/'layouts'/f'word-{n:02}.json'
        path.parent.mkdir(exist_ok=True)
        path.write_bytes((json.dumps(pages(ref),indent=2)+'\n').encode('utf8'))

