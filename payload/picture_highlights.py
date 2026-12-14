"""Recognize plain translucent bitmap brushes; text overlap is checked by caller."""
from pathlib import Path
from tempfile import TemporaryDirectory
from collections import Counter
from PIL import Image


def image_color(image):
    image=image.convert('RGBA')
    image.thumbnail((240,80))
    pixels=list(image.getdata())
    visible=[p for p in pixels if p[3]>20]
    # Require transparency, a dense footprint and one saturated ink color.
    # Opaque screenshots, text, borders and illustrations are not brush assets.
    if len(visible)<len(pixels)*.65:return None
    if sum(p[3]<240 for p in visible)<len(visible)*.95:return None
    colors=Counter((r//16,g//16,b//16) for r,g,b,a in visible)
    dominant=colors.most_common(1)[0][0]
    same=[p for p in visible if max(abs(p[i]//16-dominant[i]) for i in range(3))<=1]
    if len(same)<len(visible)*.97:return None
    rgb=tuple(round(sum(p[i] for p in same)/len(same)) for i in range(3))
    if max(rgb)-min(rgb)<45:return None
    # Every interior column and row must be substantially filled (not an outline).
    w,h=image.size
    if any(sum(pixels[y*w+x][3]>20 for y in range(h))<h*.55 for x in range(w//10,w-w//10)):return None
    if any(sum(pixels[y*w+x][3]>20 for x in range(w))<w*.55 for y in range(h//10,h-h//10)):return None
    return rgb[0]|rgb[1]<<8|rgb[2]<<16


def brush_color(shape):
    with TemporaryDirectory(prefix='ppt-brush-') as tmp:
        path=Path(tmp)/'brush.png'
        shape.Export(str(path),2)
        with Image.open(path) as im:return image_color(im)
