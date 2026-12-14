"""Render slides of a .pptx to PNG with PowerPoint, for agents that need to look at their edits.

Usage: python deck_render_tool.py <deck.pptx> <output-dir> [page ...]
Without pages every slide is rendered. Files are written as <output-dir>/slide-<n>.png.
"""
from pathlib import Path
import sys

import pythoncom
import win32com.client


def render(deck_path, folder, pages=None, width=1280):
    deck_path, folder = Path(deck_path).resolve(), Path(folder).resolve()
    folder.mkdir(parents=True, exist_ok=True)
    pythoncom.CoInitialize()
    try:
        app = win32com.client.Dispatch('PowerPoint.Application')
        deck = app.Presentations.Open(str(deck_path), -1, 0, 0)
        try:
            pw, ph = deck.PageSetup.SlideWidth, deck.PageSetup.SlideHeight
            scale = width / max(pw, ph)
            total = deck.Slides.Count
            written = []
            for page in pages or range(1, total + 1):
                if not 1 <= page <= total:
                    raise SystemExit(f'page {page} out of range 1..{total}')
                target = folder / f'slide-{page}.png'
                deck.Slides(page).Export(str(target), 'PNG', round(pw * scale), round(ph * scale))
                written.append(target)
            return total, written
        finally:
            deck.Close()
    finally:
        pythoncom.CoUninitialize()


def main():
    if len(sys.argv) < 3:
        raise SystemExit(__doc__)
    pages = [int(value) for value in sys.argv[3:]] or None
    total, written = render(sys.argv[1], sys.argv[2], pages)
    print(f'{total} slides in deck; rendered {len(written)}:')
    for item in written:
        print(item)


if __name__ == '__main__':
    main()
