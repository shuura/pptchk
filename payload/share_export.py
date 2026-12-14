"""Share-sized images, without saving or marking the presentation final."""
from pathlib import Path
import os
import re
import tempfile
import zipfile


def export(deck, dest):
    dest = Path(dest)
    n = deck.Slides.Count
    sw, sh = deck.PageSetup.SlideWidth, deck.PageSetup.SlideHeight
    scale = min(1920 / sw, 1080 / sh)
    w, h = max(1, round(sw * scale)), max(1, round(sh * scale))
    with tempfile.TemporaryDirectory(prefix='.分享图-', dir=dest.parent) as tmp:
        batch = Path(tmp) / 'pages'
        batch.mkdir()
        deck.Export(str(batch), 'PNG', w, h)
        pages = {}
        for path in batch.iterdir():
            match = re.search(r'(\d+)$', path.stem)
            if match and path.suffix.lower() == '.png':
                pages[int(match[1])] = path
        zipped = Path(tmp) / 'result.zip'
        digits = max(3, len(str(n)))
        with zipfile.ZipFile(zipped, 'w', compression=zipfile.ZIP_STORED) as archive:
            for i in range(1, n+1):
                if len(pages)==n and i in pages:
                    path = pages[i]
                else:
                    path = Path(tmp) / 'one.png'
                    deck.Slides(i).Export(str(path), 'PNG', w, h)
                from PIL import Image
                import io
                with Image.open(path) as im:
                    buf=io.BytesIO()
                    im.save(buf,format='PNG',compress_level=6)
                entry=f'{i:0{digits}d}.png'
                if buf.tell()<path.stat().st_size:archive.writestr(entry,buf.getvalue())
                else:archive.write(path,entry)
        os.replace(zipped, dest)
    return n, dest.stat().st_size
