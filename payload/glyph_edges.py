"""Horizontal ink bounds measured in the selected Windows font."""
import ctypes as C
from ctypes import wintypes as W
from functools import lru_cache

class Metrics(C.Structure):
    _fields_=[('width',W.UINT),('height',W.UINT),('origin',W.POINT),('advance_x',C.c_short),('advance_y',C.c_short)]
class Fixed(C.Structure):
    _fields_=[('fract',W.WORD),('value',C.c_short)]
class Matrix(C.Structure):
    _fields_=[('m11',Fixed),('m12',Fixed),('m21',Fixed),('m22',Fixed)]

@lru_cache(maxsize=256)
def ink_fractions(face,char,bold=False,italic=False):
    g=C.WinDLL('gdi32',use_last_error=True)
    g.CreateCompatibleDC.argtypes=[W.HDC];g.CreateCompatibleDC.restype=W.HDC
    g.CreateFontW.argtypes=[C.c_int]*5+[W.DWORD]*8+[W.LPCWSTR];g.CreateFontW.restype=W.HFONT
    g.SelectObject.argtypes=[W.HDC,W.HGDIOBJ];g.SelectObject.restype=W.HGDIOBJ
    g.DeleteObject.argtypes=[W.HGDIOBJ];g.DeleteDC.argtypes=[W.HDC]
    g.GetGlyphOutlineW.argtypes=[W.HDC,W.UINT,W.UINT,C.POINTER(Metrics),W.DWORD,C.c_void_p,C.POINTER(Matrix)]
    g.GetGlyphOutlineW.restype=W.DWORD
    dc=g.CreateCompatibleDC(None)
    font=g.CreateFontW(-1024,0,0,0,700 if bold else 400,int(italic),0,0,1,0,0,0,0,face)
    old=g.SelectObject(dc,font)
    try:
        metrics=Metrics();matrix=Matrix(Fixed(0,1),Fixed(0,0),Fixed(0,0),Fixed(0,1))
        status=g.GetGlyphOutlineW(dc,ord(char),0,C.byref(metrics),0,None,C.byref(matrix))
        if status == 0xFFFFFFFF or metrics.advance_x <= 0 or not metrics.width:
            return None
        return (metrics.origin.x/metrics.advance_x,
                (metrics.origin.x+metrics.width)/metrics.advance_x)
    finally:
        g.SelectObject(dc,old);g.DeleteObject(font);g.DeleteDC(dc)

def ink_edges(ch, char):
    left, width = ch.BoundLeft, ch.BoundWidth
    # GetGlyphOutlineW expects a BMP character. Keep PowerPoint bounds otherwise.
    if ord(char) > 0xFFFF or width <= 0:
        return left, left+width
    font = ch.Font
    face = font.NameFarEast if ord(char) > 255 else font.Name
    fractions = ink_fractions(face, char, font.Bold == -1, font.Italic == -1) if face else None
    if fractions is None:
        return left, left+width
    return tuple(left+fraction*width for fraction in fractions)


def trim_right(ch, char):
    if char not in '，。！？；：、,.!?;:':
        return 0.0
    return max(0.0, ch.BoundLeft+ch.BoundWidth-ink_edges(ch, char)[1])
