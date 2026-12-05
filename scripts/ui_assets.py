"""Deterministic, offline MSForms artwork. Uses only the Python standard library."""
from __future__ import annotations
import math
import struct
import uuid

PALETTES = {
    'Light': {'bg': (245,245,247), 'surface': (255,255,255), 'line': (222,222,226), 'field': (255,255,255), 'segment': (232,232,237), 'selected': (255,255,255), 'accent': (0,113,227)},
    'Dark': {'bg': (32,32,34), 'surface': (44,44,46), 'line': (69,69,72), 'field': (37,37,39), 'segment': (53,53,56), 'selected': (91,91,96), 'accent': (10,132,255)},
}


def rounded_bmp(w, h, radius, background, fill, border=None):
    """2x antialiased RGB BMP; no fonts or external image dependencies."""
    scale = 2
    width, height = w*scale, h*scale
    stride = (width*3+3)&~3
    data = bytearray(stride*height)
    def coverage(x,y,inset):
        cx = min(max(x, radius), w-radius)
        cy = min(max(y, radius), h-radius)
        r = radius-inset
        if inset <= x <= w-inset and inset <= y <= h-inset:
            return max(0.0,min(1.0,(r-math.hypot(x-cx,y-cy))*scale+0.5))
        return 0.0
    for py in range(height):
        y=(py+0.5)/scale
        for px in range(width):
            x=(px+0.5)/scale
            a=coverage(x,y,0)
            b=coverage(x,y,0.5) if border else a
            outer=border or fill
            rgb=[round(background[i]*(1-a)+outer[i]*(a-b)+fill[i]*b) for i in range(3)]
            offset=(height-py-1)*stride+px*3
            data[offset:offset+3]=bytes(reversed(rgb))
    return b'BM'+struct.pack('<IHHI',54+len(data),0,0,54)+struct.pack('<IiiHHIIiiII',40,width,height,1,24,0,len(data),5669,5669,0,0)+data


def corner_gif(width, height, radius, background):
    """Transparent middle and opaque rounded corners for changing color wells."""
    width *= 2
    height *= 2
    radius *= 2
    # Clear before every literal keeps the GIF code width fixed at 3 bits.
    pixels=[]
    for y in range(height):
        for x in range(width):
            cx=min(max(x+0.5,radius),width-radius)
            cy=min(max(y+0.5,radius),height-radius)
            pixels.append(1 if math.hypot(x+0.5-cx,y+0.5-cy)>radius else 0)
    codes=[]
    for pixel in pixels: codes.extend([4,pixel])
    codes.append(5)
    packed=bytearray(); acc=bits=0
    for code in codes:
        acc|=code<<bits;bits+=3
        while bits>=8:
            packed.append(acc&255);acc>>=8;bits-=8
    if bits:packed.append(acc&255)
    blocks=b''.join(bytes([len(packed[i:i+255])])+packed[i:i+255] for i in range(0,len(packed),255))
    return b'GIF89a'+struct.pack('<HHBBB',width,height,0x80,0,0)+bytes((0,0,0))+bytes(background)+b'!\xf9\x04\x01\x00\x00\x00\x00'+b','+struct.pack('<HHHHB',0,0,width,height,0)+b'\x02'+blocks+b'\x00;'


def artwork(name):
    mode='Dark' if name.endswith('Dark') else 'Light'
    kind=name.removesuffix(mode)
    p=PALETTES[mode]
    if kind=='Card':return rounded_bmp(294,206,10,p['bg'],p['surface'],p['line'])
    if kind in ('Field','Range','Small'):
        width={'Field':220,'Range':118,'Small':40}[kind]
        outside=p['surface'] if kind!='Range' else p['bg']
        return rounded_bmp(width,30,6,outside,p['field'],p['line'])
    if kind=='Secondary':return rounded_bmp(104,30,6,p['surface'],p['field'],p['line'])
    if kind=='Cancel':return rounded_bmp(78,30,6,p['bg'],p['field'],p['line'])
    if kind=='Primary':return rounded_bmp(96,30,6,p['bg'],p['accent'])
    if kind=='Segment':return rounded_bmp(360,34,8,p['bg'],p['segment'])
    if kind=='Pill':return rounded_bmp(118,30,6,p['segment'],p['selected'])
    if kind=='Candidate':return corner_gif(130,23,6,p['surface'])
    if kind=='Well':return corner_gif(36,36,7,p['surface'])
    if kind=='Swatch':return corner_gif(32,32,6,p['bg'])
    raise ValueError(name)


def embed_picture(control, data):
    """MS-OFORMS GuidAndPicture containing an OLE StdPicture."""
    record=control.record
    field=next(f for f in record.spec.data if f.name=='Picture')
    record.mask |= 1<<field.bit
    record.values['Picture']=0xFFFF
    record.pictures['Picture']=uuid.UUID('0BE35204-8F91-11CE-9DE3-00AA004BB851').bytes_le+struct.pack('<II',0x746C,len(data))+data
