import glob, zlib, io, struct, time, collections
import numpy as np, zstandard
from PIL import Image
import pillow_avif
def T(f):
    s=time.perf_counter(); r=f(); return r,(time.perf_counter()-s)*1000
def enc(im,fmt,**kw):
    o=io.BytesIO(); im.save(o,fmt,**kw); return o.getvalue()
rows=collections.OrderedDict(); px=0; nb=0; raw=0; alpha=0; src=collections.Counter()
def rec(k,n,et=0,dt=0):
    r=rows.setdefault(k,[0,0.0,0.0]); r[0]+=n; r[1]+=et; r[2]+=dt
fs=sorted(glob.glob('/tmp/ovcap/relaxed@1/*/*-k2.bin'))
for f in fs:
    p=open(f,'rb').read(); raw+=len(p)
    o,et=T(lambda: zlib.compress(p,6)); _,dt=T(lambda: zlib.decompress(o)); rec('now: raw pixels in gzip 6',len(o),et,dt)
    c=zstandard.ZstdCompressor(level=3); o,et=T(lambda: c.compress(p)); _,dt=T(lambda: zstandard.ZstdDecompressor().decompress(o)); rec('raw pixels in Zstandard 3',len(o),et,dt)
    at=4; n=struct.unpack_from('<I',p,0)[0]
    for _ in range(n):
        at+=4; l=struct.unpack_from('<I',p,at)[0]; at+=4+l; t=p[at]; at+=1
        if t!=0: break
        s=p[at]; w,h=struct.unpack_from('<II',p,at+1); at+=9; a=np.frombuffer(p,np.uint8,w*h*4,at).reshape(h,w,4); at+=w*h*4
        nb+=1; px+=w*h; src[s]+=1
        opaque=a[...,3].min()==255; alpha+= (not opaque)
        im=Image.fromarray(a,'RGBA'); im=im.convert('RGB') if opaque else im
        for k,fmt,kw in [('PNG (level 6)','PNG',dict(compress_level=6)),('WebP lossless m0','WEBP',dict(lossless=True,method=0,quality=0)),('WebP lossless m4','WEBP',dict(lossless=True,method=4)),('lossy WebP q90','WEBP',dict(quality=90,method=4)),('lossy AVIF q80','AVIF',dict(quality=80,speed=8)),('lossy JPEG q90 (opaque only)','JPEG',dict(quality=90))]:
            if fmt=='JPEG' and not opaque: o,et=T(lambda: enc(im,'PNG',compress_level=6))
            else: o,et=T(lambda: enc(im,fmt,**kw))
            def d():
                x=Image.open(io.BytesIO(o)); x.load()
            _,dt=T(d); rec(k,len(o),et,dt)
now=rows['now: raw pixels in gzip 6'][0]; mp=px/1e6
print(f'{len(fs)} asset messages, {nb} bitmaps ({alpha} with transparency), {mp:.1f} MP, {raw/1e6:.1f} MB decoded; source image/scratch: {dict(src)}')
print(f'{"method":32}{"MB":>8}{"vs now":>8}{"enc ms/MP":>11}{"dec ms/MP":>11}')
for k,(n,et,dt) in rows.items(): print(f'{k:32}{n/1e6:>8.2f}{n/now*100:>7.0f}%{et/mp:>11.1f}{dt/mp:>11.1f}')
