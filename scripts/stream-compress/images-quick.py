import glob, io, zlib, collections, time, sys
from PIL import Image
import pillow_jxl
def T(f):
    s=time.perf_counter(); r=f(); return r,(time.perf_counter()-s)*1000
def enc(im,fmt,**kw):
    o=io.BytesIO(); im.save(o,fmt,**kw); return o.getvalue()
def dec(b):
    im=Image.open(io.BytesIO(b)); im.load(); return im
for mode,per in (('protected@2',2),('tiles@1',3),('tiles@2',3)):
    by=collections.defaultdict(list)
    for f in sorted(glob.glob(f'/tmp/ovcap/{mode}/*/*-k[35].bin')): by[f.split('/')[-2]].append(f)
    files=[f for d in sorted(by) for f in by[d][:per]]; R=collections.OrderedDict(); px=0
    for f in files:
        b=open(f,'rb').read(); png=b[b.find(b'\x89PNG'):]; im=dec(png); px+=im.width*im.height
        if im.mode=='RGBA' and im.getextrema()[3][0]==255: im=im.convert('RGB')
        g,gt=T(lambda: zlib.compress(b,6)); _,dt=T(lambda: dec(png)); r=R.setdefault('now',[0,0,0]); r[0]+=len(g); r[1]+=gt; r[2]+=dt
        for k,fmt,kw in (('png z6 re-encode','PNG',dict(compress_level=6)),('webp m0','WEBP',dict(lossless=True,method=0,quality=0)),('webp m4','WEBP',dict(lossless=True,method=4)),('jxl e1','JXL',dict(lossless=True,effort=1))):
            o,et=T(lambda: enc(im,fmt,**kw)); _,dt=T(lambda: dec(o)); r=R.setdefault(k,[0,0,0]); r[0]+=len(o); r[1]+=et; r[2]+=dt
    mp=px/1e6; print(mode,len(files),f'{mp:.0f}MP')
    for k,(n,et,dt) in R.items(): print(f'  {k:18}{n/1e6:7.2f}MB {n/R["now"][0]*100:4.0f}%  enc {et/mp:6.1f}  dec {dt/mp:5.1f} ms/MP')
