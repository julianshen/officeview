import glob, io, os, zlib, collections, sys, time
import numpy as np
from PIL import Image, ImageDraw, ImageFont
import zstandard
FONT=glob.glob(os.path.join(os.path.dirname(os.path.abspath(__file__)),'../../fontpack')+'/**/*iberation*ans*egular*',recursive=True)+glob.glob(os.path.join(os.path.dirname(os.path.abspath(__file__)),'../../fontpack')+'/**/*.ttf',recursive=True)
def stamp(P,fs,text='officeview · protected',two=True):
    """P x P periodic alpha tile (0..255*0.15) of text rotated 45deg, wrapping at the edges"""
    f=ImageFont.truetype(FONT[0],fs); big=Image.new('L',(P*3,P*3),0)
    t=Image.new('L',(P*3,fs*2),0); ImageDraw.Draw(t).text((10,0),text,fill=255,font=f); t=t.rotate(45,expand=True,resample=Image.BICUBIC)
    for dx in (-P,0,P):
        for dy in (-P,0,P):
            for sx in ((0,P//2) if two else (0,)): big.paste(255,(P+dx+sx-t.width//2+P//2,P+dy-t.height//2+P//2),t)
    return (np.asarray(big.crop((P,P,2*P,2*P))).astype(np.float32)*0.15/255)
def apply(a,S,ox=0,oy=0):
    h,w,_=a.shape; P=S.shape[0]
    al=np.tile(S,(h//P+2,w//P+2))[oy:oy+h,ox:ox+w,None]
    return np.round(a*(1-al)).astype(np.uint8)
def webp(a,**kw):
    o=io.BytesIO(); Image.fromarray(a).save(o,'WEBP',lossless=True,**kw); return len(o.getvalue())
def png_gz(a):
    o=io.BytesIO(); Image.fromarray(a).convert('RGBA').save(o,'PNG',compress_level=6); return len(zlib.compress(o.getvalue(),6))
def planar_up(a):
    g=a[...,1]; pls=[g,(a[...,0]-g),(a[...,2]-g)]
    return b''.join(np.concatenate([p[:1],p[1:]-p[:-1]]).tobytes() for p in pls)
def run(mode,P,fs,tile):
    S=stamp(P,fs); white=np.full((P*2,P*4,3),255,np.uint8)
    dict_raw=planar_up(apply(white,S))[:P*2*P*4]  # G plane of the stamp on white
    zd=zstandard.ZstdCompressionDict(dict_raw,dict_type=zstandard.DICT_TYPE_RAWCONTENT)
    prm=zstandard.ZstdCompressionParameters.from_level(3,window_log=24)
    Zn=zstandard.ZstdCompressor(compression_params=prm); Zd=zstandard.ZstdCompressor(compression_params=prm,dict_data=zd)
    t=collections.Counter(); n=0; px=0; tm=collections.Counter()
    for f in sorted(glob.glob(f'/tmp/ovcap/{mode}/*/*-k[35].bin')):
        d=open(f,'rb').read(); im=Image.open(io.BytesIO(d[d.find(b'\x89PNG'):])); im.load(); a4=np.asarray(im.convert('RGBA'))
        if a4[...,3].min()<255: continue
        a=np.ascontiguousarray(a4[...,:3]); n+=1; px+=a.shape[0]*a.shape[1]
        # tiles: phase is the same in every tile when the period divides 512; pages: phase 0
        m=apply(a,S)
        t['1 no visible mark: WebP m4']+=webp(a,method=4)
        t['2 exact repeating mark: PNG in gzip (today\'s format)']+=png_gz(m)
        t['3 exact repeating mark: WebP lossless m0']+=webp(m,method=0,quality=0)
        t['4 exact repeating mark: WebP lossless m4']+=webp(m,method=4)
        s=time.perf_counter(); pu=planar_up(m); tp=time.perf_counter()-s
        s=time.perf_counter(); t['5 exact repeating mark: planes + Zstandard 3']+=len(Zn.compress(pu)); tm['5']+=time.perf_counter()-s+tp
        s=time.perf_counter(); t['6 exact repeating mark: planes + Zstandard 3 + mark dictionary']+=len(Zd.compress(pu)); tm['6']+=time.perf_counter()-s+tp
    return n,px,t,tm,len(dict_raw)
TF=int(sys.argv[1]); PF=int(sys.argv[2])
if len(sys.argv)>3:
    for P,fs in ((256,TF),(512,2*TF),(512,PF)): print(P,fs,'simulated mark covers %.1f%%'%((np.round(255*(1-stamp(P,fs)))<255).mean()*100))
    sys.exit()
real={}
for a,mode in [('tiles-nomark@1','tiles-plain@1'),('tiles-nomark@2','tiles-plain@2'),('nomark@1','plain@1')]:
    now=w4=w0=0
    for f in sorted(glob.glob(f'/tmp/ovcap/{a}/*/*-k[35].bin')):
        d=open(f,'rb').read(); im=Image.open(io.BytesIO(d[d.find(b'\x89PNG'):])); im.load(); a4=np.asarray(im.convert('RGBA'))
        if a4[...,3].min()<255: continue
        now+=len(zlib.compress(d,6)); w4+=webp(np.ascontiguousarray(a4[...,:3]),method=4); w0+=webp(np.ascontiguousarray(a4[...,:3]),method=0,quality=0)
    P,fs={'tiles-plain@1':(256,TF),'tiles-plain@2':(512,2*TF),'plain@1':(512,PF)}[mode]
    n,px,t,tm,dl=run(mode,P,fs,mode.startswith('tiles'))
    print(f'\n== {mode}: {n} images, {px/1e6:.1f} MP, mark period {P}px, dictionary {dl/1e3:.0f} KB raw')
    print(f'{"0 today (mark as drawn now): PNG in gzip":66}{now/1e6:7.2f} MB 100%')
    print(f'{"0b today\'s mark: WebP lossless m0":66}{w0/1e6:7.2f} MB {w0/now*100:3.0f}%')
    print(f'{"0c today\'s mark: WebP lossless m4":66}{w4/1e6:7.2f} MB {w4/now*100:3.0f}%')
    for k in sorted(t): print(f'{k:66}{t[k]/1e6:7.2f} MB {t[k]/now*100:3.0f}%' + (f'   enc {tm[k[0]]*1000/(px/1e6):.1f} ms/MP' if k[0] in tm else ''))
