import glob, zlib, io, struct, sys, time, json, collections
import numpy as np
from PIL import Image
import pillow_avif, pillow_jxl, zstandard, brotli
MODES=sys.argv[1].split(','); PER_DOC=int(sys.argv[2]) if len(sys.argv)>2 else 3
def t(f):
    s=time.perf_counter(); r=f(); return r,(time.perf_counter()-s)*1000
def enc_pil(fmt,**kw):
    def f(im):
        o=io.BytesIO(); im.save(o,fmt,**kw); return o.getvalue()
    return f
def dec_pil(b):
    im=Image.open(io.BytesIO(b)); im.load(); return im
zc={l:zstandard.ZstdCompressor(level=l) for l in (3,9,19)}; zd=zstandard.ZstdDecompressor()
def idx(im):
    """palette-index plane (<=256 colours) else None"""
    a=np.asarray(im); v=a.reshape(-1,a.shape[2]).view(np.dtype((np.void,a.shape[2]))).ravel()
    u,inv=np.unique(v,return_inverse=True)
    if len(u)>256: return None
    return u.tobytes()+inv.astype(np.uint8).tobytes()
codecs={ # name: (encode(im)->bytes, decode(bytes) or None, lossless)
 'png-as-sent': None,
 'png8/rgb opt (pillow z6)': (enc_pil('PNG',compress_level=6),dec_pil),
 'webp-ll m0': (enc_pil('WEBP',lossless=True,method=0,quality=0),dec_pil),
 'webp-ll m4': (enc_pil('WEBP',lossless=True,method=4,quality=75),dec_pil),
 'webp-ll m6': (enc_pil('WEBP',lossless=True,method=6,quality=100),dec_pil),
 'jxl-ll e1': (enc_pil('JXL',lossless=True,effort=1),dec_pil),
 'jxl-ll e3': (enc_pil('JXL',lossless=True,effort=3),dec_pil),
 'jxl-ll e7': (enc_pil('JXL',lossless=True,effort=7),dec_pil),
 'avif-ll s8': (enc_pil('AVIF',quality=100,subsampling='4:4:4',speed=8),dec_pil),
 'rgb+zstd3': (lambda im: zc[3].compress(im.tobytes()), lambda b: zd.decompress(b)),
 'rgb+zstd19': (lambda im: zc[19].compress(im.tobytes()), lambda b: zd.decompress(b)),
 'rgb+brotli5': (lambda im: brotli.compress(im.tobytes(),quality=5,lgwin=24), brotli.decompress),
 'lossy webp q90': (enc_pil('WEBP',quality=90,method=4),dec_pil),
 'lossy avif q80 s8': (enc_pil('AVIF',quality=80,speed=8),dec_pil),
 'lossy jxl d1 e3': (enc_pil('JXL',quality=90,effort=3),dec_pil),
 'lossy jpeg q90': (enc_pil('JPEG',quality=90),dec_pil),
}
LOSSY={k for k in codecs if k.startswith('lossy')}
res={}
for mode in MODES:
    by=collections.defaultdict(list)
    for f in sorted(glob.glob(f'/tmp/ovcap/{mode}/*/*-k[35].bin')): by[f.split('/')[-2]].append(f)
    files=[f for d in sorted(by) for f in by[d][:PER_DOC]]
    agg=collections.defaultdict(lambda:[0,0.0,0.0,0.0,0]); px=0; gz_now=0; gzt=0; nidx=0
    for f in files:
        b=open(f,'rb').read(); i=b.find(b'\x89PNG'); png=b[i:]
        im0,dt=t(lambda: dec_pil(png)); 
        opaque = im0.mode!='RGBA' or im0.getextrema()[3][0]==255
        im=im0.convert('RGB') if opaque else im0
        px+=im.width*im.height
        g,gt=t(lambda: zlib.compress(b,6)); gz_now+=len(g); gzt+=gt
        a=agg['png-as-sent']; a[0]+=len(png); a[2]+=dt; a[4]+=1
        ref=np.asarray(im).astype(np.int16)
        for name,c in codecs.items():
            if c is None: continue
            if name.startswith('avif-ll') and im.width*im.height>1.5e6: continue
            try: out,et=t(lambda: c[0](im))
            except Exception as e: print('ERR',name,e); continue
            back,dtm=t(lambda: c[1](out))
            a=agg[name]; a[0]+=len(out); a[1]+=et; a[2]+=dtm; a[4]+=1
            if name in LOSSY:
                d=np.asarray(back.convert(im.mode)).astype(np.int16)-ref; a[3]+=float((d*d).mean())
        # custom: index plane + zstd
        ip,et0=t(lambda: idx(im))
        if ip is not None:
            nidx+=1
            for l in (3,19):
                out,et=t(lambda: zc[l].compress(ip)); _,dtm=t(lambda: zd.decompress(out)); a=agg[f'index+zstd{l} (<=256 col only)']; a[0]+=len(out); a[1]+=et+et0; a[2]+=dtm; a[4]+=1
    mp=px/1e6
    print(f'\n== {mode}: {len(files)} images, {mp:.1f} MP; as sent today (PNG inside gzip-6) = {gz_now/1e6:.2f} MB, outer gzip costs {gzt/mp:.1f} ms/MP; <=256-colour images: {nidx}')
    print(f'{"codec":34}{"n":>4}{"MB":>8}{"vs now":>8}{"enc ms/MP":>11}{"dec ms/MP":>11}{"PSNR":>7}')
    for name,a in agg.items():
        n=a[4]; 
        if n==0: continue
        full = n==len(files)
        psnr = f'{10*np.log10(255*255/(a[3]/n)):.1f}' if a[3] else ''
        print(f'{name:34}{n:>4}{a[0]/1e6:>8.2f}{(a[0]/gz_now*100 if full else float("nan")):>7.0f}%{(a[1]/mp if full else float("nan")):>11.1f}{(a[2]/mp if full else float("nan")):>11.1f}{psnr:>7}')
    res[mode]={k:v for k,v in agg.items()}; res[mode]['_']=[len(files),mp,gz_now,gzt]
json.dump(res,open(f'/tmp/ovcap/raster-{MODES[0]}.json','w'))
