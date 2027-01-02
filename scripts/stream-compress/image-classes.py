import glob, zlib, io, sys, time, collections, json
import numpy as np
from PIL import Image
import pillow_jxl, pillow_avif, zstandard
mode=sys.argv[1]; PER=int(sys.argv[2]); B=16; TH=int(sys.argv[3]) if len(sys.argv)>3 else 128
def T(f):
    s=time.perf_counter(); r=f(); return r,(time.perf_counter()-s)*1000
def enc(im,fmt,**kw):
    o=io.BytesIO(); im.save(o,fmt,**kw); return o.getvalue()
def dec(b):
    im=Image.open(io.BytesIO(b)); im.load(); return im
Z3=zstandard.ZstdCompressor(compression_params=zstandard.ZstdCompressionParameters.from_level(3,window_log=25)); ZD=zstandard.ZstdDecompressor()
def planar_up(a):
    g=a[...,1]; pls=[g,(a[...,0]-g),(a[...,2]-g)]
    return b''.join(np.concatenate([p[:1],p[1:]-p[:-1]]).tobytes() for p in pls)
def photo_mask(a):
    h,w,_=a.shape; H,W=h//B*B,w//B*B
    v=(a[:H,:W,0].astype(np.uint32)<<16|a[:H,:W,1].astype(np.uint32)<<8|a[:H,:W,2])
    blk=v.reshape(H//B,B,W//B,B).transpose(0,2,1,3).reshape(H//B,W//B,B*B); blk=np.sort(blk,axis=2)
    n=(np.diff(blk,axis=2)!=0).sum(axis=2)+1
    m=np.zeros(((h+B-1)//B,(w+B-1)//B),bool); m[:H//B,:W//B]=n>TH
    return m
by=collections.defaultdict(list)
for f in sorted(glob.glob(f'/tmp/ovcap/{mode}/*/*-k[35].bin')): by[f.split('/')[-2]].append(f)
files=[f for d in sorted(by) for f in by[d][:PER]]
cls=collections.defaultdict(lambda: collections.defaultdict(lambda:[0,0.0,0.0])); cnt=collections.Counter(); pxs=collections.Counter(); mse=collections.defaultdict(list)
for f in files:
    b=open(f,'rb').read(); png=b[b.find(b'\x89PNG'):]
    im0=dec(png); a4=np.asarray(im0.convert('RGBA'))
    if a4[...,3].min()<255: cnt['skipped-alpha']+=1; continue
    im=im0.convert('RGB'); a=np.asarray(im); h,w,_=a.shape
    m=photo_mask(a); frac=m.mean()
    c='text/flat (no photo blocks)' if frac==0 else 'mixed (<50% photo)' if frac<0.5 else 'photo (>=50%)'
    cnt[c]+=1; pxs[c]+=w*h; R=cls[c]
    def rec(k,n,et=0,dt=0): R[k][0]+=n; R[k][1]+=et; R[k][2]+=dt
    g,gt=T(lambda: zlib.compress(b,6)); _,pd=T(lambda: dec(png)); rec('now: PNG in gzip-6',len(g),gt,pd)
    for k,kw in [('WebP lossless m0',dict(lossless=True,method=0,quality=0)),('WebP lossless m2',dict(lossless=True,method=2,quality=50)),('WebP lossless m4',dict(lossless=True,method=4,quality=75))]:
        o,et=T(lambda: enc(im,'WEBP',**kw)); _,dt=T(lambda: dec(o)); rec(k,len(o),et,dt)
    for k,kw in [('JPEG XL lossless e1',dict(lossless=True,effort=1)),('JPEG XL lossless e7',dict(lossless=True,effort=7))]:
        o,et=T(lambda: enc(im,'JXL',**kw)); _,dt=T(lambda: dec(o)); rec(k,len(o),et,dt)
    o,et=T(lambda: Z3.compress(planar_up(a))); _,dt=T(lambda: ZD.decompress(o)); rec('planes+Zstandard 3 (new, needs WASM)',len(o),et,dt)
    for k,fmt,kw in [('lossy WebP q90 whole page','WEBP',dict(quality=90,method=4)),('lossy AVIF q80 whole page','AVIF',dict(quality=80,speed=8)),('lossy JPEG XL d1 whole page','JXL',dict(quality=90,effort=3))]:
        o,et=T(lambda: enc(im,fmt,**kw)); bk,dt=T(lambda: dec(o)); rec(k,len(o),et,dt)
        d=np.asarray(bk.convert('RGB')).astype(np.int16)-a; mse[(c,k)].append(float((d*d).mean()))
    # split: lossless layer with photo blocks blanked + lossy layer with only photo blocks
    M=np.kron(m,np.ones((B,B),bool))[:h,:w]
    for name,lkw,pf,pkw in [('split: WebP lossless m2 + lossy WebP q90 (new)',dict(lossless=True,method=2,quality=50),'WEBP',dict(quality=90,method=4)),
                            ('split: WebP lossless m4 + lossy AVIF q80 (new)',dict(lossless=True,method=4,quality=75),'AVIF',dict(quality=80,speed=8,subsampling='4:4:4'))]:
        def run():
            L=a.copy(); L[M]=255; n=len(enc(Image.fromarray(L),'WEBP',**lkw)); out=[n]
            if frac>0:
                P=a.copy(); P[~M]=255; pb=enc(Image.fromarray(P),pf,**pkw); out+= [pb]
            return out
        o,et=T(run); n=o[0]+len(zlib.compress(np.packbits(m).tobytes()))
        dt=T(lambda: dec(enc(Image.fromarray(np.where(M[...,None],255,a).astype(np.uint8)),'WEBP',**lkw)))[1]*0  # decode timed below
        rec_d=0; err=np.zeros_like(a,dtype=np.int16)
        if frac>0:
            bk,rec_d=T(lambda: dec(o[1])); err=np.where(M[...,None],np.asarray(bk.convert('RGB')).astype(np.int16)-a,0); n+=len(o[1])
        Lb=enc(Image.fromarray(np.where(M[...,None],255,a).astype(np.uint8)),'WEBP',**lkw); _,ld=T(lambda: dec(Lb))
        rec(name,n,et,ld+rec_d); mse[(c,name)].append(float((err.astype(np.float64)**2).sum()/max(1,M.sum()*3)) if frac>0 else 0.0)
print(f'== {mode}, {len(files)} images, block {B}px, photo if >{TH} colours; {dict(cnt)}')
out={}
for c in cls:
    mp=pxs[c]/1e6; now=cls[c]['now: PNG in gzip-6'][0]
    print(f'\n-- {c}: {cnt[c]} images, {mp:.1f} MP')
    print(f'{"method":50}{"KB/MP":>8}{"vs now":>8}{"enc ms/MP":>11}{"dec ms/MP":>11}{"PSNR dB":>9}')
    for k,v in cls[c].items():
        ms=[x for x in mse.get((c,k),[]) if x>0]; ps=f'{10*np.log10(65025/np.mean(ms)):.1f}' if ms else ''
        print(f'{k:50}{v[0]/1e3/mp:>8.0f}{v[0]/now*100:>7.0f}%{v[1]/mp:>11.1f}{v[2]/mp:>11.1f}{ps:>9}')
        out.setdefault(c,{})[k]=[v[0]/1e3/mp,v[0]/now,v[1]/mp,v[2]/mp,ps]
json.dump({'counts':dict(cnt),'mp':dict(pxs),'rows':out},open(f'/tmp/ovcap/classes-{mode}.json','w'))
