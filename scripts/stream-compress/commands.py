import glob, zlib, io, struct, time, collections, random, sys
import numpy as np, zstandard, brotli
from PIL import Image
def T(f):
    s=time.perf_counter(); r=f(); return r,(time.perf_counter()-s)*1000
STATE=['lineWidth','lineCap','lineJoin','miterLimit','lineDash','lineDashOffset','globalAlpha','globalCompositeOperation','imageSmoothingEnabled','imageSmoothingQuality','letterSpacing','wordSpacing','direction','lang','fontKerning','fontVariantCaps','shadowBlur','shadowOffsetX','shadowOffsetY','font','textAlign','textBaseline','fontStretch','textRendering']
ENUM={'lineCap','lineJoin','imageSmoothingQuality','direction','fontKerning','textAlign','textBaseline','textRendering'}
STR={'globalCompositeOperation','letterSpacing','wordSpacing','lang','fontVariantCaps','font','fontStretch'}
PA=[0,2,2,4,6,5,5,7,4,4,0]
def split(p):
    """column split of one UNIT_COMMANDS payload: (small ints, f64s, string bytes, tile bytes)"""
    ctl=bytearray(p[:13]); f=[]; st=bytearray(); tiles=bytearray(); at=13; n=len(p)
    def u8():
        nonlocal at; v=p[at]; at+=1; ctl.append(v); return v
    def u32(keep=True):
        nonlocal at; v=struct.unpack_from('<I',p,at)[0]; at+=4
        if keep: ctl.extend(struct.pack('<I',v))
        return v
    def f64(k=1):
        nonlocal at; f.append(p[at:at+8*k]); at+=8*k
    def s():
        nonlocal at; l=u32(); st.extend(p[at:at+l]); at+=l
    while at<n:
        c=u8()
        if c in (1,2): pass
        elif c==3: m=u8(); f64(6 if m<2 else 2 if m<4 else 1)
        elif c==4: u8(); s()
        elif c==5: u8(); u32()
        elif c==6:
            mask=u32()
            for i,k in enumerate(STATE):
                if mask>>i&1:
                    if k in ENUM or k=='imageSmoothingEnabled': u8()
                    elif k=='lineDash':
                        cnt=struct.unpack_from('<H',p,at)[0]; ctl.extend(p[at:at+2]); at+=2; f64(cnt)
                    elif k in STR: s()
                    else: f64()
        elif c==7:
            sub=u8(); f64(PA[sub])
            if sub in (5,7): u8()
            if sub==9: f64(u8())
        elif c==8: u8(); u8()
        elif c==9: u8(); f64(4)
        elif c==10:
            u8(); s(); f64(2)
            if u8(): f64()
            f64(u32())
        elif c==11: u32(); a=u8(); f64(a-1)
        elif c==12:
            u32(); u32(); f64(2); l=u32(); tiles.extend(p[at:at+l]); at+=l
        else: raise Exception(f'op {c}')
    fb=b''.join(f); a=np.frombuffer(fb,np.uint8).reshape(-1,8)
    return bytes(ctl), a, bytes(st), bytes(tiles)
def columnar(p, fixed=False):
    ctl,a,st,tiles=split(p)
    v=a.copy().view('<f8').ravel()
    if fixed:
        # exact fixed-point: values that are k/64 within int32 go to a zigzag varint-ish i32 column, the rest stay f64
        q=v*64.0; ok=np.isfinite(q)&(np.abs(q)<2**31)&(q==np.round(q))&~((v==0)&np.signbit(v))
        qi=np.where(ok,q,0).astype(np.int64); z=((qi<<1)^(qi>>63)).astype(np.uint32)
        z=z[ok]; rest=a[~ok]
        cols=np.packbits(ok).tobytes()+b''.join((z>>(8*i)&255).astype(np.uint8).tobytes() for i in range(4))+rest.T.tobytes()
    else:
        cols=a.T.tobytes()   # byte-plane shuffle
    return struct.pack('<III',len(ctl),len(a),len(st))+ctl+st+cols+tiles
docs=sorted(glob.glob('/tmp/ovcap/relaxed@1/*'))
units={d.split('/')[-1]:[open(f,'rb').read() for f in sorted(glob.glob(d+'/*-k4.bin'))] for d in docs}
units={k:v for k,v in units.items() if v}
allu=[(k,u) for k,v in units.items() for u in v]
raw=sum(len(u) for _,u in allu)
opbytes=collections.Counter()
for _,u in allu:
    ctl,a,st,tiles=split(u); opbytes['small fields']+=len(ctl); opbytes['numbers (f64)']+=a.size; opbytes['text and fonts']+=len(st); opbytes['inline bitmaps']+=len(tiles)
print(f'{len(allu)} command units from {len(units)} documents, {raw/1e6:.2f} MB decoded; what is in them: '+', '.join(f'{k} {v/raw*100:.0f}%' for k,v in opbytes.items()))
# dictionary: train on even documents, test on odd (and swap) so no unit is compressed with a dictionary that saw it
names=sorted(units); halves=[names[0::2],names[1::2]]
def train(names_):
    samples=[u for k in names_ for u in units[k]]; samplesC=[columnar(u,True) for u in samples]
    return zstandard.train_dictionary(64*1024,samples), zstandard.train_dictionary(64*1024,samplesC)
dicts={}
for i in (0,1):
    d,dc=train(halves[1-i])
    for k in halves[i]: dicts[k]=(d,dc)
rows=collections.OrderedDict()
def rec(k,n,et,dt):
    r=rows.setdefault(k,[0,0.0,0.0]); r[0]+=n; r[1]+=et; r[2]+=dt
zdz=zstandard.ZstdDecompressor()
for doc,us in units.items():
    d,dc=dicts[doc]; prev=b''; prevC=b''
    for u in us:
        o,et=T(lambda: zlib.compress(u,6)); _,dt=T(lambda: zlib.decompress(o)); rec('now: gzip 6',len(o)+12,et,dt)
        for l in (3,9,19):
            c=zstandard.ZstdCompressor(level=l); o,et=T(lambda: c.compress(u)); _,dt=T(lambda: zdz.decompress(o)); rec(f'Zstandard {l}',len(o),et,dt)
        for q in (5,11):
            o,et=T(lambda: brotli.compress(u,quality=q)); _,dt=T(lambda: brotli.decompress(o)); rec(f'Brotli {q}',len(o),et,dt)
        c=zstandard.ZstdCompressor(level=3,dict_data=d); o,et=T(lambda: c.compress(u)); dd=zstandard.ZstdDecompressor(dict_data=d); _,dt=T(lambda: dd.decompress(o)); rec('Zstandard 3 + trained dictionary (64 KB)',len(o),et,dt)
        # session context: earlier pages of the same document act as the dictionary
        if prev:
            pd=zstandard.ZstdCompressionDict(prev[-(1<<20):],dict_type=zstandard.DICT_TYPE_RAWCONTENT); c=zstandard.ZstdCompressor(level=3,dict_data=pd)
            o,et=T(lambda: c.compress(u)); rec('Zstandard 3 + earlier pages as context',len(o),et,0)
        else:
            c=zstandard.ZstdCompressor(level=3,dict_data=d); o,et=T(lambda: c.compress(u)); rec('Zstandard 3 + earlier pages as context',len(o),et,0)
        prev+=u
        for fixed,name in ((False,'new: columns'),(True,'new: columns + exact fixed-point')):
            cu,tt=T(lambda: columnar(u,fixed))
            c=zstandard.ZstdCompressor(level=3); o,et=T(lambda: c.compress(cu)); _,dt=T(lambda: zdz.decompress(o)); rec(f'{name} + Zstandard 3',len(o),et,dt)
            c=zstandard.ZstdCompressor(level=9); o,et=T(lambda: c.compress(cu)); rec(f'{name} + Zstandard 9',len(o),et,dt)
            o,et=T(lambda: zlib.compress(cu,6)); _,dt=T(lambda: zlib.decompress(o)); rec(f'{name} + gzip 6 (no new decoder in browser)',len(o)+12,et,dt)
            if fixed:
                c=zstandard.ZstdCompressor(level=3,dict_data=dc); o,et=T(lambda: c.compress(cu)); rec(f'{name} + Zstandard 3 + trained dictionary',len(o),et,dt)
                pc=zstandard.ZstdCompressor(level=3,dict_data=zstandard.ZstdCompressionDict(prevC[-(1<<20):],dict_type=zstandard.DICT_TYPE_RAWCONTENT)) if prevC else zstandard.ZstdCompressor(level=3,dict_data=dc)
                o,et=T(lambda: pc.compress(cu)); rec(f'{name} + Zstandard 3 + earlier pages as context',len(o),et,dt)
                prevC+=cu
now=rows['now: gzip 6'][0]; mb=raw/1e6
print(f'{"method":62}{"KB":>8}{"vs now":>8}{"enc MB/s":>10}{"dec MB/s":>10}   (column-split time itself is Python and not counted)')
for k,(n,et,dt) in rows.items(): print(f'{k:62}{n/1e3:>8.0f}{n/now*100:>7.0f}%{mb/(et/1000):>10.0f}{(mb/(dt/1000) if dt else float("nan")):>10.0f}')
