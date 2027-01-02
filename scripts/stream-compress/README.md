# Stream compression measurements

Measurement scripts. They change nothing the stream server sends.

`capture.ts` opens stream sessions against every document in `corpus/` and `corpus-s0/` and writes the decoded
payload of each binary message to disk. The Python scripts then compare compression methods on those payloads.

```bash
bun scripts/fetch-corpus.ts && bun scripts/stream-s0/fetch-extra.ts
P="bun --preload ./scripts/stream-s0/napi-preload.ts scripts/stream-compress/capture.ts /tmp/ovcap"
$P                     # protected@1, protected@2, relaxed@1, tiles@1, tiles@2 (both marks on)
OV_CAP_NOMARK=1 $P     # forensic mark off
OV_CAP_PLAIN=1 $P      # both marks off

pip install zstandard brotli pillow pillow-avif-plugin pillow-jxl-plugin numpy
python3 scripts/stream-compress/images.py protected@1 3        # every codec, 3 pages per document
python3 scripts/stream-compress/images-quick.py                # protected@2 and tiles, fast codecs
python3 scripts/stream-compress/image-classes.py protected@1 3 # by content class; split lossless + lossy prototype
python3 scripts/stream-compress/repeating-mark.py 27 60        # exactly repeating visible mark, with a dictionary
python3 scripts/stream-compress/commands.py                    # UNIT_COMMANDS: gzip, Zstandard, Brotli, dictionaries, column split
python3 scripts/stream-compress/assets.py                      # ASSET_DEFINE bitmaps
```

Times are single-thread, from the C libraries behind Pillow and python-zstandard on a cloud x86 machine. They
compare methods with each other; they are not browser or phone measurements. `repeating-mark.py` draws its own
mark at the real mark's pixel coverage (about 7 %), so its sizes are a simulation of a renderer change.

## The shipped change, measured on the real build

`raster-webp@1` (lossless WebP at libwebp method 0, quality 80) and the whole-pixel visible mark on sheet tiles.
Both marks on. "Before" is the PNG path with the mark as it was drawn before the change.

```bash
R="bun --preload ./scripts/stream-s0/napi-preload.ts scripts/stream-compress/encode-cost.ts"
$R pages /tmp/ovcap/nomark@1 2 /tmp/dec/pages1        # canonical rasters in, marked PNG and WebP out
node scripts/stream-compress/decode-cost.mjs /tmp/dec/pages1 [--throttle 4]
```

| Stream | Wire bytes, after vs before | Server encode job, ms per megapixel | Chromium decode, ms per megapixel |
|---|---|---|---|
| Page images, normal resolution (83) | 59 % | 83, was 151 | 10.0, PNG 8.3 |
| Page images, high resolution (42) | 60 % | 84, was 152 | not measured |
| Sheet tiles, normal resolution (131) | 33 % | 75, was 156 | 6.9, PNG 9.7 |
| Sheet tiles, high resolution (135) | 46 % | 66, was 140 | 7.4, PNG 9.6 |

- The encode job is the whole per-session step: decode the canonical PNG, add the Layer-1 mark, encode. gzip adds 2 to
  6 ms per megapixel before and under 0.5 after.
- Without the repeating mark, WebP alone brings tiles to 49 % (normal) and 53 % (high).
- With the forensic mark off, tiles reach 19 % (normal) and 35 % (high) of their PNG size: the Layer-1 mark's cells
  break some of the repeats.
- With the CPU slowed four times in DevTools, decode is 16.7 (WebP) against 15.6 (PNG) for pages and 18.7 against 23.1
  for normal tiles. Decode time is about the same in both formats.
- Why method 0 with quality 80: at quality 75 or less libwebp looks back 16 to 256 rows, and the mark repeats 94 to 188
  rows apart. On tiles, method 0 at quality 80 is within a few points of method 4 at under half its time.
