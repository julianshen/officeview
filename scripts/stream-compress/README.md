# Stream compression measurements

Measurement only. Nothing here changes what the stream server sends.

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
