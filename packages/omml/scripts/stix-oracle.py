"""
Generates the fontTools oracle the package's font reader is tested against (tests/fixtures/stix-oracle-*.json).

Offline only, never in CI. Run from a throwaway venv with the pinned fontTools:

    python3 -m venv /tmp/oracle-venv && /tmp/oracle-venv/bin/pip install fonttools==4.69.1
    /tmp/oracle-venv/bin/python -I packages/omml/scripts/stix-oracle.py packages/omml/fonts/STIXTwoMath-Regular.otf packages/omml/tests/fixtures

Outline hash (must match tests/font-cff.test.ts): RecordingPen ops become `M x y`, `L x y`, `C x1 y1 x2 y2 x y`
and `Z`, joined by single spaces; each number is floor(v * 64 + 0.5); the hash is the first 16 hex digits of the
string's SHA-256. Bounds come from BoundsPen (exact, including curve extrema) in the same 1/64 units.
"""
import hashlib
import json
import math
import sys

import fontTools
from fontTools.pens.boundsPen import BoundsPen
from fontTools.pens.recordingPen import RecordingPen
from fontTools.ttLib import TTFont

PINNED = "4.69.1"


def q(v):
    return math.floor(v * 64 + 0.5)


def canonical(ops):
    out = []
    for op, args in ops:
        if op == "moveTo":
            out.append("M %d %d" % (q(args[0][0]), q(args[0][1])))
        elif op == "lineTo":
            out.append("L %d %d" % (q(args[0][0]), q(args[0][1])))
        elif op == "curveTo":
            if len(args) != 3:
                raise SystemExit("curveTo with %d points" % len(args))
            out.append("C " + " ".join("%d %d" % (q(x), q(y)) for x, y in args))
        elif op == "closePath":
            out.append("Z")
        else:
            raise SystemExit("unexpected pen op " + op)
    return " ".join(out)


def value(record):
    return record.Value if hasattr(record, "Value") else record


def kern(mk):
    if mk is None:
        return None
    return {
        "heights": [value(h) for h in mk.CorrectionHeight],
        "kerns": [value(k) for k in mk.KernValue],
    }


def construction(font, gc):
    out = {"variants": [{"glyphId": font.getGlyphID(v.VariantGlyph), "advance": v.AdvanceMeasurement} for v in gc.MathGlyphVariantRecord]}
    if gc.GlyphAssembly is not None:
        a = gc.GlyphAssembly
        out["assembly"] = {
            "italicCorrection": value(a.ItalicsCorrection),
            "parts": [
                {
                    "glyphId": font.getGlyphID(p.glyph),
                    "startConnector": p.StartConnectorLength,
                    "endConnector": p.EndConnectorLength,
                    "fullAdvance": p.FullAdvance,
                    "extender": bool(p.PartFlags & 1),
                }
                for p in a.PartRecords
            ],
        }
    return out


def ssty(font):
    gsub = font["GSUB"].table
    lookups = set()
    for record in gsub.FeatureList.FeatureRecord:
        if record.FeatureTag == "ssty":
            lookups.update(record.Feature.LookupListIndex)
    out = {}
    for index in sorted(lookups):
        lookup = gsub.LookupList.Lookup[index]
        for sub in lookup.SubTable:
            kind = lookup.LookupType
            if kind == 7:
                kind, sub = sub.ExtensionLookupType, sub.ExtSubTable
            if kind == 3:
                pairs = {g: (alts[0], alts[1] if len(alts) > 1 else alts[0]) for g, alts in sub.alternates.items() if alts}
            elif kind == 1:
                pairs = {g: (s, s) for g, s in sub.mapping.items()}
            else:
                raise SystemExit("ssty lookup type %d" % kind)
            for g, (one, two) in pairs.items():
                out.setdefault(str(font.getGlyphID(g)), [font.getGlyphID(one), font.getGlyphID(two)])
    return out


def main(font_path, out_dir):
    if fontTools.version != PINNED:
        raise SystemExit("fontTools %s, expected %s" % (fontTools.version, PINNED))
    raw = open(font_path, "rb").read()
    sha = hashlib.sha256(raw).hexdigest()
    font = TTFont(font_path)
    order = font.getGlyphOrder()
    head = {"generator": "fontTools " + fontTools.version, "fontSha256": sha}

    hmtx = font["hmtx"]
    metrics = dict(head)
    metrics.update({
        "unitsPerEm": font["head"].unitsPerEm,
        "numGlyphs": font["maxp"].numGlyphs,
        "ascender": font["hhea"].ascent,
        "descender": font["hhea"].descent,
        "advances": [hmtx[name][0] for name in order],
        "cmap": {str(cp): font.getGlyphID(name) for cp, name in sorted(font.getBestCmap().items())},
    })

    glyphs = font.getGlyphSet()
    outlines = []
    for name in order:
        rec = RecordingPen()
        glyphs[name].draw(rec)
        digest = hashlib.sha256(canonical(rec.value).encode("ascii")).hexdigest()[:16]
        bp = BoundsPen(glyphs)
        glyphs[name].draw(bp)
        outlines.append([digest] + ([q(v) for v in bp.bounds] if bp.bounds else []))
    outline_fixture = dict(head)
    outline_fixture["glyphs"] = outlines

    m = font["MATH"].table
    constants = {}
    for conv in m.MathConstants.getConverters():
        constants[conv.name] = value(getattr(m.MathConstants, conv.name))
    info = m.MathGlyphInfo
    gid = font.getGlyphID
    italic = info.MathItalicsCorrectionInfo
    accent = info.MathTopAccentAttachment
    kerns = info.MathKernInfo
    variants = m.MathVariants
    math_fixture = dict(head)
    math_fixture.update({
        "constants": constants,
        "italicCorrections": {str(gid(g)): value(v) for g, v in zip(italic.Coverage.glyphs, italic.ItalicsCorrection)},
        "topAccentAttachments": {str(gid(g)): value(v) for g, v in zip(accent.TopAccentCoverage.glyphs, accent.TopAccentAttachment)},
        "extendedShapes": sorted(gid(g) for g in info.ExtendedShapeCoverage.glyphs),
        "kerns": {
            str(gid(g)): {
                "topRight": kern(r.TopRightMathKern),
                "topLeft": kern(r.TopLeftMathKern),
                "bottomRight": kern(r.BottomRightMathKern),
                "bottomLeft": kern(r.BottomLeftMathKern),
            }
            for g, r in zip(kerns.MathKernCoverage.glyphs, kerns.MathKernInfoRecords)
        },
        "minConnectorOverlap": variants.MinConnectorOverlap,
        "vertical": {str(gid(g)): construction(font, c) for g, c in zip(variants.VertGlyphCoverage.glyphs, variants.VertGlyphConstruction)},
        "horizontal": {str(gid(g)): construction(font, c) for g, c in zip(variants.HorizGlyphCoverage.glyphs, variants.HorizGlyphConstruction)},
        "ssty": ssty(font),
    })

    for name, data in (("metrics", metrics), ("outlines", outline_fixture), ("math", math_fixture)):
        with open("%s/stix-oracle-%s.json" % (out_dir, name), "w") as f:
            json.dump(data, f, separators=(",", ":"), sort_keys=False)
            f.write("\n")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
