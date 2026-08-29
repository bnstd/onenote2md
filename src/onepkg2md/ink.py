"""Decode OneNote's handwriting and render it to SVG.

A library, not a command. `extract.py` reads the strokes during its walk and places each one
where it was drawn, so there is no second pass to run — an earlier version of this tool had
one, and it could only ever attach a page-wide drawing to a page rather than put a scribble in
the margin where the margin is.

## The stroke encoding

`onestore.py`'s patch 13 is what makes the strokes *reachable* (jcid `0x00020047`, path in prid
`0x340b`). This is how they decode.

**Multi-byte signed integers.** Accumulate the low 7 bits of each byte until one arrives with
the top bit clear. The LSB of the result is the sign, the rest is the magnitude.

**The first value is a count** of the values that follow.

**Three dimensions: x, y, pressure.** The published description is "all of the X values, then
all of the Y values, then any other dimensions the stroke happens to record", which makes a
two-way split look reasonable. It is not, and the failure is not obvious: a wrong split
produces plausible handwriting with the pen apparently dragged across the page between every
letter, rather than noise. `_dimensions()` therefore verifies the split per stroke instead of
trusting the constant, scoring each candidate on whether the resulting path has steps far
larger than its median. The format allows other dimensions, and a wrong split is invisible in
the numbers alone.

**Coordinates are differentials**, accumulated from an absolute first value.

**Verify a decode by looking at it.** The failure mode above is plausible handwriting, not
garbage, so a numeric check cannot catch it. Render a page and open it.
"""
import statistics


STROKE_JCID = 0x00020047
INK_PATH_PRID = 0x340b


def varints(data: bytes) -> list:
    out, acc, shift = [], 0, 0
    for b in data:
        acc |= (b & 0x7F) << shift
        if b & 0x80:
            shift += 7
            continue
        out.append(-(acc >> 1) if acc & 1 else (acc >> 1))
        acc, shift = 0, 0
    return out


def _accumulate(deltas):
    out, cur = [], 0
    for d in deltas:
        cur += d
        out.append(cur)
    return out


def _roughness(xs, ys) -> float:
    """Fraction of steps far larger than typical. A correct split scores ~0."""
    steps = [abs(xs[i] - xs[i - 1]) + abs(ys[i] - ys[i - 1]) for i in range(1, len(xs))]
    if not steps:
        return 1.0
    median = statistics.median(steps) or 1
    return sum(1 for s in steps if s > median * 20) / len(steps)


def _dimensions(rest) -> int:
    """How many dimensions this stroke records. Three, unless the numbers disagree."""
    best, chosen = None, 3
    for d in (3, 2, 4, 5):
        if len(rest) % d:
            continue
        n = len(rest) // d
        score = _roughness(_accumulate(rest[:n]), _accumulate(rest[n:2 * n]))
        if best is None or score < best:
            best, chosen = score, d
        if score == 0.0 and d == 3:
            break                       # the overwhelming common case; stop early
    return chosen


def stroke_points(blob: bytes):
    v = varints(blob)
    if len(v) < 7:
        return []
    rest = v[1:]
    n = len(rest) // _dimensions(rest)
    return list(zip(_accumulate(rest[:n]), _accumulate(rest[n:2 * n])))


def svg(strokes, width=1200) -> str:
    xs = [p[0] for s in strokes for p in s]
    ys = [p[1] for s in strokes for p in s]
    x0, y0 = min(xs), min(ys)
    w, h = max(1, max(xs) - x0), max(1, max(ys) - y0)
    pad = max(w, h) * 0.02
    stroke_w = max(w, h) / 400
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" '
        f'height="{int(width * (h + 2 * pad) / (w + 2 * pad))}" '
        f'viewBox="{x0 - pad} {y0 - pad} {w + 2 * pad} {h + 2 * pad}">',
        f'<rect x="{x0 - pad}" y="{y0 - pad}" width="{w + 2 * pad}" '
        f'height="{h + 2 * pad}" fill="#ffffff"/>']
    for s in strokes:
        d = 'M ' + ' L '.join(f'{x} {y}' for x, y in s)
        parts.append(f'<path d="{d}" fill="none" stroke="#141414" '
                     f'stroke-width="{stroke_w:.2f}" stroke-linecap="round" '
                     f'stroke-linejoin="round"/>')
    parts.append('</svg>')
    return '\n'.join(parts)
