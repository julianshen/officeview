"""The Python side of a run: one process, one workbook, then it is destroyed.

It reads steps from standard input and writes one answer per step to standard
output, as frames of a 4-byte big-endian length and UTF-8 JSON. It never speaks
first after its greeting and it has nothing to ask for.

This program is not a security boundary. The workbook's code runs in this same
process and can do whatever the process can. What keeps that harmless is the
sandbox the process runs in, and the server's decoder, which trusts nothing
written here. The size checks below only give a script a clear error early.
"""
import ast
import base64
import datetime
import io
import json
import math
import os
import re
import struct
import sys
import time
import tokenize
import traceback

PROTOCOL = 1
# The server's decoder enforces these. They are repeated here only so that a result over a limit becomes an error in
# its own cell: sent as it is, the decoder would refuse the frame and the whole run would end.
TEXT_MAX = 64 * 1024  # UTF-16 units, as the server counts them
GRID_MAX_CELLS = 1_000_000
GRID_MAX_ROWS = 1_048_576
GRID_MAX_COLS = 16_384
RESULT_MAX = 1024 * 1024  # the bytes of a result that carries no picture
IMAGE_MAX = 4 * 1024 * 1024
PREVIEW_ROWS = 10
LIBRARIES = ('numpy', 'pandas', 'matplotlib', 'seaborn', 'statsmodels', 'scipy', 'scikit-learn')
PLACEHOLDER_NAME = re.compile(r'P(\d{1,4})\Z')


class Unreturnable(Exception):
    """A value that cannot be a cell's result. `error` is the Excel error the cell shows."""

    def __init__(self, error, message):
        super().__init__(message)
        self.error = error


def read_exact(stream, n):
    data = b''
    while len(data) < n:
        chunk = stream.read(n - len(data))
        if not chunk:
            return None
        data += chunk
    return data


def read_step(stream):
    head = read_exact(stream, 4)
    if head is None:
        return None
    body = read_exact(stream, struct.unpack('>I', head)[0])
    return None if body is None else json.loads(body.decode('utf-8'))


def encode(message):
    return json.dumps(message, allow_nan=False, ensure_ascii=False).encode('utf-8')


def write_frame(stream, message):
    body = message if isinstance(message, bytes) else encode(message)
    stream.write(struct.pack('>I', len(body)) + body)
    stream.flush()


def units(text):
    """The text's length in UTF-16 units, which is how the server counts it."""
    return len(text.encode('utf-16-le', 'surrogatepass')) // 2


def clip(text):
    """The text cut to the limit, never through the middle of a character."""
    if len(text) <= TEXT_MAX // 2 or units(text) <= TEXT_MAX:
        return text
    cut = text.encode('utf-16-le', 'surrogatepass')[:TEXT_MAX * 2]
    if 0xD8 <= cut[-1] <= 0xDB:  # the first half of a pair whose second half was cut off
        cut = cut[:-2]
    return cut.decode('utf-16-le', 'surrogatepass')


def serial(value, date1904):
    """A date or a time as an Excel serial number."""
    if isinstance(value, datetime.datetime):
        if value.tzinfo is not None:
            value = value.replace(tzinfo=None)
        if date1904:
            return (value - datetime.datetime(1904, 1, 1)) / datetime.timedelta(days=1)
        # The 1900 system has a 29 February 1900 that never was, at serial 60. Real days before it are one lower.
        days = (value - datetime.datetime(1899, 12, 30)) / datetime.timedelta(days=1)
        return days if value >= datetime.datetime(1900, 3, 1) else days - 1
    return serial(datetime.datetime(value.year, value.month, value.day), date1904)


def scalar(value, date1904):
    """One cell's worth of a Python value."""
    if value is None or isinstance(value, bool):
        return value
    pandas = sys.modules.get('pandas')
    if pandas is not None and value is pandas.NA:
        return None
    if hasattr(value, 'item') and getattr(value, 'shape', None) == ():
        value = value.item()  # a NumPy scalar
        if value is None or isinstance(value, bool):
            return value
    if isinstance(value, int):
        return value if abs(value) < 2 ** 53 else float(value)
    if isinstance(value, float):
        if math.isnan(value):
            return None
        return value if math.isfinite(value) else {'error': '#NUM!'}
    if isinstance(value, str):
        if len(value) > TEXT_MAX // 2 and units(value) > TEXT_MAX:
            raise Unreturnable('#CALC!', 'a text of {} characters is too long for a cell'.format(len(value)))
        return value
    if isinstance(value, (datetime.datetime, datetime.date)):
        if value != value:  # NaT
            return None
        return serial(value, date1904)
    return clip(str(value))


def grid(rows, date1904):
    rows = [list(row) for row in rows]
    width = max((len(row) for row in rows), default=0)
    if not rows or width == 0:
        raise Unreturnable('#CALC!', 'an empty result')
    if len(rows) > GRID_MAX_ROWS or width > GRID_MAX_COLS or len(rows) * width > GRID_MAX_CELLS:
        raise Unreturnable('#SPILL!', 'a result of {} by {} cells is too large'.format(len(rows), width))
    values = [[scalar(v, date1904) for v in row] + [None] * (width - len(row)) for row in rows]
    return {'rows': len(rows), 'cols': width, 'values': values}


def figure_png(figure):
    out = io.BytesIO()
    figure.savefig(out, format='png')
    data = out.getvalue()
    if len(data) > IMAGE_MAX:
        raise Unreturnable('#CALC!', 'a picture of {} bytes is too large'.format(len(data)))
    return base64.b64encode(data).decode('ascii')


def pending_figure():
    """The current Matplotlib figure, when the script drew one. Never imports Matplotlib itself."""
    pyplot = sys.modules.get('matplotlib.pyplot')
    if pyplot is None or not pyplot.get_fignums():
        return None
    return pyplot.gcf()


def close_figures():
    pyplot = sys.modules.get('matplotlib.pyplot')
    if pyplot is not None:
        pyplot.close('all')


def as_figure(value):
    figure_type = getattr(sys.modules.get('matplotlib.figure'), 'Figure', None)
    if figure_type is None:
        return None
    if isinstance(value, figure_type):
        return value
    owner = getattr(value, 'figure', None)  # an Axes, or a seaborn grid
    return owner if isinstance(owner, figure_type) else None


def table_of(value):
    """Rows for a value that fills several cells, or None for a value that fills one."""
    pandas = sys.modules.get('pandas')
    numpy = sys.modules.get('numpy')
    if pandas is not None and isinstance(value, pandas.DataFrame):
        return [list(value.columns)] + value.astype(object).values.tolist()
    if pandas is not None and isinstance(value, pandas.Series):
        return [[v] for v in value.astype(object).tolist()]
    if numpy is not None and isinstance(value, numpy.ndarray):
        if value.ndim == 0:
            return None
        if value.ndim == 1:
            return [[v] for v in value.tolist()]
        if value.ndim == 2:
            return value.tolist()
        raise Unreturnable('#CALC!', 'an array of {} dimensions cannot fill cells'.format(value.ndim))
    if isinstance(value, (list, tuple)):
        if value and all(isinstance(v, (list, tuple)) for v in value):
            return [list(v) for v in value]
        return [[v] for v in value]
    return None


def as_value(value, date1904):
    figure = as_figure(value)
    if figure is None and value is None:
        figure = pending_figure()
    if figure is not None:
        return {'type': 'image', 'png': figure_png(figure)}
    rows = table_of(value)
    if rows is not None:
        return {'type': 'grid', **grid(rows, date1904)}
    return {'type': 'scalar', 'value': scalar(value, date1904)}


def as_object(value, date1904):
    figure = as_figure(value)
    if figure is None and value is None:
        figure = pending_figure()
    if figure is not None:
        return {'type': 'object', 'typeName': 'Image', 'text': 'Image', 'png': figure_png(figure)}
    out = {'type': 'object', 'typeName': type(value).__name__, 'text': clip(str(value))}
    pandas = sys.modules.get('pandas')
    if pandas is not None and isinstance(value, pandas.DataFrame) and len(value.columns):
        head = value.head(PREVIEW_ROWS)
        rows = [[''] + list(head.columns)] + [[index] + row for index, row in zip(head.index.tolist(), head.astype(object).values.tolist())]
        out['preview'] = grid(rows, date1904)
    return out


def with_references(code):
    """The script with each `%Px%` made a reference handle. Text inside a string literal is left as it is.

    `%P2%` is not Python, but it is three Python tokens: `%`, the name `P2`, `%`. Only that run of tokens, with nothing
    between them, is a reference; the same characters inside a string are one string token and are not touched.
    """
    try:
        tokens = list(tokenize.generate_tokens(io.StringIO(code).readline))
    except (tokenize.TokenError, SyntaxError):
        return code  # not Python: parsing it reports the error
    lines = code.splitlines(keepends=True)
    starts = [0]
    for line in lines:
        starts.append(starts[-1] + len(line))
    at = lambda position: starts[position[0] - 1] + position[1]
    spans = []
    for first, name, last in zip(tokens, tokens[1:], tokens[2:]):
        if first.type != tokenize.OP or first.string != '%' or last.type != tokenize.OP or last.string != '%':
            continue
        number = PLACEHOLDER_NAME.match(name.string) if name.type == tokenize.NAME else None
        if number and first.end == name.start and name.end == last.start:
            spans.append((at(first.start), at(last.end), number.group(1)))
    for start, end, number in reversed(spans):
        code = code[:start] + '__ov_ref__({})'.format(number) + code[end:]
    return code


def run_cell(code, namespace):
    """Runs a script as a notebook cell: the value of its last expression is the result."""
    source = with_references(code)
    tree = ast.parse(source, '<cell>', 'exec')
    last = tree.body[-1] if tree.body and isinstance(tree.body[-1], ast.Expr) else None
    if last is not None:
        tree.body.pop()
    exec(compile(tree, '<cell>', 'exec'), namespace)
    if last is None:
        return None
    return eval(compile(ast.Expression(last.value), '<cell>', 'eval'), namespace)


def failure(error):
    if isinstance(error, Unreturnable):
        return {'type': 'error', 'error': error.error, 'message': clip(str(error))}
    import excel
    code = '#BLOCKED!' if isinstance(error, excel.XlUnavailable) else '#PYTHON!'
    text = ''.join(traceback.format_exception_only(type(error), error)).strip()
    return {'type': 'error', 'error': code, 'message': clip(text)}


def versions():
    from importlib import metadata
    found = {}
    for name in LIBRARIES:
        try:
            found[name] = metadata.version(name)
        except metadata.PackageNotFoundError:
            pass
    return found


def main():
    # The frames own the real standard output. Whatever a script or a library prints goes nowhere, so it cannot
    # break the framing.
    frames = os.fdopen(os.dup(1), 'wb')
    steps = os.fdopen(os.dup(0), 'rb')
    sink = os.open(os.devnull, os.O_RDWR)
    for fd in (0, 1, 2):
        os.dup2(sink, fd)
    os.environ['MPLBACKEND'] = 'Agg'
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import excel

    namespace = {'__name__': '__main__', 'xl': excel.xl, '__ov_ref__': excel._Ref}
    date1904 = False
    write_frame(frames, {'step': 'hello', 'protocol': PROTOCOL, 'python': sys.version.split()[0], 'libraries': versions()})
    started = False
    while True:
        step = read_step(steps)
        if step is None or step.get('step') == 'end':
            return
        if step.get('step') == 'init' and not started:
            started = True
            date1904 = bool(step.get('date1904'))
            if step.get('protocol') != PROTOCOL:
                return
            # A failing start-up is reported by the first cell that needs what it defines.
            try:
                run_cell(step.get('code') or '', namespace)
            except BaseException:
                pass
            close_figures()
            continue
        if step.get('step') != 'cell' or not started:
            return
        began = time.monotonic()
        excel._bind(step.get('args') or {})
        try:
            value = run_cell(step['code'], namespace)
            body = as_object(value, date1904) if step.get('returns') == 'object' else as_value(value, date1904)
        except (Exception, SystemExit) as error:
            body = failure(error)
        finally:
            close_figures()
            excel._bind({})
        head = {'step': 'result', 'id': step['id'], 'ms': int((time.monotonic() - began) * 1000)}
        # The whole frame is built and measured before its first byte goes out.
        try:
            frame = encode({**head, **body})
            if 'png' not in body and len(frame) > RESULT_MAX:
                frame = encode({**head, 'type': 'error', 'error': '#CALC!', 'message': 'a result of {} bytes is too large'.format(len(frame))})
        except (ValueError, UnicodeError) as error:
            frame = encode({**head, 'type': 'error', 'error': '#CALC!', 'message': 'the result cannot be sent: {}'.format(type(error).__name__)})
        write_frame(frames, frame)


if __name__ == '__main__':
    main()
