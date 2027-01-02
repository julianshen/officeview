"""Drives the Python side as the server would: a child process, frames on its pipes."""
import base64
import json
import os
import struct
import subprocess
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
RUNNER = os.path.join(HERE, '..', 'ovpy', 'runner.py')

# What Excel for Mac 16.118 wrote into tests/fixtures/xlsx-python/excel-mac-16.118.xlsx.
EXCEL_INIT = """import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
import statsmodels as sm
import excel
import warnings

warnings.simplefilter('ignore')

excel.set_xl_scalar_conversion(excel.convert_to_scalar)
excel.set_xl_array_conversion(excel.convert_to_dataframe)
"""
A1_B4 = {'rows': 4, 'cols': 2, 'values': [['x', 'y'], [1, 10], [2, 20], [3, 40]]}


class Run:
    def __init__(self, init='import excel', date1904=False):
        # An empty environment, as in the sandbox.
        self.child = subprocess.Popen([sys.executable, '-I', RUNNER], stdin=subprocess.PIPE, stdout=subprocess.PIPE, env={})
        self.hello = self.read()
        self.next = 0
        self.send({'step': 'init', 'protocol': 1, 'code': init, 'date1904': date1904})

    def send(self, message):
        body = json.dumps(message).encode('utf-8')
        self.child.stdin.write(struct.pack('>I', len(body)) + body)
        self.child.stdin.flush()

    def read(self):
        head = self.child.stdout.read(4)
        if len(head) < 4:
            return None
        return json.loads(self.child.stdout.read(struct.unpack('>I', head)[0]).decode('utf-8'))

    def cell(self, code, args=None, returns='value'):
        self.send({'step': 'cell', 'id': self.next, 'returns': returns, 'code': code, 'args': args or {}})
        answer = self.read()
        assert answer['step'] == 'result' and answer['id'] == self.next, answer
        self.next += 1
        return answer

    def close(self):
        self.send({'step': 'end'})
        self.child.stdin.close()
        rest = self.child.stdout.read()
        self.child.stdout.close()
        return self.child.wait(timeout=30), rest


def stop(child):
    if child.poll() is None:
        child.kill()
    child.wait(timeout=30)
    for stream in (child.stdin, child.stdout):
        if not stream.closed:
            stream.close()


class RunnerTest(unittest.TestCase):
    def run_of(self, *args, **kwargs):
        run = Run(*args, **kwargs)
        self.addCleanup(stop, run.child)
        return run

    def test_greets_with_its_versions(self):
        run = self.run_of()
        self.assertEqual(run.hello['step'], 'hello')
        self.assertEqual(run.hello['protocol'], 1)
        self.assertEqual(run.hello['python'], sys.version.split()[0])
        self.assertIn('pandas', run.hello['libraries'])
        self.assertEqual(run.close(), (0, b''))

    def test_the_workbook_excel_saved(self):
        """The four cells of the fixture, in order, in one session. Excel saved 70 for the first."""
        run = self.run_of(EXCEL_INIT)
        first = run.cell('xl(%P2%, headers=True)["y"].sum()', {'2': A1_B4})
        self.assertEqual((first['type'], first['value']), ('scalar', 70))
        frame = run.cell('df = xl(%P2%, headers=True)\ndf', {'2': A1_B4}, returns='object')
        self.assertEqual((frame['type'], frame['typeName']), ('object', 'DataFrame'))
        self.assertEqual(frame['preview'], {'rows': 4, 'cols': 3, 'values': [['', 'x', 'y'], [0, 1, 10], [1, 2, 20], [2, 3, 40]]})
        # The third cell uses `df` from the second: one session for the workbook.
        plot = run.cell('import matplotlib.pyplot as plt\nplt.plot(df["x"], df["y"])\nplt.show()', returns='object')
        self.assertEqual((plot['type'], plot['typeName']), ('object', 'Image'))
        self.assertEqual(base64.b64decode(plot['png'])[:8], b'\x89PNG\r\n\x1a\n')
        picture = run.cell('plt.plot(df["x"], df["y"] * 2)\nplt.show()')
        self.assertEqual(picture['type'], 'image')
        self.assertEqual(base64.b64decode(picture['png'])[:8], b'\x89PNG\r\n\x1a\n')
        # A figure belongs to the cell that drew it.
        self.assertEqual(run.cell('None')['value'], None)

    def test_values_out(self):
        run = self.run_of('import numpy as np\nimport pandas as pd\nimport datetime')
        self.assertEqual(run.cell('1 + 1')['value'], 2)
        self.assertEqual(run.cell('"a" * 3')['value'], 'aaa')
        self.assertEqual(run.cell('1 < 2')['value'], True)
        self.assertEqual(run.cell('x = 5')['value'], None)
        self.assertEqual(run.cell('np.float64(2.5)')['value'], 2.5)
        self.assertEqual(run.cell('np.int64(7)')['value'], 7)
        self.assertEqual(run.cell('float("nan")')['value'], None)
        self.assertEqual(run.cell('float("inf")')['value'], {'error': '#NUM!'})
        self.assertEqual(run.cell('pd.NA')['value'], None)
        self.assertEqual(run.cell('datetime.date(2027, 1, 2)')['value'], 46389)
        self.assertEqual(run.cell('datetime.datetime(2027, 1, 2, 12)')['value'], 46389.5)
        self.assertEqual(run.cell('pd.Timestamp("1900-03-01")')['value'], 61)
        grid = run.cell('pd.DataFrame({"a": [1, 2], "b": ["x", None]})')
        self.assertEqual((grid['rows'], grid['cols'], grid['values']), (3, 2, [['a', 'b'], [1, 'x'], [2, None]]))
        self.assertEqual(run.cell('pd.Series([1.5, 2.5])')['values'], [[1.5], [2.5]])
        self.assertEqual(run.cell('np.arange(6).reshape(2, 3)')['values'], [[0, 1, 2], [3, 4, 5]])
        self.assertEqual(run.cell('[1, "b"]')['values'], [[1], ['b']])
        self.assertEqual(run.cell('[[1, 2], [3]]')['values'], [[1, 2], [3, None]])
        self.assertEqual(run.cell('{"k": 1}')['value'], "{'k': 1}")

    def test_a_reference_is_read_only_outside_string_literals(self):
        run = self.run_of()
        one = {'2': {'rows': 1, 'cols': 1, 'values': [[5]]}}
        self.assertEqual(run.cell('"%P2%"', one)['value'], '%P2%')
        self.assertEqual(run.cell("'''rate: %P2% of\n%P3%'''", one)['value'], 'rate: %P2% of\n%P3%')
        self.assertEqual(run.cell('import re\nre.sub(r"%P(\\d)%", r"<\\1>", "a %P7% b")', one)['value'], 'a <7> b')
        self.assertEqual(run.cell('"%P2%: " + str(xl(%P2%))  # %P2%', one)['value'], '%P2%: 5')
        self.assertEqual(run.cell('f"{xl(%P2%) + 1}"', one)['value'], '6')
        self.assertEqual(run.cell('x = 1\nxl(\n  %P2%\n) * 2', one)['value'], 10)
        # A remainder written with spaces is arithmetic, not a reference.
        self.assertEqual(run.cell('P2 = 3\n7 % P2 % 2', one)['value'], 1)

    def test_the_day_1900_never_had(self):
        run = self.run_of('import datetime')
        self.assertEqual(run.cell('datetime.date(1900, 1, 1)')['value'], 1)
        self.assertEqual(run.cell('datetime.date(1900, 2, 28)')['value'], 59)
        self.assertEqual(run.cell('datetime.date(1900, 3, 1)')['value'], 61)
        self.assertEqual(run.cell('datetime.datetime(1900, 2, 28, 12)')['value'], 59.5)
        self.assertEqual(run.cell('datetime.date(2000, 1, 1)')['value'], 36526)

    def test_the_1904_date_system(self):
        run = self.run_of('import datetime', date1904=True)
        self.assertEqual(run.cell('datetime.date(1904, 1, 2)')['value'], 1)

    def test_values_in(self):
        run = self.run_of(EXCEL_INIT)
        self.assertEqual(run.cell('xl(%P2%)', {'2': {'rows': 1, 'cols': 1, 'values': [[42]]}})['value'], 42)
        self.assertEqual(run.cell('xl(%P2%) is None', {'2': {'rows': 1, 'cols': 1, 'values': [[{'error': '#DIV/0!'}]]}})['value'], True)
        plain = run.cell('xl(%P3%)', {'3': A1_B4})
        self.assertEqual(plain['values'][0], [0, 1])
        self.assertEqual(plain['values'][1], ['x', 'y'])
        self.assertEqual(run.cell('type(xl(%P2%)).__name__', {'2': A1_B4})['value'], 'DataFrame')

    def test_a_script_reads_only_what_its_formula_names(self):
        run = self.run_of(EXCEL_INIT)
        for code, args in [
            ('xl(%P2%)', {}),
            ('xl(%P2%)', {'2': {'unavailable': 'missing-sheet'}}),
            ('xl("Sheet2!A1")', {'2': A1_B4}),
            ('xl(%P9%)', {'2': A1_B4}),
        ]:
            answer = run.cell(code, args)
            self.assertEqual((answer['type'], answer['error']), ('error', '#BLOCKED!'), code)
        # The arguments of one step are gone by the next.
        run.cell('kept = %P2%', {'2': A1_B4})
        self.assertEqual(run.cell('xl(kept)')['error'], '#BLOCKED!')

    def test_errors_are_results_and_the_session_goes_on(self):
        run = self.run_of()
        for code, message in [('1 / 0', 'ZeroDivisionError'), ('nope', 'NameError'), ('def', 'SyntaxError'), ('raise SystemExit(3)', 'SystemExit'), ('import sys\nsys.exit(1)', 'SystemExit')]:
            answer = run.cell(code)
            self.assertEqual((answer['type'], answer['error']), ('error', '#PYTHON!'), code)
            self.assertIn(message, answer['message'])
        self.assertEqual(run.cell('"x" * 70000')['error'], '#CALC!')
        self.assertEqual(run.cell('[[0] * 1001] * 1000')['error'], '#SPILL!')
        self.assertEqual(run.cell('[]')['error'], '#CALC!')
        self.assertEqual(run.cell('"\\ud800"')['error'], '#CALC!')
        # Over a limit of the server's decoder: an error in this cell, never a frame the decoder would refuse.
        self.assertEqual(run.cell('[[0] * 20000]')['error'], '#SPILL!')
        big = run.cell('[[123456789.25] * 1000] * 600')
        self.assertEqual((big['type'], big['error']), ('error', '#CALC!'))
        self.assertEqual(run.cell('"\\U0001f600" * 40000')['error'], '#CALC!')
        self.assertEqual(len(run.cell('"\\U0001f600" * 32768')['value']), 32768)
        clipped = run.cell('raise ValueError("\\U0001f600" * 40000)')
        self.assertLessEqual(len(clipped['message'].encode('utf-16-le')) // 2, 64 * 1024)
        clipped.get('message').encode('utf-8')
        text = run.cell('class Long:\n    def __str__(self):\n        return "a" + "\\U0001f600" * 40000\nLong()', returns='object')['text']
        self.assertLessEqual(len(text.encode('utf-16-le')) // 2, 64 * 1024)
        text.encode('utf-8')
        self.assertEqual(run.cell('2 + 2')['value'], 4)

    def test_printing_cannot_break_the_frames(self):
        run = self.run_of()
        answer = run.cell('import sys, os\nprint("x" * 100)\nsys.stderr.write("y")\nos.write(1, b"zzzz")\nsys.stdout.flush()\n7')
        self.assertEqual(answer['value'], 7)
        self.assertEqual(run.close(), (0, b''))

    def test_a_failing_start_up_shows_in_the_cell_that_needs_it(self):
        run = self.run_of('import no_such_module as nsm\nafter = 1')
        self.assertIn('NameError', run.cell('after')['message'])
        self.assertEqual(run.cell('1')['value'], 1)

    def test_it_stops_on_end_on_a_closed_pipe_and_on_a_step_out_of_order(self):
        self.assertEqual(self.run_of().close()[0], 0)
        cut = self.run_of()
        cut.child.stdin.close()
        self.assertEqual(cut.child.wait(timeout=30), 0)
        early = Run.__new__(Run)
        early.child = subprocess.Popen([sys.executable, '-I', RUNNER], stdin=subprocess.PIPE, stdout=subprocess.PIPE, env={})
        self.addCleanup(stop, early.child)
        early.read()
        early.send({'step': 'cell', 'id': 0, 'returns': 'value', 'code': '1', 'args': {}})
        self.assertIsNone(early.read())
        self.assertEqual(early.child.wait(timeout=30), 0)


if __name__ == '__main__':
    unittest.main()
