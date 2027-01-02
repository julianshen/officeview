"""The `excel` module a workbook's start-up code imports.

Excel writes this start-up code into every workbook with Python cells:

    import excel
    excel.set_xl_scalar_conversion(excel.convert_to_scalar)
    excel.set_xl_array_conversion(excel.convert_to_dataframe)

This module provides those four names and `xl()`. It is written from the
documented behaviour of Python in Excel, not from Microsoft's module.

`xl()` can only return what the server sent with the step: the values of the
references the cell's own formula names. It cannot read a file, another cell
or the network, and it has nothing to ask the server for.
"""

__all__ = ['xl', 'convert_to_scalar', 'convert_to_dataframe', 'set_xl_scalar_conversion', 'set_xl_array_conversion', 'XlUnavailable']


class XlUnavailable(Exception):
    """The script read a reference it was not given."""


class _Ref:
    """What `%Px%` stands for in a stored script: a handle to one argument of the step."""
    __slots__ = ('number',)

    def __init__(self, number):
        self.number = number

    def __repr__(self):
        return '%P{}%'.format(self.number)


def _cell(value):
    # An Excel error in a cell reaches Python as a missing value.
    if isinstance(value, dict):
        return None
    return value


def convert_to_scalar(value):
    """One cell: its value as it is."""
    return value


def convert_to_dataframe(values, headers=False):
    """A rectangle of cells: a DataFrame, its first row as the column names when `headers` is true."""
    import pandas as pd
    if headers:
        return pd.DataFrame(values[1:], columns=values[0])
    return pd.DataFrame(values)


_scalar_conversion = convert_to_scalar
_array_conversion = convert_to_dataframe
_args = {}


def set_xl_scalar_conversion(convert):
    global _scalar_conversion
    _scalar_conversion = convert


def set_xl_array_conversion(convert):
    global _array_conversion
    _array_conversion = convert


def _bind(args):
    """The runner hands over the arguments of the step that is about to run."""
    global _args
    _args = args


def xl(ref, headers=False):
    """The values of a reference the cell's formula names."""
    if not isinstance(ref, _Ref):
        raise XlUnavailable('xl() reads only the references in the cell\'s formula')
    arg = _args.get(str(ref.number))
    if arg is None:
        raise XlUnavailable('{!r} is not an argument of this cell'.format(ref))
    if 'unavailable' in arg:
        raise XlUnavailable('{!r} is not available: {}'.format(ref, arg['unavailable']))
    values = [[_cell(v) for v in row] for row in arg['values']]
    if arg['rows'] == 1 and arg['cols'] == 1:
        return _scalar_conversion(values[0][0])
    return _array_conversion(values, headers=headers)
