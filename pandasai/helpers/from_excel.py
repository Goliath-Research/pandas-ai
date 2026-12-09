"""
Helper Module to Handle Data
This module collects the helper function on handling various Data Sources.

"""
from __future__ import annotations

from io import BytesIO

import pandas as pd
from pandas.io.common import get_handle

from .archive_limits import bounded_zip_copy


def from_excel(file, sheet: str | int | None = 0) -> pd.DataFrame:
    """
    Return a pandas DataFrame from an Excel file.
    Wrapper for pandas.read_excel().

    Zip-based workbooks (xlsx, xlsm, xlsb) whose members would inflate beyond
    the limits in ``pandasai.helpers.archive_limits`` are refused with a
    ValueError before anything is decompressed.

    Args:
        file (str):  A file path to be read
        sheet (str | int): Name of the sheet or Sheet No. Default is 0

    Returns (pd.DataFrame): A Pandas Dataframe

    """

    if isinstance(file, bytes):
        file = BytesIO(file)

    with get_handle(file, "rb", is_text=False) as handles:
        checked = bounded_zip_copy(handles.handle)
        source = handles.handle if checked is None else checked
        return pd.read_excel(source, sheet_name=sheet)
