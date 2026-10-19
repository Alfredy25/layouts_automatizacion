"""Locate the real header row inside a raw layout workbook."""

from pathlib import Path

import pandas as pd


def find_header_row(file_path: str | Path) -> int:
    """
    Return the 0-based row index that contains ``UA REMITENTE``.

    Layouts often have title rows above the real table header.
    """
    dataframe = pd.read_excel(file_path, header=None)

    for row_index, row in dataframe.iterrows():
        if "UA REMITENTE" in row.values:
            return int(row_index)

    return 0
