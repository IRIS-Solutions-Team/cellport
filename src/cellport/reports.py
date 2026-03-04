r"""
"""


#[

from __future__ import annotations

# Typing imports
from typing import Iterable

# Third-party imports
import xlsxwriter as xw
import datapie as ap

# Local imports
from .data_sheets import TimeSeriesDataSheet

#]


__all__ = (
    "Report",
)


class Report:
    r"""
    """
    #[

    def __init__(
        self,
        file_name: str,
    ) -> None:
        r"""
        """
        self.file_name = file_name
        self.sheets = []

    def add_time_series_data_sheet(
        self,
        **kwargs,
    ) -> TimeSeriesDataSheet:
        r"""
        """
        sheet = TimeSeriesDataSheet(**kwargs, )
        self.sheets.append(sheet, )
        return sheet

    def build(
        self,
    ) -> None:
        r"""
        """
        _check_file_closed(self.file_name, )
        workbook = xw.Workbook(self.file_name, )
        for i in self.sheets:
            worksheet = workbook.add_worksheet(name=i.name, )
            i.build(worksheet, )
        workbook.close()

    #]


def _check_file_closed(file_name: str, ) -> None:
    r"""
    """
    try:
        with open(file_name, "a", ) as _:
            pass
    except:
        raise IOError(f"Close file '{file_name}' before rebuilding the report." )

