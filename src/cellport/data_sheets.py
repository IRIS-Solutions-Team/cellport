r"""
"""


#[

from __future__ import annotations

# Standard library imports
from collections import Counter

# Typing imports
from typing import Iterable

# Third-party imports
import xlsxwriter as xw
import datapie as ap

#]


class TimeSeriesDataSheet:
    r"""
    """
    #[

    def __init__(
        self,
        name: str,
        span: Iterable[ap.Period, ...],
        data_names: Iterable[str, ...],
        data_source: ap.DataBox,
    ) -> None:
        r"""
        """
        self.name = name
        span = tuple(span)
        data_names = tuple(data_names)
        #
        if not span:
            raise ValueError(
                f"Empty time span specified in data sheet '{self.name}'"
            )
        self.span = span
        duplicate_names = _find_duplicate_names(data_names, )
        if duplicate_names:
            raise ValueError(
                f"Duplicate data names defined in data sheet '{self.name}': "
                f"{' '.join(duplicate_names, )}"
            )
        invalid_names = _find_invalid_data_names(data_names, self.span, data_source, )
        if invalid_names:
            raise ValueError(
                f"Invalid data names in data sheet '{self.name}': "
                f"{' '.join(invalid_names, )}"
            )
        #
        self.data_names = data_names
        self.layout = _create_layout(data_names, )
        self.data_snapshot = _take_data_snapshot(data_names, self.span, data_source, )

    @property
    def frequency(self, ) -> ap.Frequency:
        r"""
        """
        return self.span[0].frequency

    def build(
        self,
        worksheet,
    ) -> None:
        span_strings = tuple(i.to_sdmx_string() for i in self.span)
        worksheet.write_row(*self.layout["_span"], span_strings, )
        for i in self.data_names:
           worksheet.write_row(*self.layout[i], self.data_snapshot[i], )

    #]


def _take_data_snapshot(
    data_names: Iterable[str, ...],
    span: Iterable[ap.Period, ...],
    data_source: ap.DataBox,
) -> None:
    r"""
    Populate data after validation.
    """
    span = tuple(span, )
    return {
        name: data_source[name].get_values(span, )
        for name in data_names
    }


def _create_layout(
    data_names: Iterable[str, ...],
) -> None:
    all_names = ("_span", ) + tuple(data_names, )
    return {
        n: (i, 1, )
        for i, n, in enumerate(all_names, )
    }


def _find_duplicate_names(names: Iterable[str, ...], ) -> None:
    r"""
    """
    name_counts = Counter(names, )
    return tuple(
        name for name, count in name_counts.items()
        if count > 1
    )


def _find_invalid_data_names(
    data_names: Iterable[str, ...],
    span: Iterable[ap.Period, ...],
    data_source: ap.DataBox,
) -> dict[str, list]:
    r"""
    Validate series names and return list of valid names.
    """
    invalid_names = []
    span = tuple(span, )
    frequency = span[0].frequency
    for name in data_names:
        if name not in data_source:
            invalid_names.append(name)
            continue
        item = data_source[name]
        if not isinstance(item, ap.Series, ):
            invalid_names.append(name)
            continue
        if item.frequency != frequency:
            invalid_names.append(name)
            continue
    return invalid_names

