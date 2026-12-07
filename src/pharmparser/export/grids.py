"""Pure sheet builders.

A :class:`Grid` is everything a sheet contains — its cells *and* the layout the
writer needs to style them — described without touching openpyxl. That is the
point: the report's rules used to live inside worksheet-writing loops, so the only
way to test them was to build a workbook. Here they are ordinary functions
returning ordinary data, and :mod:`pharmparser.export.xlsx_writer` is the single
place that knows about Excel.
"""

from __future__ import annotations

from collections.abc import Mapping

from pydantic import BaseModel, ConfigDict, Field

from ..config import DATA_SHEET, PERCENT_SHEET, ExportSettings
from ..domain import DifferenceFn, PriceTable, absolute_difference, comparison_rows, percentage_difference, summarise

Cell = str | int | float | None
"""One cell's value. ``None`` is written as a genuinely empty cell."""

HEADER_OFFSET = 2
"""Blank spacer rows above the header, left free for the macro buttons."""

NOT_STOCKED = "Нет"
"""Displayed where a pharmacy does not stock an item.

Only a rendering concern: the domain represents absence as ``None`` so it never
travels inside otherwise-numeric data (B9).
"""

MIN_STYLED_COLUMNS = 26
"""Style at least A..Z so sheets keep their familiar width even when narrow.

Bug B10 was the reverse of this: the formatters iterated ``string.ascii_uppercase``
and therefore stopped styling at Z, silently dropping column widths and conditional
formatting past ~13 pharmacies.
"""

ANALYSIS_COLUMNS = 9
"""Columns used by the redesigned analysis dashboard."""

INTEGER_FORMAT = "0"
DECIMAL_FORMAT = "0.00"
ROUBLES_FORMAT = '0.00 "BYN"'
PERCENT_FORMAT = '0.00"%"'
"""Excel number formats. Values are already rounded; these only fix how they read."""


class AnalysisPresentation(BaseModel):
    """Semantic layout metadata for the styled analysis dashboard.

    Every row and cell the writer styles is named here, by the builder that put the
    content there, so the writer never has to know which row holds what.
    """

    model_config = ConfigDict(frozen=True, extra="forbid")

    title_row: int
    subtitle_row: int
    merged_ranges: tuple[tuple[int, int, int, int], ...]
    """``(first row, first column, last row, last column)``, 1-based and inclusive."""
    section_rows: tuple[int, ...]
    metric_rows: tuple[int, ...]
    table_header_row: int
    table_first_row: int
    table_last_row: int
    """Equal to ``table_header_row`` when there are no competitors to list."""
    table_difference_column: int
    """The breakdown's signed column, colour-scaled like the data sheets."""
    note_rows: tuple[int, ...]
    number_formats: tuple[tuple[int, int, str], ...] = ()
    """``(row, column, format)`` for individual cells outside the breakdown table."""
    table_number_formats: Mapping[int, str] = Field(default_factory=dict)
    """Format by 1-based column, applied to every row of the breakdown table."""


class Grid(BaseModel):
    """A whole sheet: its cells plus how they should be laid out."""

    model_config = ConfigDict(frozen=True, extra="forbid")

    title: str
    rows: tuple[tuple[Cell, ...], ...]
    width: int
    """Number of columns actually carrying content."""
    column_widths: Mapping[int, float] = Field(default_factory=dict)
    """Explicit widths by 1-based column index; every other column gets the default."""
    default_column_width: float = 15
    header_row: int | None = None
    """1-based row holding the column headers, or ``None`` for a sheet without one.

    Doubles as the marker for "this is a data sheet": those get an autofilter, and
    they are the sheets the VBA sort/filter buttons are attached to.
    """
    difference_columns: tuple[int, ...] = ()
    """1-based indices of the "Разница" columns, which are colour-scaled and sortable."""
    below_colour: str | None = None
    """Fill for a negative difference — the competitor undercuts the reference."""
    above_colour: str | None = None
    """Fill for a positive difference — the competitor is dearer."""
    analysis_presentation: AnalysisPresentation | None = None
    """Present only for the dashboard sheet; interpreted by the workbook writer."""

    @property
    def last_row(self) -> int:
        return len(self.rows)

    @property
    def first_data_row(self) -> int | None:
        return None if self.header_row is None else self.header_row + 1


def _difference_columns(width: int) -> tuple[int, ...]:
    return tuple(range(4, width + 1, 2))


def _data_header(table: PriceTable) -> tuple[Cell, ...]:
    header: list[Cell] = ["Название", table.reference.name]
    for competitor in table.competitors:
        header += [competitor.name, "Разница"]
    return tuple(header)


def _data_rows(table: PriceTable, difference: DifferenceFn) -> list[tuple[Cell, ...]]:
    rows: list[tuple[Cell, ...]] = []
    for row in comparison_rows(table, difference):
        cells: list[Cell] = [row.item, row.prices[0] if row.prices[0] is not None else NOT_STOCKED]
        for price, delta in zip(row.prices[1:], row.differences, strict=True):
            cells.append(price if price is not None else NOT_STOCKED)
            # Left blank when undefined, so it stays distinguishable from a
            # genuine difference of zero (B9).
            cells.append(delta)
        rows.append(tuple(cells))
    return rows


def build_data_grid(settings: ExportSettings, table: PriceTable, difference: DifferenceFn, title: str) -> Grid:
    """A price sheet: one row per item, a price and a difference per competitor."""
    # "Название" + the reference price, then a price and a difference per competitor.
    width = 2 + 2 * len(table.competitors)
    differences = _difference_columns(width)
    widths: dict[int, float] = {1: settings.col_width}
    for column in differences:
        widths[column] = settings.diff_width
    return Grid(
        title=title,
        rows=(
            *((),) * HEADER_OFFSET,
            _data_header(table),
            *_data_rows(table, difference),
        ),
        width=width,
        column_widths=widths,
        default_column_width=settings.cell_width,
        header_row=HEADER_OFFSET + 1,
        difference_columns=differences,
        below_colour=settings.red,
        above_colour=settings.green,
    )


class _DashboardBuilder:
    """Appends dashboard rows and remembers where each kind of row landed."""

    def __init__(self) -> None:
        self.rows: list[tuple[Cell, ...]] = []
        self.merged: list[tuple[int, int, int, int]] = []
        self.sections: list[int] = []
        self.metrics: list[int] = []
        self.notes: list[int] = []
        self.formats: list[tuple[int, int, str]] = []

    def add(self, *cells: Cell) -> int:
        """Append one row and return its 1-based number."""
        self.rows.append(cells)
        return len(self.rows)

    def blank(self) -> None:
        self.add()

    def banner(self, text: str) -> int:
        """A row whose single cell spans the whole dashboard."""
        row = self.add(text)
        self.merged.append((row, 1, row, ANALYSIS_COLUMNS))
        return row

    def section(self, text: str) -> None:
        self.sections.append(self.banner(text))

    def note(self, text: str) -> None:
        self.notes.append(self.banner(text))

    def metric_row(self, *metrics: tuple[str, Cell, str]) -> None:
        """Up to four ``(label, value, number format)`` pairs side by side."""
        row = self.add(*(cell for label, value, _ in metrics for cell in (label, value)))
        self.metrics.append(row)
        for index, (_, _, number_format) in enumerate(metrics):
            self.formats.append((row, 2 * index + 2, number_format))


def build_analysis_grid(settings: ExportSettings, table: PriceTable) -> Grid:
    """Build the presentation-ready market dashboard."""
    summary = summarise(table)
    sheet = _DashboardBuilder()

    title_row = sheet.banner("АНАЛИЗ ЦЕН И АССОРТИМЕНТА")
    subtitle_row = sheet.add(
        f"Базовая аптека: {summary.reference.name}",
        *(None,) * 5,
        "Конкурентов",
        None,
        len(summary.competitors),
    )
    sheet.merged += [(subtitle_row, 1, subtitle_row, 6), (subtitle_row, 7, subtitle_row, 8)]
    sheet.blank()

    sheet.section("КЛЮЧЕВЫЕ ПОКАЗАТЕЛИ")
    sheet.metric_row(
        ("Ассортимент", summary.assortment, INTEGER_FORMAT),
        ("Дешевле всех", summary.cheapest_everywhere, INTEGER_FORMAT),
        ("Уникальные товары", summary.unique_items, INTEGER_FORMAT),
        ("Средняя цена, BYN", _round_metric(summary.mean_price), ROUBLES_FORMAT),
    )
    sheet.metric_row(
        ("Позиций на рынке", summary.market_assortment, INTEGER_FORMAT),
        ("Средний ассортимент конкурентов", _round_metric(summary.mean_competitor_assortment), DECIMAL_FORMAT),
        ("Общих с рынком", summary.shared_market_items, INTEGER_FORMAT),
        ("Только у конкурентов", summary.competitor_only_items, INTEGER_FORMAT),
    )
    sheet.blank()

    sheet.section("ЦЕНОВАЯ ПОЗИЦИЯ")
    sheet.metric_row(
        ("Сравнимых пар цен", summary.comparisons, INTEGER_FORMAT),
        ("У нас дешевле", summary.reference_cheaper, INTEGER_FORMAT),
        ("У нас дороже", summary.reference_dearer, INTEGER_FORMAT),
        ("Цена совпадает", summary.equal_prices, INTEGER_FORMAT),
    )
    sheet.metric_row(
        ("Средняя разница, BYN", _round_metric(summary.mean_difference), ROUBLES_FORMAT),
        ("Средняя разница, %", _round_metric(summary.mean_difference_percent), PERCENT_FORMAT),
        ("Доля выгодных сравнений, %", _round_metric(summary.advantageous_share), PERCENT_FORMAT),
    )
    sheet.note("Положительная разница означает, что цена конкурента выше.")
    sheet.blank()

    sheet.section("СРАВНЕНИЕ С КОНКУРЕНТАМИ")
    table_header_row = sheet.add(
        "Аптека",
        "Ассортимент",
        "Общие позиции",
        "У нас дешевле",
        "У нас дороже",
        "Цена равна",
        "Только у конкурента",
        "Средняя цена, BYN",
        "Разница, %",
    )
    for stats in summary.competitors:
        sheet.add(
            stats.pharmacy.name,
            stats.assortment,
            stats.shared,
            stats.dearer,
            stats.cheaper,
            stats.equal,
            stats.unique,
            _round_metric(stats.mean_price),
            _round_metric(stats.mean_difference_percent),
        )
    table_last_row = len(sheet.rows)
    sheet.blank()
    sheet.note(
        "«Дешевле всех» совпадает с Apply Filters: цена есть у всех конкурентов и каждая разница > 0. "
        "«Уникальные товары» есть только у базовой аптеки."
    )

    return Grid(
        title=settings.title,
        rows=tuple(sheet.rows),
        width=ANALYSIS_COLUMNS,
        column_widths={1: 30, 2: 15, 3: 22, 4: 17, 5: 17, 6: 15, 7: 22, 8: 20, 9: 16},
        default_column_width=17,
        analysis_presentation=AnalysisPresentation(
            title_row=title_row,
            subtitle_row=subtitle_row,
            merged_ranges=tuple(sheet.merged),
            section_rows=tuple(sheet.sections),
            metric_rows=tuple(sheet.metrics),
            table_header_row=table_header_row,
            table_first_row=table_header_row + 1,
            table_last_row=table_last_row,
            table_difference_column=ANALYSIS_COLUMNS,
            note_rows=tuple(sheet.notes),
            number_formats=tuple(sheet.formats),
            table_number_formats={8: ROUBLES_FORMAT, 9: PERCENT_FORMAT},
        ),
    )


def _round_metric(value: float) -> float:
    return round(value, 2)


def build_grids(settings: ExportSettings, table: PriceTable) -> list[Grid]:
    """Every sheet of the report, in workbook order."""
    return [
        build_data_grid(settings, table, absolute_difference, DATA_SHEET),
        build_data_grid(settings, table, percentage_difference, PERCENT_SHEET),
        build_analysis_grid(settings, table),
    ]
