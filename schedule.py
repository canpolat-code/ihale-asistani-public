"""Extract, match and populate an Excel unit-price proposal schedule."""

from collections.abc import Callable, Iterable, Iterator, Mapping
from dataclasses import dataclass, field
from math import isfinite

from openpyxl.cell.cell import MergedCell
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet


class ScheduleFormatError(ValueError):
    """The workbook has no recognizable proposal schedule on its active sheet."""


@dataclass(frozen=True)
class ScheduleItem:
    row: int
    code: str
    description: str


@dataclass
class ScheduleResult:
    matched: int = 0
    unmatched: list[ScheduleItem] = field(default_factory=list)
    skipped_rows: list[int] = field(default_factory=list)


def find_columns(sheet: Worksheet) -> tuple[int, dict[str, int]]:
    """Locate the proposal table's header and map the supported column titles."""
    titles = {
        "code": ("is kalemi no", "poz no"),
        "description": ("is kaleminin adi", "is tanimi", "aciklama"),
        "price": ("birim fiyat",),
        "quantity": ("miktar", "miktari"),
        "amount": ("tutar", "tutari"),
    }
    turkish = str.maketrans("çğıöşü", "cgiosu")
    for row_number, row in enumerate(sheet.iter_rows(values_only=True), start=1):
        columns = {}
        duplicates = set()
        for index, cell_value in enumerate(row, start=1):
            if not isinstance(cell_value, str):
                continue
            text = cell_value.casefold().replace("\u0307", "").translate(turkish).replace("(", " (")
            text = " ".join(text.split()).rstrip(".:")
            for name, variants in titles.items():
                if any(text == title or text.startswith(f"{title} ") for title in variants):
                    if name in columns:
                        duplicates.add(name)
                    columns[name] = index
        required = {"code", "price", "quantity", "amount"}
        if required <= columns.keys():
            if required & duplicates:
                raise ScheduleFormatError("Teklif cetvelinde yinelenen fiyatlandırma başlıkları bulundu.")
            return row_number, columns
    raise ScheduleFormatError("Poz No (veya İş Kalemi No), Miktar, Birim Fiyat ve Tutar başlıkları bulunamadı.")


def extract_items(sheet: Worksheet, header: int, columns: dict[str, int]) -> Iterator[ScheduleItem]:
    """Extract item codes and available descriptions from the rows below the header."""
    for row in range(header + 1, sheet.max_row + 1):
        code = str(sheet.cell(row, columns["code"]).value).strip()
        if code.casefold().replace("\u0307", "") in {
            "", "none", "nan", "poz no", "iş kalemi no", "toplam", "ara toplam", "genel toplam",
        }:
            continue
        description_column = columns.get("description")
        description = sheet.cell(row, description_column).value if description_column else None
        yield ScheduleItem(row, code, str(description or "").strip())


def populate_schedule(
    workbook: Workbook, find_prices: Callable[[Iterable[str]], Mapping[str, float]]
) -> ScheduleResult:
    """Match by exact code and write only price and amount cells on the active sheet."""
    sheet = workbook.active
    if not isinstance(sheet, Worksheet):
        raise ScheduleFormatError("Etkin Excel sekmesinde teklif cetveli bulunamadı.")
    header, columns = find_columns(sheet)
    items = list(extract_items(sheet, header, columns))
    prices = find_prices(item.code for item in items)
    merged_anchors = {(area.min_row, area.min_col) for area in sheet.merged_cells.ranges}
    result = ScheduleResult()
    for item in items:
        price_cell = sheet.cell(item.row, columns["price"])
        amount_cell = sheet.cell(item.row, columns["amount"])
        price = prices.get(item.code)
        protected_price = isinstance(price_cell, MergedCell) or (item.row, columns["price"]) in merged_anchors
        protected_amount = isinstance(amount_cell, MergedCell) or (item.row, columns["amount"]) in merged_anchors
        if price is None:
            result.unmatched.append(item)
        try:
            if price is None:
                if not protected_price:
                    price_cell.value = None
                if not protected_amount:
                    amount_cell.value = None
                if protected_price or protected_amount:
                    result.skipped_rows.append(item.row)
                continue
            if protected_price or protected_amount or price_cell.data_type == "f":
                result.skipped_rows.append(item.row)
                continue
            price_cell.value = price
            result.matched += 1
            if amount_cell.data_type == "f":
                continue
            quantity = sheet.cell(item.row, columns["quantity"])
            if quantity.data_type == "f":
                amount_cell.value = f"={quantity.coordinate}*{price_cell.coordinate}"
                continue
            try:
                value = str(quantity.value).strip()
                if "," in value:
                    value = value.replace(".", "").replace(",", ".")
                amount = float(value) * price
            except ValueError:
                amount = None
            if amount is None or not isfinite(amount):
                amount_cell.value = None
                result.skipped_rows.append(item.row)
            else:
                amount_cell.value = amount
        except AttributeError:
            result.skipped_rows.append(item.row)
    return result
