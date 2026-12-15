"""Daily Volume calculations for Excel Unicode tab-delimited clipboard text."""
import csv
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from io import StringIO
import re

HEADERS = {2: "Trade Commitment", 5: "Trade Seller", 11: "Trade Buyer",
           16: "Trade Status", 38: "Closer", 40: "Days Aged", 43: "Age Range"}
ENTITIES = {name.casefold() for name in (
    "Goldman Sachs Bank Europe SE", "Goldman Sachs Bank USA",
    "Goldman Sachs Lending Partners LLC", "Goldman Sachs International Bank")}
NUMBER = re.compile(r"[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?\Z")


def number(value, address):
    value = value.strip()
    if value.startswith("(") and value.endswith(")"):
        value = "-" + value[1:-1]
    if len(value) > 24 or not NUMBER.fullmatch(value):
        raise ValueError(f"Check {address} in the trade sheet. Expected a number.")
    return Decimal(value.replace(",", ""))


def ratio(numerator, denominator):
    if denominator == 0:
        return ""
    return format((numerator / Decimal(denominator)).quantize(
        Decimal(".01"), rounding=ROUND_HALF_UP), "f")


@dataclass
class Region:
    trades: int = 0
    old: int = 0
    age: Decimal = Decimal(0)

    def add(self, age, old):
        self.trades += 1
        self.age += age
        self.old += old

    def cells(self):
        return [str(self.trades), str(self.old), ratio(self.age, self.trades)]


@dataclass
class Report:
    total: Region = field(default_factory=Region)
    blr: Region = field(default_factory=Region)
    dal: Region = field(default_factory=Region)
    rows: int = 0
    buys: int = 0
    sells: int = 0
    bought: Decimal = Decimal(0)
    sold: Decimal = Decimal(0)

    def regions(self):
        return [self.total.cells()] + [
            region.cells() + [ratio(100 * region.trades, self.total.trades)]
            for region in (self.blr, self.dal)]

    def table1(self):
        total, blr, dal = self.regions()
        return "\t".join(total + [""] + blr + ["", ""] + dal)

    def gs(self):
        return [str(self.buys), format(self.bought, "f"), str(self.sells),
                format(self.sold, "f"), str(self.buys + self.sells),
                format(self.bought + self.sold, "f")]


def calculate(text):
    reader = csv.reader(StringIO(text.lstrip("\ufeff"), newline=""),
                        delimiter="\t", strict=True)
    report = Report()
    header = None
    try:
        for row_num, row in enumerate(reader, 1):
            if not any(cell.strip() for cell in row):
                continue
            if header is None:
                for index, expected in HEADERS.items():
                    actual = row[index] if index < len(row) else ""
                    if re.sub(r"\s+", "", actual).casefold() != expected.replace(" ", "").casefold():
                        raise ValueError(f"Missing or shifted header '{expected}'. Copy the full sheet from A1.")
                header = row
                continue
            if len(row) < 44:
                raise ValueError(f"Row {row_num} ends before AR. Copy the full range again.")
            report.rows += 1
            if row[16].strip().casefold() not in {"open", "ready"}:
                continue
            age = number(row[40], f"AO{row_num}") if row[40].strip() else Decimal(0)
            old = row[43].strip().casefold() == "greater than 13 days old"
            report.total.add(age, old)
            closer = row[38].strip().casefold()
            if closer in {"", "blr"}:
                report.blr.add(age, old)
            elif closer in {"dal", "proest"}:
                report.dal.add(age, old)
            buy = row[11].strip().casefold() in ENTITIES
            sell = row[5].strip().casefold() in ENTITIES
            if buy or sell:
                commitment = number(row[2], f"C{row_num}")
                if buy:
                    report.buys += 1
                    report.bought += commitment
                if sell:
                    report.sells += 1
                    report.sold += commitment
    except csv.Error as exc:
        raise ValueError(f"Invalid Excel text near line {reader.line_num}. Copy the range again.") from exc
    if not report.rows:
        raise ValueError("Copy the header and trade rows from Excel, starting at A1.")
    return report
