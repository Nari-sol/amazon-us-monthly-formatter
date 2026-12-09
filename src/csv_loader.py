"""CSV loader and validator for Amazon US Custom Transaction reports."""

from __future__ import annotations

import csv
import io
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal, InvalidOperation
from typing import List, Optional, Tuple
from zoneinfo import ZoneInfo

JST = ZoneInfo("Asia/Tokyo")

# Explicit fixed-offset zones for US Pacific Daylight / Standard Time
TIMEZONE_MAP = {
    "PDT": ZoneInfo("Etc/GMT+7"),  # UTC-7 (JST is UTC+9 -> +16h)
    "PST": ZoneInfo("Etc/GMT+8"),  # UTC-8 (JST is UTC+9 -> +17h)
}

REQUIRED_COLUMNS = [
    "date/time",
    "settlement id",
    "type",
    "order id",
    "sku",
    "description",
    "product sales",
    "promotional rebates",
    "selling fees",
    "fba fees",
    "other transaction fees",
    "other",
    "total",
    "Transaction Status",
    "Transaction Release Date",
]

AMOUNT_COLUMNS = [
    "product sales",
    "product sales tax",
    "shipping credits",
    "shipping credits tax",
    "gift wrap credits",
    "giftwrap credits tax",
    "Regulatory Fee",
    "Tax On Regulatory Fee",
    "promotional rebates",
    "promotional rebates tax",
    "marketplace withheld tax",
    "selling fees",
    "fba fees",
    "other transaction fees",
    "other",
    "total",
]

VALID_STATUSES = {"Released", "Deferred"}


@dataclass(frozen=True)
class ValidationIssue:
    """Represents a row-level or file-level validation error."""

    csv_row_number: Optional[int]
    reason: str
    order_id: str = ""
    transaction_type: str = ""
    raw_release_date: str = ""


@dataclass(frozen=True)
class ParsedTransactionRow:
    """Validated raw transaction row with parsed dates and Decimal amounts."""

    csv_row_number: int
    posted_dt_jst: datetime
    release_dt_jst: datetime
    release_tz: str
    settlement_id: str
    transaction_type: str
    order_id: str
    sku: str
    description: str
    transaction_status: str
    amounts: dict[str, Decimal]


@dataclass
class CsvLoadResult:
    """Result of loading and validating an Amazon US transaction CSV."""

    encoding: str
    header_row_number: int
    headers: List[str]
    rows: List[ParsedTransactionRow]
    issues: List[ValidationIssue]


def decode_csv_bytes(raw_bytes: bytes) -> Tuple[str, str]:
    """Decode CSV bytes trying common encodings without silently dropping invalid bytes."""
    if not raw_bytes:
        raise ValueError("CSVファイルが空です。")
    for enc in ("utf-8-sig", "utf-8", "cp932", "shift_jis", "utf-16"):
        try:
            return raw_bytes.decode(enc), enc
        except UnicodeDecodeError:
            continue
    raise ValueError("CSVファイルの文字コードを判別できませんでした（UTF-8 / CP932 / Shift_JIS / UTF-16 に対応）。")


def parse_amazon_datetime(raw_value: str, field_name: str) -> Tuple[datetime, str]:
    """Parse an Amazon US timestamp with explicit PDT/PST timezone and convert to JST."""
    text = (raw_value or "").strip()
    if not text:
        raise ValueError(f"{field_name} が空欄です。")

    parts = text.rsplit(" ", 1)
    if len(parts) != 2:
        raise ValueError(f"{field_name} に時刻帯が含まれていません: '{text}'")

    dt_part, tz_abbr = parts[0].strip(), parts[1].strip()
    if tz_abbr not in TIMEZONE_MAP:
        raise ValueError(f"{field_name} の時刻帯 '{tz_abbr}' は未対応または不明です（PDT / PST のみ対応）。")

    try:
        naive_dt = datetime.strptime(dt_part, "%b %d, %Y %I:%M:%S %p")
    except ValueError as exc:
        raise ValueError(f"{field_name} の日時形式が不正です: '{text}'") from exc

    aware_dt = naive_dt.replace(tzinfo=TIMEZONE_MAP[tz_abbr])
    return aware_dt.astimezone(JST), tz_abbr


def parse_decimal(raw_value: str, col_name: str, allow_blank_zero: bool = True) -> Decimal:
    """Parse a currency string into Decimal."""
    text = (raw_value or "").strip().replace(",", "")
    if text == "":
        if allow_blank_zero:
            return Decimal("0")
        raise ValueError(f"{col_name} が空欄です。")
    try:
        return Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"{col_name} の数値が不正です: '{raw_value}'") from exc


def detect_header_row(all_rows: List[List[str]]) -> Tuple[int, List[str]]:
    """Find the header row in a CSV that may contain preamble description lines."""
    required_set = set(REQUIRED_COLUMNS)
    best_match_idx: Optional[int] = None
    best_match_count = 0

    for idx, row in enumerate(all_rows):
        normalized = [c.strip() for c in row]
        if required_set.issubset(set(normalized)):
            return idx + 1, normalized
        overlap = len(required_set.intersection(normalized))
        if overlap > best_match_count:
            best_match_count = overlap
            best_match_idx = idx

    if best_match_idx is not None and best_match_count >= 5:
        found = set(c.strip() for c in all_rows[best_match_idx])
        missing = [c for c in REQUIRED_COLUMNS if c not in found]
        raise ValueError(f"必要なCSV列が不足しています（ヘッダー候補 {best_match_idx + 1}行目）: {', '.join(missing)}")

    raise ValueError("CSVから必須列を含むヘッダー行を検出できませんでした。")


def load_and_validate_csv(raw_bytes: bytes) -> CsvLoadResult:
    """Load CSV bytes, detect header, validate rows, and detect exact duplicates."""
    text, encoding = decode_csv_bytes(raw_bytes)
    reader = csv.reader(io.StringIO(text))
    all_rows = list(reader)
    if not all_rows:
        raise ValueError("CSVファイルにデータ行がありません。")

    header_row_num, headers = detect_header_row(all_rows)
    data_rows = all_rows[header_row_num:]

    parsed_rows: List[ParsedTransactionRow] = []
    issues: List[ValidationIssue] = []
    seen_raw_rows: dict[Tuple[str, ...], int] = {}

    for offset, raw_row in enumerate(data_rows, start=header_row_num + 1):
        # Skip completely empty trailing lines
        if not raw_row or all(cell.strip() == "" for cell in raw_row):
            continue

        if len(raw_row) < len(headers):
            issues.append(ValidationIssue(offset, f"列数が不足しています（期待 {len(headers)}列 / 実際 {len(raw_row)}列）。"))
            continue

        row_tuple = tuple(cell.strip() for cell in raw_row[: len(headers)])
        if row_tuple in seen_raw_rows:
            first_row = seen_raw_rows[row_tuple]
            row_dict_tmp = dict(zip(headers, row_tuple))
            issues.append(
                ValidationIssue(
                    offset,
                    f"{first_row}行目と完全に同じ取引行が重複しています。",
                    order_id=row_dict_tmp.get("order id", ""),
                    transaction_type=row_dict_tmp.get("type", ""),
                    raw_release_date=row_dict_tmp.get("Transaction Release Date", ""),
                )
            )
            continue
        seen_raw_rows[row_tuple] = offset

        row_dict = dict(zip(headers, row_tuple))
        order_id = row_dict.get("order id", "")
        tx_type = row_dict.get("type", "")
        status = row_dict.get("Transaction Status", "")
        raw_rel_date = row_dict.get("Transaction Release Date", "")

        if status not in VALID_STATUSES:
            issues.append(
                ValidationIssue(
                    offset,
                    f"Transaction Status が不正です: '{status}'（Released または Deferred のみ有効）。",
                    order_id=order_id,
                    transaction_type=tx_type,
                    raw_release_date=raw_rel_date,
                )
            )
            continue

        try:
            posted_jst, _ = parse_amazon_datetime(row_dict.get("date/time", ""), "date/time")
            release_jst, release_tz = parse_amazon_datetime(raw_rel_date, "Transaction Release Date")
        except ValueError as exc:
            issues.append(
                ValidationIssue(
                    offset,
                    str(exc),
                    order_id=order_id,
                    transaction_type=tx_type,
                    raw_release_date=raw_rel_date,
                )
            )
            continue

        amounts: dict[str, Decimal] = {}
        amount_error: Optional[str] = None
        for col in AMOUNT_COLUMNS:
            if col in row_dict:
                try:
                    amounts[col] = parse_decimal(
                        row_dict[col],
                        col,
                        allow_blank_zero=(col != "total"),
                    )
                except ValueError as exc:
                    amount_error = str(exc)
                    break
        if amount_error:
            issues.append(
                ValidationIssue(
                    offset,
                    amount_error,
                    order_id=order_id,
                    transaction_type=tx_type,
                    raw_release_date=raw_rel_date,
                )
            )
            continue

        parsed_rows.append(
            ParsedTransactionRow(
                csv_row_number=offset,
                posted_dt_jst=posted_jst,
                release_dt_jst=release_jst,
                release_tz=release_tz,
                settlement_id=row_dict.get("settlement id", ""),
                transaction_type=tx_type,
                order_id=order_id,
                sku=row_dict.get("sku", ""),
                description=row_dict.get("description", ""),
                transaction_status=status,
                amounts=amounts,
            )
        )

    return CsvLoadResult(
        encoding=encoding,
        header_row_number=header_row_num,
        headers=headers,
        rows=parsed_rows,
        issues=issues,
    )
