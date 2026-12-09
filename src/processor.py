"""Transaction filtering, validation, grouping, and Excel-compatible rounding."""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from typing import Dict, List, Optional, Tuple

from src.csv_loader import CsvLoadResult, ParsedTransactionRow, ValidationIssue

TARGET_TYPE_LABELS: Dict[str, str] = {
    "Order": "通常売上",
    "Liquidations": "在庫買取業者への売却",
    "Refund": "返金",
}

KNOWN_EXCLUDED_TYPES: Dict[str, str] = {
    "FBA Transaction fees": "FBA手数料・保管等（対象外）",
    "Adjustment": "補填・調整（対象外）",
    "Transfer": "送金（対象外）",
    "Debt": "債務決済（対象外）",
}

TAX_COLUMNS = (
    "product sales tax",
    "shipping credits tax",
    "giftwrap credits tax",
    "Tax On Regulatory Fee",
    "promotional rebates tax",
    "marketplace withheld tax",
)

NON_TAX_AMOUNT_COLUMNS = (
    "product sales",
    "shipping credits",
    "gift wrap credits",
    "Regulatory Fee",
    "promotional rebates",
    "selling fees",
    "fba fees",
    "other transaction fees",
    "other",
    "total",
)


def is_zero_tax_retrocharge(row: ParsedTransactionRow) -> bool:
    """Return True only when Order_Retrocharge has net-zero tax adjustments and all other amounts are 0."""
    if row.transaction_type != "Order_Retrocharge":
        return False
    tax_sum = sum((row.amounts.get(col, Decimal("0")) for col in TAX_COLUMNS), Decimal("0"))
    non_tax_all_zero = all(row.amounts.get(col, Decimal("0")) == Decimal("0") for col in NON_TAX_AMOUNT_COLUMNS)
    return tax_sum == Decimal("0") and non_tax_all_zero

EXTRA_BREAKDOWN_COLS = [
    "product sales tax",
    "shipping credits",
    "shipping credits tax",
    "gift wrap credits",
    "giftwrap credits tax",
    "Regulatory Fee",
    "Tax On Regulatory Fee",
    "promotional rebates tax",
    "marketplace withheld tax",
]


def excel_round(value: Decimal) -> int:
    """Round Decimal to nearest integer away from zero, matching Excel ROUND(x, 0)."""
    return int(value.quantize(Decimal("1"), rounding=ROUND_HALF_UP))


@dataclass(frozen=True)
class OutputLineItem:
    """A single row ready for the upper Excel table."""

    csv_row_number: int
    release_date: date
    transaction_type_raw: str
    transaction_type_jp: str
    order_id: str
    settlement_id: str
    sku: str
    description: str
    product_sales: Decimal
    promotional_rebates: Decimal
    amazon_fees: Decimal
    other: Decimal
    total_usd: Decimal
    yen_raw: Decimal
    yen_rounded: int
    j_subtotal_range: Optional[Tuple[int, int]] = None  # 0-based indices within output list
    q_subtotal_range: Optional[Tuple[int, int]] = None  # 0-based indices within output list
    settlement_group_index: int = 0


@dataclass(frozen=True)
class ExcludedTypeSummary:
    """Aggregated count and amounts for a known excluded transaction type."""

    transaction_type: str
    label: str
    count: int
    product_sales_sum: Decimal
    total_usd_sum: Decimal


@dataclass
class ProcessResult:
    """Complete result of processing CSV rows for a target year/month and rate."""

    target_year: int
    target_month: int
    rate: Decimal
    output_items: List[OutputLineItem] = field(default_factory=list)
    excluded_summaries: List[ExcludedTypeSummary] = field(default_factory=list)
    tax_adjustment_zero_rows: List[ParsedTransactionRow] = field(default_factory=list)
    deferred_in_month_rows: List[ParsedTransactionRow] = field(default_factory=list)
    out_of_month_count: int = 0
    unknown_type_rows: List[ParsedTransactionRow] = field(default_factory=list)
    issues: List[ValidationIssue] = field(default_factory=list)

    @property
    def can_export(self) -> bool:
        return (
            len(self.issues) == 0
            and len(self.unknown_type_rows) == 0
        )

    @property
    def type_breakdown(self) -> Dict[str, Tuple[int, Decimal, Decimal]]:
        """Return {jp_label: (count, product_sales_sum, total_usd_sum)}."""
        stats: Dict[str, List] = {}
        for item in self.output_items:
            if item.transaction_type_jp not in stats:
                stats[item.transaction_type_jp] = [0, Decimal("0"), Decimal("0")]
            stats[item.transaction_type_jp][0] += 1
            stats[item.transaction_type_jp][1] += item.product_sales
            stats[item.transaction_type_jp][2] += item.total_usd
        return {k: (v[0], v[1], v[2]) for k, v in stats.items()}

    @property
    def total_product_sales_usd(self) -> Decimal:
        return sum((item.product_sales for item in self.output_items), Decimal("0"))

    @property
    def total_usd(self) -> Decimal:
        return sum((item.total_usd for item in self.output_items), Decimal("0"))

    @property
    def total_yen_rounded(self) -> int:
        return sum(item.yen_rounded for item in self.output_items)


def process_transactions(
    csv_result: CsvLoadResult,
    target_year: int,
    target_month: int,
    rate: Decimal,
) -> ProcessResult:
    """Filter, validate, group, and compute subtotals/yen amounts for the target month."""
    result = ProcessResult(
        target_year=target_year,
        target_month=target_month,
        rate=rate,
        issues=list(csv_result.issues),
    )

    if rate <= Decimal("0"):
        result.issues.append(ValidationIssue(None, "為替レートは0より大きい数値を入力してください。"))
        return result

    in_month_released: List[ParsedTransactionRow] = []
    excluded_buckets: Dict[str, List[ParsedTransactionRow]] = defaultdict(list)

    for row in csv_result.rows:
        in_target_month = (
            row.release_dt_jst.year == target_year
            and row.release_dt_jst.month == target_month
        )
        if not in_target_month:
            result.out_of_month_count += 1
            continue

        if row.transaction_type == "Order_Retrocharge":
            if is_zero_tax_retrocharge(row):
                result.tax_adjustment_zero_rows.append(row)
            else:
                result.unknown_type_rows.append(row)
            continue

        # Check unknown transaction types in target month (both Released and Deferred)
        if (
            row.transaction_type not in TARGET_TYPE_LABELS
            and row.transaction_type not in KNOWN_EXCLUDED_TYPES
        ):
            result.unknown_type_rows.append(row)
            continue

        if row.transaction_status == "Deferred":
            result.deferred_in_month_rows.append(row)
            continue

        if row.transaction_type in KNOWN_EXCLUDED_TYPES:
            excluded_buckets[row.transaction_type].append(row)
            continue

        in_month_released.append(row)

    for tx_type, bucket in excluded_buckets.items():
        result.excluded_summaries.append(
            ExcludedTypeSummary(
                transaction_type=tx_type,
                label=KNOWN_EXCLUDED_TYPES[tx_type],
                count=len(bucket),
                product_sales_sum=sum((r.amounts.get("product sales", Decimal("0")) for r in bucket), Decimal("0")),
                total_usd_sum=sum((r.amounts.get("total", Decimal("0")) for r in bucket), Decimal("0")),
            )
        )

    # Validate target rows (settlement_id presence and E..H == total USD)
    valid_target_rows: List[ParsedTransactionRow] = []
    for row in in_month_released:
        if not row.settlement_id:
            result.issues.append(
                ValidationIssue(
                    row.csv_row_number,
                    "小計に必要な settlement id（決済ID）が欠落しています。",
                    order_id=row.order_id,
                    transaction_type=row.transaction_type,
                    raw_release_date=row.release_dt_jst.strftime("%Y-%m-%d %H:%M:%S JST"),
                )
            )
            continue

        e_val = row.amounts["product sales"]
        f_val = row.amounts["promotional rebates"]
        g_val = (
            row.amounts["selling fees"]
            + row.amounts["fba fees"]
            + row.amounts["other transaction fees"]
        )
        h_val = row.amounts["other"]
        i_val = row.amounts["total"]

        if e_val + f_val + g_val + h_val != i_val:
            non_zero_extras = [
                f"{col}={row.amounts[col]}"
                for col in EXTRA_BREAKDOWN_COLS
                if col in row.amounts and row.amounts[col] != Decimal("0")
            ]
            detail = f"（非ゼロの未分類項目: {', '.join(non_zero_extras)}）" if non_zero_extras else ""
            result.issues.append(
                ValidationIssue(
                    row.csv_row_number,
                    f"内訳(E～H列={e_val + f_val + g_val + h_val})と合計USD(I列={i_val})が一致しません{detail}。",
                    order_id=row.order_id,
                    transaction_type=row.transaction_type,
                    raw_release_date=row.release_dt_jst.strftime("%Y-%m-%d %H:%M:%S JST"),
                )
            )
            continue

        valid_target_rows.append(row)

    if not valid_target_rows:
        return result

    # Sort by settlement group (ordered by earliest release_dt_jst per settlement_id)
    # Within each settlement_id, keep (transaction_type_jp, description) contiguous
    # preserving each group's earliest appearance order.
    settlement_groups: Dict[str, List[ParsedTransactionRow]] = defaultdict(list)
    for row in valid_target_rows:
        settlement_groups[row.settlement_id].append(row)

    sorted_settlements = sorted(
        settlement_groups.items(),
        key=lambda kv: (min(r.release_dt_jst for r in kv[1]), kv[0]),
    )

    ordered_rows: List[Tuple[int, ParsedTransactionRow]] = []
    for s_idx, (_, s_rows) in enumerate(sorted_settlements):
        sub_groups: Dict[Tuple[str, str], List[ParsedTransactionRow]] = defaultdict(list)
        for r in s_rows:
            jp_type = TARGET_TYPE_LABELS[r.transaction_type]
            sub_groups[(jp_type, r.description)].append(r)

        sorted_sub_groups = sorted(
            sub_groups.items(),
            key=lambda kv: (
                min(r.release_dt_jst.date() for r in kv[1]),
                min(r.release_dt_jst for r in kv[1]),
                min(r.csv_row_number for r in kv[1]),
            ),
        )
        for _, g_rows in sorted_sub_groups:
            g_sorted = sorted(
                g_rows,
                key=lambda r: (
                    r.release_dt_jst.date(),
                    -r.release_dt_jst.timestamp(),
                    r.csv_row_number,
                ),
            )
            for r in g_sorted:
                ordered_rows.append((s_idx, r))

    # Build OutputLineItems
    items_raw: List[OutputLineItem] = []
    for s_idx, r in ordered_rows:
        e_val = r.amounts["product sales"]
        f_val = r.amounts["promotional rebates"]
        g_val = (
            r.amounts["selling fees"]
            + r.amounts["fba fees"]
            + r.amounts["other transaction fees"]
        )
        h_val = r.amounts["other"]
        i_val = r.amounts["total"]
        yen_raw = e_val * rate
        yen_rounded = excel_round(yen_raw)

        items_raw.append(
            OutputLineItem(
                csv_row_number=r.csv_row_number,
                release_date=r.release_dt_jst.date(),
                transaction_type_raw=r.transaction_type,
                transaction_type_jp=TARGET_TYPE_LABELS[r.transaction_type],
                order_id=r.order_id,
                settlement_id=r.settlement_id,
                sku=r.sku,
                description=r.description,
                product_sales=e_val,
                promotional_rebates=f_val,
                amazon_fees=g_val,
                other=h_val,
                total_usd=i_val,
                yen_raw=yen_raw,
                yen_rounded=yen_rounded,
                settlement_group_index=s_idx,
            )
        )

    # Assign J (same settlement_id + transaction_type_jp + description) and Q (same settlement_id) subtotal ranges
    n = len(items_raw)
    j_ranges: Dict[int, Tuple[int, int]] = {}
    q_ranges: Dict[int, Tuple[int, int]] = {}

    j_start = 0
    q_start = 0
    for idx in range(n):
        is_last = idx == n - 1
        cur = items_raw[idx]
        nxt = items_raw[idx + 1] if not is_last else None

        if (
            is_last
            or nxt.settlement_id != cur.settlement_id
            or nxt.transaction_type_jp != cur.transaction_type_jp
            or nxt.description != cur.description
        ):
            j_ranges[idx] = (j_start, idx)
            j_start = idx + 1

        if is_last or nxt.settlement_id != cur.settlement_id:
            q_ranges[idx] = (q_start, idx)
            q_start = idx + 1

    result.output_items = [
        OutputLineItem(
            csv_row_number=item.csv_row_number,
            release_date=item.release_date,
            transaction_type_raw=item.transaction_type_raw,
            transaction_type_jp=item.transaction_type_jp,
            order_id=item.order_id,
            settlement_id=item.settlement_id,
            sku=item.sku,
            description=item.description,
            product_sales=item.product_sales,
            promotional_rebates=item.promotional_rebates,
            amazon_fees=item.amazon_fees,
            other=item.other,
            total_usd=item.total_usd,
            yen_raw=item.yen_raw,
            yen_rounded=item.yen_rounded,
            j_subtotal_range=j_ranges.get(idx),
            q_subtotal_range=q_ranges.get(idx),
            settlement_group_index=item.settlement_group_index,
        )
        for idx, item in enumerate(items_raw)
    ]

    return result
