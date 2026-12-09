"""Streamlit application for formatting Amazon US monthly transaction CSVs."""

from __future__ import annotations

from datetime import date
from decimal import Decimal, InvalidOperation
from typing import Optional

import pandas as pd
import streamlit as st

from src.csv_loader import load_and_validate_csv
from src.excel_builder import build_excel_bytes
from src.processor import ProcessResult, process_transactions

st.set_page_config(page_title="米国Amazon 月次成型", layout="wide")


def _parse_rate(raw_rate: str) -> Optional[Decimal]:
    text = (raw_rate or "").strip().replace(",", "")
    if not text:
        return None
    try:
        val = Decimal(text)
    except InvalidOperation:
        return None
    if not val.is_finite() or val <= Decimal("0"):
        return None
    return val


def main() -> None:
    st.title("米国Amazon 月次成型")
    st.caption("Amazon US トランザクションCSVから経理指定書式の月別Excelを作成します。")

    st.info(
        "CSVの取得範囲は原取引日（date/time）に依存するため、対象月以前の取引も含めてCSVを取得してください。"
        "（例：米国時間9月末の取引が日本時間10月1日に支払確定する場合があります。アップロードされたCSVだけで取得漏れがないとは断定できません。）"
    )

    col_left, col_right = st.columns([1.2, 1.0])

    with col_left:
        uploaded_file = st.file_uploader(
            "1. Amazon US トランザクションCSVをアップロード",
            type=["csv"],
        )

        today = date.today()
        y_col, m_col = st.columns(2)
        with y_col:
            target_year = int(
                st.number_input(
                    "2. 対象年",
                    min_value=2020,
                    max_value=2099,
                    value=today.year,
                    step=1,
                )
            )
        with m_col:
            target_month = int(
                st.number_input(
                    "対象月",
                    min_value=1,
                    max_value=12,
                    value=today.month,
                    step=1,
                )
            )

    with col_right:
        raw_rate = st.text_input(
            "3. TTMレート（1米ドル＝何円）",
            value="",
            placeholder="例: 157.54",
        )
        st.markdown(
            "確認先：[三菱UFJリサーチ＆コンサルティング 過去3ヶ月為替相場](https://www.murc-kawasesouba.jp/fx/past_3month.php)"
        )
        st.caption(
            "リンク先で米ドル（USD）のTTMレートを確認し、1米ドルあたりの円レートを入力してください。"
            "使用する基準日は経理の運用に合わせてください。"
        )

    run_clicked = st.button("Excelを作成", type="primary")

    if run_clicked:
        st.session_state.pop("last_output", None)
        if uploaded_file is None:
            st.error("CSVファイルをアップロードしてください。")
            return

        rate_val = _parse_rate(raw_rate)
        if rate_val is None:
            st.error("TTMレート（1米ドル＝何円）に0より大きい数値を入力してください。")
            return

        try:
            raw_bytes = uploaded_file.getvalue()
            csv_result = load_and_validate_csv(raw_bytes)
        except ValueError as exc:
            st.error(f"CSV読み込みエラー: {exc}")
            return

        proc_result = process_transactions(
            csv_result=csv_result,
            target_year=target_year,
            target_month=target_month,
            rate=rate_val,
        )

        excel_bytes: Optional[bytes] = None
        if proc_result.can_export:
            excel_bytes = build_excel_bytes(proc_result)

        st.session_state["last_output"] = {
            "filename": f"アメリカAmazon消込確認用_{target_year}年{target_month:02d}月.xlsx",
            "proc_result": proc_result,
            "excel_bytes": excel_bytes,
            "encoding": csv_result.encoding,
            "header_row": csv_result.header_row_number,
        }

    saved = st.session_state.get("last_output")
    if saved is None:
        return

    proc_result: ProcessResult = saved["proc_result"]
    excel_bytes: Optional[bytes] = saved["excel_bytes"]

    st.divider()

    # Errors & Unknown transaction types (block export)
    if proc_result.issues:
        st.error("検証エラーが見つかったため、Excel出力を停止しました。該当行と理由を確認してください。")
        issue_df = pd.DataFrame(
            [
                {
                    "CSV行": i.csv_row_number if i.csv_row_number is not None else "-",
                    "注文番号": i.order_id,
                    "取引種類": i.transaction_type,
                    "支払確定日": i.raw_release_date,
                    "理由": i.reason,
                }
                for i in proc_result.issues
            ]
        )
        st.dataframe(issue_df, use_container_width=True, hide_index=True)

    if proc_result.unknown_type_rows:
        st.error(
            "対象月に未対応（未知）の取引種類が含まれているため、Excel出力を停止しました。"
            "内容を確認してください。"
        )
        unk_df = pd.DataFrame(
            [
                {
                    "CSV行": r.csv_row_number,
                    "支払確定日(JST)": r.release_dt_jst.strftime("%Y-%m-%d %H:%M:%S"),
                    "状態": r.transaction_status,
                    "取引種類(type)": r.transaction_type,
                    "注文番号": r.order_id,
                    "決済ID": r.settlement_id,
                    "商品の詳細": r.description,
                    "商品価格合計(USD)": str(r.amounts.get("product sales", "")),
                    "合計(USD)": str(r.amounts.get("total", "")),
                }
                for r in proc_result.unknown_type_rows
            ]
        )
        st.dataframe(unk_df, use_container_width=True, hide_index=True)

    # Summary metrics
    st.subheader(f"4. 処理結果サマリー（{proc_result.target_year}年{proc_result.target_month}月 / JST支払確定日基準）")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("上段出力明細件数", f"{len(proc_result.output_items)} 件")
    m2.metric("商品価格合計 (USD)", f"{proc_result.total_product_sales_usd:,.2f} USD")
    m3.metric("合計 (USD)", f"{proc_result.total_usd:,.2f} USD")
    m4.metric("P列合計 (円・四捨五入後)", f"{proc_result.total_yen_rounded:,} 円")

    if proc_result.type_breakdown:
        breakdown_df = pd.DataFrame(
            [
                {
                    "取引種類": label,
                    "件数": cnt,
                    "商品価格合計 (USD)": f"{ps:,.2f}",
                    "合計 (USD)": f"{tot:,.2f}",
                }
                for label, (cnt, ps, tot) in proc_result.type_breakdown.items()
            ]
        )
        st.dataframe(breakdown_df, use_container_width=True, hide_index=True)

    if excel_bytes is not None:
        if len(proc_result.output_items) == 0:
            st.info(
                "このCSVの範囲では出力対象取引なし（検証エラー・未対応取引がないため、下段の手入力欄を備えたExcelを出力できます。）"
            )
        else:
            st.success("検証を通過しました。下のボタンからExcelをダウンロードし、下段を手入力してください。")
        st.download_button(
            label="5. Excelをダウンロード",
            data=excel_bytes,
            file_name=saved["filename"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

    # Output detail preview
    if proc_result.output_items:
        with st.expander(f"出力明細の確認表示（{len(proc_result.output_items)}件）", expanded=True):
            detail_df = pd.DataFrame(
                [
                    {
                        "日付(JST)": item.release_date.strftime("%Y-%m-%d"),
                        "トランザクションの種類": item.transaction_type_jp,
                        "注文番号": str(item.order_id),
                        "決済ID": str(item.settlement_id),
                        "商品の詳細": item.description,
                        "商品価格合計(USD)": float(item.product_sales),
                        "プロモーション割引合計": float(item.promotional_rebates),
                        "Amazon手数料": float(item.amazon_fees),
                        "その他": float(item.other),
                        "合計(USD)": float(item.total_usd),
                        "円換算(四捨五入前)": float(item.yen_raw),
                        "円換算(四捨五入後)": item.yen_rounded,
                    }
                    for item in proc_result.output_items
                ]
            )
            st.dataframe(detail_df, use_container_width=True, hide_index=True)

    # Excluded / Deferred / Out-of-month summary
    with st.expander("出力対象外・確認情報", expanded=True):
        st.write(
            f"- 対象月外の取引（JST支払確定日が {proc_result.target_year}年{proc_result.target_month}月 以外）："
            f"**{proc_result.out_of_month_count} 件**"
        )
        st.write(
            f"- 対象月内の Deferred（未確定・対象外）："
            f"**{len(proc_result.deferred_in_month_rows)} 件**"
        )
        st.write(
            f"- 税額調整・差引0（Order_Retrocharge / 上段から除外）："
            f"**{len(proc_result.tax_adjustment_zero_rows)} 件**"
        )
        if proc_result.tax_adjustment_zero_rows:
            tax_adj_df = pd.DataFrame(
                [
                    {
                        "CSV行": r.csv_row_number,
                        "支払確定日(JST)": r.release_dt_jst.strftime("%Y-%m-%d %H:%M:%S"),
                        "状態": r.transaction_status,
                        "区分": "税額調整・差引0",
                        "注文番号": r.order_id,
                        "商品の詳細": r.description,
                        "商品売上税": str(r.amounts.get("product sales tax", "")),
                        "マーケットプレイス源泉徴収税": str(r.amounts.get("marketplace withheld tax", "")),
                        "合計(USD)": str(r.amounts.get("total", "")),
                    }
                    for r in proc_result.tax_adjustment_zero_rows
                ]
            )
            st.dataframe(tax_adj_df, use_container_width=True, hide_index=True)
        if proc_result.deferred_in_month_rows:
            def_df = pd.DataFrame(
                [
                    {
                        "CSV行": r.csv_row_number,
                        "支払確定日(JST)": r.release_dt_jst.strftime("%Y-%m-%d %H:%M:%S"),
                        "取引種類": r.transaction_type,
                        "注文番号": r.order_id,
                        "商品の詳細": r.description,
                        "商品価格合計(USD)": str(r.amounts.get("product sales", "")),
                        "合計(USD)": str(r.amounts.get("total", "")),
                    }
                    for r in proc_result.deferred_in_month_rows
                ]
            )
            st.dataframe(def_df, use_container_width=True, hide_index=True)

        if proc_result.excluded_summaries:
            st.write("対象月内の既知の対象外取引（上段には含めません）：")
            exc_df = pd.DataFrame(
                [
                    {
                        "取引種類 (type)": e.transaction_type,
                        "区分": e.label,
                        "件数": e.count,
                        "商品価格合計 (USD)": f"{e.product_sales_sum:,.2f}",
                        "合計 (USD)": f"{e.total_usd_sum:,.2f}",
                    }
                    for e in proc_result.excluded_summaries
                ]
            )
            st.dataframe(exc_df, use_container_width=True, hide_index=True)
        else:
            st.write("- 対象月内の既知の対象外取引：0 件")


if __name__ == "__main__":
    main()
