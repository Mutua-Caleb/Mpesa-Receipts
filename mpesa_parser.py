"""Parse M-PESA SMS exports and create a detailed Excel cash-flow workbook.

Recognised activity includes money sent/received, pay-bill and till payments,
cash withdrawals/deposits, airtime, ZIIDI transfers, and balance enquiries.
Failed or cancelled attempts are kept separately and excluded from cash flow.
"""

from __future__ import annotations

import argparse
import os
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd


TRANSACTION_ID_PATTERN = re.compile(
    r"^(?P<id>[A-Z0-9]{10})\s+Confirmed\.\s*(?P<body>.*)$", re.IGNORECASE
)
MONEY_PATTERN = r"Ksh\s*(?P<amount>[\d,]+(?:\.\d{2})?)"
DATE_TIME_PATTERN = (
    r"(?P<date>\d{1,2}/\d{1,2}/\d{2,4})"
    r"(?:\s+at)?\s+(?P<time>\d{1,2}:\d{2}\s*[AP]M)"
)

SEND_OR_PAY_PATTERN = re.compile(
    MONEY_PATTERN
    + r"\s+(?P<verb>sent\s+to|paid\s+to)\s+(?P<details>.+?)\s*\.?\s+on\s+"
    + DATE_TIME_PATTERN,
    re.IGNORECASE,
)
RECEIVED_PATTERN = re.compile(
    r"(?:You\s+have\s+)?received\s+"
    + MONEY_PATTERN
    + r"\s+from\s+(?P<details>.+?)\s+on\s+"
    + DATE_TIME_PATTERN,
    re.IGNORECASE,
)
WITHDRAWAL_PATTERN = re.compile(
    r"on\s+"
    + DATE_TIME_PATTERN
    + r"\s*Withdraw\s+"
    + MONEY_PATTERN
    + r"\s+from\s+(?P<details>.+?)(?=\s+New\s+M-PESA\s+balance|$)",
    re.IGNORECASE,
)
DEPOSIT_PATTERN = re.compile(
    MONEY_PATTERN
    + r"\s+(?:deposited\s+(?:to|into)\s+(?:your\s+)?M-PESA(?:\s+account)?"
    r"|paid\s+in\s+to\s+M-PESA)\s+by\s+(?P<details>.+?)\s+on\s+"
    + DATE_TIME_PATTERN,
    re.IGNORECASE,
)
AIRTIME_PATTERN = re.compile(
    MONEY_PATTERN
    + r"(?:\s+of)?\s+airtime\s+(?:purchased|bought)"
    r"(?:\s+for\s+(?P<details>.+?))?\s+on\s+"
    + DATE_TIME_PATTERN,
    re.IGNORECASE,
)
BALANCE_ENQUIRY_PATTERN = re.compile(
    r"account\s+balance\s+was:.*?Ksh\s*(?P<balance>[\d,]+(?:\.\d{2})?)\s+on\s+"
    + DATE_TIME_PATTERN,
    re.IGNORECASE,
)

NEW_BALANCE_PATTERN = re.compile(
    r"New\s+M-PESA\s+balance\s+is\s+Ksh\s*([\d,]+(?:\.\d{2})?)", re.IGNORECASE
)
TRANSACTION_COST_PATTERN = re.compile(
    r"Transaction\s+cost,?\s*Ksh\s*([\d,]+(?:\.\d{2})?)", re.IGNORECASE
)
ACCOUNT_REFERENCE_PATTERN = re.compile(
    r"^(?P<party>.+?)\s+for\s+account\s+(?P<reference>.+)$", re.IGNORECASE
)
AGENT_PATTERN = re.compile(r"^(?P<number>\d{5,8})\s*-\s*(?P<party>.+)$")
PHONE_PATTERN = re.compile(r"^(?P<party>.*?)\s+(?P<phone>(?:\d{10}|\d{4}\*{3}\d{3}))$")
NON_COMPLETED_PATTERN = re.compile(
    r"^(?:Failed\.|You\s+have\s+cancelled|Transaction\s+(?:failed|cancelled))",
    re.IGNORECASE,
)

VISIBLE_COLUMNS = [
    "Day of the Week",
    "Date Paid",
    "Number",
    "Payee",
    "Account",
    "Amount",
    "Memo",
    "Class",
    "Time",
    "Transaction Type",
    "Direction",
    "Phone / Agent Number",
    "Reference",
    "Transaction Cost",
    "Money In",
    "Money Out",
    "Total Debit",
    "Net M-PESA Change",
    "Balance After",
    "Internal Transfer",
    "Raw Message",
]


def normalise_whitespace(value: str) -> str:
    """Collapse spaces, including non-breaking spaces from phone exports."""
    return " ".join(value.replace("\u00a0", " ").replace("\u202f", " ").split())


def money(value: str | None) -> float:
    """Convert an M-PESA amount such as '6,250.00' to a float."""
    return float(value.replace(",", "")) if value else 0.0


def parse_timestamp(date_text: str, time_text: str) -> datetime:
    """Parse M-PESA's day/month/year and 12-hour time format."""
    year_format = "%Y" if len(date_text.rsplit("/", 1)[-1]) == 4 else "%y"
    return datetime.strptime(
        f"{date_text} {normalise_whitespace(time_text).upper()}",
        f"%d/%m/{year_format} %I:%M %p",
    )


def split_party_details(details: str) -> tuple[str, str, str]:
    """Return counterparty, phone/agent number, and account reference."""
    details = normalise_whitespace(details).strip(" .")
    reference = ""

    reference_match = ACCOUNT_REFERENCE_PATTERN.match(details)
    if reference_match:
        details = reference_match.group("party").strip(" .")
        reference = reference_match.group("reference").strip(" .")

    agent_match = AGENT_PATTERN.match(details)
    if agent_match:
        return agent_match.group("party").strip(" ."), agent_match.group("number"), reference

    phone_match = PHONE_PATTERN.match(details)
    if phone_match:
        return phone_match.group("party").strip(" ."), phone_match.group("phone"), reference

    return details, "", reference


def classify_outgoing(verb: str, party: str, reference: str) -> tuple[str, bool]:
    """Classify sent/paid messages while keeping ZIIDI transfers separate."""
    if party.casefold() == "ziidi":
        return "Transfer to ZIIDI", True
    if verb.casefold().startswith("paid"):
        return "Buy Goods / Till", False
    if reference:
        return "Pay Bill", False
    return "Send Money", False


def build_record(
    *,
    transaction_id: str,
    timestamp: datetime,
    transaction_type: str,
    direction: str,
    amount: float,
    party: str,
    phone_or_agent: str,
    reference: str,
    fee: float,
    balance_after: float | None,
    internal_transfer: bool,
    raw_message: str,
    source_order: int,
) -> dict[str, Any]:
    """Build one row and calculate its effect on the M-PESA balance."""
    money_in = amount if direction == "In" else 0.0
    money_out = amount if direction == "Out" else 0.0
    total_debit = money_out + fee
    net_change = money_in - total_debit
    memo = transaction_type + (f"; reference {reference}" if reference else "")

    return {
        "Day of the Week": timestamp.strftime("%A"),
        "Date Paid": timestamp,
        "Number": transaction_id,
        "Payee": party,
        "Account": "",
        "Amount": amount,
        "Memo": memo,
        "Class": "",
        "Time": timestamp,
        "Transaction Type": transaction_type,
        "Direction": direction,
        "Phone / Agent Number": phone_or_agent,
        "Reference": reference,
        "Transaction Cost": fee,
        "Money In": money_in,
        "Money Out": money_out,
        "Total Debit": total_debit,
        "Net M-PESA Change": net_change,
        "Balance After": balance_after,
        "Internal Transfer": "Yes" if internal_transfer else "No",
        "Raw Message": raw_message,
        "_Timestamp": timestamp,
        "_Source Order": source_order,
    }


def parse_confirmed_message(
    transaction_id: str, body: str, raw_message: str, source_order: int
) -> dict[str, Any] | None:
    """Parse one confirmed M-PESA message; return None for unknown formats."""
    fee_match = TRANSACTION_COST_PATTERN.search(body)
    fee = money(fee_match.group(1)) if fee_match else 0.0
    balance_match = NEW_BALANCE_PATTERN.search(body)
    balance_after = money(balance_match.group(1)) if balance_match else None

    match = WITHDRAWAL_PATTERN.search(body)
    if match:
        party, phone_or_agent, reference = split_party_details(match.group("details"))
        return build_record(
            transaction_id=transaction_id,
            timestamp=parse_timestamp(match.group("date"), match.group("time")),
            transaction_type="Cash Withdrawal",
            direction="Out",
            amount=money(match.group("amount")),
            party=party,
            phone_or_agent=phone_or_agent,
            reference=reference,
            fee=fee,
            balance_after=balance_after,
            internal_transfer=False,
            raw_message=raw_message,
            source_order=source_order,
        )

    match = RECEIVED_PATTERN.search(body)
    if match:
        party, phone_or_agent, reference = split_party_details(match.group("details"))
        from_ziidi = party.casefold() == "ziidi"
        return build_record(
            transaction_id=transaction_id,
            timestamp=parse_timestamp(match.group("date"), match.group("time")),
            transaction_type="Transfer from ZIIDI" if from_ziidi else "Money Received",
            direction="In",
            amount=money(match.group("amount")),
            party=party,
            phone_or_agent=phone_or_agent,
            reference=reference,
            fee=fee,
            balance_after=balance_after,
            internal_transfer=from_ziidi,
            raw_message=raw_message,
            source_order=source_order,
        )

    match = DEPOSIT_PATTERN.search(body)
    if match:
        party, phone_or_agent, reference = split_party_details(match.group("details"))
        return build_record(
            transaction_id=transaction_id,
            timestamp=parse_timestamp(match.group("date"), match.group("time")),
            transaction_type="Cash Deposit",
            direction="In",
            amount=money(match.group("amount")),
            party=party,
            phone_or_agent=phone_or_agent,
            reference=reference,
            fee=fee,
            balance_after=balance_after,
            internal_transfer=False,
            raw_message=raw_message,
            source_order=source_order,
        )

    match = AIRTIME_PATTERN.search(body)
    if match:
        party, phone_or_agent, reference = split_party_details(
            match.group("details") or "Safaricom Airtime"
        )
        return build_record(
            transaction_id=transaction_id,
            timestamp=parse_timestamp(match.group("date"), match.group("time")),
            transaction_type="Airtime Purchase",
            direction="Out",
            amount=money(match.group("amount")),
            party=party,
            phone_or_agent=phone_or_agent,
            reference=reference,
            fee=fee,
            balance_after=balance_after,
            internal_transfer=False,
            raw_message=raw_message,
            source_order=source_order,
        )

    match = SEND_OR_PAY_PATTERN.search(body)
    if match:
        party, phone_or_agent, reference = split_party_details(match.group("details"))
        transaction_type, internal_transfer = classify_outgoing(
            match.group("verb"), party, reference
        )
        return build_record(
            transaction_id=transaction_id,
            timestamp=parse_timestamp(match.group("date"), match.group("time")),
            transaction_type=transaction_type,
            direction="Out",
            amount=money(match.group("amount")),
            party=party,
            phone_or_agent=phone_or_agent,
            reference=reference,
            fee=fee,
            balance_after=balance_after,
            internal_transfer=internal_transfer,
            raw_message=raw_message,
            source_order=source_order,
        )

    match = BALANCE_ENQUIRY_PATTERN.search(body)
    if match:
        return build_record(
            transaction_id=transaction_id,
            timestamp=parse_timestamp(match.group("date"), match.group("time")),
            transaction_type="Balance Enquiry",
            direction="Information",
            amount=0.0,
            party="M-PESA",
            phone_or_agent="",
            reference="",
            fee=fee,
            balance_after=money(match.group("balance")),
            internal_transfer=False,
            raw_message=raw_message,
            source_order=source_order,
        )

    return None


def parse_transactions(
    text: str,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Return parsed activity, unparsed confirmed messages, and failed attempts."""
    records: list[dict[str, Any]] = []
    unparsed: list[dict[str, Any]] = []
    non_completed: list[dict[str, Any]] = []

    for source_order, raw_line in enumerate(text.splitlines(), start=1):
        line = normalise_whitespace(raw_line)
        if not line:
            continue

        confirmed_match = TRANSACTION_ID_PATTERN.match(line)
        if confirmed_match:
            record = parse_confirmed_message(
                confirmed_match.group("id").upper(),
                confirmed_match.group("body"),
                line,
                source_order,
            )
            if record is None:
                unparsed.append(
                    {
                        "Number": confirmed_match.group("id").upper(),
                        "Reason": "Confirmed format not yet recognised",
                        "Raw Message": line,
                    }
                )
            else:
                records.append(record)
            continue

        if NON_COMPLETED_PATTERN.match(line):
            status = "Failed" if line.casefold().startswith("failed") else "Cancelled"
            non_completed.append({"Status": status, "Raw Message": line})

    activity = pd.DataFrame(records)
    if activity.empty:
        activity = pd.DataFrame(columns=VISIBLE_COLUMNS + ["_Timestamp", "_Source Order"])
    else:
        activity = activity.sort_values(
            ["_Timestamp", "_Source Order"], kind="stable"
        ).reset_index(drop=True)

    return (
        activity,
        pd.DataFrame(unparsed, columns=["Number", "Reason", "Raw Message"]),
        pd.DataFrame(non_completed, columns=["Status", "Raw Message"]),
    )


def create_summary(activity: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Create overall, transaction-type, and daily cash-flow summaries."""
    financial = activity[activity["Direction"].isin(["In", "Out"])].copy()
    external = financial[financial["Internal Transfer"] == "No"]
    internal = financial[financial["Internal Transfer"] == "Yes"]

    if financial.empty:
        overall_rows = [
            ("Confirmed activity records", len(activity)),
            ("Completed money movements", 0),
            ("Total money into M-PESA", 0.0),
            ("Total money out (before fees)", 0.0),
            ("Transaction charges", 0.0),
            ("Total deducted from M-PESA", 0.0),
            ("Net M-PESA movement", 0.0),
        ]
    else:
        financial = financial.sort_values(["_Timestamp", "_Source Order"])
        first_row = financial.iloc[0]
        last_row = financial.iloc[-1]
        opening_balance = (
            first_row["Balance After"] - first_row["Net M-PESA Change"]
            if pd.notna(first_row["Balance After"])
            else None
        )
        closing_balance = (
            float(last_row["Balance After"])
            if pd.notna(last_row["Balance After"])
            else None
        )
        calculated_closing = (
            opening_balance + financial["Net M-PESA Change"].sum()
            if opening_balance is not None
            else None
        )
        reconciliation_difference = (
            closing_balance - calculated_closing
            if closing_balance is not None and calculated_closing is not None
            else None
        )
        if reconciliation_difference is not None and abs(reconciliation_difference) < 0.005:
            reconciliation_difference = 0.0
        overall_rows = [
            ("Period start", financial["_Timestamp"].min()),
            ("Period end", financial["_Timestamp"].max()),
            ("Confirmed activity records", len(activity)),
            ("Completed money movements", len(financial)),
            ("External money received/deposited", external["Money In"].sum()),
            ("Money moved from ZIIDI to M-PESA", internal["Money In"].sum()),
            ("Total money into M-PESA", financial["Money In"].sum()),
            ("External payments/withdrawals", external["Money Out"].sum()),
            ("Money moved from M-PESA to ZIIDI", internal["Money Out"].sum()),
            ("Total money out (before fees)", financial["Money Out"].sum()),
            ("Transaction charges", financial["Transaction Cost"].sum()),
            ("Total deducted from M-PESA", financial["Total Debit"].sum()),
            ("Net M-PESA movement", financial["Net M-PESA Change"].sum()),
            ("Estimated opening balance", opening_balance),
            ("Latest recorded balance", closing_balance),
            ("Balance reconciliation difference", reconciliation_difference),
        ]

    overall = pd.DataFrame(overall_rows, columns=["Metric", "Value"])

    if financial.empty:
        by_type = pd.DataFrame(
            columns=[
                "Transaction Type", "Count", "Amount", "Fees", "Money In",
                "Money Out", "Total Debit", "Net Change",
            ]
        )
        daily = pd.DataFrame(
            columns=["Date", "Money In", "Money Out", "Fees", "Net Change"]
        )
    else:
        by_type = (
            financial.groupby("Transaction Type", as_index=False, sort=True)
            .agg(
                Count=("Number", "count"),
                Amount=("Amount", "sum"),
                Fees=("Transaction Cost", "sum"),
                **{
                    "Money In": ("Money In", "sum"),
                    "Money Out": ("Money Out", "sum"),
                    "Total Debit": ("Total Debit", "sum"),
                    "Net Change": ("Net M-PESA Change", "sum"),
                },
            )
        )
        daily_source = financial.assign(Date=financial["_Timestamp"].dt.normalize())
        daily = (
            daily_source.groupby("Date", as_index=False, sort=True)
            .agg(
                **{
                    "Money In": ("Money In", "sum"),
                    "Money Out": ("Money Out", "sum"),
                    "Fees": ("Transaction Cost", "sum"),
                    "Net Change": ("Net M-PESA Change", "sum"),
                }
            )
        )

    return overall, by_type, daily


def add_table_if_rows(
    sheet: Any,
    frame: pd.DataFrame,
    start_row: int,
    start_col: int,
    name: str,
    style: str = "Table Style Medium 2",
) -> None:
    """Turn a populated dataframe range into an Excel table."""
    if frame.empty:
        return
    sheet.add_table(
        start_row,
        start_col,
        start_row + len(frame),
        start_col + len(frame.columns) - 1,
        {
            "name": name,
            "style": style,
            "columns": [{"header": column} for column in frame.columns],
        },
    )


def write_excel(
    activity: pd.DataFrame,
    unparsed: pd.DataFrame,
    non_completed: pd.DataFrame,
    output_path: Path,
) -> None:
    """Write a formatted workbook with activity, summaries, and quality checks."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    overall, by_type, daily = create_summary(activity)
    export_activity = activity[VISIBLE_COLUMNS].copy()

    with pd.ExcelWriter(
        output_path,
        engine="xlsxwriter",
        datetime_format="dd/mm/yyyy hh:mm AM/PM",
        date_format="dd/mm/yyyy",
    ) as writer:
        workbook = writer.book
        title_format = workbook.add_format(
            {
                "bold": True, "font_size": 18, "font_color": "#FFFFFF",
                "bg_color": "#1F4E78", "align": "left", "valign": "vcenter",
            }
        )
        section_format = workbook.add_format(
            {"bold": True, "font_size": 12, "font_color": "#FFFFFF", "bg_color": "#2F75B5"}
        )
        note_format = workbook.add_format(
            {"font_color": "#595959", "italic": True, "text_wrap": True}
        )
        currency_format = workbook.add_format(
            {"num_format": '"Ksh "#,##0.00;[Red]-"Ksh "#,##0.00'}
        )
        date_format = workbook.add_format({"num_format": "dd/mm/yyyy"})
        datetime_format = workbook.add_format({"num_format": "dd/mm/yyyy hh:mm AM/PM"})
        time_format = workbook.add_format({"num_format": "hh:mm AM/PM"})
        integer_format = workbook.add_format({"num_format": "#,##0"})
        green_format = workbook.add_format({"font_color": "#008000"})
        red_format = workbook.add_format({"font_color": "#C00000"})

        export_activity.to_excel(writer, sheet_name="Transactions", index=False)
        transactions_sheet = writer.sheets["Transactions"]
        transactions_sheet.freeze_panes(1, 0)
        transactions_sheet.set_zoom(90)
        transactions_sheet.set_default_row(18)
        add_table_if_rows(transactions_sheet, export_activity, 0, 0, "MpesaTransactions")

        column_widths = {
            "A:A": 18, "B:B": 13, "C:C": 14, "D:D": 28, "E:E": 18,
            "F:F": 14, "G:G": 31, "H:H": 15, "I:I": 12, "J:J": 23,
            "K:K": 12, "L:L": 22, "M:M": 21, "N:S": 18, "T:T": 17, "U:U": 85,
        }
        for columns, width in column_widths.items():
            transactions_sheet.set_column(columns, width)
        transactions_sheet.set_column("B:B", 13, date_format)
        transactions_sheet.set_column("I:I", 12, time_format)
        transactions_sheet.set_column("F:F", 14, currency_format)
        transactions_sheet.set_column("N:S", 18, currency_format)
        transactions_sheet.set_column("U:U", 85, None, {"hidden": True})
        for excel_row, timestamp in enumerate(activity["_Timestamp"], start=1):
            transactions_sheet.write_datetime(excel_row, 1, timestamp, date_format)
            transactions_sheet.write_datetime(excel_row, 8, timestamp, time_format)
        transactions_sheet.conditional_format(
            1, 14, max(len(export_activity), 1), 14,
            {"type": "cell", "criteria": ">", "value": 0, "format": green_format},
        )
        transactions_sheet.conditional_format(
            1, 17, max(len(export_activity), 1), 17,
            {"type": "cell", "criteria": "<", "value": 0, "format": red_format},
        )

        summary_sheet = workbook.add_worksheet("Summary")
        writer.sheets["Summary"] = summary_sheet
        summary_sheet.hide_gridlines(2)
        summary_sheet.set_zoom(95)
        summary_sheet.set_row(0, 30)
        summary_sheet.merge_range("A1:H1", "M-PESA Cash-Flow Summary", title_format)
        summary_sheet.merge_range(
            "A2:H2",
            "Money In and Money Out are principal amounts. Transaction charges are separate; Total Debit includes principal and fees.",
            note_format,
        )
        summary_sheet.write("A4", "Overall position", section_format)
        overall.to_excel(writer, sheet_name="Summary", startrow=4, startcol=0, index=False)
        add_table_if_rows(summary_sheet, overall, 4, 0, "OverallSummary")

        type_start_row = 5 + len(overall) + 2
        summary_sheet.write(type_start_row - 1, 0, "Breakdown by transaction type", section_format)
        by_type.to_excel(
            writer, sheet_name="Summary", startrow=type_start_row, startcol=0, index=False
        )
        add_table_if_rows(
            summary_sheet, by_type, type_start_row, 0, "TypeSummary", "Table Style Medium 4"
        )

        daily_start_row = type_start_row + len(by_type) + 3
        summary_sheet.write(daily_start_row - 1, 0, "Daily cash flow", section_format)
        daily.to_excel(
            writer, sheet_name="Summary", startrow=daily_start_row, startcol=0, index=False
        )
        add_table_if_rows(
            summary_sheet, daily, daily_start_row, 0, "DailySummary", "Table Style Medium 9"
        )

        summary_sheet.set_column("A:A", 40)
        summary_sheet.set_column("B:B", 22, currency_format)
        summary_sheet.set_column("C:H", 18, currency_format)

        for row_index, metric in enumerate(overall["Metric"], start=5):
            value = overall.iloc[row_index - 5]["Value"]
            if metric in {"Period start", "Period end"}:
                summary_sheet.write_datetime(row_index, 1, value, datetime_format)
            elif metric in {"Confirmed activity records", "Completed money movements"}:
                summary_sheet.write_number(row_index, 1, int(value), integer_format)

        for offset, row in by_type.reset_index(drop=True).iterrows():
            summary_sheet.write_number(type_start_row + 1 + offset, 1, int(row["Count"]), integer_format)

        for offset, timestamp in enumerate(daily["Date"], start=1):
            summary_sheet.write_datetime(daily_start_row + offset, 0, timestamp, date_format)

        if not by_type.empty:
            chart = workbook.add_chart({"type": "column"})
            chart.add_series(
                {
                    "name": "Money In",
                    "categories": ["Summary", type_start_row + 1, 0, type_start_row + len(by_type), 0],
                    "values": ["Summary", type_start_row + 1, 4, type_start_row + len(by_type), 4],
                    "fill": {"color": "#70AD47"},
                }
            )
            chart.add_series(
                {
                    "name": "Money Out",
                    "categories": ["Summary", type_start_row + 1, 0, type_start_row + len(by_type), 0],
                    "values": ["Summary", type_start_row + 1, 5, type_start_row + len(by_type), 5],
                    "fill": {"color": "#ED7D31"},
                }
            )
            chart.set_title({"name": "Money In vs Money Out by Type"})
            chart.set_y_axis({"name": "Kenya shillings", "num_format": "#,##0"})
            chart.set_legend({"position": "bottom"})
            chart.set_style(10)
            summary_sheet.insert_chart("J4", chart, {"x_scale": 1.45, "y_scale": 1.25})

        unparsed.to_excel(writer, sheet_name="Unparsed Confirmed", index=False)
        unparsed_sheet = writer.sheets["Unparsed Confirmed"]
        unparsed_sheet.freeze_panes(1, 0)
        unparsed_sheet.set_column("A:A", 15)
        unparsed_sheet.set_column("B:B", 34)
        unparsed_sheet.set_column("C:C", 100)
        add_table_if_rows(unparsed_sheet, unparsed, 0, 0, "UnparsedConfirmed")

        non_completed.to_excel(writer, sheet_name="Failed or Cancelled", index=False)
        failed_sheet = writer.sheets["Failed or Cancelled"]
        failed_sheet.freeze_panes(1, 0)
        failed_sheet.set_column("A:A", 15)
        failed_sheet.set_column("B:B", 110)
        add_table_if_rows(failed_sheet, non_completed, 0, 0, "NonCompleted")


def build_output_filename(now: datetime | None = None) -> str:
    """Return a timestamped filename such as 4Nov26_18-19-05_Mpesa_full_picture.xlsx."""
    current = now or datetime.now()
    date_part = f"{current.day}{current.strftime('%b%y')}"
    time_part = current.strftime("%H-%M-%S")
    return f"{date_part}_{time_part}_Mpesa_full_picture.xlsx"


def open_file(path: Path) -> None:
    """Open the generated workbook in the default spreadsheet application."""
    resolved = path.resolve()
    if os.name == "nt":
        os.startfile(resolved)
    elif sys.platform == "darwin":
        subprocess.run(["open", str(resolved)], check=False)
    else:
        subprocess.run(["xdg-open", str(resolved)], check=False)


def main() -> None:
    parser = argparse.ArgumentParser(
        description=(
            "Extract M-PESA activity, including cash withdrawals, and export a "
            "detailed Excel cash-flow workbook."
        )
    )
    parser.add_argument("--input", default="mpesa_log.txt", help="Path to source text file")
    parser.add_argument(
        "--output",
        default=None,
        help="Path to output Excel workbook or destination folder (defaults to timestamped filename)",
    )
    parser.add_argument(
        "--no-open",
        action="store_true",
        help="Do not automatically open the Excel file after saving",
    )
    args = parser.parse_args()

    default_name = build_output_filename()
    if args.output is None:
        output_path = Path(default_name)
    else:
        candidate = Path(args.output)
        output_path = candidate / default_name if candidate.is_dir() else candidate

    text = Path(args.input).read_text(encoding="utf-8")
    activity, unparsed, non_completed = parse_transactions(text)
    write_excel(activity, unparsed, non_completed, output_path)

    financial_count = int(activity["Direction"].isin(["In", "Out"]).sum())
    withdrawal_count = int((activity["Transaction Type"] == "Cash Withdrawal").sum())
    print(f"Created {output_path}")
    print(f"  Confirmed activity records: {len(activity)}")
    print(f"  Completed money movements: {financial_count}")
    print(f"  Cash withdrawals: {withdrawal_count}")
    print(f"  Unparsed confirmed messages: {len(unparsed)}")
    print(f"  Failed/cancelled attempts recorded separately: {len(non_completed)}")

    if not args.no_open:
        open_file(output_path)


if __name__ == "__main__":
    main()
