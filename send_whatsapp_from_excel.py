#!/usr/bin/env python3
"""Send WhatsApp messages using numbers read from an Excel file.

This tool supports two messaging modes:
1) Existing message column in Excel (via --message-column)
2) Message template generated from row fields (via --message-template)
"""

from __future__ import annotations

import argparse
import csv
import re
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd
import pywhatkit


@dataclass
class SendResult:
    row_number: int
    number: str
    status: str
    error: str = ""


class SafeDict(dict):
    """Format dict that leaves unknown placeholders unchanged."""

    def __missing__(self, key: str) -> str:
        return "{" + key + "}"


def normalize_phone(value: Any) -> str:
    """Keep digits only, to create +<countrycode><number> format later."""
    if pd.isna(value):
        return ""
    return re.sub(r"\D", "", str(value))


def normalize_record(raw_row: dict[str, Any]) -> dict[str, str]:
    """Normalize row values for placeholder-based templating."""
    normalized: dict[str, str] = {}
    for key, value in raw_row.items():
        if pd.isna(value):
            normalized[key] = ""
        else:
            normalized[key] = str(value).strip()
    return normalized


def load_rows(excel_path: Path, sheet_name: str | int = 0) -> pd.DataFrame:
    """Load rows from the given sheet."""
    return pd.read_excel(excel_path, sheet_name=sheet_name)


def validate_columns(df: pd.DataFrame, number_column: str, message_column: str | None) -> None:
    """Ensure required columns exist in the Excel file."""
    missing: list[str] = []
    if number_column not in df.columns:
        missing.append(number_column)
    if message_column and message_column not in df.columns:
        missing.append(message_column)
    if missing:
        raise ValueError(f"Missing required column(s): {', '.join(missing)}")


def build_message(row_data: dict[str, str], message_column: str | None, message_template: str | None) -> str:
    """Build outgoing message text using column or template mode."""
    if message_column:
        return row_data.get(message_column, "").strip()
    if message_template:
        return message_template.format_map(SafeDict(row_data)).strip()
    raise ValueError("Either --message-column or --message-template must be provided.")


def write_results(results: list[SendResult], output_path: Path) -> None:
    """Write send status rows to a CSV report."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8") as file:
        writer = csv.DictWriter(file, fieldnames=["row_number", "number", "status", "error"])
        writer.writeheader()
        for item in results:
            writer.writerow(
                {
                    "row_number": item.row_number,
                    "number": item.number,
                    "status": item.status,
                    "error": item.error,
                }
            )


def send_messages(
    df: pd.DataFrame,
    number_column: str,
    message_column: str | None,
    message_template: str | None,
    wait_time: int,
    close_tab: bool,
    gap_seconds: int,
    dry_run: bool,
    max_messages: int | None,
    result_path: Path,
) -> None:
    """Send each row's message to the corresponding WhatsApp number."""
    records = df.to_dict(orient="records")
    if max_messages is not None:
        records = records[:max_messages]

    if not records:
        print("No rows found. Nothing to send.")
        return

    results: list[SendResult] = []
    print(f"Processing {len(records)} row(s)...")

    for idx, record in enumerate(records, start=1):
        row_data = normalize_record(record)
        number = normalize_phone(row_data.get(number_column, ""))
        message = build_message(row_data, message_column, message_template)

        if not number:
            error = f"Missing/invalid number in column: {number_column}"
            print(f"[{idx}/{len(records)}] Skipped: {error}")
            results.append(SendResult(row_number=idx, number="", status="skipped", error=error))
            continue

        if not message:
            error = "Message is empty after processing"
            print(f"[{idx}/{len(records)}] Skipped +{number}: {error}")
            results.append(SendResult(row_number=idx, number=number, status="skipped", error=error))
            continue

        if dry_run:
            preview = message.replace("\n", " ")[:70]
            print(f"[{idx}/{len(records)}] DRY-RUN +{number}: {preview}")
            results.append(SendResult(row_number=idx, number=number, status="dry_run"))
            continue

        try:
            print(f"[{idx}/{len(records)}] Sending to +{number}...")
            pywhatkit.sendwhatmsg_instantly(
                phone_no=f"+{number}",
                message=message,
                wait_time=wait_time,
                tab_close=close_tab,
                close_time=3,
            )
            print(f"[{idx}/{len(records)}] Sent to +{number}.")
            results.append(SendResult(row_number=idx, number=number, status="sent"))
        except Exception as exc:
            error = str(exc)
            print(f"[{idx}/{len(records)}] Failed for +{number}: {error}")
            results.append(SendResult(row_number=idx, number=number, status="failed", error=error))

        if idx < len(records):
            time.sleep(gap_seconds)

    write_results(results, result_path)
    print(f"Done. Results saved to: {result_path}")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Send WhatsApp messages from an Excel file via WhatsApp Web."
    )
    parser.add_argument("excel", type=Path, help="Path to input .xlsx file")
    parser.add_argument("--sheet", default=0, help="Sheet name or index (default: 0)")
    parser.add_argument(
        "--number-column",
        default="WhatsApp Number",
        help="Excel column to read WhatsApp number from (default: 'WhatsApp Number')",
    )
    parser.add_argument(
        "--message-column",
        default=None,
        help="Excel column with full message text (if omitted, use --message-template)",
    )
    parser.add_argument(
        "--message-template",
        default=None,
        help="Template text using Excel headers, e.g. 'Hi {School Name}, rating {Rating}'",
    )
    parser.add_argument(
        "--wait-time",
        type=int,
        default=20,
        help="Seconds to wait for WhatsApp Web to load each message (default: 20)",
    )
    parser.add_argument(
        "--gap-seconds",
        type=int,
        default=8,
        help="Delay between messages in seconds (default: 8)",
    )
    parser.add_argument(
        "--keep-tab-open",
        action="store_true",
        help="Do not auto-close browser tab after each send",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Preview sends without sending any WhatsApp message",
    )
    parser.add_argument(
        "--max-messages",
        type=int,
        default=None,
        help="Limit number of processed rows for safer trial runs",
    )
    parser.add_argument(
        "--result-file",
        type=Path,
        default=Path("send_results.csv"),
        help="CSV output file for per-row send status (default: send_results.csv)",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    if not args.excel.exists():
        raise FileNotFoundError(f"Excel file not found: {args.excel}")

    if not args.message_column and not args.message_template:
        raise ValueError("Provide either --message-column or --message-template.")

    df = load_rows(args.excel, sheet_name=args.sheet)
    validate_columns(df, number_column=args.number_column, message_column=args.message_column)

    send_messages(
        df=df,
        number_column=args.number_column,
        message_column=args.message_column,
        message_template=args.message_template,
        wait_time=args.wait_time,
        close_tab=not args.keep_tab_open,
        gap_seconds=args.gap_seconds,
        dry_run=args.dry_run,
        max_messages=args.max_messages,
        result_path=args.result_file,
    )


if __name__ == "__main__":
    main()
