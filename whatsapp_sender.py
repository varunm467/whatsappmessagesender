"""
WhatsApp Bulk Sender
--------------------
Reads an Excel file from the Desktop and sends WhatsApp messages
via WhatsApp Web to every phone number listed in the file.

Excel columns expected:
  - Phone   : phone number with country code (e.g. +919876543210)  [required]
  - Message : per-contact message                                   [optional]
  - Name    : contact name (used only for logging)                  [optional]

Usage:
  python whatsapp_sender.py                          # auto-detect Excel on Desktop
  python whatsapp_sender.py --file path/to/file.xlsx
  python whatsapp_sender.py --message "Hi there!" --delay 25
"""

import argparse
import os
import re
import sys
import time
from pathlib import Path

import pandas as pd
import pywhatkit as kit


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def get_desktop_path() -> Path:
    return Path.home() / "Desktop"


def find_excel_files_on_desktop() -> list[Path]:
    desktop = get_desktop_path()
    return sorted(desktop.glob("*.xlsx")) + sorted(desktop.glob("*.xls"))


def format_phone(raw: str) -> str | None:
    """Normalise a phone number and ensure it starts with '+'."""
    phone = re.sub(r"[\s\-\(\)\.]", "", str(raw).strip())
    if not phone:
        return None
    if not phone.startswith("+"):
        phone = "+" + phone
    # Basic sanity: must have at least 7 digits after the +
    digits = re.sub(r"\D", "", phone)
    if len(digits) < 7:
        return None
    return phone


# ---------------------------------------------------------------------------
# Core sender
# ---------------------------------------------------------------------------

def send_messages(
    excel_path: str,
    default_message: str,
    phone_col: str,
    message_col: str,
    delay: int,
) -> None:
    print(f"\nReading: {excel_path}")

    try:
        df = pd.read_excel(excel_path, dtype=str)
    except Exception as exc:
        print(f"[ERROR] Could not read Excel file: {exc}")
        sys.exit(1)

    df.columns = [c.strip() for c in df.columns]
    print(f"Columns : {list(df.columns)}")
    print(f"Rows    : {len(df)}\n")

    if phone_col not in df.columns:
        print(f"[ERROR] Column '{phone_col}' not found.")
        print(f"Available columns: {list(df.columns)}")
        sys.exit(1)

    has_msg_col = message_col in df.columns
    has_name_col = "Name" in df.columns

    success, failed, skipped = 0, 0, 0

    for idx, row in df.iterrows():
        row_num = int(idx) + 1  # type: ignore[arg-type]
        name = str(row["Name"]).strip() if has_name_col else f"Row {row_num}"
        phone = format_phone(row[phone_col])

        if not phone:
            print(f"[{row_num}] SKIP  {name} — invalid phone: {row[phone_col]}")
            skipped += 1
            continue

        # Determine message for this contact
        if has_msg_col and pd.notna(row[message_col]) and str(row[message_col]).strip():
            message = str(row[message_col]).strip()
        else:
            message = default_message

        preview = (message[:60] + "…") if len(message) > 60 else message
        print(f"[{row_num}] Sending to {name} ({phone}) | \"{preview}\"")

        try:
            kit.sendwhatmsg_instantly(
                phone,
                message,
                wait_time=delay,    # seconds for WhatsApp Web to load
                tab_close=True,     # close the tab after sending
                close_time=3,       # seconds before closing the tab
            )
            print(f"     ✓ Sent")
            success += 1
        except Exception as exc:
            print(f"     ✗ Failed — {exc}")
            failed += 1

        # Brief pause so the browser can recover before the next message
        time.sleep(5)

    print("\n" + "=" * 40)
    print(f"Done.  Success: {success}  |  Failed: {failed}  |  Skipped: {skipped}")
    print("=" * 40)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Send WhatsApp messages from an Excel file via WhatsApp Web."
    )
    parser.add_argument(
        "--file", "-f",
        help="Path to Excel file. Defaults to auto-detecting on the Desktop.",
    )
    parser.add_argument(
        "--message", "-m",
        default="Hello!",
        help='Default message when the Excel row has no "Message" value. (default: "Hello!")',
    )
    parser.add_argument(
        "--phone-col",
        default="Phone",
        help='Name of the column containing phone numbers. (default: "Phone")',
    )
    parser.add_argument(
        "--message-col",
        default="Message",
        help='Name of the column containing per-row messages. (default: "Message")',
    )
    parser.add_argument(
        "--delay", "-d",
        type=int,
        default=20,
        help="Seconds to wait for WhatsApp Web to load before sending. (default: 20)",
    )
    args = parser.parse_args()

    # ---- Resolve Excel file ------------------------------------------------
    if args.file:
        excel_path = args.file
        if not os.path.isfile(excel_path):
            print(f"[ERROR] File not found: {excel_path}")
            sys.exit(1)
    else:
        excel_files = find_excel_files_on_desktop()
        if not excel_files:
            print("[ERROR] No Excel (.xlsx / .xls) files found on your Desktop.")
            print("Place the file on the Desktop or pass --file <path>.")
            sys.exit(1)
        elif len(excel_files) == 1:
            excel_path = str(excel_files[0])
            print(f"Auto-detected: {excel_path}")
        else:
            print("Multiple Excel files found on Desktop:")
            for i, f in enumerate(excel_files, 1):
                print(f"  {i}. {f.name}")
            while True:
                try:
                    choice = int(input("Select file number: "))
                    if 1 <= choice <= len(excel_files):
                        excel_path = str(excel_files[choice - 1])
                        break
                except ValueError:
                    pass
                print("Invalid choice. Try again.")

    # ---- Confirm -----------------------------------------------------------
    print(f"\nFile            : {excel_path}")
    print(f"Phone column    : {args.phone_col}")
    print(f"Message column  : {args.message_col}")
    print(f"Default message : {args.message}")
    print(f"Load delay      : {args.delay}s")
    print(
        "\nNOTE: Keep WhatsApp Web already open and logged in before proceeding.\n"
        "      Do NOT use your keyboard/mouse while messages are being sent."
    )
    confirm = input("\nProceed? (y/n): ").strip().lower()
    if confirm != "y":
        print("Cancelled.")
        sys.exit(0)

    send_messages(
        excel_path=excel_path,
        default_message=args.message,
        phone_col=args.phone_col,
        message_col=args.message_col,
        delay=args.delay,
    )


if __name__ == "__main__":
    main()
