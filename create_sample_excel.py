"""
Creates a sample Excel file on your Desktop (whatsapp_contacts.xlsx)
so you can see the expected format before using whatsapp_sender.py.

Usage:
  python create_sample_excel.py
"""

from pathlib import Path
import pandas as pd


def main() -> None:
    data = {
        "Name": ["Alice Johnson", "Bob Smith", "Carol White"],
        # Replace with real numbers including country code (+ prefix)
        "Phone": ["+919876543210", "+14155552671", "+447911123456"],
        # Leave Message blank to use the --message default from whatsapp_sender.py
        "Message": [
            "Hi Alice! Just checking in 😊",
            "Hey Bob, hope you're doing well!",
            "",   # empty → will use the default message
        ],
    }

    df = pd.DataFrame(data)
    output = Path.home() / "Desktop" / "whatsapp_contacts.xlsx"
    df.to_excel(output, index=False)
    print(f"Sample file created: {output}")
    print("\nColumns:")
    print("  Phone   — phone number with country code (required)")
    print("  Message — per-contact message; leave blank to use the default")
    print("  Name    — display name for logging (optional)\n")


if __name__ == "__main__":
    main()
