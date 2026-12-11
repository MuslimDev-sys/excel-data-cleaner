"""Build a realistic messy orders workbook for testing.

The file contains padded text, inconsistent capitalisation, duplicate rows,
empty rows, missing values, and mixed date formats.
"""

from __future__ import annotations

import random
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook

SAMPLE_FILENAME = "messy_orders_sample.xlsx"

HEADERS = [
    "Order ID ",
    "Customer Name",
    " city",
    "Product",
    "Quantity",
    "Unit  Price",
    "Order Date",
    "Status",
    "Notes",
]

CUSTOMERS = [
    "ahmed hassan",
    "AHMED HASSAN",
    "Mona Saleh",
    "mona saleh ",
    "Youssef Ibrahim",
    "youssef  ibrahim",
    "Salma Adel",
    "SALMA ADEL",
    "Karim Mostafa",
    " nora Samir",
    "Omar Khaled",
    "heba Fathy",
]

CITIES = [
    "cairo",
    "CAIRO",
    "Cairo ",
    " cairo",
    "giza",
    "GIZA ",
    "alexandria",
    "Alexandria",
    "new cairo",
    "NEW CAIRO",
    "mansoura",
]

PRODUCTS = [
    "wireless mouse",
    "WIRELESS MOUSE",
    "Wireless Mouse ",
    "usb-c cable",
    "USB-C Cable ",
    "laptop stand",
    "LAPTOP STAND",
    "mechanical keyboard",
    "Mechanical  Keyboard",
    "hd webcam",
    "HD Webcam ",
    "docking station",
]

STATUSES = ["pending", "Pending ", "PENDING", "completed", "COMPLETED", "shipped", "Shipped "]

NOTES = [
    None,
    "",
    "urgent delivery",
    " gift wrap ",
    "Leave at reception",
    "call before delivery",
    "  ",
]


def _format_date(value: date, style: str) -> str | datetime:
    if style == "iso":
        return value.strftime("%Y-%m-%d")
    if style == "long":
        return value.strftime("%b %d, %Y")
    if style == "short":
        return f"{value.month}/{value.day}/{value.year}"
    return datetime(value.year, value.month, value.day)


def _build_rows(rng: random.Random, count: int = 52) -> list[list[object]]:
    start_date = date(2024, 1, 2)
    rows: list[list[object]] = []

    for index in range(count):
        order_date = start_date + timedelta(days=rng.randint(0, 240))
        quantity: object = rng.randint(1, 20)
        if rng.random() < 0.08:
            quantity = None
        elif rng.random() < 0.08:
            quantity = f" {quantity} "

        unit_price: object = round(rng.uniform(8.0, 320.0), 2)
        if rng.random() < 0.08:
            unit_price = None
        elif rng.random() < 0.18:
            unit_price = f"${unit_price:,.2f}"

        order_id = f"ORD-{1000 + index}"
        if rng.random() < 0.15:
            order_id = f"{order_id} "

        rows.append(
            [
                order_id,
                rng.choice(CUSTOMERS),
                rng.choice(CITIES),
                rng.choice(PRODUCTS),
                quantity,
                unit_price,
                _format_date(order_date, rng.choice(["iso", "long", "short", "date"])),
                rng.choice(STATUSES),
                rng.choice(NOTES),
            ]
        )

    # Exact duplicate rows, including the original spacing.
    for _ in range(6):
        rows.insert(rng.randrange(len(rows) + 1), list(rng.choice(rows)))

    # Completely empty rows.
    for _ in range(4):
        rows.insert(rng.randrange(len(rows) + 1), [None] * len(HEADERS))

    return rows


def generate_messy_excel(output_path: str) -> str:
    """Write the sample workbook and return its path."""
    target = Path(output_path)
    if target.suffix.lower() != ".xlsx":
        target = target.with_suffix(".xlsx")
    target.parent.mkdir(parents=True, exist_ok=True)

    rng = random.Random(42)
    rows = _build_rows(rng)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Orders"
    sheet.append(HEADERS)
    for row in rows:
        sheet.append(row)

    workbook.save(target)
    return str(target)


if __name__ == "__main__":
    default_path = Path(__file__).with_name(SAMPLE_FILENAME)
    saved_path = generate_messy_excel(str(default_path))
    print(f"Sample workbook created: {saved_path}")
