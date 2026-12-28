"""Exact decimal I/O for the v5 cell layout in numbers-parser 4.23.2.

The parser's normal float path can change a decimal in both directions, even
on a save that only edits text. Keep the 16 original bytes on individual cells.
No global changes to numbers-parser and no fixed number of decimal places.
"""

import math
from copy import copy
from decimal import Decimal
from types import MethodType

from numbers_parser import NumberCell
from numbers_parser.constants import DECIMAL128_BIAS

COEFFICIENT_BITS = 113
COEFFICIENT_MASK = (1 << COEFFICIENT_BITS) - 1
MAX_SAFE_INT = (1 << 53) - 1


def unpack(payload):
    if len(payload) != 16:
        raise ValueError("Invalid Numbers decimal payload.")
    raw = int.from_bytes(payload, "little")
    coefficient = raw & COEFFICIENT_MASK
    exponent = ((raw >> COEFFICIENT_BITS) & 0x3FFF) - DECIMAL128_BIAS
    if coefficient >= 10**34 or exponent > 6111:
        raise ValueError("Unsupported Numbers decimal encoding.")
    # The string constructor is exact even if the current Decimal context has
    # fewer than 34 digits. Multiplying by a power of ten here could round.
    sign = "-" if raw >> 127 else ""
    return Decimal(f"{sign}{coefficient}e{exponent}")


def pack(value):
    if not value.is_finite():
        raise ValueError("Use a finite decimal value.")
    sign, digits, exponent = value.as_tuple()
    if len(digits) > 34 or not -6176 <= exponent <= 6111:
        raise ValueError("Use at most 34 decimal digits and a supported exponent.")
    coefficient = int("".join(map(str, digits)))
    raw = (sign << 127) | ((exponent + DECIMAL128_BIAS) << COEFFICIENT_BITS) | coefficient
    return raw.to_bytes(16, "little")


def as_decimal(value):
    return value if isinstance(value, Decimal) else Decimal(str(value))


def wire(value):
    """Use ordinary JSON numbers only when they round-trip to the same decimal."""
    if value.is_zero() and value.is_signed():
        return -0.0
    if value == value.to_integral_value() and value.copy_abs() <= MAX_SAFE_INT:
        return int(value)
    approx = float(value)
    if math.isfinite(approx) and Decimal(str(approx)) == value and value.copy_abs() <= MAX_SAFE_INT:
        return approx
    return {"decimal": str(value)}


def payload(cell):
    if cell._buffer is not None and cell._flags & 1:
        if cell._buffer[0] != 5 or len(cell._buffer) < 28:
            raise ValueError("Unsupported numeric cell layout.")
        return cell._buffer[12:28]
    if hasattr(cell, "_exact_payload"):
        return cell._exact_payload
    return pack(as_decimal(cell.value))


def value(cell):
    return unpack(payload(cell))


def write(table, row, col, number):
    exact = as_decimal(number)
    data = pack(exact)
    if not math.isfinite(float(exact)):
        raise ValueError("Number exceeds the parser's supported magnitude. No changes applied.")
    # Let the library construct a normal numeric cell with all table metadata.
    # Avoid the parser's 15-digit rounding path for float inputs.
    table.write(row, col, 0)
    cell = table.cell(row, col)
    cell._exact_payload = data
    cell._value = cell._d128 = float(exact)


def _serialize(cell):
    # Use the pinned library for flags, format references, styles and comments.
    # Serialize a harmless numeric placeholder and change just the decimal slot.
    placeholder = copy(cell)
    placeholder._value = 0
    buf = NumberCell._to_buffer(placeholder)
    if not buf or len(buf) < 28 or buf[0] != 5 or not buf[8] & 1:
        raise ValueError("Unexpected Numbers cell layout. No changes applied.")
    return buf[:12] + payload(cell) + buf[28:]


def preserve(cell):
    # Bind to this document's cell only. Neither the class nor site-packages changes.
    cell._to_buffer = MethodType(_serialize, cell)


def display(cell):
    exact = value(cell)
    encoded = wire(exact)
    if isinstance(encoded, dict):
        return encoded["decimal"]
    # Keep ordinary currency, percentage and custom formatting in the library.
    formatted = copy(cell)
    formatted._value = formatted._d128 = float(exact)
    return formatted.formatted_value
