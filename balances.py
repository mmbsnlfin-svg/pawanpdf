"""Validate the optional Excel opening-balance input."""
from decimal import Decimal, InvalidOperation
from io import BytesIO
import re

def invoice_key(value):
    return str(value).strip().upper()

def load_balances(data):
    from openpyxl import load_workbook
    wb = load_workbook(BytesIO(data), read_only=True, data_only=False)
    try:
        rows = iter(wb.active.iter_rows(values_only=True))
        headers = next(rows, ())
        def norm(x):
            return re.sub(r'[^a-z0-9]', '', str(x or '').lower())
        names = [norm(v) for v in headers]
        def column(options):
            found = [i for i,n in enumerate(names) if n in options]
            if len(found) != 1:
                raise ValueError('Excel must have one Invoice Number and one Opening Balance column.')
            return found[0]
        a = column({'invoicenumber','invoiceno'})
        b = column({'openingbalance','previousbalance'})
        result = {}
        for line, row in enumerate(rows, 2):
            if not any(v is not None and str(v).strip() for v in row):
                continue
            inv = row[a] if a < len(row) else None
            raw = row[b] if b < len(row) else None
            if not isinstance(inv, str) or not inv.strip() or inv.startswith('='):
                raise ValueError(f'Row {line}: invoice number must be text.')
            key = invoice_key(inv)
            if key in result:
                raise ValueError(f'Row {line}: duplicate invoice number {key}.')
            try:
                amount = Decimal(str(raw).strip().replace(',', ''))
                if not amount.is_finite() or amount < 0 or amount != amount.quantize(Decimal('.01')):
                    raise ValueError
            except (InvalidOperation, ValueError):
                raise ValueError(f'Row {line}: enter a non-negative numeric opening balance with at most two decimals (no formulas).')
            result[key] = amount
        if not result:
            raise ValueError('No opening-balance rows found.')
        return result
    finally:
        wb.close()
