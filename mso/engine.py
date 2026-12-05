"""Read an order spreadsheet, group rows into orders, and create them in Oracle Fusion."""
from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass, field
from typing import Callable, Iterable

import openpyxl
import requests

API_PATH = "/fscmRestApi/resources/11.13.18.05/salesOrdersForOrderHub"

# Spreadsheet header -> internal key. Headers are matched case-insensitively,
# ignoring spaces, '#', '.', '_' and '-'.
COLUMN_ALIASES = {
    "business_unit": ["businessunit", "bu"],
    "customer": ["customer", "customername", "buyingparty"],
    "order_type": ["ordertype", "transactiontype"],
    "customer_po": ["customerpurchaseorder", "customerpo", "ponumber", "customerponumber"],
    "requested_date": ["requesteddate", "requestedshipdate", "requestdate"],
    "line_number": ["line", "linenumber", "lineno", "linenum"],
    "item": ["item", "itemnumber", "product", "productnumber"],
    "quantity": ["quantity", "qty", "orderedquantity"],
    "uom": ["uom", "unitofmeasure", "uomcode"],
    "payment_terms": ["paymentterms", "terms"],
    "warehouse": ["warehouse", "shipfrom", "fulfillmentorganization", "organization"],
    "currency": ["currency", "currencycode"],
}

HEADER_KEYS = ["business_unit", "customer", "order_type", "customer_po", "currency"]
REQUIRED = ["business_unit", "customer", "order_type", "line_number", "item", "quantity"]


def _norm(text) -> str:
    return re.sub(r"[\s#._\-]", "", str(text or "")).lower()


@dataclass
class Row:
    excel_row: int
    values: dict


@dataclass
class Order:
    rows: list[Row] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    status: str = ""          # "Created", "Failed", "Invalid", "Valid"
    order_number: str = ""
    message: str = ""

    @property
    def header(self) -> dict:
        return self.rows[0].values

    @property
    def first_row(self) -> int:
        return self.rows[0].excel_row


@dataclass
class Settings:
    base_url: str
    username: str
    password: str
    source_system: str = "OPS"
    currency: str = "USD"
    default_uom: str = "Each"
    timeout: int = 120


# ---------------------------------------------------------------- reading

def read_rows(path: str) -> tuple[list[str], list[Row], dict]:
    """Return (original headers, data rows, column map key->index)."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    rows_iter = ws.iter_rows(values_only=True)
    headers = [h for h in next(rows_iter, [])]
    lookup = {}
    for key, aliases in COLUMN_ALIASES.items():
        for idx, h in enumerate(headers):
            if _norm(h) in aliases:
                lookup[key] = idx
                break
    rows = []
    for n, raw in enumerate(rows_iter, start=2):
        if raw is None or all(v is None or str(v).strip() == "" for v in raw):
            continue
        values = {}
        for key, idx in lookup.items():
            v = raw[idx] if idx < len(raw) else None
            if isinstance(v, str):
                v = v.strip() or None
            values[key] = v
        rows.append(Row(n, values))
    wb.close()
    return [str(h) if h is not None else "" for h in headers], rows, lookup


def _as_int(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)) and float(v).is_integer():
        return int(v)
    try:
        f = float(str(v).strip())
        return int(f) if f.is_integer() else None
    except (TypeError, ValueError):
        return None


def group_orders(rows: Iterable[Row], lookup: dict) -> list[Order]:
    """Each row with line number 1 starts a new order; later rows join it."""
    orders: list[Order] = []
    missing_cols = [k for k in REQUIRED if k not in lookup]
    for row in rows:
        line = _as_int(row.values.get("line_number"))
        if line == 1 or not orders:
            orders.append(Order())
            if line != 1:
                orders[-1].errors.append(
                    f"Row {row.excel_row}: first order line must have Line# 1")
        orders[-1].rows.append(row)
    for order in orders:
        if missing_cols:
            order.errors.append("Missing column(s) in spreadsheet: " + ", ".join(missing_cols))
        validate(order)
        if order.errors:
            order.status = "Invalid"
            order.message = "; ".join(order.errors)
    return orders


def validate(order: Order) -> None:
    head = order.header
    seen = set()
    for i, row in enumerate(order.rows):
        v = row.values
        r = row.excel_row
        for key in ("item", "quantity"):
            if v.get(key) in (None, ""):
                order.errors.append(f"Row {r}: {key.replace('_', ' ')} is blank")
        if i == 0:
            for key in ("business_unit", "customer", "order_type"):
                if v.get(key) in (None, ""):
                    order.errors.append(f"Row {r}: {key.replace('_', ' ')} is blank")
        else:
            for key in HEADER_KEYS:
                if v.get(key) not in (None, "") and v.get(key) != head.get(key):
                    order.errors.append(
                        f"Row {r}: {key.replace('_', ' ')} '{v.get(key)}' differs from line 1 "
                        f"'{head.get(key)}' of the same order")
        line = _as_int(v.get("line_number"))
        if line is None or line < 1:
            order.errors.append(f"Row {r}: Line# must be a whole number")
        elif line in seen:
            order.errors.append(f"Row {r}: Line# {line} is repeated in this order")
        seen.add(line)
        q = v.get("quantity")
        if q not in (None, ""):
            try:
                if float(q) <= 0:
                    order.errors.append(f"Row {r}: quantity must be greater than 0")
            except (TypeError, ValueError):
                order.errors.append(f"Row {r}: quantity '{q}' is not a number")
        d = v.get("requested_date")
        if d not in (None, "") and _fmt_date(d) is None:
            order.errors.append(f"Row {r}: requested date '{d}' is not a valid date")


# ---------------------------------------------------------------- payload

def _fmt_date(v):
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%dT%H:%M:%S+00:00")
    if isinstance(v, dt.date):
        return v.strftime("%Y-%m-%dT00:00:00+00:00")
    s = str(v).strip()
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y", "%d-%b-%Y", "%d-%b-%y"):
        try:
            return dt.datetime.strptime(s, fmt).strftime("%Y-%m-%dT00:00:00+00:00")
        except ValueError:
            pass
    return None


def _num(v):
    f = float(v)
    return int(f) if f.is_integer() else f


def source_number(batch_id: str, index: int) -> str:
    return f"MSO-{batch_id}-{index:04d}"


def build_payload(order: Order, settings: Settings, src_number: str) -> dict:
    h = order.header
    payload = {
        "SourceTransactionNumber": src_number,
        "SourceTransactionSystem": settings.source_system,
        "SourceTransactionId": src_number,
        "BusinessUnitName": h["business_unit"],
        "RequestingBusinessUnitName": h["business_unit"],
        "BuyingPartyName": h["customer"],
        "TransactionTypeCode": h["order_type"],
        "TransactionalCurrencyCode": h.get("currency") or settings.currency,
        "FreezePriceFlag": False,
        "FreezeShippingChargeFlag": False,
        "FreezeTaxFlag": False,
        "SubmittedFlag": True,
        "lines": [],
    }
    if h.get("customer_po") not in (None, ""):
        payload["CustomerPONumber"] = str(h["customer_po"])
    for row in order.rows:
        v = row.values
        line_no = str(_as_int(v["line_number"]))
        line = {
            "SourceTransactionLineId": line_no,
            "SourceTransactionLineNumber": line_no,
            "SourceTransactionScheduleId": line_no,
            "SourceScheduleNumber": line_no,
            "TransactionCategoryCode": "ORDER",
            "ProductNumber": str(v["item"]),
            "OrderedQuantity": _num(v["quantity"]),
            "OrderedUOM": str(v.get("uom") or settings.default_uom),
        }
        date = v.get("requested_date") or h.get("requested_date")
        if date not in (None, ""):
            line["RequestedShipDate"] = _fmt_date(date)
        terms = v.get("payment_terms") or h.get("payment_terms")
        if terms:
            line["PaymentTerms"] = str(terms)
        wh = v.get("warehouse") or h.get("warehouse")
        if wh:
            line["RequestedFulfillmentOrganizationCode"] = str(wh)
        payload["lines"].append(line)
    return payload


# ---------------------------------------------------------------- REST

def _error_text(resp: requests.Response) -> str:
    text = resp.text or ""
    try:
        data = resp.json()
        text = data.get("detail") or data.get("title") or text
        msgs = data.get("o:errorDetails") or []
        if msgs:
            text = "; ".join(m.get("detail", "") for m in msgs if m.get("detail")) or text
    except ValueError:
        pass
    text = re.sub(r"\s+", " ", text).strip()
    return f"HTTP {resp.status_code}: {text[:1500]}"


def create_order(session: requests.Session, settings: Settings, payload: dict) -> tuple[bool, str, str]:
    """POST one order. Returns (ok, order_number, message)."""
    url = settings.base_url.rstrip("/") + API_PATH
    try:
        resp = session.post(url, json=payload, timeout=settings.timeout,
                            auth=(settings.username, settings.password),
                            headers={"Content-Type": "application/json",
                                     "Accept": "application/json"})
    except requests.RequestException as exc:
        return False, "", f"Connection error: {exc}"
    if resp.status_code in (200, 201):
        try:
            data = resp.json()
        except ValueError:
            data = {}
        number = str(data.get("OrderNumber") or "")
        status = data.get("StatusCode") or data.get("Status") or ""
        msg = f"Created{' - status ' + status if status else ''}"
        return True, number, msg
    return False, "", _error_text(resp)


def test_connection(settings: Settings) -> tuple[bool, str]:
    url = settings.base_url.rstrip("/") + API_PATH
    try:
        resp = requests.get(url, params={"limit": 1, "onlyData": "true", "fields": "OrderNumber"},
                            auth=(settings.username, settings.password),
                            timeout=60, headers={"Accept": "application/json"})
    except requests.RequestException as exc:
        return False, f"Connection error: {exc}"
    if resp.status_code == 200:
        return True, "Connected to Oracle Fusion successfully."
    if resp.status_code == 401:
        return False, "Login failed (HTTP 401). Check the username and password."
    if resp.status_code == 403:
        return False, "Logged in, but this user is not allowed to use the Sales Orders API (HTTP 403)."
    return False, _error_text(resp)


def process_orders(orders: list[Order], settings: Settings, batch_id: str,
                   progress: Callable[[int, int, Order], None] | None = None,
                   validate_only: bool = False,
                   should_stop: Callable[[], bool] | None = None) -> None:
    session = requests.Session()
    total = len(orders)
    for i, order in enumerate(orders, start=1):
        if should_stop and should_stop():
            for o in orders[i - 1:]:
                if not o.status:
                    o.status, o.message = "Skipped", "Run was stopped"
            break
        if order.status != "Invalid":
            if validate_only:
                order.status, order.message = "Valid", "Passed checks (not sent)"
            else:
                payload = build_payload(order, settings, source_number(batch_id, i))
                ok, number, msg = create_order(session, settings, payload)
                order.status = "Created" if ok else "Failed"
                order.order_number, order.message = number, msg
        if progress:
            progress(i, total, order)


# ---------------------------------------------------------------- results

def write_results(input_path: str, orders: list[Order], out_path: str, batch_id: str) -> None:
    """Copy the input workbook and add Status, Order Number, Source Ref and Message columns."""
    wb = openpyxl.load_workbook(input_path)
    ws = wb.worksheets[0]
    last_col = ws.max_column
    while last_col > 1 and ws.cell(1, last_col).value in (None, ""):
        last_col -= 1
    titles = ["Result Status", "Fusion Order Number", "Source Reference", "Result Message"]
    for j, t in enumerate(titles, start=1):
        c = ws.cell(1, last_col + j, t)
        c.font = openpyxl.styles.Font(bold=True)
    fills = {
        "Created": "C6EFCE", "Valid": "C6EFCE",
        "Failed": "FFC7CE", "Invalid": "FFC7CE", "Skipped": "FFEB9C",
    }
    for i, order in enumerate(orders, start=1):
        for row in order.rows:
            vals = [order.status, order.order_number,
                    source_number(batch_id, i) if order.status in ("Created", "Failed") else "",
                    order.message]
            for j, val in enumerate(vals, start=1):
                c = ws.cell(row.excel_row, last_col + j, val)
                if j == 1 and order.status in fills:
                    c.fill = openpyxl.styles.PatternFill("solid", fgColor=fills[order.status])
    ws.column_dimensions[openpyxl.utils.get_column_letter(last_col + 4)].width = 80
    wb.save(out_path)
