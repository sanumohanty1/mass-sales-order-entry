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
    "bill_to_name": ["billtocustomername", "billtocustomer", "billtoname"],
    "bill_to_account": ["billtocustomeraccount", "billtoaccount", "billtoaccountnumber",
                        "billtocustomeraccountnumber"],
    "ship_to_name": ["shiptocustomername", "shiptocustomer", "shiptoname"],
    "ship_to_address": ["shiptoaddress", "shiptocustomeraddress"],
    "ship_to_site": ["shiptosite", "shiptositenumber", "shiptositeid"],
}

HEADER_KEYS = ["business_unit", "customer", "order_type", "customer_po", "currency",
               "bill_to_name", "bill_to_account", "ship_to_name", "ship_to_address", "ship_to_site"]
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
    ship_to: dict | None = None   # resolved shipToCustomer entry
    order_type_code: str | None = None
    notes: list[str] = field(default_factory=list)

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


def _text_id(v) -> str:
    """Turn 45001.0 into '45001'; leave other text alone."""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def parse_address(text: str) -> dict:
    """Split '44201 NOBEL DR,Alameda,Fremont, CA 94538' into Address1/City/State/PostalCode."""
    parts = [p.strip() for p in str(text).split(",") if p.strip()]
    out = {}
    if not parts:
        return out
    m = re.match(r"^([A-Za-z]{2})\s+(\d{5}(?:-\d{4})?)$", parts[-1])
    if m and len(parts) >= 2:
        out["State"], out["PostalCode"] = m.group(1).upper(), m.group(2)
        parts = parts[:-1]
    out["Address1"] = parts[0]
    if len(parts) >= 2:
        out["City"] = parts[-1]
    if len(parts) >= 3:
        out["Address2"] = ", ".join(parts[1:-1])
    return out


def ship_to_from_sheet(h: dict) -> dict:
    """shipToCustomer entry built only from spreadsheet values (no lookup)."""
    ship = {}
    if h.get("ship_to_name"):
        ship["PartyName"] = str(h["ship_to_name"])
    site = h.get("ship_to_site")
    if site not in (None, "") and _text_id(site).isdigit() and len(_text_id(site)) >= 10:
        ship["SiteId"] = int(_text_id(site))
    elif h.get("ship_to_address"):
        a = parse_address(h["ship_to_address"])
        ship.update({k: v for k, v in a.items() if k != "Address2"})
    return ship


def _addr_key(text) -> str:
    return re.sub(r"[^a-z0-9]", "", str(text or "").lower())


def match_site(addresses: list[dict], sheet_address: str | None, site_number: str | None):
    """Pick one Fusion address. Returns (address or None, problem text)."""
    if site_number:
        hits = [a for a in addresses if _text_id(a.get("AddressNumber") or "") == site_number]
        if len(hits) == 1:
            return hits[0], ""
        return None, f"site number {site_number} not found for this customer"
    if not sheet_address:
        return None, ""
    want = parse_address(sheet_address)
    a1, pc = _addr_key(want.get("Address1")), (want.get("PostalCode") or "")[:5]
    hits = [a for a in addresses if _addr_key(a.get("Address1")) == a1
            and (not pc or str(a.get("PostalCode") or "")[:5] == pc)]
    if len(hits) > 1:
        ship_hits = [a for a in hits if _is_ship_to(a)]
        hits = ship_hits or hits
    if len(hits) == 1:
        return hits[0], ""
    if not hits:
        return None, f"no address of this customer matches '{sheet_address}'"
    return None, f"{len(hits)} addresses match '{sheet_address}'; add a Ship To Site number"


def _is_ship_to(addr: dict) -> bool:
    for p in addr.get("AddressPurpose") or []:
        if str(p.get("Purpose") or "").upper().startswith("SHIP"):
            return True
    return False


ACCOUNTS_PATH = "/crmRestApi/resources/11.13.18.05/accounts"


class ShipToResolver:
    """Look up the ship-to customer's addresses in Fusion to find the site id."""

    def __init__(self, session: requests.Session, settings: "Settings"):
        self.session, self.settings = session, settings
        self.cache: dict[str, tuple[list | None, str]] = {}

    def _addresses(self, name: str):
        if name in self.cache:
            return self.cache[name]
        url = self.settings.base_url.rstrip("/") + ACCOUNTS_PATH
        q = name.replace("'", "''")
        try:
            r = self.session.get(url, timeout=60, auth=(self.settings.username, self.settings.password),
                                 headers={"Accept": "application/json"},
                                 params={"q": f"OrganizationName='{q}'", "expand": "Address,Address.AddressPurpose",
                                         "onlyData": "true", "limit": 25})
        except requests.RequestException as exc:
            res = (None, f"address lookup failed: {exc}")
        else:
            if r.status_code != 200:
                res = (None, f"address lookup not available ({_error_text(r)[:200]})")
            else:
                items = r.json().get("items", [])
                addrs = []
                for acct in items:
                    for a in acct.get("Address") or []:
                        a["_PartyId"] = acct.get("PartyId")
                        addrs.append(a)
                res = (addrs, "" if items else f"customer '{name}' not found")
        self.cache[name] = res
        return res

    def resolve(self, order: Order) -> None:
        h = order.header
        base = ship_to_from_sheet(h)
        if "SiteId" in base or not h.get("ship_to_name") or not (h.get("ship_to_address") or h.get("ship_to_site")):
            order.ship_to = base
            return
        addrs, problem = self._addresses(str(h["ship_to_name"]))
        site_no = _text_id(h["ship_to_site"]) if h.get("ship_to_site") not in (None, "") else None
        if addrs is None:
            if site_no and not h.get("ship_to_address"):
                order.errors.append(f"Ship-to: could not look up site {site_no}, {problem}")
                return
            order.ship_to = base
            order.notes.append(f"Ship-to sent as text, {problem}")
            return
        hit, problem = match_site(addrs, h.get("ship_to_address"), site_no)
        if hit is None:
            order.errors.append(f"Ship-to: {problem}")
            return
        order.ship_to = {"PartyName": str(h["ship_to_name"]), "SiteId": hit.get("AddressId")}
        if hit.get("_PartyId"):
            order.ship_to["PartyId"] = hit["_PartyId"]
        order.notes.append(f"Ship-to site {hit.get('AddressNumber') or hit.get('AddressId')}")


LOOKUPS_PATH = "/fscmRestApi/resources/11.13.18.05/fndStaticLookups"


class OrderTypeResolver:
    """Translate the order type shown on the order page (e.g. 'Standard Order') into its code."""

    def __init__(self, session: requests.Session, settings: "Settings"):
        self.session, self.settings = session, settings
        self.loaded = False
        self.by_text: dict[str, str] = {}
        self.names: list[str] = []
        self.problem = ""

    def _load(self):
        self.loaded = True
        url = self.settings.base_url.rstrip("/") + LOOKUPS_PATH
        try:
            r = self.session.get(url, timeout=60, auth=(self.settings.username, self.settings.password),
                                 headers={"Accept": "application/json"},
                                 params={"finder": "LookupTypeFinder;BindLookupType=ORA_DOO_ORDER_TYPES",
                                         "onlyData": "true", "limit": 500})
        except requests.RequestException as exc:
            self.problem = f"order type lookup failed: {exc}"
            return
        if r.status_code != 200:
            self.problem = f"order type lookup not available ({_error_text(r)[:200]})"
            return
        for it in r.json().get("items", []):
            if it.get("EnabledFlag") not in (None, "Y", True):
                continue
            code, meaning = it.get("LookupCode"), it.get("Meaning")
            if not code:
                continue
            self.by_text[str(code).strip().upper()] = code
            if meaning:
                self.by_text[str(meaning).strip().upper()] = code
                self.names.append(str(meaning))
        if not self.by_text:
            self.problem = "no order types returned by Fusion"

    def resolve(self, order: Order) -> None:
        if not self.loaded:
            self._load()
        value = str(order.header.get("order_type") or "").strip()
        if not value:
            return
        if self.problem:
            order.order_type_code = value
            order.notes.append(f"Order type sent as written, {self.problem}")
            return
        code = self.by_text.get(value.upper())
        if code is None:
            order.errors.append(f"Order type '{value}' not found in Fusion. Valid order types: "
                                + ", ".join(sorted(self.names)))
            return
        order.order_type_code = code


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
        "TransactionTypeCode": order.order_type_code or str(h["order_type"]),
        "TransactionalCurrencyCode": h.get("currency") or settings.currency,
        "FreezePriceFlag": False,
        "FreezeShippingChargeFlag": False,
        "FreezeTaxFlag": False,
        "SubmittedFlag": True,
        "lines": [],
    }
    if h.get("customer_po") not in (None, ""):
        payload["CustomerPONumber"] = str(h["customer_po"])
    bill = {}
    if h.get("bill_to_name"):
        bill["PartyName"] = str(h["bill_to_name"])
    if h.get("bill_to_account") not in (None, ""):
        bill["AccountNumber"] = _text_id(h["bill_to_account"])
    if bill:
        payload["billToCustomer"] = [bill]
    ship = order.ship_to if order.ship_to is not None else ship_to_from_sheet(h)
    if ship:
        payload["shipToCustomer"] = [ship]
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
    online = bool(settings.base_url and settings.password)
    resolver = ShipToResolver(session, settings) if online else None
    types = OrderTypeResolver(session, settings) if online else None
    total = len(orders)
    for i, order in enumerate(orders, start=1):
        if should_stop and should_stop():
            for o in orders[i - 1:]:
                if not o.status:
                    o.status, o.message = "Skipped", "Run was stopped"
            break
        if order.status != "Invalid" and resolver:
            types.resolve(order)
            resolver.resolve(order)
            if order.errors:
                order.status, order.message = "Invalid", "; ".join(order.errors)
        if order.status != "Invalid":
            notes = ("; " + "; ".join(order.notes)) if order.notes else ""
            if validate_only:
                order.status, order.message = "Valid", "Passed checks (not sent)" + notes
            else:
                payload = build_payload(order, settings, source_number(batch_id, i))
                ok, number, msg = create_order(session, settings, payload)
                order.status = "Created" if ok else "Failed"
                order.order_number, order.message = number, msg + (notes if ok else "")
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
