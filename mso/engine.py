"""Read an order spreadsheet, group rows into orders, and create them in Oracle Fusion."""
from __future__ import annotations

import datetime as dt
import difflib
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
    "customer_number": ["customernumber", "partynumber", "registryid", "customerpartynumber"],
    "shipping_instructions": ["shippinginstructions", "shipinstructions", "shippinginstruction"],
    "packing_instructions": ["packinginstructions", "packinstructions", "packinginstruction"],
    "freight_terms": ["freightterms", "freightterm", "freighttermscode"],
    "ship_method": ["shipmethod", "shippingmethod", "shipvia"],
}

HEADER_KEYS = ["business_unit", "customer", "customer_number", "order_type", "customer_po", "currency",
               "bill_to_name", "bill_to_account", "ship_to_name", "ship_to_address", "ship_to_site",
               "shipping_instructions", "packing_instructions", "freight_terms", "ship_method"]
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
    freight_terms_code: str | None = None
    ship_method: dict | None = None
    ship_to_used: str = ""
    customer_used: str = ""
    buying_party_id: int | None = None
    bill_to_account_id: int | None = None
    source_ref: str = ""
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


# ---- address normalisation for matching

_ABBREV = {
    "street": "st", "str": "st", "avenue": "ave", "av": "ave", "drive": "dr", "road": "rd",
    "boulevard": "blvd", "lane": "ln", "court": "ct", "circle": "cir", "place": "pl",
    "parkway": "pkwy", "pky": "pkwy", "highway": "hwy", "terrace": "ter", "trail": "trl",
    "way": "way", "square": "sq", "expressway": "expy", "freeway": "fwy", "center": "ctr",
    "centre": "ctr", "plaza": "plz", "point": "pt", "crossing": "xing", "mount": "mt",
    "north": "n", "south": "s", "east": "e", "west": "w", "northeast": "ne",
    "northwest": "nw", "southeast": "se", "southwest": "sw",
}
_UNIT_WORDS = r"(suite|ste|unit|apt|apartment|bldg|building|floor|fl|room|rm|dept|#)"


def street_tokens(line) -> list[str]:
    """'44201 Nobel Drive, Suite 200' -> ['44201', 'nobel', 'dr']"""
    s = str(line or "").lower()
    s = re.split(r"\b" + _UNIT_WORDS + r"\b|#", s)[0]
    s = re.sub(r"[^a-z0-9 ]", " ", s)
    return [_ABBREV.get(t, t) for t in s.split()]


def _street_number(tokens: list[str]) -> str:
    return tokens[0] if tokens and re.match(r"^\d+[a-z]?$", tokens[0]) else ""


def describe_address(a: dict) -> str:
    bits = [a.get("Address1"), a.get("City"),
            " ".join(x for x in (a.get("State"), a.get("PostalCode")) if x)]
    return ", ".join(str(b) for b in bits if b)


def _candidates_text(addresses: list[dict], limit: int = 10) -> str:
    ship = [a for a in addresses if _is_ship_to(a)] or addresses
    rows = [f"site {a.get('AddressNumber')}: {describe_address(a)}" for a in ship[:limit]]
    more = f" (+{len(ship) - limit} more)" if len(ship) > limit else ""
    return "; ".join(rows) + more


def match_site(addresses: list[dict], sheet_address: str | None, site_number: str | None):
    """Pick one Fusion address. Returns (address or None, problem text, warning text)."""
    if site_number:
        hits = [a for a in addresses if _text_id(a.get("AddressNumber") or "") == site_number]
        if len(hits) != 1:
            return None, (f"site number {site_number} not found for this customer. "
                          f"Ship-to sites: {_candidates_text(addresses)}"), ""
        warn = ""
        if sheet_address:
            best, _, _ = _best_address(addresses, sheet_address)
            if best is not hits[0]:
                warn = (f"Ship To Address '{sheet_address}' does not match site {site_number} "
                        f"({describe_address(hits[0])}); site number was used")
        return hits[0], "", warn
    if not sheet_address:
        return None, "", ""
    best, problem, _ = _best_address(addresses, sheet_address)
    if best is None:
        return None, f"{problem}. Ship-to sites: {_candidates_text(addresses)}", ""
    return best, "", ""


def _best_address(addresses: list[dict], sheet_address: str):
    want = parse_address(sheet_address)
    wt = street_tokens(want.get("Address1"))
    wnum = _street_number(wt)
    wzip = (want.get("PostalCode") or "")[:5]
    pool = [a for a in addresses if not wzip or str(a.get("PostalCode") or "")[:5] == wzip]
    if wnum:
        pool = [a for a in pool if _street_number(street_tokens(a.get("Address1"))) == wnum]
    if not pool:
        return None, f"no address of this customer matches '{sheet_address}'", 0
    exact = [a for a in pool if street_tokens(a.get("Address1")) == wt]
    if len(exact) > 1:
        exact = [a for a in exact if _is_ship_to(a)] or exact
    if len(exact) == 1:
        return exact[0], "", 1.0
    if len(exact) > 1:
        return None, f"{len(exact)} addresses match '{sheet_address}'; add a Ship To Site number", 1.0
    scored = sorted(((difflib.SequenceMatcher(None, " ".join(wt),
                                              " ".join(street_tokens(a.get("Address1")))).ratio(), i, a)
                     for i, a in enumerate(pool)), key=lambda x: -x[0])
    top = scored[0]
    second = scored[1][0] if len(scored) > 1 else 0
    if top[0] >= 0.85 and top[0] - second >= 0.1:
        return top[2], "", top[0]
    if top[0] >= 0.85:
        return None, f"more than one address is close to '{sheet_address}'; add a Ship To Site number", top[0]
    return None, f"no address of this customer matches '{sheet_address}'", top[0]


def _is_ship_to(addr: dict) -> bool:
    for p in addr.get("AddressPurpose") or []:
        if str(p.get("Purpose") or "").upper().startswith("SHIP"):
            return True
    return False


ACCOUNTS_PATH = "/crmRestApi/resources/11.13.18.05/accounts"


def _get_all(session, settings, path: str, params: dict, max_pages: int = 20):
    """GET a Fusion collection, following hasMore. Returns (items or None, problem)."""
    url = settings.base_url.rstrip("/") + path
    items, offset = [], 0
    for _ in range(max_pages):
        p = dict(params, onlyData="true", offset=offset)
        p.setdefault("limit", 500)
        try:
            r = session.get(url, timeout=60, auth=(settings.username, settings.password),
                            headers={"Accept": "application/json"}, params=p)
        except requests.RequestException as exc:
            return None, f"lookup failed: {exc}"
        if r.status_code != 200:
            return None, f"lookup not available ({_error_text(r)[:200]})"
        data = r.json()
        got = data.get("items", [])
        items.extend(got)
        if not data.get("hasMore") or not got:
            break
        offset += len(got)
    return items, ""


class CustomerResolver:
    """Pin the exact Fusion customer for each order, then find the ship-to site.

    The customer is taken from, in order: the Customer Number column (party number),
    the bill-to account when it belongs to the customer named, or a unique name match.
    """

    def __init__(self, session: requests.Session, settings: "Settings"):
        self.session, self.settings = session, settings
        self.party_cache: dict[tuple, tuple] = {}
        self.acct_cache: dict[str, tuple] = {}

    # ---- Fusion calls (cached)
    def _parties(self, queries: list[str]):
        """Search customers. Tries the Sales 'accounts' resource, then the Customer Hub
        'hubOrganizations' resource (which also lists customers that are not sales accounts).
        Returns (items or None if every call failed, problem text)."""
        key = tuple(queries)
        if key in self.party_cache:
            return self.party_cache[key]
        problems, any_ok = [], False
        for path, label in ((ACCOUNTS_PATH, "accounts"), (HUB_ORGS_PATH, "hubOrganizations")):
            for q in queries:
                items = None
                for expand in ("Address,Address.AddressPurpose", "Address"):
                    items, problem = _get_all(self.session, self.settings, path,
                                              {"q": q, "expand": expand, "limit": 25}, max_pages=1)
                    if items is not None:
                        break
                if items is None:
                    problems.append(f"{label}: {problem}")
                    break           # this resource is not usable; skip its other queries
                any_ok = True
                if items:
                    self.party_cache[key] = (items, "")
                    return self.party_cache[key]
        res = ([] if any_ok else None, "; ".join(dict.fromkeys(problems)))
        self.party_cache[key] = res
        return res

    def parties_by_name(self, name: str):
        return self._parties([f"OrganizationName='{_q(name)}'",
                              f"UPPER(OrganizationName)='{_q(name.upper())}'"])

    def party_by_number(self, number: str):
        items, problem = self._parties([f"PartyNumber='{_q(number)}'"])
        if items is None:
            return None, f"customer {problem}"
        return (items[0] if items else {}), ""

    def _account_rows(self, criteria: str):
        """customerAccountSitesLOV rows. Fusion requires a site purpose, so try bill-to then ship-to sites."""
        problems, any_ok, rows = [], False, []
        for purpose in ("BILL_TO", "SHIP_TO"):
            items, problem = _get_all(self.session, self.settings, ACCOUNT_SITES_PATH,
                                      {"finder": f"ReceivablesCustomerAccountFinder;{criteria},SitePurpose={purpose}",
                                       "limit": 100}, max_pages=1)
            if items is None:
                problems.append(problem)
                continue
            any_ok = True
            rows.extend(items)
            if items:
                break
        return (rows if any_ok else None), (problems[0] if problems else "")

    def account(self, number: str):
        """Customer account by account number -> ({CustomerAccountId, PartyNumber, CustomerName} or {}, problem)."""
        if number not in self.acct_cache:
            items, problem = self._account_rows(f"AccountNumber={number}")
            if items is None:
                self.acct_cache[number] = (None, f"account {problem}")
            else:
                hits = [i for i in items if _text_id(i.get("AccountNumber") or "") == number]
                self.acct_cache[number] = ((hits[0] if hits else {}), "")
        return self.acct_cache[number]

    def accounts_for_name(self, name: str) -> str:
        items, _ = self._account_rows(f"CustomerName={name}")
        pairs = sorted({(str(i.get("PartyNumber")), str(i.get("AccountNumber"))) for i in items or []})
        return "; ".join(f"party {p} account {a}" for p, a in pairs)

    # ---- per order
    def _pick_by_name(self, name: str, order: Order, role: str):
        items, problem = self.parties_by_name(name)
        if items is None:
            return None, f"customer {problem}"
        if not items:
            extra = f" (lookup notes: {problem})" if problem else ""
            order.errors.append(f"{role} '{name}' not found in Fusion{extra}")
            return None, ""
        if len(items) > 1:
            accts = self.accounts_for_name(name)
            listing = accts or ", ".join(f"party {p.get('PartyNumber')}" for p in items)
            order.errors.append(f"{len(items)} customers in Fusion are named '{name}' ({listing}). "
                                f"Add the Bill To Customer Account or a Customer Number to choose one")
            return None, ""
        return items[0], ""

    def resolve(self, order: Order) -> None:
        h = order.header
        name = str(h.get("customer") or "").strip()
        offline = []

        # 1. bill-to account
        acct = None
        if h.get("bill_to_account") not in (None, ""):
            acct_no = _text_id(h["bill_to_account"])
            acct, problem = self.account(acct_no)
            if acct is None:
                offline.append(problem)
            elif not acct:
                order.errors.append(f"Bill To Customer Account {acct_no} not found in Fusion")
            else:
                order.bill_to_account_id = acct.get("CustomerAccountId")
                want = h.get("bill_to_name") or name
                if want and _name_key(want) != _name_key(acct.get("CustomerName")):
                    order.errors.append(
                        f"Bill To Customer Account {acct_no} belongs to '{acct.get('CustomerName')}', "
                        f"not '{want}'")

        # 2. buying customer
        party = None
        if h.get("customer_number") not in (None, ""):
            cnum = _text_id(h["customer_number"])
            party, problem = self.party_by_number(cnum)
            if party is None:
                offline.append(problem)
            elif not party:
                order.errors.append(f"Customer Number {cnum} not found in Fusion")
                party = None
            elif name and _name_key(name) != _name_key(party.get("OrganizationName")):
                order.errors.append(f"Customer Number {cnum} is '{party.get('OrganizationName')}', not '{name}'")
                party = None
        elif acct and _name_key(acct.get("CustomerName")) == _name_key(name):
            party, problem = self.party_by_number(str(acct.get("PartyNumber")))
            if party is None:
                offline.append(problem)
            party = party or None
        elif name:
            party, problem = self._pick_by_name(name, order, "Customer")
            if problem:
                offline.append(problem)
        if party:
            order.buying_party_id = party.get("PartyId")
            order.customer_used = f"{party.get('OrganizationName')} (party {party.get('PartyNumber')})"
            order.notes.append(f"Customer {order.customer_used}")

        # 3. ship-to
        self._resolve_ship_to(order, party, acct, offline)
        if offline:
            order.notes.append("Customer sent as written, " + offline[0])
        if order.errors and offline:
            order.errors.append("Lookup problems: " + "; ".join(dict.fromkeys(offline)))

    def _resolve_ship_to(self, order: Order, party, acct, offline: list) -> None:
        h = order.header
        base = ship_to_from_sheet(h)
        st_name = str(h.get("ship_to_name") or "").strip()
        if "SiteId" in base or not st_name or not (h.get("ship_to_address") or h.get("ship_to_site")):
            order.ship_to = base
            return
        site_no = _text_id(h["ship_to_site"]) if h.get("ship_to_site") not in (None, "") else None
        st_party, problem = None, ""
        if party and _name_key(st_name) == _name_key(party.get("OrganizationName")):
            st_party = party
        elif acct and _name_key(st_name) == _name_key(acct.get("CustomerName")):
            st_party, problem = self.party_by_number(str(acct.get("PartyNumber")))
        else:
            n_err = len(order.errors)
            st_party, problem = self._pick_by_name(st_name, order, "Ship To Customer")
            if len(order.errors) > n_err:
                return
        if st_party is None or problem:
            if site_no:
                order.errors.append(f"Ship-to: could not look up site {site_no}, {problem or 'customer unknown'}")
                return
            order.ship_to = base
            if problem:
                offline.append(problem)
            return
        addrs = st_party.get("Address") or []
        if not addrs:
            order.errors.append(f"Ship-to: '{st_name}' has no addresses in Fusion")
            return
        hit, problem, warn = match_site(addrs, h.get("ship_to_address"), site_no)
        if hit is None:
            order.errors.append(f"Ship-to: {problem}")
            return
        order.ship_to = {"PartyName": st_name, "SiteId": hit.get("AddressId"), "PartyId": st_party.get("PartyId")}
        order.ship_to_used = f"Site {hit.get('AddressNumber') or hit.get('AddressId')}: {describe_address(hit)}"
        order.notes.append(f"Ship-to {order.ship_to_used}")
        if warn:
            order.notes.append("Warning: " + warn)


def _q(text: str) -> str:
    return str(text).replace("'", "''")


def _name_key(text) -> str:
    return re.sub(r"[^a-z0-9]", "", str(text or "").lower())


HUB_ORGS_PATH = "/crmRestApi/resources/11.13.18.05/hubOrganizations"
ACCOUNT_SITES_PATH = "/fscmRestApi/resources/11.13.18.05/customerAccountSitesLOV"


LOOKUPS_PATH = "/fscmRestApi/resources/11.13.18.05/fndStaticLookups"


class LookupResolver:
    """Translate a value shown on the order page (e.g. 'Standard Order') into its lookup code."""

    def __init__(self, session, settings, lookup_types: list[str], label: str):
        self.session, self.settings = session, settings
        self.lookup_types, self.label = lookup_types, label
        self.loaded = False
        self.by_text: dict[str, str] = {}
        self.names: list[str] = []
        self.problem = ""

    def _load(self):
        self.loaded = True
        last_problem = ""
        for lt in self.lookup_types:
            items, problem = _get_all(self.session, self.settings, LOOKUPS_PATH,
                                      {"finder": f"LookupTypeFinder;BindLookupType={lt}"})
            if items is None:
                last_problem = problem
                continue
            for it in items:
                if it.get("EnabledFlag") not in (None, "Y", True):
                    continue
                code, meaning = it.get("LookupCode"), it.get("Meaning")
                if not code:
                    continue
                self.by_text[str(code).strip().upper()] = code
                if meaning:
                    self.by_text[str(meaning).strip().upper()] = code
                    self.names.append(str(meaning))
            if self.by_text:
                return
        self.problem = f"{self.label} {last_problem or 'lookup returned no values'}"

    def code_for(self, value: str, order: Order) -> str | None:
        """Return the code, or None after recording an error. Falls back to the raw value."""
        if not self.loaded:
            self._load()
        value = str(value).strip()
        if self.problem:
            order.notes.append(f"{self.label.capitalize()} sent as written, {self.problem}")
            return value
        code = self.by_text.get(value.upper())
        if code is None:
            order.errors.append(f"{self.label.capitalize()} '{value}' not found in Fusion. Valid values: "
                                + ", ".join(sorted(set(self.names))))
        return code


CARRIERS_PATH = "/fscmRestApi/resources/11.13.18.05/carriers"


def _ship_key(text) -> str:
    return re.sub(r"[^a-z0-9]", "", str(text or "").lower())


class ShipMethodResolver:
    """Turn a shipping method as shown in Fusion (e.g. 'UPS Parcel Ground') into carrier, mode and service level."""

    def __init__(self, session, settings):
        self.session, self.settings = session, settings
        self.loaded = False
        self.methods: dict[str, dict] = {}
        self.names: list[str] = []
        self.problem = ""

    def _load(self):
        self.loaded = True
        items, problem = _get_all(self.session, self.settings, CARRIERS_PATH,
                                  {"expand": "shippingMethods", "limit": 200})
        if items is None:
            self.problem = f"ship method {problem}"
            return
        for c in items:
            if c.get("ActiveFlag") is False:
                continue
            carrier = c.get("CarrierName") or c.get("PartyName") or ""
            for m in c.get("shippingMethods") or []:
                if m.get("ActiveFlag") is False:
                    continue
                entry = {"ShippingCarrierId": c.get("CarrierId"),
                         "ShippingMode": m.get("ModeOfTransport"),
                         "ShippingServiceLevel": m.get("ServiceLevel")}
                display = " ".join(x for x in (carrier, m.get("ModeOfTransport"), m.get("ServiceLevel")) if x)
                self.names.append(display)
                for k in (display, m.get("ShipMethodCode"),
                          " ".join(x for x in (carrier, m.get("ServiceLevel"), m.get("ModeOfTransport")) if x)):
                    if k:
                        self.methods.setdefault(_ship_key(k), entry)
        if not self.methods:
            self.problem = "no shipping methods returned by Fusion"

    def resolve(self, value: str, order: Order) -> dict | None:
        if not self.loaded:
            self._load()
        if self.problem:
            order.errors.append(f"Ship method '{value}' could not be checked: {self.problem}")
            return None
        hit = self.methods.get(_ship_key(value))
        if hit is None:
            order.errors.append(f"Ship method '{value}' not found in Fusion. Valid values: "
                                + ", ".join(sorted(set(self.names))[:40]))
        return hit


def _num(v):
    f = float(v)
    return int(f) if f.is_integer() else f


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
    if order.buying_party_id:
        payload["BuyingPartyId"] = order.buying_party_id
    bill = {}
    if h.get("bill_to_name"):
        bill["PartyName"] = str(h["bill_to_name"])
    if h.get("bill_to_account") not in (None, ""):
        bill["AccountNumber"] = _text_id(h["bill_to_account"])
    if order.bill_to_account_id:
        bill["CustomerAccountId"] = order.bill_to_account_id
    if bill:
        payload["billToCustomer"] = [bill]
    ship = order.ship_to if order.ship_to is not None else ship_to_from_sheet(h)
    if ship:
        payload["shipToCustomer"] = [ship]
    if h.get("shipping_instructions"):
        payload["ShippingInstructions"] = str(h["shipping_instructions"])
    if h.get("packing_instructions"):
        payload["PackingInstructions"] = str(h["packing_instructions"])
    if order.freight_terms_code:
        payload["FreightTermsCode"] = order.freight_terms_code
    elif h.get("freight_terms"):
        payload["FreightTerms"] = str(h["freight_terms"])
    if order.ship_method:
        payload.update(order.ship_method)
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


def process_orders(orders: list[Order], settings: Settings, next_number: Callable[[], str],
                   progress: Callable[[int, int, Order], None] | None = None,
                   validate_only: bool = False,
                   should_stop: Callable[[], bool] | None = None) -> None:
    """Check and create orders. next_number() hands out the order number for each order sent."""
    session = requests.Session()
    online = bool(settings.base_url and settings.password)
    customers = CustomerResolver(session, settings) if online else None
    types = LookupResolver(session, settings, ["ORA_DOO_ORDER_TYPES"], "order type") if online else None
    freight = LookupResolver(session, settings, ["ORA_FREIGHT_TERMS", "FREIGHT_TERMS"],
                             "freight terms") if online else None
    methods = ShipMethodResolver(session, settings) if online else None
    total = len(orders)
    for i, order in enumerate(orders, start=1):
        if should_stop and should_stop():
            for o in orders[i - 1:]:
                if not o.status:
                    o.status, o.message = "Skipped", "Run was stopped"
            break
        h = order.header
        if order.status != "Invalid" and online:
            if h.get("order_type"):
                order.order_type_code = types.code_for(h["order_type"], order)
            if h.get("freight_terms"):
                order.freight_terms_code = freight.code_for(h["freight_terms"], order)
            if h.get("ship_method"):
                order.ship_method = methods.resolve(str(h["ship_method"]), order)
            customers.resolve(order)
            if order.errors:
                order.status, order.message = "Invalid", "; ".join(dict.fromkeys(order.errors))
        if order.status != "Invalid":
            notes = ("; " + "; ".join(order.notes)) if order.notes else ""
            if validate_only:
                order.status, order.message = "Valid", "Passed checks (not sent)" + notes
            else:
                order.source_ref = next_number()
                payload = build_payload(order, settings, order.source_ref)
                ok, number, msg = create_order(session, settings, payload)
                order.status = "Created" if ok else "Failed"
                order.order_number, order.message = number, msg + (notes if ok else "")
        if progress:
            progress(i, total, order)


# ---------------------------------------------------------------- results

def write_results(input_path: str, orders: list[Order], out_path: str) -> None:
    """Copy the input workbook and add result columns."""
    wb = openpyxl.load_workbook(input_path)
    ws = wb.worksheets[0]
    last_col = ws.max_column
    while last_col > 1 and ws.cell(1, last_col).value in (None, ""):
        last_col -= 1
    titles = ["Result Status", "Fusion Order Number", "Source Order Number", "Ship-To Used", "Result Message"]
    for j, t in enumerate(titles, start=1):
        c = ws.cell(1, last_col + j, t)
        c.font = openpyxl.styles.Font(bold=True)
    fills = {
        "Created": "C6EFCE", "Valid": "C6EFCE",
        "Failed": "FFC7CE", "Invalid": "FFC7CE", "Skipped": "FFEB9C",
    }
    for order in orders:
        for row in order.rows:
            vals = [order.status, order.order_number, order.source_ref, order.ship_to_used, order.message]
            for j, val in enumerate(vals, start=1):
                c = ws.cell(row.excel_row, last_col + j, val)
                if j == 1 and order.status in fills:
                    c.fill = openpyxl.styles.PatternFill("solid", fgColor=fills[order.status])
    widths = [14, 18, 20, 45, 90]
    for j, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(last_col + j)].width = w
    wb.save(out_path)
