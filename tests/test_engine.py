import datetime as dt
import json
import threading
from http.server import BaseHTTPRequestHandler, HTTPServer

import openpyxl
import pytest

from mso import engine
from mso.numbering import OrderNumberer


def numbers(initials="AM"):
    return OrderNumberer(initials, today=lambda: dt.date(2026, 12, 13)).next

HEAD = ['Business Unit', 'Customer', 'Order Type', 'Customer Purchase Order', 'Requested Date',
        'Line#', 'Item', 'Quantity', 'UOM', 'Payment Terms', 'Warehouse']


def make_book(tmp_path, rows, headers=HEAD):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(headers)
    for r in rows:
        ws.append(r)
    p = tmp_path / "orders.xlsx"
    wb.save(p)
    return str(p)


D = dt.datetime(2027, 1, 1)
GOOD = [
    ['ERGO US BU', 'TD SYNNEX CORP', 'GENERAL', 'PO1', D, 1, 'SV42-6301-1', 2, 'Each', '30 Net', None],
    ['ERGO US BU', 'TD SYNNEX CORP', 'GENERAL', 'PO1', D, 2, 'SV42-6102-1', 1, None, '30 Net', 'M1'],
    [None] * 11,
    ['ERGO US BU', 'ACME', 'GENERAL', 'PO2', D, 1, 'X1', 5, 'Each', '30 Net', None],
]
SETTINGS = engine.Settings("https://x.example.com", "u", "p")


def load(tmp_path, rows, headers=HEAD):
    _, rs, lookup = engine.read_rows(make_book(tmp_path, rows, headers))
    return engine.group_orders(rs, lookup)


def test_grouping_by_line_one(tmp_path):
    orders = load(tmp_path, GOOD)
    assert [len(o.rows) for o in orders] == [2, 1]
    assert all(o.status == "" for o in orders)


def test_original_template_without_quantity_is_flagged(tmp_path):
    hdr = [h for h in HEAD if h not in ("Quantity", "UOM")]
    rows = [[v for i, v in enumerate(r) if HEAD[i] not in ("Quantity", "UOM")] for r in GOOD]
    orders = load(tmp_path, rows, hdr)
    assert all(o.status == "Invalid" for o in orders)
    assert "quantity" in orders[0].message


def test_validation_errors(tmp_path):
    rows = [
        ['BU', 'C', 'T', 'PO', D, 2, 'I', 1, None, None, None],     # does not start with 1
        ['BU', 'C', 'T', 'PO', D, 1, 'I', 0, None, None, None],     # qty 0
        ['BU', 'OTHER', 'T', 'PO', 'notadate', 2, None, 1, None, None, None],
    ]
    orders = load(tmp_path, rows)
    assert orders[0].status == "Invalid" and "Line# 1" in orders[0].message
    m = orders[1].message
    assert "greater than 0" in m and "differs" in m and "item is blank" in m and "not a valid date" in m


def test_payload(tmp_path):
    o = load(tmp_path, GOOD)[0]
    p = engine.build_payload(o, SETTINGS, "MSO-1-0001")
    assert p["SubmittedFlag"] is True
    assert p["BuyingPartyName"] == "TD SYNNEX CORP"
    assert p["BusinessUnitName"] == "ERGO US BU"
    assert p["TransactionTypeCode"] == "GENERAL"
    assert p["CustomerPONumber"] == "PO1"
    l1, l2 = p["lines"]
    assert l1["ProductNumber"] == "SV42-6301-1" and l1["OrderedQuantity"] == 2
    assert l1["RequestedShipDate"] == "2027-01-01T00:00:00+00:00"
    assert l1["PaymentTerms"] == "30 Net"
    assert "RequestedFulfillmentOrganizationCode" not in l1
    assert l2["OrderedUOM"] == "Each" and l2["RequestedFulfillmentOrganizationCode"] == "M1"
    json.dumps(p)


SYNNEX_ADDRS = [
    {"AddressId": 300000111, "AddressNumber": "1001", "Address1": "44201 Nobel Dr",
     "City": "Fremont", "State": "CA", "PostalCode": "94538-3178"},
    {"AddressId": 300000222, "AddressNumber": "1002", "Address1": "1 Main St",
     "City": "Clearwater", "State": "FL", "PostalCode": "33760"}]
PARTIES = [
    {"PartyId": 777, "PartyNumber": "P777", "OrganizationName": "TD SYNNEX CORP", "Address": SYNNEX_ADDRS,
     "_sales": False},   # a customer that is not a sales account: only the Customer Hub lists it
    {"PartyId": 778, "PartyNumber": "P778", "OrganizationName": "Mixed Case Inc", "Address": []},
    {"PartyId": 888, "PartyNumber": "P888", "OrganizationName": "ACME", "Address": []},
    {"PartyId": 901, "PartyNumber": "P901", "OrganizationName": "DUP CO", "Address": [
        {"AddressId": 501, "AddressNumber": "5001", "Address1": "10 Oak St", "City": "Austin",
         "State": "TX", "PostalCode": "73301"}]},
    {"PartyId": 902, "PartyNumber": "P902", "OrganizationName": "DUP CO", "Address": [
        {"AddressId": 502, "AddressNumber": "5002", "Address1": "10 Oak Street", "City": "Austin",
         "State": "TX", "PostalCode": "73301"}]},
]
ACCOUNTS = [
    {"AccountNumber": "45001", "CustomerAccountId": 9001, "CustomerName": "TD SYNNEX CORP", "PartyNumber": "P777"},
    {"AccountNumber": "45002", "CustomerAccountId": 9002, "CustomerName": "TD SYNNEX CORP", "PartyNumber": "P777"},
    {"AccountNumber": "61001", "CustomerAccountId": 9101, "CustomerName": "DUP CO", "PartyNumber": "P901"},
    {"AccountNumber": "62001", "CustomerAccountId": 9201, "CustomerName": "DUP CO", "PartyNumber": "P902"},
]


class FakeFusion(BaseHTTPRequestHandler):
    received = []
    hub_only = False

    def do_POST(self):
        body = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
        FakeFusion.received.append((self.path, self.headers.get("Authorization"), body))
        if body["BuyingPartyName"] == "ACME":
            self.send_response(400)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(b"The customer ACME is not valid.")
        else:
            self.send_response(201)
            self.send_header("Content-Type", "application/json")
            self.end_headers()
            self.wfile.write(json.dumps({"OrderNumber": "100234", "StatusCode": "OPEN"}).encode())

    def do_GET(self):
        FakeFusion.received.append((self.path, self.headers.get("Authorization"), None))
        from urllib.parse import urlparse, parse_qs
        qs = {k: v[0] for k, v in parse_qs(urlparse(self.path).query).items()}
        path = urlparse(self.path).path
        if "fndStaticLookups" in path and "FREIGHT" in qs.get("finder", ""):
            body = {"items": [] if "ORA_FREIGHT_TERMS" in qs["finder"] else [
                {"LookupCode": "PREPAID", "Meaning": "Prepaid", "EnabledFlag": "Y"},
                {"LookupCode": "COLLECT", "Meaning": "Collect", "EnabledFlag": "Y"}]}
        elif "carriers" in path:
            body = {"items": [{"CarrierId": 5001, "CarrierName": "UPS", "ActiveFlag": True, "shippingMethods": [
                {"ShipMethodCode": "UPS-PARCEL-GROUND", "ModeOfTransport": "Parcel", "ServiceLevel": "Ground",
                 "ActiveFlag": True}]}], "hasMore": False}
        elif "fndStaticLookups" in path:
            body = {"items": [
                {"LookupCode": "GENERAL", "Meaning": "General Order", "EnabledFlag": "Y"},
                {"LookupCode": "STD", "Meaning": "Standard Order", "EnabledFlag": "Y"},
                {"LookupCode": "OLD", "Meaning": "Old Type", "EnabledFlag": "N"}]}
        elif "customerAccountSitesLOV" in path:
            f = dict(x.split("=", 1) for x in qs["finder"].split(";", 1)[1].split(","))
            if "SitePurpose" not in f:
                self.send_response(400); self.end_headers()
                self.wfile.write(b"Attribute bindSitePurpose is required."); return
            rows = [a for a in ACCOUNTS if ("AccountNumber" not in f or a["AccountNumber"] == f["AccountNumber"])
                    and ("CustomerName" not in f or a["CustomerName"] == f["CustomerName"])]
            body = {"items": rows}
        elif "accounts" in path or "hubOrganizations" in path:
            if FakeFusion.hub_only and "accounts" in path:
                self.send_response(403); self.end_headers(); return
            field, value = qs["q"].split("=", 1)
            value = value.strip("'").replace("''", "'")
            up = field.startswith("UPPER(")
            field = field[6:-1] if up else field
            pool = PARTIES if "hubOrganizations" in path else [p for p in PARTIES if p.get("_sales", True)]
            body = {"items": [{k: v for k, v in p.items() if k != "_sales"} for p in pool
                              if (str(p[field]).upper() if up else str(p[field])) == value]}
        else:
            body = {"items": []}
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.end_headers()
        self.wfile.write(json.dumps(body).encode())

    def log_message(self, *a):
        pass


@pytest.fixture
def server():
    srv = HTTPServer(("127.0.0.1", 0), FakeFusion)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    yield f"http://127.0.0.1:{srv.server_port}"
    srv.shutdown()


def test_end_to_end(tmp_path, server):
    FakeFusion.received.clear()
    path = make_book(tmp_path, GOOD)
    _, rs, lookup = engine.read_rows(path)
    orders = engine.group_orders(rs, lookup)
    s = engine.Settings(server, "user", "pw")
    engine.process_orders(orders, s, numbers())
    assert [o.status for o in orders] == ["Created", "Failed"]
    assert orders[0].order_number == "100234"
    assert "ACME is not valid" in orders[1].message
    first_post = [r for r in FakeFusion.received if r[2]][0]
    assert first_post[0] == engine.API_PATH
    assert first_post[1].startswith("Basic ")
    assert first_post[2]["TransactionTypeCode"] == "GENERAL"  # code given directly still works
    out = tmp_path / "out.xlsx"
    engine.write_results(path, orders, str(out))
    ws = openpyxl.load_workbook(out).active
    assert ws.cell(1, 12).value == "Result Status"
    assert ws.cell(2, 13).value == "100234" and ws.cell(3, 13).value == "100234"
    assert ws.cell(5, 12).value == "Failed"


NEW_HEAD = ['Business Unit', 'Customer', 'Bill To Customer Name', 'Bill To customer Account',
            'Ship To Customer Name', 'Ship To Address', 'Order Type', 'Customer Purchase Order',
            'Requested Date', 'Line#', 'Item', 'Payment Terms', 'Warehouse', 'Quantity', 'UOM']
ADDR = '44201 NOBEL DR,Alameda,Fremont, CA 94538'
NEW_ROWS = [
    ['ERGO US BU', 'TD SYNNEX CORP', 'TD SYNNEX CORP', 45001, 'TD SYNNEX CORP', ADDR, 'GENERAL',
     'PO1', D, 1, 'SV42-6301-1', '30 Net', None, 1, 'Each'],
    ['ERGO US BU', 'TD SYNNEX CORP', 'TD SYNNEX CORP', 45001, 'TD SYNNEX CORP', ADDR, 'GENERAL',
     'PO1', D, 2, 'SV42-6102-1', '30 Net', None, 1, 'Each'],
    ['ERGO US BU', 'TD SYNNEX CORP', 'TD SYNNEX CORP', 45001, 'TD SYNNEX CORP', '9 Nowhere Rd, Fremont, CA 94538',
     'GENERAL', 'PO2', D, 1, 'SV42-6301-1', '30 Net', None, 1, 'Each'],
]


def test_parse_address():
    a = engine.parse_address(ADDR)
    assert a == {"Address1": "44201 NOBEL DR", "Address2": "Alameda", "City": "Fremont",
                 "State": "CA", "PostalCode": "94538"}


def test_new_template_payload_without_lookup(tmp_path):
    o = load(tmp_path, NEW_ROWS, NEW_HEAD)[0]
    p = engine.build_payload(o, SETTINGS, "S1")
    assert p["billToCustomer"] == [{"PartyName": "TD SYNNEX CORP", "AccountNumber": "45001"}]
    assert p["shipToCustomer"][0]["PartyName"] == "TD SYNNEX CORP"
    assert p["shipToCustomer"][0]["Address1"] == "44201 NOBEL DR"
    assert p["lines"][0]["OrderedQuantity"] == 1


def test_ship_to_differs_between_lines_is_flagged(tmp_path):
    rows = [list(r) for r in NEW_ROWS[:2]]
    rows[1][5] = '1 Main St, Clearwater, FL 33760'
    o = load(tmp_path, rows, NEW_HEAD)[0]
    assert o.status == "Invalid" and "ship to address" in o.message


def test_ship_to_lookup_end_to_end(tmp_path, server):
    FakeFusion.received.clear()
    path = make_book(tmp_path, NEW_ROWS, NEW_HEAD)
    _, rs, lookup = engine.read_rows(path)
    orders = engine.group_orders(rs, lookup)
    engine.process_orders(orders, engine.Settings(server, "u", "p"), numbers())
    assert orders[0].status == "Created", orders[0].message
    assert "Ship-to Site 1001: 44201 Nobel Dr" in orders[0].message
    assert orders[1].status == "Invalid" and "no address of this customer matches" in orders[1].message
    posts = [b for path_, _, b in FakeFusion.received if b]
    assert len(posts) == 1
    assert posts[0]["shipToCustomer"] == [{"PartyName": "TD SYNNEX CORP", "SiteId": 300000111, "PartyId": 777}]
    assert posts[0]["billToCustomer"][0] == {"PartyName": "TD SYNNEX CORP", "AccountNumber": "45001",
                                             "CustomerAccountId": 9001}
    assert posts[0]["BuyingPartyId"] == 777
    gets = [path_ for path_, _, b in FakeFusion.received if b is None and "accounts" in path_]
    assert len(gets) == 1  # cached per customer


def test_lookup_unavailable_falls_back_to_text(tmp_path, server, monkeypatch):
    monkeypatch.setattr(engine, "ACCOUNTS_PATH", "/nope")
    class R:
        status_code = 403
        text = "Forbidden"
        def json(self): raise ValueError
    o = load(tmp_path, NEW_ROWS[:1], NEW_HEAD)[0]
    res = engine.CustomerResolver(type("S", (), {"get": lambda *a, **k: R()})(), SETTINGS)
    res.resolve(o)
    assert not o.errors and o.ship_to["Address1"] == "44201 NOBEL DR"
    assert "Customer sent as written" in o.notes[0]


def test_ship_to_site_number(tmp_path, server):
    FakeFusion.received.clear()
    head = [("Ship To Site" if h == "Ship To Address" else h) for h in NEW_HEAD]
    rows = [list(r) for r in NEW_ROWS[:2]]
    for r in rows:
        r[5] = 1002
    path = make_book(tmp_path, rows, head)
    _, rs, lookup = engine.read_rows(path)
    orders = engine.group_orders(rs, lookup)
    engine.process_orders(orders, engine.Settings(server, "u", "p"), numbers())
    assert orders[0].status == "Created", orders[0].message
    post = [b for _, _, b in FakeFusion.received if b][0]
    assert post["shipToCustomer"] == [{"PartyName": "TD SYNNEX CORP", "SiteId": 300000222, "PartyId": 777}]


def test_ship_to_site_number_unknown(tmp_path, server):
    head = [("Ship To Site" if h == "Ship To Address" else h) for h in NEW_HEAD]
    rows = [list(NEW_ROWS[0])]
    rows[0][5] = 17008
    orders = load(tmp_path, rows, head)
    engine.process_orders(orders, engine.Settings(server, "u", "p"), numbers())
    assert orders[0].status == "Invalid" and "site number 17008 not found" in orders[0].message


def test_order_type_name_to_code(tmp_path, server):
    FakeFusion.received.clear()
    rows = [list(r) for r in NEW_ROWS[:3]]
    rows[0][6] = rows[1][6] = "Standard Order"
    rows[2][6] = "Old Type"
    rows[2][5] = ADDR
    orders = load(tmp_path, rows, NEW_HEAD)
    engine.process_orders(orders, engine.Settings(server, "u", "p"), numbers())
    assert orders[0].status == "Created", orders[0].message
    post = [b for _, _, b in FakeFusion.received if b][0]
    assert post["TransactionTypeCode"] == "STD"
    assert orders[1].status == "Invalid" and "Order type 'Old Type' not found" in orders[1].message
    assert "General Order, Standard Order" in orders[1].message
    lookups = [p for p, _, b in FakeFusion.received if b is None and "fndStaticLookups" in p]
    assert len(lookups) == 1


# ---------------------------------------------------------------- v1.4 requirements

def test_order_numbers_daily_sequence(tmp_path):
    store = tmp_path / "seq.json"
    day = {"d": dt.date(2026, 12, 13)}
    n = OrderNumberer("am", store, today=lambda: day["d"])
    assert n.peek() == "AM20261213100"
    assert [n.next(), n.next()] == ["AM20261213100", "AM20261213101"]
    # a later run the same day carries on
    assert OrderNumberer("AM", store, today=lambda: day["d"]).next() == "AM20261213102"
    # other initials keep their own count
    assert OrderNumberer("JS", store, today=lambda: day["d"]).next() == "JS20261213100"
    day["d"] = dt.date(2026, 12, 14)
    assert n.next() == "AM20261214100"


def test_order_number_sent_and_written(tmp_path, server):
    FakeFusion.received.clear()
    path = make_book(tmp_path, GOOD)
    _, rs, lookup = engine.read_rows(path)
    orders = engine.group_orders(rs, lookup)
    engine.process_orders(orders, engine.Settings(server, "u", "p"), numbers())
    post = [b for _, _, b in FakeFusion.received if b][0]
    assert post["SourceTransactionNumber"] == "AM20261213100"
    assert orders[0].source_ref == "AM20261213100"
    assert orders[1].source_ref == "AM20261213101"   # failed orders still use up a number
    out = tmp_path / "o.xlsx"
    engine.write_results(path, orders, str(out))
    ws = openpyxl.load_workbook(out).active
    assert ws.cell(1, 14).value == "Source Order Number" and ws.cell(2, 14).value == "AM20261213100"


def test_check_only_uses_no_numbers(tmp_path, server):
    orders = load(tmp_path, GOOD)
    used = []
    engine.process_orders(orders, engine.Settings(server, "u", "p"), lambda: used.append(1) or "X",
                          validate_only=True)
    assert not used and orders[0].status == "Valid"


FUSION_ADDRS = [
    {"AddressId": 1, "AddressNumber": "1001", "Address1": "44201 Nobel Dr", "City": "Fremont",
     "State": "CA", "PostalCode": "94538-3178", "AddressPurpose": [{"Purpose": "SHIP_TO"}]},
    {"AddressId": 2, "AddressNumber": "1002", "Address1": "44210 Nobel Dr", "City": "Fremont",
     "State": "CA", "PostalCode": "94538", "AddressPurpose": [{"Purpose": "SHIP_TO"}]},
    {"AddressId": 3, "AddressNumber": "1003", "Address1": "16202 Bay Vista Drive Suite 100",
     "City": "Clearwater", "State": "FL", "PostalCode": "33760"},
]


@pytest.mark.parametrize("typed,site", [
    ("44201 NOBEL DRIVE, Fremont, CA 94538", "1001"),
    ("44201 Nobel Dr., Suite 5, Fremont, CA 94538", "1001"),
    ("16202 Bay Vista Dr, Clearwater, FL 33760", "1003"),
    ("16202 Bayvista Dr, Clearwater, FL 33760", "1003"),        # close spelling
])
def test_address_matching_tolerant(typed, site):
    hit, problem, _ = engine.match_site(FUSION_ADDRS, typed, None)
    assert hit is not None, problem
    assert hit["AddressNumber"] == site


def test_address_no_match_lists_sites():
    hit, problem, _ = engine.match_site(FUSION_ADDRS, "99 Elm St, Fremont, CA 94538", None)
    assert hit is None
    assert "site 1001: 44201 Nobel Dr, Fremont, CA 94538-3178" in problem


def test_site_number_wins_with_warning():
    hit, problem, warn = engine.match_site(FUSION_ADDRS, "16202 Bay Vista Dr, Clearwater, FL 33760", "1001")
    assert hit["AddressNumber"] == "1001" and not problem
    assert "does not match site 1001" in warn
    hit, _, warn = engine.match_site(FUSION_ADDRS, "44201 Nobel Drive, Fremont, CA 94538", "1001")
    assert warn == ""


SHIP_HEAD = NEW_HEAD + ["Shipping Instructions", "Packing Instructions", "Freight Terms", "Ship Method"]


def test_shipping_columns(tmp_path, server):
    FakeFusion.received.clear()
    extra = ["Call before delivery", "Shrink wrap pallets", "Collect", "UPS-Parcel-Ground"]
    rows = [list(r) + extra for r in NEW_ROWS[:2]]
    bad = list(NEW_ROWS[0]) + ["", "", "Free", "FedEx Air"]
    bad[7] = "PO9"
    rows.append(bad)
    orders = load(tmp_path, rows, SHIP_HEAD)
    engine.process_orders(orders, engine.Settings(server, "u", "p"), numbers())
    assert orders[0].status == "Created", orders[0].message
    post = [b for _, _, b in FakeFusion.received if b][0]
    assert post["ShippingInstructions"] == "Call before delivery"
    assert post["PackingInstructions"] == "Shrink wrap pallets"
    assert post["FreightTermsCode"] == "COLLECT"
    assert post["ShippingCarrierId"] == 5001
    assert post["ShippingMode"] == "Parcel" and post["ShippingServiceLevel"] == "Ground"
    m = orders[1].message
    assert orders[1].status == "Invalid"
    assert "Freight terms 'Free' not found" in m and "Collect, Prepaid" in m
    assert "Ship method 'FedEx Air' not found" in m and "UPS Parcel Ground" in m



# ---------------------------------------------------------------- v1.5: duplicate customer names

CUST_HEAD = ['Business Unit', 'Customer', 'Customer Number', 'Bill To Customer Name', 'Bill To Customer Account',
             'Ship To Customer Name', 'Ship To Address', 'Order Type', 'Line#', 'Item', 'Quantity']


def cust_row(customer, number=None, bill_name=None, acct=None, ship_name=None, addr=None, po_line=1):
    return ['BU', customer, number, bill_name, acct, ship_name, addr, 'GENERAL', po_line, 'X1', 1]


def run(tmp_path, server, row):
    FakeFusion.received.clear()
    orders = load(tmp_path, [row], CUST_HEAD)
    engine.process_orders(orders, engine.Settings(server, "u", "p"), numbers())
    posts = [b for _, _, b in FakeFusion.received if b]
    return orders[0], (posts[0] if posts else None)


def test_duplicate_name_without_account_is_stopped(tmp_path, server):
    o, post = run(tmp_path, server, cust_row("DUP CO"))
    assert o.status == "Invalid" and post is None
    assert "2 customers in Fusion are named 'DUP CO'" in o.message
    assert "party P901 account 61001" in o.message and "party P902 account 62001" in o.message


def test_duplicate_name_pinned_by_account(tmp_path, server):
    o, post = run(tmp_path, server, cust_row("DUP CO", acct=62001, ship_name="DUP CO",
                                             addr="10 Oak St, Austin, TX 73301"))
    assert o.status == "Created", o.message
    assert post["BuyingPartyId"] == 902
    assert post["billToCustomer"][0]["CustomerAccountId"] == 9201
    assert post["shipToCustomer"][0] == {"PartyName": "DUP CO", "SiteId": 502, "PartyId": 902}


def test_duplicate_name_pinned_by_customer_number(tmp_path, server):
    o, post = run(tmp_path, server, cust_row("DUP CO", number="P901"))
    assert o.status == "Created", o.message
    assert post["BuyingPartyId"] == 901


def test_customer_number_name_mismatch(tmp_path, server):
    o, post = run(tmp_path, server, cust_row("ACME", number="P901"))
    assert o.status == "Invalid" and "Customer Number P901 is 'DUP CO', not 'ACME'" in o.message


def test_account_belongs_to_someone_else(tmp_path, server):
    o, post = run(tmp_path, server, cust_row("DUP CO", bill_name="DUP CO", acct=45001))
    assert o.status == "Invalid"
    assert "Bill To Customer Account 45001 belongs to 'TD SYNNEX CORP', not 'DUP CO'" in o.message


def test_unknown_account_and_customer(tmp_path, server):
    o, _ = run(tmp_path, server, cust_row("NOBODY INC", acct=11111))
    assert "Bill To Customer Account 11111 not found" in o.message
    assert "Customer 'NOBODY INC' not found" in o.message


def test_ship_to_customer_ambiguous(tmp_path, server):
    o, _ = run(tmp_path, server, cust_row("TD SYNNEX CORP", acct=45001, ship_name="DUP CO",
                                         addr="10 Oak St, Austin, TX 73301"))
    assert o.status == "Invalid" and "customers in Fusion are named 'DUP CO'" in o.message



def test_customer_found_in_hub_when_not_a_sales_account(tmp_path, server):
    # no bill-to account: must find TD SYNNEX CORP by name through hubOrganizations
    o, post = run(tmp_path, server, cust_row("TD SYNNEX CORP", ship_name="TD SYNNEX CORP",
                                             addr="44201 Nobel Drive, Fremont, CA 94538"))
    assert o.status == "Created", o.message
    assert post["BuyingPartyId"] == 777 and post["shipToCustomer"][0]["SiteId"] == 300000111


def test_customer_name_case_insensitive(tmp_path, server):
    o, post = run(tmp_path, server, cust_row("MIXED CASE INC"))
    assert o.status == "Created", o.message
    assert post["BuyingPartyId"] == 778


def test_sales_accounts_resource_forbidden(tmp_path, server):
    FakeFusion.hub_only = True
    try:
        o, post = run(tmp_path, server, cust_row("TD SYNNEX CORP", acct=45001))
    finally:
        FakeFusion.hub_only = False
    assert o.status == "Created", o.message
    assert post["BuyingPartyId"] == 777


def test_not_found_message_explains_lookup(tmp_path, server):
    o, _ = run(tmp_path, server, cust_row("NOBODY INC"))
    assert "Customer 'NOBODY INC' not found in Fusion" in o.message


def test_duplicate_error_not_repeated(tmp_path, server):
    o, _ = run(tmp_path, server, cust_row("DUP CO", ship_name="DUP CO", addr="10 Oak St, Austin, TX 73301"))
    assert o.message.count("customers in Fusion are named 'DUP CO'") == 1
