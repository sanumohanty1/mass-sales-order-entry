import datetime as dt
import json
import threading
from http.server import BaseHTTPRequestHandler, HTTPServer

import openpyxl
import pytest

from mso import engine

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


class FakeFusion(BaseHTTPRequestHandler):
    received = []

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
        if "fndStaticLookups" in self.path:
            body = {"items": [
                {"LookupCode": "GENERAL", "Meaning": "General Order", "EnabledFlag": "Y"},
                {"LookupCode": "STD", "Meaning": "Standard Order", "EnabledFlag": "Y"},
                {"LookupCode": "OLD", "Meaning": "Old Type", "EnabledFlag": "N"}]}
        elif "accounts" in self.path and "SYNNEX" in self.path:
            body = {"items": [{"PartyId": 777, "OrganizationName": "TD SYNNEX CORP", "Address": [
                {"AddressId": 300000111, "AddressNumber": "1001", "Address1": "44201 Nobel Dr",
                 "City": "Fremont", "State": "CA", "PostalCode": "94538-3178"},
                {"AddressId": 300000222, "AddressNumber": "1002", "Address1": "1 Main St",
                 "City": "Clearwater", "State": "FL", "PostalCode": "33760"}]}]}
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
    engine.process_orders(orders, s, "B1")
    assert [o.status for o in orders] == ["Created", "Failed"]
    assert orders[0].order_number == "100234"
    assert "ACME is not valid" in orders[1].message
    first_post = [r for r in FakeFusion.received if r[2]][0]
    assert first_post[0] == engine.API_PATH
    assert first_post[1].startswith("Basic ")
    assert first_post[2]["TransactionTypeCode"] == "GENERAL"  # code given directly still works
    out = tmp_path / "out.xlsx"
    engine.write_results(path, orders, str(out), "B1")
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
    engine.process_orders(orders, engine.Settings(server, "u", "p"), "B2")
    assert orders[0].status == "Created", orders[0].message
    assert "Ship-to site 1001" in orders[0].message
    assert orders[1].status == "Invalid" and "no address of this customer matches" in orders[1].message
    posts = [b for path_, _, b in FakeFusion.received if b]
    assert len(posts) == 1
    assert posts[0]["shipToCustomer"] == [{"PartyName": "TD SYNNEX CORP", "SiteId": 300000111, "PartyId": 777}]
    assert posts[0]["billToCustomer"][0]["AccountNumber"] == "45001"
    gets = [path_ for path_, _, b in FakeFusion.received if b is None and "accounts" in path_]
    assert len(gets) == 1  # cached per customer


def test_lookup_unavailable_falls_back_to_text(tmp_path, server, monkeypatch):
    monkeypatch.setattr(engine, "ACCOUNTS_PATH", "/nope")
    class R:
        status_code = 403
        text = "Forbidden"
        def json(self): raise ValueError
    o = load(tmp_path, NEW_ROWS[:1], NEW_HEAD)[0]
    res = engine.ShipToResolver(None, SETTINGS)
    res.session = type("S", (), {"get": lambda *a, **k: R()})()
    res.resolve(o)
    assert not o.errors and o.ship_to["Address1"] == "44201 NOBEL DR"
    assert "sent as text" in o.notes[0]


def test_ship_to_site_number(tmp_path, server):
    FakeFusion.received.clear()
    head = [("Ship To Site" if h == "Ship To Address" else h) for h in NEW_HEAD]
    rows = [list(r) for r in NEW_ROWS[:2]]
    for r in rows:
        r[5] = 1002
    path = make_book(tmp_path, rows, head)
    _, rs, lookup = engine.read_rows(path)
    orders = engine.group_orders(rs, lookup)
    engine.process_orders(orders, engine.Settings(server, "u", "p"), "B3")
    assert orders[0].status == "Created", orders[0].message
    post = [b for _, _, b in FakeFusion.received if b][0]
    assert post["shipToCustomer"] == [{"PartyName": "TD SYNNEX CORP", "SiteId": 300000222, "PartyId": 777}]


def test_ship_to_site_number_unknown(tmp_path, server):
    head = [("Ship To Site" if h == "Ship To Address" else h) for h in NEW_HEAD]
    rows = [list(NEW_ROWS[0])]
    rows[0][5] = 17008
    orders = load(tmp_path, rows, head)
    engine.process_orders(orders, engine.Settings(server, "u", "p"), "B4")
    assert orders[0].status == "Invalid" and "site number 17008 not found" in orders[0].message


def test_order_type_name_to_code(tmp_path, server):
    FakeFusion.received.clear()
    rows = [list(r) for r in NEW_ROWS[:3]]
    rows[0][6] = rows[1][6] = "Standard Order"
    rows[2][6] = "Old Type"
    rows[2][5] = ADDR
    orders = load(tmp_path, rows, NEW_HEAD)
    engine.process_orders(orders, engine.Settings(server, "u", "p"), "B5")
    assert orders[0].status == "Created", orders[0].message
    post = [b for _, _, b in FakeFusion.received if b][0]
    assert post["TransactionTypeCode"] == "STD"
    assert orders[1].status == "Invalid" and "Order type 'Old Type' not found" in orders[1].message
    assert "General Order, Standard Order" in orders[1].message
    lookups = [p for p, _, b in FakeFusion.received if b is None and "fndStaticLookups" in p]
    assert len(lookups) == 1
