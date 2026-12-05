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
    assert FakeFusion.received[0][0] == engine.API_PATH
    assert FakeFusion.received[0][1].startswith("Basic ")
    out = tmp_path / "out.xlsx"
    engine.write_results(path, orders, str(out), "B1")
    ws = openpyxl.load_workbook(out).active
    assert ws.cell(1, 12).value == "Result Status"
    assert ws.cell(2, 13).value == "100234" and ws.cell(3, 13).value == "100234"
    assert ws.cell(5, 12).value == "Failed"
