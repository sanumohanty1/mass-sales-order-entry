# Mass Sales Order Entry for Oracle Fusion

A small Windows app that reads a spreadsheet of sales orders and creates and submits them in
Oracle Fusion Cloud Order Management through the `salesOrdersForOrderHub` REST API.

## Getting started

1. Download `MassSalesOrderEntry-windows.zip` from the latest release (or the latest build) and unzip it.
2. Run `MassSalesOrderEntry.exe`. Windows SmartScreen may warn because the file is not code-signed:
   click **More info → Run anyway**.
3. On first run, enter:
   * **Fusion URL**, for example `https://abcd-dev1.fa.us2.oraclecloud.com`
   * **Username** and **Password** (basic auth). Click **Test connection**, then **Save**.

   The URL and username are saved in `%APPDATA%\MassSalesOrderEntry\settings.json`.
   The password is saved in **Windows Credential Manager** (entry `MassSalesOrderEntry`), never in a plain file.
   Change them later with **Connection settings…**.
4. Click **Browse…**, choose your order spreadsheet, then:
   * **Check file only** validates the file without sending anything to Fusion.
   * **Create orders in Fusion** creates and submits every valid order.
5. A results workbook is saved next to your input file
   (`<name>_results_<timestamp>.xlsx`) with each row's status, Fusion order number and any error message.

## Spreadsheet layout

Use `Order_Template.xlsx`. The first sheet is read; column order does not matter, headers are matched by name.

| Column | Required | Sent to Fusion as |
|---|---|---|
| Business Unit | Yes | `BusinessUnitName`, `RequestingBusinessUnitName` |
| Customer | Yes | `BuyingPartyName` |
| Bill To Customer Name | No | `billToCustomer.PartyName` |
| Bill To Customer Account | No | `billToCustomer.AccountNumber` |
| Ship To Customer Name | No | `shipToCustomer.PartyName` |
| Ship To Address | No | matched to the customer's site, sent as `shipToCustomer.SiteId` |
| Ship To Site | No | the customer's site number; looked up in Fusion and sent as `shipToCustomer.SiteId` |
| Order Type | Yes | the order type name shown on the order page (or its code); looked up and sent as `TransactionTypeCode` |
| Customer Purchase Order | No | `CustomerPONumber` |
| Requested Date | No | line `RequestedShipDate` |
| Line# | Yes | line number |
| Item | Yes | line `ProductNumber` |
| Quantity | Yes | line `OrderedQuantity` |
| UOM | No (default *Each*) | line `OrderedUOM` |
| Payment Terms | No | line `PaymentTerms` |
| Warehouse | No | line `RequestedFulfillmentOrganizationCode` |
| Currency | No (default *USD*) | `TransactionalCurrencyCode` |

**Ship-to lookup:** when a ship-to name and Ship To Site number are given, the app finds that site
number among the customer's addresses in Fusion and sends its id; an unknown site number flags the order.
If you use Ship To Address instead, the app reads that customer's
addresses from Fusion (`/crmRestApi/resources/11.13.18.05/accounts`) and picks the one whose first
address line and 5-digit ZIP match, e.g. `44201 NOBEL DR,Alameda,Fremont, CA 94538` matches
`44201 Nobel Dr`, ZIP `94538`. If no address matches, that order is flagged and not sent. If the user
is not allowed to read accounts, the address is sent as text and Fusion resolves it. **Check file only**
also runs this lookup when a connection is saved, so you can check ship-tos before creating orders.

**Order type lookup:** the app reads the order types from Fusion (lookup `ORA_DOO_ORDER_TYPES`
via `/fscmRestApi/resources/11.13.18.05/fndStaticLookups`) and converts the name to its code. An unknown
order type flags the order and the message lists the valid names. If the lookup isn't permitted, the
value is sent as written.

**Grouping rule:** a row with `Line# = 1` starts a new order. Following rows with Line# 2, 3, … are
lines of that order. Header values (business unit, customer, bill-to, ship-to, order type, PO, currency) are taken
from line 1; if a later line has a different value, that order is flagged and not sent.

Each order gets a unique source reference `MSO-<timestamp>-<n>` (source system `OPS` by default,
changeable in settings), shown in the results file so you can trace it in Fusion.

## Building from source

```
pip install -r requirements.txt pyinstaller
pyinstaller --onefile --windowed --name MassSalesOrderEntry --hidden-import keyring.backends.Windows run_app.py
```

GitHub Actions builds the exe on every push to `main` and publishes it as a release named after the
version in `mso/__init__.py`. Bump that version to publish a new release.

Run tests with `python -m pytest tests`.
