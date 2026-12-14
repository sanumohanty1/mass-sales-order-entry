# Mass Sales Order Entry for Oracle Fusion

A small Windows app that reads a spreadsheet of sales orders and creates and submits them in
Oracle Fusion Cloud Order Management through the `salesOrdersForOrderHub` REST API.

## Getting started

1. Download `MassSalesOrderEntry-windows.zip` from the latest release (or the latest build) and unzip it.
2. Run `MassSalesOrderEntry.exe`. Windows SmartScreen may warn because the file is not code-signed:
   click **More info → Run anyway**.
3. On first run, enter:
   * **Fusion URL**, for example `https://abcd-dev1.fa.us2.oraclecloud.com`
   * **Username** and **Password** (basic auth)
   * **Your initials** (start of every order number)

   Click **Test connection**, then **Save**.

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
| Customer | Yes | `BuyingPartyName`, plus `BuyingPartyId` once the customer is identified (see below) |
| Customer Number | No | the customer's party number (Registry ID); picks the customer directly |
| Bill To Customer Name | No | `billToCustomer.PartyName` |
| Bill To Customer Account | No | `billToCustomer.AccountNumber` |
| Ship To Customer Name | No | `shipToCustomer.PartyName` |
| Ship To Site | No | the customer's site number; looked up in Fusion and sent as `shipToCustomer.SiteId`. Wins over Ship To Address |
| Ship To Address | No | matched to one of the customer's sites (see below), sent as `shipToCustomer.SiteId` |
| Shipping Instructions | No | `ShippingInstructions` |
| Packing Instructions | No | `PackingInstructions` |
| Freight Terms | No | name as shown in Fusion; looked up and sent as `FreightTermsCode` |
| Ship Method | No | as shown in Fusion, e.g. `UPS Parcel Ground`; sent as `ShippingCarrierId`, `ShippingMode`, `ShippingServiceLevel` |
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

**Identifying the customer:** several customers can share a name, so the app pins the exact one:
1. **Customer Number** column, if filled in. Stops the order if that number belongs to a differently named customer.
2. Otherwise the **Bill To Customer Account**, when that account belongs to the customer named.
3. Otherwise the name, if exactly one customer has it. If several do, the order is stopped and the
   message lists each one's party number and account numbers.

The bill-to account is checked too: if it belongs to a different customer than Bill To Customer Name
(or Customer, when that is blank) the order is stopped. Ship-to sites are searched only within the
identified customer (or the ship-to customer, identified the same way). Lookups use
`/crmRestApi/resources/11.13.18.05/accounts`, then `/crmRestApi/resources/11.13.18.05/hubOrganizations`
(which also lists customers that are not sales accounts; names are matched ignoring case), and `/fscmRestApi/resources/11.13.18.05/customerAccountSitesLOV`;
if the user may not read them, names are sent as written.

**Ship-to lookup:** the app reads the ship-to customer's addresses from Fusion
(`/crmRestApi/resources/11.13.18.05/accounts`).
* With a **Ship To Site** number, that site is used. If a Ship To Address is also given and points to a
  different site, the result message carries a warning.
* With only a **Ship To Address** (`street, [extra], city, ST 12345`), the app compares street number,
  street name and 5-digit ZIP. Common abbreviations count as the same (Drive/Dr, Street/St, North/N, …)
  and suite, unit or floor details are ignored. If no exact match, a close spelling is accepted only when
  one address is clearly the best. Otherwise the order is stopped and the message lists the customer's
  ship-to sites with their numbers.
* The site used is written to the **Ship-To Used** column of the results file. **Check file only**
  shows it too, so you can review matches before creating orders.
* The app never creates new addresses in Fusion.

**Freight terms and ship method:** freight terms are looked up like order type. Ship methods are read
from `/fscmRestApi/resources/11.13.18.05/carriers?expand=shippingMethods`; an unknown value stops the
order and the message lists valid values.

**Order numbers:** each order is sent with source order number `<initials><YYYYMMDD><n>`, where n starts
at 100 each day and goes up by 1 per order sent, e.g. `AM20261213100`. Each user enters their initials once
in Connection settings; the last number is remembered in `%APPDATA%\MassSalesOrderEntry\order_sequence.json`,
so a second run the same day carries on. Orders that fail in Fusion still use up their number.

**Order type lookup:** the app reads the order types from Fusion (lookup `ORA_DOO_ORDER_TYPES`
via `/fscmRestApi/resources/11.13.18.05/fndStaticLookups`) and converts the name to its code. An unknown
order type flags the order and the message lists the valid names. If the lookup isn't permitted, the
value is sent as written.

**Grouping rule:** a row with `Line# = 1` starts a new order. Following rows with Line# 2, 3, … are
lines of that order. Order-level values (business unit, customer, bill-to, ship-to, order type, PO, currency, instructions, freight terms, ship method) are taken
from line 1; if a later line has a different value, that order is flagged and not sent.


## Building from source

```
pip install -r requirements.txt pyinstaller
pyinstaller --onefile --windowed --name MassSalesOrderEntry --hidden-import keyring.backends.Windows run_app.py
```

GitHub Actions builds the exe on every push to `main` and publishes it as a release named after the
version in `mso/__init__.py`. Bump that version to publish a new release.

Run tests with `python -m pytest tests`.
