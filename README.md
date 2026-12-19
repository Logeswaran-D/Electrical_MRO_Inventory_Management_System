# Electrical MRO Spares Inventory Tracker (Excel)

An Excel workbook that tracks stock, reorder points and consumption for electrical maintenance (MRO) spares such as MCBs, MCCBs, ACBs, RCCBs, contactors, relays, fuses, capacitors, PCB cards and conductors, across three stores.

> **Sample data only.** All products, costs, suppliers and transactions are generated for practice. No real company data is used.

![Dashboard](screenshots/dashboard.png)

## Why I built it
In my production engineer role at L&T (switchgear), I saw how one missing spare or consumable can stop a line. Later I handled vendors, purchase orders and stock records at Bhima and Venu. I built this tracker to practise MRO inventory control in Excel: min-max levels, reorder points, criticality, ageing and ABC analysis.

## What it does
- Tracks **20 electrical products across 3 stores** (Main Store, Maintenance Store, Panel Shop) = 60 stock lines.
- Calculates **QuantityOnHand** from the Transactions sheet (opening stock, receipts, issues).
- Flags items as **OK / REORDER / CRITICAL** using a reorder point.
- Classifies items by **criticality** (V = Vital, E = Essential, D = Desirable), **ageing** (moving / non-moving) and **ABC** (by consumption value).
- Shows a **dashboard** with KPI cards, four charts and Site slicers.

## Dashboard snapshot (sample data)

| KPI | Value |
|---|---|
| Total stock value | ₹1,84,92,897 |
| Items to reorder (REORDER + CRITICAL) | 15 |
| Critical items | 14 |
| Vital items at risk | 4 |
| Non-moving stock value | ₹10,02,195 |
| Issues, last 3 months | ₹56,53,417 |

Charts: stock value by category, top 10 items by value, monthly consumption trend (Sep–Nov 2025), ABC split (A = 6, B = 3, C = 51 stock lines).

What the sample data shows: the Breakers & Conductors category (mainly the two ACBs) holds about 94% of the stock value, so those items deserve the closest control.

![Inventory sheet with status flags](screenshots/inventory.png)

## Sheets
| Sheet | Purpose |
|---|---|
| Inventory | Stock by site and product, with reorder point, status, order quantity, ageing |
| Transactions | Opening stock, receipts and issues (issues stored as negative quantities) |
| Products | Product master: category, cost, reorder level, supplier, criticality, lead time, ABC |
| Dashboard | KPI cards, pivot charts, slicers |

## Key formulas
```excel
QuantityOnHand = SUMIFS(Transactions[Quantity], Transactions[ProductID], [@ProductID], Transactions[Site], [@Site])
Stock Value    = [@QuantityOnHand] * [@[Cost/Unit]]

Total stock value   = SUM(Inventory[Stock Value])
Items to reorder    = COUNTIFS(Inventory[Status],"REORDER") + COUNTIFS(Inventory[Status],"CRITICAL")
Critical items      = COUNTIFS(Inventory[Status],"CRITICAL")
Vital items at risk = COUNTIFS(Inventory[Criticality],"V", Inventory[Status],"CRITICAL")
Non-moving value    = SUMIFS(Inventory[Stock Value], Inventory[Ageing],"Non-moving")
Issues (last 3 mo.) = SUMIFS(Transactions[IssueValue], Transactions[Date], ">="&EDATE(MAX(Transactions[Date]),-3))
```
### Reorder logic
- **ReorderPoint** = Reorder Level (used as safety stock) + AvgMonthlyUse × LeadTimeDays ÷ 30, rounded up.
- **Status** compares QuantityOnHand with the ReorderPoint and shows OK / REORDER / CRITICAL.
- The older **Reorder** column (from the original template) compares stock with the Reorder Level only, so it can differ from Status.
- **ABC** is assigned from each product's share of total consumption value.

## Data checks I ran
- No negative stock on any line.
- No positive quantities on Issue rows; no blank Site values.
- Site names consistent across sheets.
- Dashboard totals reconcile with pivot grand totals.

## Limitations
- Sample data, 3 months of activity; lead times and consumption are illustrative.
- Order quantities are formula-driven and not capped by budget, so high-value items need a manual review.
- Status compares stock with the reorder point, so with low sample usage some items show CRITICAL despite long stock cover. A v2 would flag CRITICAL only when stock cover is shorter than the lead time.
- Opening stock rows were added to avoid negative balances in the generated data.

## Skills practised
Excel structured tables, SUMIFS / COUNTIFS / XLOOKUP, EDATE, pivot tables and charts, slicers, conditional formatting, data cleaning and validation, MRO inventory concepts (min-max, reorder point, safety stock, VED, ABC, lead time).

## Credit
Built on the free **Inventory Management System** Excel template by Mynda Treacy, [My Online Training Hub](https://www.myonlinetraininghub.com/). I changed the products to electrical spares and added the criticality, lead time, reorder point, status, order quantity, ageing and ABC logic, the data cleaning, and the dashboard. The original template design belongs to its author.

## Author
Logeswaran D · [GitHub](https://github.com/Logeswaran-D)
