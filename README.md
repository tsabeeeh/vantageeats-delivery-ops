# VantageEats Delivery Operations Control

An Excel workbook with VBA that reads six months of delivery marketplace data, tests it against seven operational rules, and reconciles orders against payments, refunds and rider payouts. There is no database. The workbook is the whole system.

The data is synthetic. No real company, customer or rider is behind it.

## The problem

At month end an operations manager asks where the money is going and how much of it. A dashboard stops at the totals. This workbook names the problem (late zones, slow kitchens, cancellations, refund and promo abuse, rider use), puts a dollar figure on each one, then proves the money adds up by matching four sources that rarely agree. What is left after those explanations is reported as an unexplained residual instead of being folded into a total.

## What it does

1. Reads the raw sheets into arrays once.
2. Builds every aggregate in one pass over the orders.
3. Applies seven exception rules, each with its own threshold and money at stake.
4. Reconciles the four money sources and splits the difference into explained parts and a residual.
5. Writes the summary, exception log, reconciliation and one-page manager report, and exports the log to CSV.

## The workbook

18 sheets. `01_ControlPanel` holds the status cell, four buttons and a run log. `02_Settings` holds the 19 named ranges the code reads and the FX table. `03_Orders` to `10_Customers` are the raw data: 65,252 orders, 60,874 payments, 2,626 refunds, 5,382 rider payouts, 40 zones, 110 restaurants, 201 riders, 9,000 customers. `11_Summary`, `12_Exceptions`, `13_Reconciliation` and `14_ManagerReport` are the outputs. `00_ReadMe` and `17_DataDictionary` explain the file.

## The code

Seven modules, 73 procedures, and one direction of dependency: modMain calls modData, which calls modExceptions, then modReconcile, then modReport. modConfig and modUtil sit under all of them.

| Module | Lines | Job |
| --- | --- | --- |
| modUtil | 216 | Sheet and named range lookup, date parsing, binary search, run log |
| modConfig | 104 | Reads every threshold once into one record, holds the FX table |
| modData | 596 | Loads the raw sheets into typed arrays, converts every amount to USD |
| modExceptions | 545 | One pass for all aggregates, then the seven rules |
| modReconcile | 141 | Matches the four money sources and splits the difference |
| modReport | 345 | Writes the four output sheets and the CSV |
| modMain | 200 | The entry points the buttons call |

Thresholds sit in `02_Settings` as named ranges, so the code asks for `thrSlaBreachPct` instead of a cell address, and a missing name stops the run with a message that names it. Column positions are declared once, in modData.

## The analysis

`11_Summary` carries 20 KPIs, a market table sorted by GMV, an orders by hour curve and a day by hour grid.

`12_Exceptions` applies the seven rules: late share by zone, slow kitchens by restaurant, cancellations, refund abuse, promo abuse, rider under-use, rider cherry-picking. A rule only fires on a sample big enough to trust, and each one carries the money at stake. The log is sorted by money at stake, and every row has its evidence and a recommended action.

`13_Reconciliation` compares actual net (payments less refunds less payouts) with expected net, explains the difference by four named parts, and reports what is left. On the shipped data the difference is 1,160.73 USD and the residual is 0.00.

## Running it

Open the .xlsm, enable macros, go to `01_ControlPanel` and press 1. Refresh analysis. For `14_ManagerReport` run `RunAll` from the editor (Alt+F11, F5 inside `RunAll`). Status shows in C3 and in the run log. The .bas files in `src/vba/` are the same code: remove the existing module first, then File > Import File, because importing over a module can leave two copies.

## Limits

Thresholds are plausible defaults, not tuned on a real operation. The exception log is a snapshot, and each run replaces the previous one. Rider use is measured inside each rider's own city.
