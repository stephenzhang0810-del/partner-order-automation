# Test Cases

Messy orders I ran through the workbook before handing it over, and what should happen. Example data only.

| # | Input | Expected result |
|---|---|---|
| 1 | Clean order: 3 sampleable products, valid Tuesday delivery, all ship-to fields filled | Every line OK, Checks shows **READY TO SEND**, Plant_Order lists all 3 lines |
| 2 | Same product entered on two lines | Both lines flagged "Duplicate product, combine lines", neither reaches Plant_Order |
| 3 | Product name typed in by hand (not from the dropdown) | "Not on product list" |
| 4 | Discontinued product, or a share-size bag | "Can't sample (discontinued or not snack size)" |
| 5 | Cases left blank, or entered as 2.5 or 0 | "Enter cases" or "Cases must be a whole number above 0" |
| 6 | One line over 40 cases | Line passes as "OK - large line, confirm with plant", and Checks adds a note to confirm the pallet split |
| 7 | Ship-to address left blank | Checks: "FIX: missing ship-to address", status NOT READY |
| 8 | Delivery requested on a Monday | Checks: "FIX: plant only delivers Tue/Thu" |
| 9 | Delivery 3 days out on a product with a 7-day lead time | Checks: "FIX: needs 7 days, only 3 given" |
| 10 | Three separate requests combined into one big order (several large lines) | Each large line flagged for confirmation, Plant_Order total equals the sum of the clean lines |
| 11 | Order fixed after flags, then emailed and logged | Budget_Tracker gains one row per line, pending total drops to 0, order lines clear |
