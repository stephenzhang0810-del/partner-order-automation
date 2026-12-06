# Handover Guide: Running the Order Workbook

For whoever owns sample orders after me.

## Weekly
1. When a partner order comes in, open the Checks tab. If it says **READY TO SEND**, run `DraftPlantOrderEmail`, review the email, and send it.
2. After it's sent, run `LogOrderToBudget`. This adds the order to the budget tracker and clears the order lines.
3. If Checks says **NOT READY**, send the partner the issue from the Checks tab, or fix it yourself if it's obvious.

## When products change
1. On **Product_Master**, update the Status column (Core, New Launch, Limited Time, Discontinued). Add new products at the bottom with a SKU, cost per case, lead time and plant code.
2. Run `RefreshSampleList`. The partner dropdown updates to match.

## Settings (Lists tab)
| Setting | Where |
|---|---|
| Plant order email address | Lists, cell E2 |
| Large line threshold (cases) | Lists, cell E3 |
| Sampling budget | Lists, cell E4 |
| Delivery days | Lists, columns B and C (weekday number: Monday = 1) |
| Partner names | Lists, column A |

## If something breaks
- **A product shows "Not on product list":** the name was typed in, or it was renamed on Product_Master. Pick it from the dropdown again.
- **The dropdown is missing a product:** check its Status and pack size on Product_Master, then run `RefreshSampleList`.
- **The macro won't run:** the file has to be saved as `.xlsm`, with macros enabled.
- **Budget looks too high:** make sure `LogOrderToBudget` was only run once per order.
