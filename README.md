# Partner Sample Order Automation

An Excel and VBA workflow I built to fix a slow, manual sample ordering process for a CPG company's sports partnerships team.

> **This is a rebuild with fake data.** The original lives inside the company. Every product, partner, cost and email address here is made up so the project can be public. The structure, rules and logic follow what I built, with two differences listed under [What's different from the original](#whats-different-from-the-original).

---

## The problem

Sports partners request free product samples from us a few times a week for events and games. Before this, every order went like this:

1. A partner sent a request on their own form
2. Someone on our team retyped it, line by line, into the format the manufacturing plant needs
3. Half the time something was wrong and it bounced back

The biggest issue wasn't the retyping. The product list partners ordered from had around 300 items, and most of them were discontinued or the wrong pack size. On one of my first orders, 3 of the 8 lines had to be swapped out. Missing ship-to details, lead times and delivery days caused the rest of the back and forth.

So the fix had to stop bad orders from being placed at all, not just make retyping faster.

## What I built

| Piece | What it does |
|---|---|
| **Product master** | Every product tagged by status: Core, New Launch, Limited Time, Discontinued. A formula decides what can be sampled (not discontinued, snack size only). |
| **Partner order form** | Partners pick from a dropdown that only shows products we can actually ship, then enter cases. |
| **Automatic checks** | Every line and header field is checked as it's typed: lead time, delivery day, ship-to details, duplicates, large orders. |
| **Plant order form** | Rebuilds the order in the plant's format by itself. Only lines that pass every check come through. Nobody retypes anything. |
| **Email macro** | One click drafts the order email to the plant with the table, totals, ship-to and PO reference filled in. It opens for review and never sends on its own. Internal only, never in the partner's copy. |
| **Budget tracker** | Tracks sample spend (cost of goods) against the sampling budget, including the order that's about to go out. Demo version, see below. |
| **Guides** | A partner guide and a handover guide, so the process doesn't depend on me. |

## How it flows

```
Partner fills order form ──► Checks run automatically ──► Plant form fills itself
                                      │                            │
                                 NOT READY                   READY TO SEND
                              (shows what to fix)                  │
                                                     DraftPlantOrderEmail macro
                                                                   │
                                                     Email opens in Outlook for review
                                                                   │
                                                     LogOrderToBudget macro
                                                     (spend updated, form cleared)
```

## The checks

| Check | Rule | Why it's there |
|---|---|---|
| Product on list | Must match the product master | Typed-in or old product names were the main source of swaps |
| Can sample | Not discontinued, snack size only | Stops the order before it reaches the plant |
| Cases | Whole number above zero | Blank and decimal cases broke plant forms |
| Duplicates | Same product twice gets flagged | Duplicate lines double-counted |
| Large lines | Over 40 cases gets a confirmation flag | In testing, big orders were where counts went wrong |
| Ship-to details | Name, address and contact required | Missing ship-to info caused most of the back and forth |
| Delivery day | Plant only delivers on set days | Orders kept landing on days the plant doesn't ship |
| Lead time | Longest lead time on the order sets the earliest delivery date | Rush requests the plant couldn't meet |

The demo workbook opens on a messy sample order on purpose, so you can see the checks catch a duplicate line, a product that isn't on the list, a large line and a missing address.

## What's different from the original

- **The email step.** At work I deliberately kept the email macro out of the file partners fill in, so they never see internal contacts or the plant's details. This demo puts everything in one workbook so it's a single download.
- **The budget tracker.** I was still building the cost of goods tracker when my term ended. The version here shows where it was headed. Budget, costs and spend are all invented.

## Testing

Before handing it over, I tested it against messy orders. Testing caught issues that would have undercounted large orders before the tool went live, which is why large lines now get a second look. The test cases for this rebuild are in [`tests/test-cases.md`](tests/test-cases.md).

## Results (from the original, on the job)

- Roughly 95% of the manual copying between forms is gone
- Saves about 1 to 3 hours a week
- Partners are using the new form, and my manager is looking at extending it to more product types

## What I learned

The automation was the easy part. The real win was cutting the product list down to what we can actually ship, because that's what removed most of the rework. Fix what feeds the process before you speed it up.

## Built with

- Excel: INDEX/MATCH, COUNTIF, data validation, conditional formatting, named ranges
- VBA, including Outlook automation
- Copilot, to help write and debug the macros. I'm not a developer. I mapped the process, wrote out exactly what each step needed to do, then iterated with the AI on the code and tested it until it held up.

## Try it

1. Download [`workbook/partner_order_workbook_demo.xlsx`](workbook/partner_order_workbook_demo.xlsx)
2. Open the Visual Basic editor (Alt + F11), then File > Import File, and import the three files in [`vba/`](vba)
3. Save as a macro-enabled workbook (`.xlsm`)
4. Fix the issues on the Checks tab, then run `DraftPlantOrderEmail` (needs Outlook on Windows)

The formulas and checks work without the macros, so you can explore the whole workbook straight away.

## Repo layout

```
workbook/   demo workbook with fake data
vba/        the three macros (email, product list refresh, budget log)
docs/       partner guide and handover guide
tests/      messy order cases and what each check should catch
```
