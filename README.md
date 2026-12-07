# Partner Sample Order Automation

An Excel and VBA workflow I built at a CPG company to standardize how sports partners order product samples.

## The problem

I owned the sample order process for the sports partnerships team. Partners sent sample orders a few times a week, many of them tied to contractual commitments, and every partner used its own form. Each order had to be reformatted by hand into the manufacturing plant's standard format before it could be submitted.

The bigger issue was the product list partners ordered from. It had around 300 items, and most of them were discontinued or the wrong pack size. On one of my first orders, 3 of the 8 lines had to be swapped. Product details had to be looked up in a separate master file, and plant rules (pickup and delivery days, extra notice for large orders) caused the rest of the back and forth.

So the fix had to stop bad orders from being placed in the first place, not just make retyping faster.

## What I built

- **One standard order form** to replace the partner-specific formats
- **SKU mapping and validation** so partners can only order products that can actually ship, and the order is checked before it goes anywhere
- **Automatic plant order** generated from the partner form, so nobody retypes it
- **The email step kept internal.** I deliberately kept the order email and any macro out of the file partners fill in, so they never see internal contacts or plant details
- **A cost tracker for the sampling budget**, which was still in progress when my term ended

## Results

- Roughly 95% of the manual copying between forms is gone
- Saves about 1 to 3 hours a week
- My manager asked me to extend it to non-standard products and to auto-draft the order email

## What I learned

The automation was the easy part. The real win was cutting the product list down to what we can actually ship, because that removed most of the rework. Fix what feeds the process before you speed it up.

## Built with

Excel, VBA, AI-assisted macro development
