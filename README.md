# Weekly Call-Off Optimizer

A VBA tool I built as an inventory planner to automate weekly packaging call-offs — deciding how much committed stock to actually pull in from each vendor. It replaces an eyeball judgement call with a rules-driven process that avoids ordering stock we don't need yet and tracks the deferred spend as a saving.

## The Problem

We buy on purchase agreements (vendor already holds the stock); my task here is the call-off. The naïve "below target → reorder" approach wastes money two ways:

- **Binary-trigger / over-replenishment:** firing a call-off the moment stock dips below target drags in a full MOQ we don't need yet, even when existing cover is healthy.
- **Joint-replenishment / forced over-ordering:** vendors have a minimum shipment value on top of each item's MOQ. So to top up 2–3 short items, you're forced to call in ~$10k across the whole range — eating newly delivered stock of items that weren't even short.

## What I Did

1. **Deferral rule** — compute inventory cover (months on hand) per line and only call off when cover drops below a threshold; everything above is deferred and logged as a saving.
2. **Joint-replenishment split** — for minimum-shipment vendors, pull the full item range (demand, SOH, GIT, open orders) and split the order so items reach a *similar run-out time*, hitting the vendor minimum with stock we'll actually consume.
3. **Automated the rest** — import/cleanse ERP + planning exports, match demand against open agreements, combine both paths into one release list, build the vendor form, and record the saving.

## Why It's Here

I'm not a developer — I'm a supply-chain planner who taught myself enough VBA to fix a process that was quietly tying up cash in excess stock. The hard part wasn't the automation, it was spotting the two structural rules: *when not to order* (deferral) and *how to order across a constrained range without waste* (joint replenishment). The same pattern — defined rules, high line volume, real cost to getting it wrong — applies to adjacent planning and reconciliation work.

## Technical Notes

- Written in **VBA (Excel)**, organised into clustered modules (config/helpers, imports, PA prep, call-off, vendor-demand workbench, combination, final form, savings).
- Sheets resolved via a single helper matching on internal `CodeName` (survives tab renaming) with a name fallback; all paths read from a config sheet, not hard-coded.
- Repeated operations factored into shared routines; performance handled by toggling screen-updating and calculation mode around bulk ops.

## A Note on Data

All identifying data removed. Vendor codes and PA numbers are placeholders, paths come from a config sheet, and there are no real company names, prices, or records anywhere. It demonstrates the *method* — deferral against a cover threshold and balanced joint replenishment — which is standard inventory practice.
