# Priority Deliverables Tracker and Weekly Exception Report (Excel)

A tracker for the deliverables a CEO or Chief of Staff assigns across functions. It flags slippage automatically and produces the weekly exception report, so follow-up time goes to the items that need an intervention.

## How it works

| Sheet | Purpose |
|---|---|
| `Settings` | Report date and thresholds (at-risk gap, due-soon window, stale-update limit) |
| `Tracker` | One row per deliverable: owner, milestones, % complete, last update, evidence of status, intervention needed |
| `Exception_Report` | KPI summary and an auto-generated list of every Overdue, At-risk or stale item with its issue and required intervention |
| `Action_Log` | Actions agreed in SLT and CEO reviews, tracked to closure |

**Status logic (formulas only, no macros):**
- *Complete* when 100% done.
- *Overdue* when the report date is past the due date.
- *At risk* when progress trails the share of time used by more than 15 pp, or when the item is due within 7 days and under 80% complete.
- *Stale* when the owner's last evidence-based update is more than 7 days old.

The issue text is written by formula, for example "40% done vs 81% of time used; due in 6 days", so the weekly note needs no retyping. Changing the report date recalculates every status.

## Demo result (illustrative sample of 18 deliverables)

- 11 of 16 open items flagged: 2 overdue, 9 at risk, 5 with stale updates, 4 of them high priority.
- 6 flagged items carry a named intervention (a decision, an escalation or a data request) for the weekly SLT note.
- 2 of 5 agreed SLT actions overdue in the action log.

Built with openpyxl (`build_tracker.py`) and checked with a full LibreOffice recalculation: 274 formulas, zero errors. Works in Excel 2010 or later (INDEX/MATCH, COUNTIFS; no dynamic arrays).

*Sample data only: deliverables are illustrative, not real company work. Tamzid Mashrur Ahmed, December 2026*

## Rebuild

```
python build_tracker.py Priority_Deliverables_Tracker.xlsx   # needs openpyxl
```
