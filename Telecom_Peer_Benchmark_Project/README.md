# Bangladesh Mobile Operators: Peer Benchmarking and Revenue Scenarios

An executive-style benchmarking exercise built only from public data: company results for Grameenphone, Robi and Banglalink, and BTRC subscriber statistics (January to September 2026).

**Business question:** where does Robi lead and trail its peers, and what revenue range is plausible for FY2026 and FY2027?

## What is in the repo

| File | What it is |
|---|---|
| `Telecom_Peer_Benchmark_Model.xlsx` | Excel model: sourced inputs, peer ratios, data validation checks, market share, FY2026 run-rate scenarios, FY2027 sensitivity grid |
| `Telecom_Peer_Benchmark_Deck.pptx` | 7-slide decision-ready deck: action titles, executive summary, exhibits, next steps |
| `build_model.py`, `build_deck.js` | Scripts that rebuild both files, so every number is reproducible |

## Key findings

- Robi took **35.6% of industry net additions** in Jan to Sep 2026 against a **30.8% share** of the subscriber base (+4.8 pp).
- **77.5%** of Robi subscribers use data vs **58.1%** at Grameenphone.
- Robi's PAT margin is **9.4% vs 18.7%** at GP, while standardised EBITDA margins are close (43.8% vs 45.3%), so most of the profit gap sits below EBITDA.
- The reported ARPU gap is BDT 5.2 a month, but revenue per average subscriber shows a gap of **BDT 10.7**. A validation check found GP's reported ARPU does not reconcile to its revenue (3.6% gap), while Robi's reconciles within 0.1%.
- FY2026 revenue scenarios: **BDT 105.9 to 107.5bn** (+6.0% to +7.6%). FY2027 sensitivity: **BDT 104.6 to 117.6bn** across 15 subscriber and ARPU growth combinations; each 1 pp of ARPU growth is worth about BDT 1.1bn.

## Method

1. Collected FY2025 and 2026 quarterly figures from company disclosures and BTRC, each tagged with a source and a **Fact / Estimate / Hypothesis** label.
2. Reconciled operator subscriber sums to BTRC totals (within 0.05m) and tested whether reported ARPU reconciles to revenue.
3. Built ratios and scenarios with formulas only; assumptions sit in labelled yellow cells.
4. Wrote the deck storyline first (executive summary, then one message per slide) and built exhibits that state the conclusion.

## Limitations

Operators define ARPU and subscribers differently, Banglalink publishes few Bangladesh-level metrics, and scenarios are illustrative ranges, not forecasts. This is an independent analysis and is not affiliated with any operator.

*Tamzid Mashrur Ahmed, December 2026*

## Rebuild

```
python build_model.py Telecom_Peer_Benchmark_Model.xlsx   # needs openpyxl
node build_deck.js                                        # needs pptxgenjs
```
