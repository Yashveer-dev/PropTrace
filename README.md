# PropTrace: Counterfactual Financial Environments for Measuring & Training Causal Risk-to-Forecast Propagation

**Pilot Repository (`v0.1` — 5 Counterfactual Deal Pairs / 10 Multi-Document `.xlsx` Data Rooms)**
Author: **Yashveer Shukla** (`yashveer.shukla.2006@gmail.com` · VIT-AP University)

## Motivation

In *DealTrace* (Hyk, FinNLP 2026), frontier models reconcile narrative memoranda against financial workbooks at ~90% precision in Stage 2, yet propagate only **1.6% to 37%** of flagged discrepancies into the Stage 5 recommendation, while unstructured self-critique degrades scores (`-7.9` points on Claude Opus 4.7, `p = 0.019`) at `2-5x` cost. Two structural evaluation bottlenecks remain open:

1. **Unbounded Live-Deal Recall & Statistical Power:** Raw live deal packages (`N = 10` in *DealTrace*) lack an exhaustive ground-truth inventory of latent discrepancies and lack statistical power for within-model paired knockouts.
2. **Silent Forecast Drop-Off & GAAP Line-Item Misattribution:** Even when an agent flags a footnote discrepancy, unstructured stage handoffs either drop the risk before cell forecasting or misattribute below-the-line cash items (e.g., expiring interest-rate swaps or mandatory capex escrows, which hit Free Cash Flow `Forecast!C8:C9`) directly into Operating Adjusted EBITDA (`Forecast!C7`).

## What This Pilot Implements

- **`build_pilot_packages.py`**: Deterministically constructs **5 paired M&A / LBO / Credit deal data rooms (`10` packages total: `D0_control` vs. `D1_counterfactual`)** across Enterprise SaaS, Industrial Manufacturing, Outpatient Healthcare, Cold-Chain Logistics, and Semiconductor Metrology. Every package pairs a Confidential Information Memorandum (`01_management_memo.md`), US GAAP Primary Filing Footnotes & Legal Schedules (`02_primary_filing_footnotes.md`), and a formula-driven two-sheet Excel model (`deal_model.xlsx`: `Forecast` and `Valuation`).
- **`verifier.py`**: Programmatic zero-LLM-judge evaluation harness comparing three scaffolding conditions across paired `(D0, D1)` rollouts:
  1. `stage_outline`: Sequential *DealTrace*-style stage handoff (Stage 2 Reconciliation -> Stage 3/5 Forecast & Verdict).
  2. `outline_critique`: Sequential outline followed by an Investment Committee self-critique pass.
  3. `risk_to_cell_gate` (**PropTrace Typed Commitment Scaffold**): Enforces a typed GAAP schema binding every Stage-2 discrepancy `r_k` to explicit workbook coordinates (`c7_ebitda_adj_m` vs. `c8_below_ebitda_cash_adj_m`) or a signed `< $0.20M` materiality waiver prior to valuation rollup.

## Reproducing Pilot Results

```bash
pip install openpyxl
python build_pilot_packages.py
python verifier.py
```

Outputs full per-pair counterfactual deltas and summary rates to `results/pilot_summary.json`.
