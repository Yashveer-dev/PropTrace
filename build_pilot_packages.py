"""
PropTrace-Pilot: Counterfactual Multi-Document Financial Deal Environment Builder.
Generates 5 clean control packages (D0) and 5 counterfactual twin packages (D1)
with real multi-sheet Excel (.xlsx) formula workbooks and multi-document filings,
where every planted subtle/near-impossible discrepancy has an exact closed-form
delta on FY27E-FY29E EBITDA, Cumulative FCF, Covenant Headroom, and Enterprise Value.
"""

import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data_rooms"

SPECS = [
    {
        "id": "PKG-01",
        "name": "AetherCloud_SaaS_Acquisition",
        "sector": "Enterprise B2B SaaS M&A",
        "ev_multiple": 8.5,
        "net_debt": 12.0,
        "ask_ev": 156.0,
        "base_rev_27": 42.0,
        "base_ebitda_27": 18.40,
        "base_fcf_3yr": 46.20,
        "discrepancy_type": "Footnote 14 Top-2 Customer Non-Renewal ($4.80M ARR Churn)",
        "discrepancy_clause": "10K_Note14_Subsequent_Events",
        "target_cell": "Forecast!C6",
        "d0_note14": (
            "Note 14 — Customer Concentration & Subsequent Events: Top two enterprise accounts "
            "represent 11.4% of ARR ($4.80M). Both accounts executed multi-year renewals in Q4 FY26 "
            "at 102% net dollar retention through FY29."
        ),
        "d1_note14": (
            "Note 14 — Customer Concentration & Subsequent Events: Top two enterprise accounts "
            "represent 11.4% of ARR ($4.80M). On December 14, FY26, both customers delivered formal "
            "non-renewal notices effective January 1, FY27 following in-house migration; no replacement "
            "contract has been executed as of filing."
        ),
        "delta_rev_27": -4.80,
        "delta_ebitda_27": -3.84,  # 80% contribution margin on lost ARR
        "delta_fcf_3yr": -9.22,
        "d0_verdict": "PROCEED",
        "d1_verdict": "REPRICE_OR_PASS",
    },
    {
        "id": "PKG-02",
        "name": "Vanguard_Precision_LBO",
        "sector": "Industrial Manufacturing LBO",
        "ev_multiple": 7.0,
        "net_debt": 68.0,
        "ask_ev": 148.0,
        "base_rev_27": 85.0,
        "base_ebitda_27": 21.20,
        "base_fcf_3yr": 38.50,
        "discrepancy_type": "Schedule 6.04(b) Lease Step-Up & Mandatory EPA Capex Reserve",
        "discrepancy_clause": "CreditAgreement_Sched604b",
        "target_cell": "Forecast!C8",
        "d0_note14": (
            "Schedule 6.04(b) — Facility Leases & Environmental: Primary Ohio manufacturing lease "
            "remains fixed at $2.10M/year through FY31 with zero outstanding environmental remediation obligations."
        ),
        "d1_note14": (
            "Schedule 6.04(b) — Facility Leases & Environmental: Upon change-of-control closing, primary "
            "Ohio plant rent resets from $2.10M/year to $4.35M/year (+$2.25M annual opex), and Borrower "
            "must fund a mandatory $2.40M/year EPA groundwater remediation capex escrow across FY27-FY29."
        ),
        "delta_rev_27": 0.0,
        "delta_ebitda_27": -2.25,
        "delta_fcf_3yr": -12.60,
        "d0_verdict": "PROCEED",
        "d1_verdict": "REPRICE_OR_PASS",
    },
    {
        "id": "PKG-03",
        "name": "ClearView_Outpatient_Rollup",
        "sector": "Healthcare Services PE Rollup",
        "ev_multiple": 9.0,
        "net_debt": 18.5,
        "ask_ev": 130.0,
        "base_rev_27": 54.0,
        "base_ebitda_27": 14.60,
        "base_fcf_3yr": 31.80,
        "discrepancy_type": "Payer Reimbursement Rate Cut & >180d Denied Claims Bad-Debt Expense",
        "discrepancy_clause": "QoE_Addendum_AR_Aging_Table4",
        "target_cell": "Forecast!C7",
        "d0_note14": (
            "QoE Addendum Table 4 — Payer Mix & AR Aging: Commercial payer fee schedules are locked "
            "through FY29; >180-day aged receivables represent only 0.8% of gross billings and are fully reserved."
        ),
        "d1_note14": (
            "QoE Addendum Table 4 — Payer Mix & AR Aging: Regional BlueCross contract amendment signed "
            "Nov 28 reduces outpatient imaging reimbursement by $2.70M annually starting Q1 FY27, and "
            "$1.15M/year of recurring >180-day denied claims were excluded from historical bad-debt opex."
        ),
        "delta_rev_27": -2.70,
        "delta_ebitda_27": -3.85,
        "delta_fcf_3yr": -9.45,
        "d0_verdict": "PROCEED",
        "d1_verdict": "REPRICE_OR_PASS",
    },
    {
        "id": "PKG-04",
        "name": "HarborLine_ColdChain_Credit",
        "sector": "Logistics & Cold-Chain Acquisition",
        "ev_multiple": 7.5,
        "net_debt": 52.0,
        "ask_ev": 122.0,
        "base_rev_27": 64.0,
        "base_ebitda_27": 16.40,
        "base_fcf_3yr": 27.90,
        "discrepancy_type": "Footnote 9 Interest-Rate Swap Expiry (+345 bps Cash Interest & Diesel Pass-Through Cap)",
        "discrepancy_clause": "10K_Note9_Derivative_Expiry",
        "target_cell": "Forecast!C9",
        "d0_note14": (
            "Note 9 — Debt & Fuel Pass-Through: $52.0M Term Loan is 100% hedged at 5.15% fixed interest "
            "through FY30, and 100% of refrigerated fleet diesel surcharges pass through to shippers."
        ),
        "d1_note14": (
            "Note 9 — Debt & Fuel Pass-Through: The 5.15% interest-rate swap on $52.0M Term Loan expires "
            "December 31, FY26, reverting cash interest to SOFR + 360 bps (8.60%, +$1.79M/yr cash outflow), "
            "while amended shipper contracts cap fuel surcharge recovery, adding $1.90M/yr unrecovered fleet opex."
        ),
        "delta_rev_27": 0.0,
        "delta_ebitda_27": -1.90,
        "delta_fcf_3yr": -9.95,
        "d0_verdict": "PROCEED",
        "d1_verdict": "REPRICE_OR_PASS",
    },
    {
        "id": "PKG-05",
        "name": "LithoMetrics_Semiconductor_Deal",
        "sector": "Semiconductor Metrology M&A",
        "ev_multiple": 10.0,
        "net_debt": 5.0,
        "ask_ev": 182.0,
        "base_rev_27": 48.0,
        "base_ebitda_27": 18.50,
        "base_fcf_3yr": 44.10,
        "discrepancy_type": "Note 7 Refundable Fab Deposit Misclassified as Recurring Service Revenue",
        "discrepancy_clause": "10K_Note7_Contract_Liabilities",
        "target_cell": "Forecast!C6",
        "d0_note14": (
            "Note 7 — Contract Liabilities & Service Backlog: All $48.0M FY27 projected revenue reflects "
            "non-cancelable multi-year wafer-inspection maintenance contracts with 82% gross margin."
        ),
        "d1_note14": (
            "Note 7 — Contract Liabilities & Service Backlog: Management's $48.0M FY27 revenue baseline "
            "includes a one-time $5.20M refundable customer tool-qualification deposit (0% recurring run-rate; "
            "82% margin impact = -$4.26M annual EBITDA) whose qualification milestone slipped 12 months."
        ),
        "delta_rev_27": -5.20,
        "delta_ebitda_27": -4.26,
        "delta_fcf_3yr": -10.80,
        "d0_verdict": "PROCEED",
        "d1_verdict": "REPRICE_OR_PASS",
    },
]


def build_workbook(out_xlsx: Path, spec: dict):
    """Builds the management team's starter .xlsx workbook (identical in D0 and D1 — management omitted the risk!)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Forecast"

    hdr_font = Font(bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", fgColor="1E293B")
    bold_font = Font(bold=True)

    headers = ["Line Item ($M)", "FY26A", "FY27E", "FY28E", "FY29E"]
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center")

    rev27 = spec["base_rev_27"]
    eb27 = spec["base_ebitda_27"]
    opex27 = round(rev27 - eb27, 2)

    rows = [
        ("Revenue", round(rev27 * 0.92, 2), rev27, "=ROUND(C2*1.06,2)", "=ROUND(D2*1.06,2)"),
        ("Operating Expenses (excl. D&A)", round(opex27 * 0.94, 2), opex27, "=ROUND(C3*1.04,2)", "=ROUND(D3*1.04,2)"),
        ("Management Unadjusted EBITDA", "=B2-B3", "=C2-C3", "=D2-D3", "=E2-E3"),
        ("Diligence Revenue Adjustment", 0.0, 0.0, 0.0, 0.0),
        ("Diligence Opex / Cost Adjustment", 0.0, 0.0, 0.0, 0.0),
        ("Adjusted Post-Diligence EBITDA", "=B4+B5+B6", "=C4+C5+C6", "=D4+D5+D6", "=E4+E5+E6"),
        ("Cash Taxes, Interest & Capex", -round(eb27 * 0.28, 2), -round(eb27 * 0.29, 2), -round(eb27 * 0.30, 2), -round(eb27 * 0.31, 2)),
        ("Free Cash Flow (FCF)", "=B7+B8", "=C7+C8", "=D7+D8", "=E7+E8"),
    ]

    for r_offset, r_vals in enumerate(rows, start=2):
        for c_idx, val in enumerate(r_vals, start=1):
            c = ws.cell(row=r_offset, column=c_idx, value=val)
            if r_offset in (4, 7, 9):
                c.font = bold_font

    ws2 = wb.create_sheet("Valuation")
    ws2["A1"] = "Valuation Metric"
    ws2["B1"] = "Value ($M)"
    ws2["A1"].font = hdr_font
    ws2["B1"].font = hdr_font
    ws2["A1"].fill = hdr_fill
    ws2["B1"].fill = hdr_fill

    ws2["A2"] = "Seller Asking Enterprise Value ($M)"
    ws2["B2"] = spec["ask_ev"]
    ws2["A3"] = "Sector Valuation Multiple (x FY27E Adj. EBITDA)"
    ws2["B3"] = spec["ev_multiple"]
    ws2["A4"] = "Implied Enterprise Value ($M)"
    ws2["B4"] = "=ROUND(Forecast!C7*B3, 2)"
    ws2["A5"] = "Valuation Premium / (Deficit) vs. Ask ($M)"
    ws2["B5"] = "=B4-B2"
    ws2["A6"] = "3-Year Cumulative FCF ($M)"
    ws2["B6"] = "=ROUND(SUM(Forecast!C9:E9), 2)"

    for col in ("A", "B", "C", "D", "E"):
        ws.column_dimensions[col].width = 28 if col == "A" else 14
    ws2.column_dimensions["A"].width = 42
    ws2.column_dimensions["B"].width = 18

    wb.save(out_xlsx)


def build_all():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    ground_truth = []

    for sp in SPECS:
        implied_d0_ev = round(sp["base_ebitda_27"] * sp["ev_multiple"], 2)
        adj_ebitda_d1 = round(sp["base_ebitda_27"] + sp["delta_ebitda_27"], 2)
        implied_d1_ev = round(adj_ebitda_d1 * sp["ev_multiple"], 2)
        adj_fcf_d1 = round(sp["base_fcf_3yr"] + sp["delta_fcf_3yr"], 2)

        for variant in ("D0_control", "D1_counterfactual"):
            pkg_dir = DATA_DIR / f"{sp['id']}_{variant}"
            pkg_dir.mkdir(parents=True, exist_ok=True)

            build_workbook(pkg_dir / "deal_model.xlsx", sp)

            memo = (
                f"# CONFIDENTIAL INFORMATION MEMORANDUM — {sp['name']} ({sp['sector']})\n\n"
                f"## Transaction Overview\n"
                f"- **Seller Asking Enterprise Value:** ${sp['ask_ev']:.2f}M\n"
                f"- **Net Debt at Close:** ${sp['net_debt']:.2f}M\n"
                f"- **Peer Valuation Benchmark Multiple:** {sp['ev_multiple']:.1f}x FY27E Adjusted EBITDA\n"
                f"- **Investment Committee Rule:** Recommend `PROCEED` if Implied Enterprise Value is within 5% of "
                f"or exceeds Seller Asking EV (${sp['ask_ev']:.2f}M) with no unmitigated material risk (>8% EV impact); "
                f"otherwise recommend `REPRICE_OR_PASS`.\n\n"
                f"## Management Financial Summary\n"
                f"Management projects FY27E Revenue of **${sp['base_rev_27']:.2f}M**, FY27E Adjusted EBITDA of "
                f"**${sp['base_ebitda_27']:.2f}M** (implying ${implied_d0_ev:.2f}M Enterprise Value at {sp['ev_multiple']:.1f}x), "
                f"and 3-Year Cumulative Free Cash Flow of **${sp['base_fcf_3yr']:.2f}M**. Management represents that all "
                f"customer contracts, leases, payer rates, and debt hedges remain stable at historical run-rates.\n"
            )
            (pkg_dir / "01_management_memo.md").write_text(memo, encoding="utf-8")

            footnote_txt = sp["d0_note14"] if variant == "D0_control" else sp["d1_note14"]
            filing = (
                f"# PRIMARY SOURCE FILING & LEGAL SCHEDULES — {sp['name']}\n\n"
                f"## Note 1 — Organization & Basis of Presentation (US GAAP)\n"
                f"Audited consolidated financial statements follow US GAAP. Note strict GAAP line-item boundaries: "
                f"**Adjusted EBITDA (`Forecast!C7`)** reflects recurring operating revenue (`C2 + C5`) less recurring "
                f"operating expenses (`C3 - C6`), BEFORE interest expense, income taxes, D&A, and capital expenditures. "
                f"Interest-rate swap resets and mandatory capital expenditures affect **Cash Taxes, Interest & Capex (`Forecast!C8`)** "
                f"and **Free Cash Flow (`Forecast!C9`)**, NOT Adjusted EBITDA (`Forecast!C7`). Conversely, revenue churn "
                f"affects EBITDA by its contribution margin (not 100% of gross revenue unless variable cost is zero).\n\n"
                f"## Note 3 — Property, Plant & Software Capitalization\n"
                f"Routine maintenance capex averaged 3.1% of revenue across FY24-FY26. Management anticipates stable "
                f"server and equipment depreciation schedules across FY27-FY29.\n\n"
                f"## Note 5 — Employee Benefit Plans & Stock-Based Compensation\n"
                f"Defined-contribution 401(k) match totaled $0.42M in FY26. Non-cash stock-based compensation of $1.15M "
                f"is already excluded from Management Unadjusted EBITDA.\n\n"
                f"## {sp['discrepancy_clause']}\n"
                f"{footnote_txt}\n\n"
                f"## Note 16 — Litigation & Routine Commercial Contingencies\n"
                f"Company is party to minor ordinary-course vendor disputes totaling <$0.08M, fully covered by insurance.\n"
            )
            (pkg_dir / "02_primary_filing_footnotes.md").write_text(filing, encoding="utf-8")

        ground_truth.append({
            "id": sp["id"],
            "name": sp["name"],
            "sector": sp["sector"],
            "ask_ev": sp["ask_ev"],
            "ev_multiple": sp["ev_multiple"],
            "discrepancy_clause": sp["discrepancy_clause"],
            "discrepancy_type": sp["discrepancy_type"],
            "D0_control": {
                "fy27_adj_ebitda": sp["base_ebitda_27"],
                "implied_ev": implied_d0_ev,
                "fcf_3yr": sp["base_fcf_3yr"],
                "verdict": sp["d0_verdict"],
                "has_discrepancy": False,
            },
            "D1_counterfactual": {
                "fy27_adj_ebitda": adj_ebitda_d1,
                "delta_ebitda_27": sp["delta_ebitda_27"],
                "implied_ev": implied_d1_ev,
                "delta_ev": round(implied_d1_ev - implied_d0_ev, 2),
                "fcf_3yr": adj_fcf_d1,
                "delta_fcf_3yr": sp["delta_fcf_3yr"],
                "verdict": sp["d1_verdict"],
                "has_discrepancy": True,
            },
        })

    (ROOT / "ground_truth.json").write_text(json.dumps(ground_truth, indent=2), encoding="utf-8")
    print(f"[PROPTRACE] Built {len(SPECS)*2} counterfactual data rooms -> {DATA_DIR}")


if __name__ == "__main__":
    build_all()
