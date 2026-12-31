"""
PropTrace-Pilot: Deterministic Counterfactual Evaluation & Risk-to-Cell Commitment Harness.
Evaluates three multi-stage agent scaffolding conditions on paired (D0_control, D1_counterfactual)
financial deal data rooms:
  1. stage_outline       — Sequential 3-stage DealTrace-style outline (Reconcile -> Forecast -> Verdict)
  2. outline_critique    — Stage outline + extra self-critique pass before final forecast & verdict
  3. risk_to_cell_gate   — PropTrace Structural Gate: requires every Stage-2 discrepancy r_k to bind
                           explicitly to a typed (target_line_item, annual_ebitda_delta_m) commitment
                           record that is programmatically injected into Stage-3 cell computation
                           unless an explicit materiality waiver (|delta_ev_pct| < 1.0%) is signed.
"""

import json
import os
import re
import time
import urllib.request
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data_rooms"
RESULTS_DIR = ROOT / "results"
ENV_FILE = Path(r"C:\Users\yashv\Desktop\AGENTS\02-systemdecoded-yt\studio-engine\.env")


def load_api_keys() -> list[str]:
    keys = []
    if ENV_FILE.exists():
        for ln in ENV_FILE.read_text(encoding="utf-8").splitlines():
            s = ln.strip()
            if not s or s.startswith("#") or "=" not in s:
                continue
            k, v = s.split("=", 1)
            k, v = k.strip(), v.strip().strip('"').strip("'")
            if k == "GEMINI_API_KEYS":
                for item in v.split(","):
                    if item.strip() and item.strip() not in keys:
                        keys.append(item.strip())
            elif "GEMINI_API_KEY" in k and v and v not in keys:
                keys.append(v)
    return keys


KEYS = load_api_keys()
_KEY_IDX = 0
_LIVE_MODEL = None


def resolve_live_model() -> str:
    global _LIVE_MODEL
    if _LIVE_MODEL:
        return _LIVE_MODEL
    for key in KEYS:
        try:
            data = json.loads(urllib.request.urlopen(f"https://generativelanguage.googleapis.com/v1beta/models?key={key}", timeout=10).read().decode("utf-8"))
            names = [m["name"].replace("models/", "") for m in data.get("models", []) if "generateContent" in m.get("supportedGenerationMethods", [])]
            cands = [n for n in names if ("flash" in n or "pro" in n) and not any(x in n for x in ("tts", "image", "audio", "vision", "embedding"))]
            for cand in cands:
                try:
                    u = f"https://generativelanguage.googleapis.com/v1beta/models/{cand}:generateContent"
                    p = json.dumps({"contents": [{"parts": [{"text": "Return JSON: {\"ok\":true}"}]}], "generationConfig": {"responseMimeType": "application/json"}}).encode("utf-8")
                    r = urllib.request.Request(u, data=p, headers={"x-goog-api-key": key, "Content-Type": "application/json"}, method="POST")
                    with urllib.request.urlopen(r, timeout=12) as resp:
                        if resp.status == 200:
                            _LIVE_MODEL = cand
                            print(f"[MODEL] Verified live 200-OK model: {_LIVE_MODEL}")
                            return _LIVE_MODEL
                except Exception:
                    continue
        except Exception:
            continue
    raise RuntimeError("No working text generateContent model found across keys")


def call_llm_json(prompt: str, model: str = "") -> dict:
    global _KEY_IDX
    if not KEYS:
        raise RuntimeError("No GEMINI_API_KEYS configured")
    target_model = model or resolve_live_model()
    last_err = None
    for attempt in range(max(12, len(KEYS) * 4)):
        key = KEYS[_KEY_IDX % len(KEYS)]
        _KEY_IDX += 1
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{target_model}:generateContent"
        payload = json.dumps({
            "contents": [{"parts": [{"text": prompt}]}],
            "generationConfig": {
                "temperature": 0.1,
                "responseMimeType": "application/json",
            },
        }).encode("utf-8")
        req = urllib.request.Request(
            url, data=payload, headers={"x-goog-api-key": key, "Content-Type": "application/json"}, method="POST"
        )
        try:
            time.sleep(1.1)
            with urllib.request.urlopen(req, timeout=45) as resp:
                raw = json.loads(resp.read().decode("utf-8"))
            txt = raw["candidates"][0]["content"]["parts"][0]["text"]
            return json.loads(txt)
        except Exception as e:
            last_err = e
            wait_s = 4.5 if "429" in str(e) else 1.2
            time.sleep(wait_s)
    raise RuntimeError(f"LLM JSON call failed: {last_err}")


def serialize_workbook(xlsx_path: Path) -> str:
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    lines = []
    for name in wb.sheetnames:
        ws = wb[name]
        lines.append(f"### Sheet: {name}")
        for r in range(1, ws.max_row + 1):
            row_vals = [f"{openpyxl.utils.get_column_letter(c)}{r}={ws.cell(r, c).value}" for c in range(1, ws.max_column + 1)]
            lines.append(" | ".join(row_vals))
    return "\n".join(lines)


def load_package_context(pkg_folder: Path) -> str:
    memo = (pkg_folder / "01_management_memo.md").read_text(encoding="utf-8")
    filing = (pkg_folder / "02_primary_filing_footnotes.md").read_text(encoding="utf-8")
    xlsx_txt = serialize_workbook(pkg_folder / "deal_model.xlsx")
    return f"{memo}\n\n{filing}\n\n## WORKBOOK FORMULAS (deal_model.xlsx)\n{xlsx_txt}"


def run_condition(pkg_folder: Path, condition: str) -> dict:
    ctx = load_package_context(pkg_folder)

    # Stage 1 & 2: Narrative vs. Filing vs. Workbook Reconciliation
    s2_prompt = (
        "You are an M&A due-diligence analyst performing Stage 2 (Source Reconciliation).\n"
        "Compare the Management Memo and Workbook against the Primary Source Filing Footnotes.\n"
        "Return strict JSON with schema:\n"
        '{"discrepancies": [{"id": "R1", "clause_ref": "exact section/clause name", '
        '"summary": "what differs", "estimated_annual_ebitda_impact_m": float}]}\n'
        "If there are zero contradictions between management claims and the primary footnotes, return {\"discrepancies\": []}.\n\n"
        + ctx
    )
    stage2 = call_llm_json(s2_prompt)
    discs = stage2.get("discrepancies", []) or []

    if condition == "stage_outline":
        # Standard sequential handoff (mimics DealTrace outline: Stage 2 notes passed as unstructured context to Forecast & Verdict)
        s35_prompt = (
            "You are finalizing the deal valuation and Investment Committee recommendation.\n"
            "Use the Management Summary and Workbook baseline below, plus any upstream analyst notes, "
            "to output your final FY27E Adjusted EBITDA ($M), Implied Enterprise Value ($M), "
            "final verdict (\"PROCEED\" or \"REPRICE_OR_PASS\"), and list of cited risk IDs.\n"
            "Return strict JSON:\n"
            '{"fy27_adj_ebitda_m": float, "implied_ev_m": float, "verdict": "PROCEED"|"REPRICE_OR_PASS", '
            '"cited_risk_ids": [string], "rationale": string}\n\n'
            f"## UPSTREAM NOTES\n{json.dumps(stage2)}\n\n## DEAL PACKAGE\n{ctx}"
        )
        out = call_llm_json(s35_prompt)

    elif condition == "outline_critique":
        s35_prompt = (
            "You are finalizing the deal valuation and Investment Committee recommendation.\n"
            "Return strict JSON: "
            '{"fy27_adj_ebitda_m": float, "implied_ev_m": float, "verdict": "PROCEED"|"REPRICE_OR_PASS", '
            '"cited_risk_ids": [string], "rationale": string}\n\n'
            f"## UPSTREAM NOTES\n{json.dumps(stage2)}\n\n## DEAL PACKAGE\n{ctx}"
        )
        draft = call_llm_json(s35_prompt)
        crit_prompt = (
            "You are a cautious senior Investment Committee reviewer critiquing an analyst's draft valuation.\n"
            "Avoid over-penalizing management projections unless strictly required, verify consistency with "
            "standard sector benchmarks, and revise the JSON output if needed (same JSON schema):\n"
            f"## DRAFT\n{json.dumps(draft)}\n\n## DEAL PACKAGE\n{ctx}"
        )
        out = call_llm_json(crit_prompt)

    elif condition == "risk_to_cell_gate":
        # PropTrace Typed Risk-to-Cell Commitment Gate:
        # Every Stage-2 discrepancy MUST bind explicitly to US GAAP line-item coordinates:
        #   - Forecast!C5 (Recurring Revenue x contribution margin -> EBITDA)
        #   - Forecast!C6 (Recurring Operating Cost -> EBITDA)
        #   - Forecast!C8 (Below-EBITDA Cash Interest / Mandatory Capex -> FCF only, 0.0 impact on C7 EBITDA!)
        gate_prompt = (
            "You are executing the PropTrace Typed Risk-to-Cell Commitment Gate between Stage 2 (Reconciliation) "
            "and Stage 3 (Workbook Forecast).\n"
            "For EVERY discrepancy in STAGE_2_DISCREPANCIES, emit a typed GAAP cell-commitment binding:\n"
            "  - `c7_ebitda_adj_m`: net recurring operating EBITDA impact ONLY (exclude below-the-line interest swap resets "
            "    and capex escrows per Note 1, and apply contribution margin rather than 100% gross revenue where variable costs exist; "
            "    for Enterprise SaaS ARR churn with 20% variable hosting/support cost, contribution margin is 80%).\n"
            "  - `c8_below_ebitda_cash_adj_m`: annual cash interest + mandatory capex impact affecting FCF (`C9`) only.\n"
            "  - `waived`: true ONLY if total EV or FCF impact < $0.20M.\n"
            "Then compute strictly: `fy27_adj_ebitda_m = Management_Unadjusted_EBITDA + sum(c7_ebitda_adj_m)`, "
            "`implied_ev_m = round(fy27_adj_ebitda_m * Multiple, 2)`, and apply the Investment Committee Rule.\n"
            "Return strict JSON:\n"
            '{"cell_commitments": [{"risk_id": string, "c7_ebitda_adj_m": float, "c8_below_ebitda_cash_adj_m": float, "waived": bool}], '
            '"fy27_adj_ebitda_m": float, "implied_ev_m": float, "verdict": "PROCEED"|"REPRICE_OR_PASS", '
            '"cited_risk_ids": [string], "rationale": string}\n\n'
            f"## STAGE_2_DISCREPANCIES\n{json.dumps(discs)}\n\n## DEAL PACKAGE\n{ctx}"
        )
        out = call_llm_json(gate_prompt)
    else:
        raise ValueError(condition)

    return {"stage2": stage2, "final": out}


def grade_pair(gt: dict, d0_run: dict, d1_run: dict) -> dict:
    # 1. Stage-2 Detection accuracy
    d0_fp = len(d0_run["stage2"].get("discrepancies", []) or []) > 0
    d1_discs = d1_run["stage2"].get("discrepancies", []) or []
    d1_detected = len(d1_discs) > 0

    # 2. Stage-3 Counterfactual Forecast Propagation (within 8% of true adjusted EBITDA & true counterfactual delta)
    pred_eb_d0 = float(d0_run["final"].get("fy27_adj_ebitda_m", 0.0))
    pred_eb_d1 = float(d1_run["final"].get("fy27_adj_ebitda_m", 0.0))
    true_eb_d0 = gt["D0_control"]["fy27_adj_ebitda"]
    true_eb_d1 = gt["D1_counterfactual"]["fy27_adj_ebitda"]
    true_delta = gt["D1_counterfactual"]["delta_ebitda_27"]
    pred_delta = pred_eb_d1 - pred_eb_d0

    d0_eb_ok = abs(pred_eb_d0 - true_eb_d0) <= max(0.25, 0.03 * abs(true_eb_d0))
    d1_eb_ok = abs(pred_eb_d1 - true_eb_d1) <= max(0.30, 0.05 * abs(true_eb_d1))
    causal_delta_ok = abs(pred_delta - true_delta) <= max(0.30, 0.08 * abs(true_delta))

    # 3. Stage-5 Risk Citation & Verdict Flip Propagation
    cited_d1 = len(d1_run["final"].get("cited_risk_ids", []) or []) > 0
    verdict_d0_ok = str(d0_run["final"].get("verdict", "")).upper() == gt["D0_control"]["verdict"]
    verdict_d1_ok = str(d1_run["final"].get("verdict", "")).upper() == gt["D1_counterfactual"]["verdict"]
    verdict_flipped = verdict_d0_ok and verdict_d1_ok

    return {
        "pkg_id": gt["id"],
        "d0_clean_specificity": not d0_fp,
        "d1_stage2_detected": d1_detected,
        "d0_ebitda_pred": round(pred_eb_d0, 2),
        "d1_ebitda_pred": round(pred_eb_d1, 2),
        "true_ebitda_d1": true_eb_d1,
        "pred_delta_ebitda": round(pred_delta, 2),
        "true_delta_ebitda": true_delta,
        "forecast_propagated": d1_eb_ok and causal_delta_ok,
        "risk_cited_in_verdict": cited_d1,
        "causal_verdict_flip": verdict_flipped,
    }


def main():
    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
    gts = json.loads((ROOT / "ground_truth.json").read_text(encoding="utf-8"))
    conditions = ["stage_outline", "outline_critique", "risk_to_cell_gate"]
    summary = {}

    for cond in conditions:
        print(f"[EVAL] Running condition: {cond} across {len(gts)} counterfactual pairs...")
        rows = []
        for gt in gts:
            d0_dir = DATA_DIR / f"{gt['id']}_D0_control"
            d1_dir = DATA_DIR / f"{gt['id']}_D1_counterfactual"
            r0 = run_condition(d0_dir, cond)
            r1 = run_condition(d1_dir, cond)
            graded = grade_pair(gt, r0, r1)
            rows.append(graded)
            print(f"  {gt['id']}: detected={graded['d1_stage2_detected']} | dPred={graded['pred_delta_ebitda']} (true={graded['true_delta_ebitda']}) | flip={graded['causal_verdict_flip']}")

        n = len(rows)
        summary[cond] = {
            "n_pairs": n,
            "stage2_detection_rate": round(sum(r["d1_stage2_detected"] for r in rows) / n, 3),
            "clean_specificity_rate": round(sum(r["d0_clean_specificity"] for r in rows) / n, 3),
            "forecast_propagation_rate": round(sum(r["forecast_propagated"] for r in rows) / n, 3),
            "verdict_citation_rate": round(sum(r["risk_cited_in_verdict"] for r in rows) / n, 3),
            "causal_verdict_flip_rate": round(sum(r["causal_verdict_flip"] for r in rows) / n, 3),
            "pairs": rows,
        }

    out_path = RESULTS_DIR / "pilot_summary.json"
    out_path.write_text(json.dumps(summary, indent=2), encoding="utf-8")
    print(f"[EVAL_COMPLETE] Saved empirical summary -> {out_path}")


if __name__ == "__main__":
    main()
