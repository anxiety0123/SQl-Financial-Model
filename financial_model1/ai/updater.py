"""
ai/updater.py
-------------
Reads 10-K/10-Q + analyst notes and updates ALL relevant assumptions.
Covers: revenue, gross margin, EBITDA, opex, capex, guidance, debt, tax, shares.
"""

import json
import os
import re
from pathlib import Path
from typing import Optional

from model.assumptions import update_assumptions
from db.init_db import get_conn


# =============================================================================
# LLM backends
# =============================================================================

def _call_ollama(prompt, model="deepseek-r1:7b"):
    from openai import OpenAI
    client = OpenAI(base_url="http://localhost:11434/v1", api_key="ollama")
    resp   = client.chat.completions.create(
        model=model,
        messages=[{"role": "user", "content": prompt}],
        temperature=0.1,
    )
    return resp.choices[0].message.content.strip()


def _call_anthropic(prompt, model="claude-opus-4-5"):
    import anthropic
    client = anthropic.Anthropic(api_key=os.environ["ANTHROPIC_API_KEY"])
    msg    = client.messages.create(
        model=model, max_tokens=2000,
        messages=[{"role": "user", "content": prompt}],
    )
    return msg.content[0].text.strip()


def _call_openai_compatible(prompt, base_url, model, api_key="none"):
    from openai import OpenAI
    client = OpenAI(base_url=base_url, api_key=api_key)
    resp   = client.chat.completions.create(
        model=model,
        messages=[{"role": "user", "content": prompt}],
        temperature=0.1,
    )
    return resp.choices[0].message.content.strip()


BACKENDS = {
    "ollama":    lambda p, cfg: _call_ollama(p, cfg.get("model", "deepseek-r1:7b")),
    "anthropic": lambda p, cfg: _call_anthropic(p, cfg.get("model", "claude-opus-4-5")),
    "deepseek":  lambda p, cfg: _call_openai_compatible(
        p, "https://api.deepseek.com/v1",
        cfg.get("model", "deepseek-chat"),
        os.environ.get("DEEPSEEK_API_KEY", "")
    ),
    "groq":      lambda p, cfg: _call_openai_compatible(
        p, "https://api.groq.com/openai/v1",
        cfg.get("model", "llama-3.3-70b-versatile"),
        os.environ.get("GROQ_API_KEY", "")
    ),
}

# All valid assumption fields the AI can update
VALID_FIELDS = [
    "revenue_growth_yr1_pct", "revenue_growth_yr2_pct", "revenue_growth_yr3_pct",
    "revenue_growth_yr4_pct", "revenue_growth_yr5_pct",
    "gross_margin_yr1_pct", "gross_margin_yr2_pct", "gross_margin_yr3_pct",
    "gross_margin_yr4_pct", "gross_margin_yr5_pct",
    "ebitda_margin_yr1_pct", "ebitda_margin_yr2_pct", "ebitda_margin_yr3_pct",
    "ebitda_margin_yr4_pct", "ebitda_margin_yr5_pct",
    "sga_pct_of_revenue", "rd_pct_of_revenue", "da_pct_of_revenue",
    "capex_yr1", "capex_yr2", "capex_yr3", "capex_yr4", "capex_yr5",
    "nwc_pct_of_revenue", "net_debt_assumed", "interest_expense_pct",
    "tax_rate_pct", "shares_diluted_mm",
    "wacc_pct", "terminal_growth_rate_pct", "exit_multiple",
    "revenue_guidance_low", "revenue_guidance_high",
    "ebitda_guidance_low", "ebitda_guidance_high",
    "gross_margin_guidance_low", "gross_margin_guidance_high",
    "capex_guidance_low", "capex_guidance_high",
]


# =============================================================================
# Main
# =============================================================================

def update_from_source(
    ticker: str,
    source_path: Path,
    scenario: str = "base",
    backend: str = "ollama",
    backend_config: Optional[dict] = None,
    focus: Optional[str] = None,
    analyst_notes: Optional[str] = None,
    db_path: Optional[Path] = None,
    verbose: bool = False,
) -> dict:
    db_path        = db_path or Path("db/financial_model.db")
    backend_config = backend_config or {}

    print(f"\n[AI] Reading {source_path.name} for {ticker}...")
    source_text = _extract_text(source_path)
    print(f"[AI] Extracted ~{len(source_text.split()):,} words")

    conn        = get_conn(db_path)
    company_id  = _get_company_id(conn, ticker)
    assumptions = _get_assumptions_dict(conn, company_id, scenario)
    conn.close()

    if not assumptions:
        raise ValueError(f"No assumptions for {ticker}. Run: python main.py seed --ticker {ticker}")

    prompt = _build_prompt(ticker, assumptions, source_text, focus, analyst_notes)

    if verbose:
        print(f"\n--- PROMPT PREVIEW ---\n{prompt[:1000]}\n...")

    print(f"[AI] Calling {backend}...")
    call_fn = BACKENDS.get(backend)
    if not call_fn:
        raise ValueError(f"Unknown backend: {backend}")

    raw = call_fn(prompt, backend_config)
    raw = re.sub(r"<think>.*?</think>", "", raw, flags=re.DOTALL).strip()

    if verbose:
        print(f"\n--- LLM RESPONSE ---\n{raw}\n")

    result = _parse_response(raw)

    if not result.get("changes"):
        print(f"[AI] No changes: {result.get('no_change_reason', 'none identified')}")
        return result

    update_assumptions(
        ticker=ticker,
        changes=result["changes"],
        scenario=scenario,
        source_doc=source_path.name,
        db_path=db_path,
    )

    print(f"[AI] Applied {len(result['changes'])} changes")
    _print_summary(result)
    return result


# =============================================================================
# Prompt
# =============================================================================

def _build_prompt(ticker, assumptions, source_text, focus, analyst_notes):
    skip    = {"id", "company_id", "updated_at", "updated_by", "notes", "base_year",
               "fiscal_year_end_month", "scenario"}
    clean   = {k: v for k, v in assumptions.items() if k not in skip and v is not None}

    notes_block = ""
    if analyst_notes and analyst_notes.strip():
        notes_block = (
            "\nANALYST NOTES (treat as primary — override filing if needed):\n"
            "---\n" + analyst_notes.strip() + "\n---\n"
        )

    focus_block = f"\nFOCUS ON: {focus}\n" if focus else ""

    prompt = (
        "You are a senior equity research analyst updating a financial model.\n"
        "Extract ALL financial signals from the filing and analyst notes.\n\n"
        f"Company: {ticker}\n\n"
        "CURRENT ASSUMPTIONS (only change fields supported by evidence):\n"
        + json.dumps(clean, indent=2) + "\n"
        + notes_block + focus_block
        + "\nFILING TEXT:\n---\n"
        + source_text[:65000]
        + "\n---\n\n"
        "TRANSLATION RULES:\n"
        "- Revenue grew X% YoY or management guided X% growth -> update revenue_growth_yr1_pct\n"
        "- Gross margin improved/declined -> update gross_margin_yr1_pct through yr5\n"
        "- EBITDA/operating margin improved -> update ebitda_margin_yr1_pct through yr5\n"
        "- SGA costs as % of revenue changed -> update sga_pct_of_revenue\n"
        "- R&D spending changed -> update rd_pct_of_revenue\n"
        "- Capex guidance given -> update capex_yr1 AND set capex_guidance_low/high\n"
        "- Revenue guidance range given -> set revenue_guidance_low AND revenue_guidance_high\n"
        "- EBITDA guidance range given -> set ebitda_guidance_low AND ebitda_guidance_high\n"
        "- Gross margin guidance given -> set gross_margin_guidance_low AND gross_margin_guidance_high\n"
        "- Debt changed significantly -> update net_debt_assumed\n"
        "- Tax rate changed -> update tax_rate_pct\n"
        "- Costs will be reduced -> reflect in appropriate margin improvements\n"
        "- Operating leverage mentioned -> step up margins yr2-yr5\n"
        "- Always update ALL 5 years of any margin/growth field you change\n\n"
        "Return a single JSON object:\n"
        "{\n"
        '  "summary": "3-5 sentence summary of ALL key changes found",\n'
        '  "changes": [\n'
        "    {\n"
        '      "assumption_key": "must be one of: ' + ", ".join(VALID_FIELDS) + '",\n'
        '      "assumption_label": "human readable",\n'
        '      "base_value": "current value",\n'
        '      "updated_value": "new plain number (e.g. 8.0 not 8.0%)",\n'
        '      "direction": "up or down",\n'
        '      "magnitude": "e.g. +200bps",\n'
        '      "rationale": "one sentence with specific evidence",\n'
        '      "citation": "quote under 20 words from filing",\n'
        '      "driven_by": "filing or analyst_notes or both"\n'
        "    }\n"
        "  ],\n"
        '  "risks": ["risk 1", "risk 2"],\n'
        '  "opportunities": ["opportunity 1"],\n'
        '  "no_change_reason": null\n'
        "}\n\n"
        "RULES:\n"
        "- assumption_key MUST be from the valid list above — no other keys allowed\n"
        "- updated_value is a plain number only (no %, $, M, x)\n"
        "- Be comprehensive — capture EVERY financial signal, not just revenue\n"
        "- If a range is given (7-9%), use midpoint (8.0) for the assumption, set guidance_low/high\n"
        "- Return ONLY valid JSON, no markdown\n"
    )
    return prompt


# =============================================================================
# Helpers
# =============================================================================

def _extract_text(path: Path) -> str:
    if path.suffix.lower() == ".pdf":
        try:
            import pdfplumber
            pages = []
            with pdfplumber.open(path) as pdf:
                for page in pdf.pages:
                    t = page.extract_text()
                    if t:
                        pages.append(t)
            return "\n".join(pages)
        except ImportError:
            raise ImportError("Run: pip install pdfplumber")
    return path.read_text(encoding="utf-8", errors="replace")


def _get_company_id(conn, ticker):
    row = conn.execute("SELECT id FROM companies WHERE ticker=?", (ticker.upper(),)).fetchone()
    if not row:
        raise ValueError(f"Company '{ticker}' not in DB.")
    return row["id"]


def _get_assumptions_dict(conn, company_id, scenario):
    row = conn.execute(
        "SELECT * FROM assumptions WHERE company_id=? AND scenario=?",
        (company_id, scenario)
    ).fetchone()
    return dict(row) if row else {}


def _parse_response(raw: str) -> dict:
    cleaned = raw.strip().lstrip("```json").lstrip("```").rstrip("```").strip()
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError as e:
        return {
            "summary": "Failed to parse LLM response.",
            "changes": [],
            "risks": [], "opportunities": [],
            "no_change_reason": f"Parse error: {e}",
            "_raw": raw,
        }


def _print_summary(result: dict):
    G = "\033[92m"; R = "\033[91m"; GR = "\033[90m"
    B = "\033[1m";  C = "\033[96m"; RS = "\033[0m"

    print(f"\n{B}ANALYSIS SUMMARY{RS}")
    print("-" * 60)
    print(result.get("summary", ""))

    for c in result.get("changes", []):
        arrow  = "▲" if c.get("direction") == "up" else "▼"
        color  = G if c.get("direction") == "up" else R
        driver = c.get("driven_by", "filing")
        tag    = f"{C}[analyst]{RS}" if "analyst" in driver else f"{GR}[filing]{RS}"
        print(f"\n  {color}{arrow} {c.get('assumption_label')}{RS} {tag}")
        print(f"     {c.get('base_value')} -> {c.get('updated_value')}  ({c.get('magnitude','')})")
        print(f"     {GR}{c.get('rationale')}{RS}")

    for r in result.get("risks", []):
        print(f"\n  {R}Risk:{RS} {r}")
    for o in result.get("opportunities", []):
        print(f"  {G}Opp:{RS} {o}")
