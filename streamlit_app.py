import io
import json
import os
import time
from typing import Literal

import httpx
import pandas as pd
import streamlit as st
from bs4 import BeautifulSoup
from ddgs import DDGS
from google import genai
from google.genai import types
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pydantic import BaseModel, Field
from pypdf import PdfReader

# ==============================================================================
# PAGE CONFIG & STYLING
# ==============================================================================
st.set_page_config(
    page_title="CardIntel-AI | NPCI RuPay Autonomous Agent",
    page_icon="💳",
    layout="wide",
)

st.markdown(
    """
    <style>
    .hero-banner {
        background: linear-gradient(90deg, #0F294A 0%, #1E4E8C 100%);
        padding: 1.4rem 1.8rem;
        border-radius: 10px;
        border-left: 6px solid #F37021;
        color: white;
        margin-bottom: 1.2rem;
    }
    .hero-banner h1 { margin: 0; font-size: 1.75rem; color: #FFFFFF; }
    .hero-banner p { margin: 0.35rem 0 0 0; color: #D6E4F0; font-size: 0.95rem; }
    </style>
    <div class="hero-banner">
        <h1>💳 CardIntel-AI — Autonomous Credit Card Intelligence Agent</h1>
        <p>NPCI RuPay Business Team | Credit-Card-Only Benchmarking: RuPay vs. Visa, Mastercard &amp; American Express</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# PYDANTIC SCHEMAS (Credit-Card-Only Scope + Evaluator-Optimizer Gate)
# ==============================================================================
VerificationTag = Literal[
    "Verified - Primary",
    "Verified - Industry Estimate",
    "DATA GAP - Not Publicly Disclosed",
]


class MetricField(BaseModel):
    value: str = Field(description="Exact figure with unit, or 'DATA GAP'")
    period: str = Field(description="Reporting period, e.g., 'Jun 2026' or 'FY25'")
    source: str = Field(description="Primary source name and URL")
    status: VerificationTag


class NetworkCreditProfile(BaseModel):
    network: Literal["RuPay", "Visa", "Mastercard", "American Express"]
    business_model: Literal["Four-Party Open Loop", "Three-Party Closed Loop / Hybrid"]
    india_credit_cards_issued: MetricField
    global_credit_cards_issued: MetricField
    credit_card_tx_volume: MetricField
    credit_card_tx_value: MetricField
    domestic_acceptance_footprint: MetricField
    international_reach: MetricField
    entry_tier_cards: list[str]
    mass_affluent_cards: list[str]
    super_premium_cards: list[str]
    upi_credit_linkage: str
    tokenization_coft: str
    contactless_nfc: str
    digital_wallet_integrations: str
    bnpl_and_emi_capabilities: str
    ai_capabilities: str


class ReportSummary(BaseModel):
    report_name: str
    key_takeaways: list[str]


class CompetitiveMatrix(BaseModel):
    profiles: list[NetworkCreditProfile]
    report_summaries: list[ReportSummary]


class DataGapItem(BaseModel):
    metric: str
    why_missing: str
    proxy_assumption: str
    formula_or_rationale: str


class AuditVerdict(BaseModel):
    decision: Literal["PASS", "REVISE"]
    follow_up_tasks: list[str]
    corrections_made: list[str]
    public_data_gaps: list[DataGapItem]
    rupay_strategic_advantages: list[str]
    rupay_structural_weaknesses: list[str]


# ==============================================================================
# SIDEBAR CONTROLS & SECRETS LOADING
# ==============================================================================
def get_secret_key(name: str) -> str:
    try:
        return st.secrets.get(name, "")
    except Exception:
        return os.getenv(name, "")


with st.sidebar:
    st.header("⚙️ Agent Configuration")
    secret_key = get_secret_key("GEMINI_API_KEY")
    api_key = st.text_input(
        "Gemini API Key",
        value=secret_key,
        type="password",
        help="Configured via Streamlit Secrets or entered here for this session.",
    )
    primary_model = st.selectbox(
        "Primary Reasoning Model",
        ["gemini-3.5-flash-lite", "gemini-3.6-flash", "gemini-3.8-flash", "gemini-4-hydrogen"],
        index=0,
    )
    max_tool_calls = st.slider("Max Autonomous Tool Calls / Pass", 4, 12, 8)
    max_audit_loops = st.slider("Max Red-Team Audit Loops", 1, 3, 2)

    st.divider()
    st.subheader("📄 Reports to Download & Summarize")
    pdf_url_input = st.text_input(
        "Optional Public PDF URL (e.g., RBI Report / Bank MITC)",
        placeholder="https://...",
    )
    uploaded_pdfs = st.file_uploader(
        "Or Upload PDF Reports (Annual Reports / MITCs)",
        type=["pdf"],
        accept_multiple_files=True,
    )
    st.caption("Strict Guardrail: Credit Cards ONLY. Debit & PMJDY figures are actively audited out.")

# ==============================================================================
# HELPER FUNCTIONS (Resilient API Call + Excel Builder)
# ==============================================================================
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
    )
}


def build_excel_bytes(matrix: dict, audit: dict, sources: list[dict]) -> bytes:
    wb = Workbook()
    hdr_fill = PatternFill("solid", fgColor="0F294A")
    hdr_font = Font(bold=True, color="FFFFFF", size=10.5)
    green_fill = PatternFill("solid", fgColor="E6F4EA")
    amber_fill = PatternFill("solid", fgColor="FEF3C7")
    red_fill = PatternFill("solid", fgColor="FDE8E8")
    wrap = Alignment(wrap_text=True, vertical="top")

    def style_ws(ws, widths):
        for cell in ws[1]:
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = wrap
        for col, w in widths.items():
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"

    # Sheet 1: Competitive Matrix
    ws1 = wb.active
    ws1.title = "Competitive Matrix"
    profiles = matrix.get("profiles", [])
    ws1.append(["Dimension"] + [p["network"] for p in profiles])
    field_map = [
        ("Business Model", "business_model"),
        ("India Credit Cards (CIF)", "india_credit_cards_issued"),
        ("Global Credit Cards (CIF)", "global_credit_cards_issued"),
        ("Credit Card Tx Volume", "credit_card_tx_volume"),
        ("Credit Card Tx Value", "credit_card_tx_value"),
        ("Domestic Acceptance", "domestic_acceptance_footprint"),
        ("International Reach", "international_reach"),
        ("Entry-Tier Cards", "entry_tier_cards"),
        ("Mass Affluent Cards", "mass_affluent_cards"),
        ("Super Premium Cards", "super_premium_cards"),
        ("UPI Credit Linkage", "upi_credit_linkage"),
        ("Tokenization (CoFT)", "tokenization_coft"),
        ("Contactless / NFC", "contactless_nfc"),
        ("Digital Wallets", "digital_wallet_integrations"),
        ("BNPL & EMI", "bnpl_and_emi_capabilities"),
        ("AI Capabilities", "ai_capabilities"),
    ]
    for label, key in field_map:
        row, statuses = [label], [None]
        for p in profiles:
            val = p.get(key, "")
            if isinstance(val, dict):
                row.append(f"{val.get('value', '')}\n[{val.get('period', '')} | {val.get('status', '')}]\n{val.get('source', '')}")
                statuses.append(val.get("status", ""))
            elif isinstance(val, list):
                row.append(", ".join(str(x) for x in val))
                statuses.append(None)
            else:
                row.append(str(val))
                statuses.append(None)
        ws1.append(row)
        r_num = ws1.max_row
        for c_idx, st_tag in enumerate(statuses, start=1):
            if st_tag and "Primary" in st_tag:
                ws1.cell(r_num, c_idx).fill = green_fill
            elif st_tag and "Estimate" in st_tag:
                ws1.cell(r_num, c_idx).fill = amber_fill
            elif st_tag and "GAP" in st_tag:
                ws1.cell(r_num, c_idx).fill = red_fill
    style_ws(ws1, {"A": 26, "B": 36, "C": 36, "D": 36, "E": 36})

    # Sheet 2: Data Gaps & Assumptions
    ws2 = wb.create_sheet("Data Gaps & Assumptions")
    ws2.append(["Metric", "Why Missing", "Proxy Assumption", "Formula / Rationale"])
    for g in audit.get("public_data_gaps", []):
        ws2.append([g.get("metric", ""), g.get("why_missing", ""), g.get("proxy_assumption", ""), g.get("formula_or_rationale", "")])
    style_ws(ws2, {"A": 28, "B": 36, "C": 38, "D": 44})

    # Sheet 3: Reference Sources
    ws3 = wb.create_sheet("Reference Sources")
    ws3.append(["Network", "Title", "URL"])
    for item in sources:
        ws3.append([item["network"], item["title"], item["url"]])
    style_ws(ws3, {"A": 18, "B": 48, "C": 72})

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def run_cardintel_agent(
    api_key_val: str,
    model_choice: str,
    tool_budget: int,
    audit_loops: int,
    extra_pdf_url: str,
    uploaded_files,
    status_box,
):
    client = genai.Client(api_key=api_key_val)
    cascade = list(dict.fromkeys([model_choice, "gemini-3.5-flash-lite", "gemini-3.6-flash", "gemini-3.8-flash"]))
    trace: list[dict] = []
    collected_sources: list[dict] = []

    def log(stage: str, action: str, detail: str):
        ev = {"timestamp": time.strftime("%H:%M:%S"), "stage": stage, "action": action, "detail": detail[:350]}
        trace.append(ev)
        status_box.write(f"**[{ev['timestamp']}] `{stage}` — {action}:** {detail[:180]}")

    def call_resilient(contents, config, stage: str, use_chat: bool = False):
        last_err = None
        for m in cascade:
            for attempt in range(2):
                try:
                    if use_chat:
                        chat = client.chats.create(model=m, config=config)
                        return chat.send_message(contents)
                    return client.models.generate_content(model=m, contents=contents, config=config)
                except Exception as exc:
                    last_err = exc
                    msg = str(exc).upper()
                    if any(k in msg for k in ("429", "500", "503", "504", "UNAVAILABLE", "RESOURCE_EXHAUSTED")):
                        wait = 2.0 * (2 ** attempt)
                        log(stage, f"Retry ({m})", f"API load spike; retrying in {wait:.0f}s...")
                        time.sleep(wait)
                    else:
                        log(stage, f"Skipping {m}", str(exc)[:110])
                        break
        raise RuntimeError(f"All models failed in {stage}: {last_err}")

    # --- Autonomous Tools (Exposed directly to LLM) ---
    def search_web_credit_cards(query: str, target_network: str = "Ecosystem") -> str:
        """Runs a live web search via DDGS strictly for credit card market intelligence.

        Args:
            query: Search query (e.g., 'RBI credit card statistics 2026 volume value').
            target_network: 'RuPay', 'Visa', 'Mastercard', 'American Express', or 'Ecosystem'.
        """
        log("TOOL:search_web", f"Query ({target_network})", query)
        results = []
        for backend in ("auto", "lite"):
            try:
                results = DDGS().text(query, region="in-en", max_results=6, backend=backend)
                if results:
                    break
            except Exception:
                time.sleep(0.8)
        if not results:
            return "No results found for this phrasing. Try a shorter query."
        out_lines = []
        for r in results:
            title, url, body = r.get("title", ""), r.get("href", ""), r.get("body", "")
            if url:
                collected_sources.append({"network": target_network, "title": title, "url": url})
            out_lines.append(f"- {title}\n  URL: {url}\n  Snippet: {body}")
        log("TOOL:search_web", "Captured", f"{len(results)} live URLs for {target_network}")
        return "\n".join(out_lines)[:3800]

    def fetch_regulatory_page(url: str) -> str:
        """Fetches text and PDF/Excel links from a public regulatory or issuer webpage."""
        log("TOOL:fetch_page", "GET", url)
        try:
            with httpx.Client(headers=HEADERS, timeout=18.0, follow_redirects=True) as http:
                r = http.get(url)
                r.raise_for_status()
            soup = BeautifulSoup(r.text, "html.parser")
            for tag in soup(["script", "style", "nav", "footer"]):
                tag.decompose()
            text = " ".join(soup.get_text(separator=" ").split())[:3200]
            collected_sources.append({"network": "Ecosystem", "title": f"Webpage: {url}", "url": url})
            return f"PAGE EXCERPT:\n{text}"
        except Exception as exc:
            return f"Fetch failed ({exc}). Fall back to search_web_credit_cards."

    def download_and_read_pdf(url: str, label: str) -> str:
        """Downloads a public PDF report (RBI, NPCI, 10-K, Bank MITC) and extracts text."""
        log("TOOL:read_pdf", label, url)
        try:
            with httpx.Client(headers=HEADERS, timeout=25.0, follow_redirects=True) as http:
                r = http.get(url)
                r.raise_for_status()
            reader = PdfReader(io.BytesIO(r.content))
            text = "\n".join((p.extract_text() or "") for p in reader.pages[:10])
            collected_sources.append({"network": "Ecosystem", "title": f"PDF: {label}", "url": url})
            return f"Parsed {len(reader.pages)} pages:\n{text[:3800]}"
        except Exception as exc:
            return f"PDF download failed ({exc}). Use search_web_credit_cards instead."

    # --- Pre-extract any user-uploaded PDFs ---
    uploaded_context = ""
    if uploaded_files:
        chunks = []
        for uf in uploaded_files:
            reader = PdfReader(uf)
            txt = "\n".join((p.extract_text() or "") for p in reader.pages[:10])[:4500]
            chunks.append(f"=== UPLOADED PDF: {uf.name} ({len(reader.pages)} pages) ===\n{txt}")
            collected_sources.append({"network": "Uploaded Report", "title": uf.name, "url": "Local Upload"})
            log("PDF_INGEST", "Parsed Uploaded Report", f"{uf.name} ({len(reader.pages)} pages)")
        uploaded_context = "\n\n".join(chunks)

    # --- Agent 1: Autonomous ReAct Researcher ---
    def run_researcher(goal: str, pass_num: int) -> str:
        log("RESEARCH_AGENT", f"Pass #{pass_num}", f"Budget: up to {tool_budget} tool calls")
        resp = call_resilient(
            contents=goal,
            config=types.GenerateContentConfig(
                tools=[search_web_credit_cards, fetch_regulatory_page, download_and_read_pdf],
                automatic_function_calling=types.AutomaticFunctionCallingConfig(maximum_remote_calls=tool_budget),
                system_instruction=(
                    "You are an Autonomous Payments Intelligence Agent for NPCI's RuPay Business Team. "
                    "Use your tools to gather verified 2025-2026 CREDIT-CARD-ONLY data for RuPay, Visa, Mastercard, and Amex. "
                    "NEVER mix debit/PMJDY figures into credit card counts. Cite dates and real URLs from your tool calls."
                ),
            ),
            stage="RESEARCH_AGENT",
            use_chat=True,
        )
        return resp.text or ""

    pdf_instruction = f"\nAlso call download_and_read_pdf on this report URL: {extra_pdf_url}" if extra_pdf_url.strip() else ""
    initial_goal = f"""
Build a live-sourced, CREDIT-CARD-ONLY competitive dossier comparing RuPay, Visa, Mastercard, and American Express (2025-2026 data).
Use search_web_credit_cards across:
1. India RBI credit card CIF, transaction volume/value (2025-2026) and RuPay Credit Card + UPI Credit Card metrics.
2. Visa FY2025/2026 Form 10-K credit volume, tokenization, contactless, and AI capabilities.
3. Mastercard FY2025/2026 Form 10-K consumer credit cards, GDV, tokenization, and Agent Pay / AI capabilities.
4. American Express FY2025/2026 Form 10-K credit/charge CIF, billed business, discount revenue, and India positioning.
5. India retail super-premium credit card tiers (HDFC Infinia/Diners Black, ICICI Emeralde, Axis Magnus vs RuPay Select).
{pdf_instruction}

UPLOADED REPORT EXCERPTS (if any):
{uploaded_context[:7000]}
"""
    memory = [run_researcher(initial_goal, pass_num=1)]
    matrix, verdict = None, None

    # --- Agent 2 (Extractor) + Agent 3 (Evaluator-Optimizer Gate) ---
    for iteration in range(1, audit_loops + 1):
        log("EXTRACTOR_AGENT", f"Pass #{iteration}", "Structuring into Credit-Card-Only CompetitiveMatrix JSON")
        extract_prompt = f"""
Convert the verified CREDIT-CARD-ONLY research notes below into the CompetitiveMatrix JSON schema
for RuPay, Visa, Mastercard, and American Express.
- Keep exact dates, units, and real URLs from tool calls.
- Summarize major cited/uploaded reports in max 5 credit-card bullets each.
- Mark unavailable official numbers as 'DATA GAP - Not Publicly Disclosed'.

NOTES:
{chr(10).join(memory)}
"""
        resp_m = call_resilient(
            contents=extract_prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=CompetitiveMatrix,
            ),
            stage="EXTRACTOR_AGENT",
        )
        matrix = CompetitiveMatrix.model_validate_json(resp_m.text)

        log("AUDITOR_AGENT", f"Audit Gate #{iteration}", "Checking debit contamination, Amex model & data gaps")
        final_rule = (
            "FINAL PASS: set decision='PASS' and log remaining unknowns in public_data_gaps."
            if iteration >= audit_loops
            else "If debit contamination or a recoverable public credit-card fact is missing, set decision='REVISE' with up to 3 follow_up_tasks; else 'PASS'."
        )
        audit_prompt = f"""
You are a skeptical NPCI Payments Strategy Auditor acting as an Evaluator-Optimizer gate.
1. Flag any debit-card contamination in RuPay/Visa/Mastercard numbers.
2. Separate Amex's 3-party closed-loop billed business from 4-party open-loop metrics.
3. Log genuine Public Data Gaps (RBI bank-wise only CIF, confidential MDR splits) with explicit proxy assumptions & formulas.
4. List RuPay's true structural moats vs. weaknesses.
5. {final_rule}

MATRIX:
{matrix.model_dump_json(indent=2)}
"""
        resp_a = call_resilient(
            contents=audit_prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=AuditVerdict,
            ),
            stage="AUDITOR_AGENT",
        )
        verdict = AuditVerdict.model_validate_json(resp_a.text)
        log(
            "AUDITOR_AGENT",
            f"Verdict: {verdict.decision}",
            f"Follow-ups: {verdict.follow_up_tasks}" if verdict.decision == "REVISE" else "Approved for Packaging",
        )
        if verdict.decision == "PASS" or not verdict.follow_up_tasks:
            break

        retry_goal = "Auditor issued REVISE. Use tools ONLY to fix these Credit-Card-Only gaps:\n" + "\n".join(
            f"- {t}" for t in verdict.follow_up_tasks
        )
        memory.append(run_researcher(retry_goal, pass_num=iteration + 1))

    # --- Agent 4: Executive Packager ---
    log("PACKAGER_AGENT", "Drafting", "Building 1-Page Executive Summary, 5-Slide Deck & Intelligence Report")
    pack_prompt = f"""
You are an NPCI Business Relationship Manager presenting a 3-year RuPay Credit Card growth strategy to Leadership.
Using ONLY the audited data below, produce three clean Markdown sections:
## PART A: ONE-PAGE EXECUTIVE SUMMARY
## PART B: 5-SLIDE MANAGEMENT PRESENTATION OUTLINE (Action headline, 3 bullets, recommended visual, 2-sentence speaker note)
## PART C: FULL COMPETITIVE INTELLIGENCE REPORT & ASSUMPTIONS LEDGER

VERIFIED MATRIX:
{matrix.model_dump_json(indent=2)}

AUDIT VERDICT & ASSUMPTIONS:
{verdict.model_dump_json(indent=2)}
"""
    exec_md = call_resilient(contents=pack_prompt, config=None, stage="PACKAGER_AGENT").text or ""

    # Deduplicate sources
    seen, unique_sources = set(), []
    for s in collected_sources:
        if s["url"] not in seen:
            seen.add(s["url"])
            unique_sources.append(s)

    log("SYSTEM", "Complete", f"Finished with {len(unique_sources)} unique live sources.")
    return {
        "matrix": matrix.model_dump(),
        "audit": verdict.model_dump(),
        "exec_md": exec_md,
        "trace": trace,
        "sources": unique_sources,
    }


# ==============================================================================
# MAIN TABS UI
# ==============================================================================
tab_run, tab_matrix, tab_audit, tab_exec, tab_docs = st.tabs(
    [
        "🤖 1. Run Autonomous Agent",
        "📊 2. Competitive Matrix",
        "🛡️ 3. Red-Team Audit & Gaps",
        "📑 4. Executive Pack & Exports",
        "🧭 5. NPCI Agent Documentation",
    ]
)

with tab_run:
    st.subheader("Autonomous ReAct + Evaluator–Optimizer Execution")
    st.write(
        "Click below to run the 4-agent pipeline live. The Research Agent autonomously chooses web searches and PDF fetches, "
        "normalizes Credit-Card-Only specs, and passes through a Red-Team Auditor gate (`PASS` / `REVISE`)."
    )
    if st.button("🚀 Run CardIntel-AI Autonomous Agent", type="primary", use_container_width=True):
        if not api_key:
            st.error("Please enter your Gemini API key in the sidebar (or configure GEMINI_API_KEY in Streamlit Secrets).")
        else:
            with st.status("Running CardIntel-AI Multi-Agent Pipeline...", expanded=True) as status:
                try:
                    result = run_cardintel_agent(
                        api_key_val=api_key,
                        model_choice=primary_model,
                        tool_budget=max_tool_calls,
                        audit_loops=max_audit_loops,
                        extra_pdf_url=pdf_url_input,
                        uploaded_files=uploaded_pdfs,
                        status_box=status,
                    )
                    st.session_state["cardintel_result"] = result
                    status.update(label="Autonomous Run Complete!", state="complete", expanded=False)
                except Exception as exc:
                    status.update(label="Pipeline Encountered an Error", state="error")
                    st.error(f"Error: {exc}")

    if "cardintel_result" in st.session_state:
        res = st.session_state["cardintel_result"]
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Autonomous Events", len(res["trace"]))
        c2.metric("Live URLs Captured", len(res["sources"]))
        c3.metric("Auditor Verdict", res["audit"]["decision"])
        c4.metric("Public Data Gaps Logged", len(res["audit"]["public_data_gaps"]))

        st.markdown("#### Live Autonomous Decision Trace")
        st.dataframe(pd.DataFrame(res["trace"]), use_container_width=True, hide_index=True)

with tab_matrix:
    if "cardintel_result" not in st.session_state:
        st.info("Run the agent in Tab 1 to populate the live Credit-Card-Only Competitive Matrix.")
    else:
        res = st.session_state["cardintel_result"]
        profiles = res["matrix"]["profiles"]
        st.subheader("Normalized 4-Network Comparison (Credit Cards Only)")

        rows = []
        dims = [
            ("Business Model", "business_model"),
            ("India Credit Cards (CIF)", "india_credit_cards_issued"),
            ("Global Credit Cards (CIF)", "global_credit_cards_issued"),
            ("Credit Card Tx Volume", "credit_card_tx_volume"),
            ("Credit Card Tx Value", "credit_card_tx_value"),
            ("Domestic Acceptance", "domestic_acceptance_footprint"),
            ("International Reach", "international_reach"),
            ("Entry-Tier Cards", "entry_tier_cards"),
            ("Mass Affluent Cards", "mass_affluent_cards"),
            ("Super Premium Cards", "super_premium_cards"),
            ("UPI Credit Linkage", "upi_credit_linkage"),
            ("Tokenization (CoFT)", "tokenization_coft"),
            ("Contactless / NFC", "contactless_nfc"),
            ("Digital Wallets", "digital_wallet_integrations"),
            ("BNPL & EMI", "bnpl_and_emi_capabilities"),
            ("AI Capabilities", "ai_capabilities"),
        ]
        for lbl, key in dims:
            r = {"Dimension": lbl}
            for p in profiles:
                v = p.get(key, "")
                if isinstance(v, dict):
                    r[p["network"]] = f"{v['value']} ({v['period']} | {v['status']})"
                elif isinstance(v, list):
                    r[p["network"]] = ", ".join(v)
                else:
                    r[p["network"]] = str(v)
            rows.append(r)

        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True, height=580)

        st.subheader("Summarized Reports & Primary Filings")
        for rep in res["matrix"].get("report_summaries", []):
            with st.expander(f"📄 {rep['report_name']}", expanded=True):
                for b in rep.get("key_takeaways", []):
                    st.markdown(f"- {b}")

with tab_audit:
    if "cardintel_result" not in st.session_state:
        st.info("Run the agent in Tab 1 to view the Red-Team Audit & Public Data Gaps Ledger.")
    else:
        audit = st.session_state["cardintel_result"]["audit"]
        col_a, col_b = st.columns(2)
        with col_a:
            st.success("### ✅ RuPay Strategic Moats")
            for m in audit.get("rupay_strategic_advantages", []):
                st.markdown(f"- {m}")
        with col_b:
            st.warning("### ⚠️ Structural Gaps to Close")
            for w in audit.get("rupay_structural_weaknesses", []):
                st.markdown(f"- {w}")

        st.subheader("🔍 Public Data Gaps & Explicit Proxy Assumptions")
        st.dataframe(pd.DataFrame(audit.get("public_data_gaps", [])), use_container_width=True, hide_index=True)

        if audit.get("corrections_made"):
            st.subheader("🚨 Red-Team Corrections & Debit-Contamination Checks")
            for c in audit["corrections_made"]:
                st.markdown(f"- {c}")

        st.subheader("🔗 Live Verified Reference Sources")
        st.dataframe(pd.DataFrame(st.session_state["cardintel_result"]["sources"]), use_container_width=True, hide_index=True)

with tab_exec:
    if "cardintel_result" not in st.session_state:
        st.info("Run the agent in Tab 1 to generate and download the Executive Pack.")
    else:
        res = st.session_state["cardintel_result"]
        d1, d2, d3 = st.columns(3)
        xlsx_bytes = build_excel_bytes(res["matrix"], res["audit"], res["sources"])
        d1.download_button(
            "📥 Download Excel Matrix & Audit (.xlsx)",
            data=xlsx_bytes,
            file_name="CardIntel_Competitive_Matrix_Audit.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        d2.download_button(
            "📥 Download Executive Deliverables (.md)",
            data=res["exec_md"].encode("utf-8"),
            file_name="CardIntel_Executive_Deliverables.md",
            mime="text/markdown",
            use_container_width=True,
        )
        d3.download_button(
            "📥 Download Autonomous Agent Trace (.json)",
            data=json.dumps(res["trace"], indent=2).encode("utf-8"),
            file_name="CardIntel_Autonomous_Trace.json",
            mime="application/json",
            use_container_width=True,
        )
        st.divider()
        st.markdown(res["exec_md"])

with tab_docs:
    st.subheader("NPCI Assessment Deliverable 1 — Agent Architecture Documentation")
    st.markdown(
        """
**1. Creation of Agent (`CardIntel-AI`)**
- Built as a **4-agent autonomous system** combining a **ReAct Tool-Calling Researcher** (`search_web_credit_cards`, `fetch_regulatory_page`, `download_and_read_pdf`), a **Pydantic Schema Extractor**, an **Evaluator–Optimizer Red-Team Auditor** (`PASS` / `REVISE` feedback loop), and an **Executive Packager**.
- Deployed as a reusable web app on Streamlit Community Cloud so NPCI Business RMs can trigger fresh quarterly runs or upload bank MITCs/RBI PDFs on demand.

**2. AI Tools Used**
- **Google Gemini 3.x API (`google-genai` SDK):** Automatic function calling (Chat AFC), strict JSON structured outputs, and resilient model failover cascade.
- **DDGS Live Web Search + HTTPX / BeautifulSoup / PyPDF:** Quota-free live web intelligence, regulatory webpage extraction, and automated PDF downloading/summarization.
- **Streamlit + Pandas + OpenPyXL:** Interactive executive dashboard and one-click styled Excel export.

**3. Key System Prompts Used**
- *Researcher Agent:* Hard negative constraint (`CREDIT CARDS ONLY — exclude debit/PMJDY/prepaid cards`), primary source hierarchy (RBI, NPCI, SEC Form 10-Ks, Bank MITCs), mandatory date + URL citation.
- *Red-Team Auditor:* Four mandatory verification gates — debit contamination check, Amex 3-party vs. 4-party normalization, public data gap logging with proxy formulas, and `PASS`/`REVISE` retry decision.

**4. Limitations Identified & Mitigations**
- **RBI Reporting Granularity Gap:** RBI publishes card statistics bank-wise, not network-wise. *Mitigation:* Audited proxy assumptions table rather than fabricated market share.
- **Apples-to-Apples Business Model Mismatch:** Amex closed-loop billed business vs. Visa/Mastercard open-loop scheme volume. *Mitigation:* Explicit business-model separation in schema.
- **Confidential MDR & Paywalled Reports:** Sub-₹2,000 UPI CC MDR splits and syndicated reports (Nilson) are non-public. *Mitigation:* Transparently flagged as `DATA GAP - Not Publicly Disclosed` with documented commercial proxies.
- **Live Web Scraping Restrictions:** Certain bank/regulatory portals block automated bots. *Mitigation:* Graceful tool fallback to live DDGS search + manual PDF upload ingestion.

**5. Reference Sources**
- Dynamically captured and logged per run in **Tab 3 (Live Verified Reference Sources)** and Sheet 3 of the downloadable Excel workbook (anchoring on RBI Payment Systems Reports, NPCI Statistics, Visa/Mastercard/Amex Form 10-Ks, and Indian bank MITCs).
        """
    )
