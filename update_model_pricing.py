"""
Update and generate the Cline AI Models comparison spreadsheet with live pricing.
Fetches current pricing directly from the OpenRouter API where available,
falls back gracefully to verified published rates, and splits costs into pure numeric
columns (Input Cost, Output Cost, Cached Input Cost per 1M tokens) for easy sorting.
"""

import json
import os
import urllib.request
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_OUTPUT_PATH = os.path.join(SCRIPT_DIR, "Cline_AI_Models_Comparison.xlsx")

MODEL_CATALOG = [
    {
        "provider": "Anthropic",
        "name": "Claude 3.7 Sonnet (Hybrid)",
        "id": "claude-3-7-sonnet-20250219",
        "openrouter_id": "anthropic/claude-3.7-sonnet",
        "context": "200K",
        "input_cost": 3.00,
        "output_cost": 15.00,
        "cached_cost": 0.30,
        "bullets": "• Best for: Top-tier general software engineering, full repo refactoring, and multi-file architectural planning.\n• When to use: Your default daily driver in Cline when highest precision and prompt cache efficiency are needed."
    },
    {
        "provider": "Anthropic",
        "name": "Claude 3.7 Sonnet (Thinking)",
        "id": "claude-3-7-sonnet:thinking",
        "openrouter_id": "anthropic/claude-3.7-sonnet:thinking",
        "context": "200K",
        "input_cost": 3.00,
        "output_cost": 15.00,
        "cached_cost": 0.30,
        "bullets": "• Best for: Complex logic debugging, subtle race conditions, hard algorithmic design, and deep codebase analysis.\n• When to use: When tasks fail on standard Sonnet or require explicit multi-step deductive reasoning."
    },
    {
        "provider": "Anthropic",
        "name": "Claude 3.5 Sonnet",
        "id": "claude-3-5-sonnet-20241022",
        "openrouter_id": "anthropic/claude-3.5-sonnet",
        "context": "200K",
        "input_cost": 3.00,
        "output_cost": 15.00,
        "cached_cost": 0.30,
        "bullets": "• Best for: Fast, reliable agentic tool use, diff generation, and well-scoped coding tasks.\n• When to use: As a proven, rock-solid alternative to 3.7 if you experience provider rate limits."
    },
    {
        "provider": "Anthropic",
        "name": "Claude 3.5 Haiku",
        "id": "claude-3-5-haiku-20241022",
        "openrouter_id": "anthropic/claude-3.5-haiku",
        "context": "200K",
        "input_cost": 0.80,
        "output_cost": 4.00,
        "cached_cost": 0.08,
        "bullets": "• Best for: Rapid boilerplate generation, small unit tests, regex creation, and lightweight script writing.\n• When to use: When working under tight budget constraints or performing quick, single-file edits."
    },
    {
        "provider": "Anthropic",
        "name": "Claude 3 Opus",
        "id": "claude-3-opus-20240229",
        "openrouter_id": "anthropic/claude-3-opus",
        "context": "200K",
        "input_cost": 15.00,
        "output_cost": 75.00,
        "cached_cost": None,
        "bullets": "• Best for: High-level technical prose, architectural reviews, and complex human-like system guidance.\n• When to use: Rare architectural sanity checks; superseded for pure coding by Sonnet at 1/5th the cost."
    },
    {
        "provider": "OpenAI",
        "name": "OpenAI o3-mini",
        "id": "o3-mini",
        "openrouter_id": "openai/o3-mini",
        "context": "200K",
        "input_cost": 1.10,
        "output_cost": 4.40,
        "cached_cost": 0.55,
        "bullets": "• Best for: Exceptional math, algorithmic logic, test suite design, and difficult bug resolution at modest cost.\n• When to use: When you need deep reasoning on a budget and Claude 3.7 Thinking is too expensive."
    },
    {
        "provider": "OpenAI",
        "name": "OpenAI o1",
        "id": "o1",
        "openrouter_id": "openai/o1",
        "context": "200K",
        "input_cost": 15.00,
        "output_cost": 60.00,
        "cached_cost": 7.50,
        "bullets": "• Best for: Extremely difficult whole-system conceptual design, mathematics, and complex multi-step puzzles.\n• When to use: High-stakes architectural decisions where cost is no object and o3-mini falls short."
    },
    {
        "provider": "OpenAI",
        "name": "GPT-4o",
        "id": "gpt-4o",
        "openrouter_id": "openai/gpt-4o",
        "context": "128K",
        "input_cost": 2.50,
        "output_cost": 10.00,
        "cached_cost": 1.25,
        "bullets": "• Best for: Multimodal analysis (interpreting UI mockups/screenshots/receipts) and multi-language translations.\n• When to use: When feeding images into Cline or comparing code solutions against Anthropic models."
    },
    {
        "provider": "OpenAI",
        "name": "GPT-4o mini",
        "id": "gpt-4o-mini",
        "openrouter_id": "openai/gpt-4o-mini",
        "context": "128K",
        "input_cost": 0.15,
        "output_cost": 0.60,
        "cached_cost": 0.075,
        "bullets": "• Best for: Ultra-cheap triage, summarizing logs, generating small helper scripts, and batch data extraction.\n• When to use: High-volume background routines or minimal tasks where budget preservation is top priority."
    }
]
MODEL_CATALOG.extend([
    {
        "provider": "DeepSeek",
        "name": "DeepSeek R1",
        "id": "deepseek-reasoner",
        "openrouter_id": "deepseek/deepseek-r1",
        "context": "64K",
        "input_cost": 0.55,
        "output_cost": 2.19,
        "cached_cost": 0.14,
        "bullets": "• Best for: Deep chain-of-thought reasoning, difficult math/logic, and unit test edge case synthesis at pennies.\n• When to use: When you want o1-level reasoning depth at a tiny fraction of OpenAI or Anthropic prices."
    },
    {
        "provider": "DeepSeek",
        "name": "DeepSeek V3",
        "id": "deepseek-chat",
        "openrouter_id": "deepseek/deepseek-chat",
        "context": "64K",
        "input_cost": 0.27,
        "output_cost": 1.10,
        "cached_cost": 0.14,
        "bullets": "• Best for: General full-stack programming, web development, and large codebase exploration on a shoestring.\n• When to use: Day-to-day coding tasks when you want Claude 3.5 quality at ~1/10th the cost."
    },
    {
        "provider": "Google",
        "name": "Gemini 2.0 Flash",
        "id": "gemini-2.0-flash",
        "openrouter_id": "google/gemini-2.0-flash-001",
        "context": "1M",
        "input_cost": 0.10,
        "output_cost": 0.40,
        "cached_cost": 0.025,
        "bullets": "• Best for: Lightning-fast execution, massive context ingestion (entire repositories/docs), and multimodal OCR.\n• When to use: When searching massive log dumps or needing near-instantaneous responses at trivial cost."
    },
    {
        "provider": "Google",
        "name": "Gemini 2.0 Flash Thinking",
        "id": "gemini-2.0-flash-thinking",
        "openrouter_id": "google/gemini-2.0-flash-thinking-exp",
        "context": "1M",
        "input_cost": 0.10,
        "output_cost": 0.40,
        "cached_cost": 0.025,
        "bullets": "• Best for: Fast reasoning over very large code repositories with visible thinking traces.\n• When to use: Exploring sprawling codebases or troubleshooting build logs where reasoning + large context are both needed."
    },
    {
        "provider": "Google",
        "name": "Gemini 1.5 Pro",
        "id": "gemini-1.5-pro",
        "openrouter_id": "google/gemini-pro-1.5",
        "context": "2M",
        "input_cost": 1.25,
        "output_cost": 5.00,
        "cached_cost": 0.3125,
        "bullets": "• Best for: Ingesting entire enterprise codebases, full documentation sets, and long video/audio recordings.\n• When to use: When context size exceeds 200K tokens and you need the model to hold the entire project in RAM."
    },
    {
        "provider": "Open Source",
        "name": "Qwen 2.5 Coder 32B Instruct",
        "id": "qwen/qwen-2.5-coder-32b-instruct",
        "openrouter_id": "qwen/qwen-2.5-coder-32b-instruct",
        "context": "32K - 128K",
        "input_cost": 0.66,
        "output_cost": 1.00,
        "cached_cost": None,
        "bullets": "• Best for: Dedicated code generation, auto-completion logic, and syntax-accurate multi-language programming.\n• When to use: As an economical, open-weights coding specialist for standalone feature implementation."
    },
    {
        "provider": "Open Source",
        "name": "Meta Llama 3.3 70B Instruct",
        "id": "meta-llama/llama-3.3-70b-instruct",
        "openrouter_id": "meta-llama/llama-3.3-70b-instruct",
        "context": "128K",
        "input_cost": 0.59,
        "output_cost": 0.79,
        "cached_cost": 0.295,
        "bullets": "• Best for: Open-source generalist reasoning, documentation writing, and tool-calling flexibility.\n• When to use: Strong open-weights alternative when avoiding proprietary models without sacrificing capability."
    },
    {
        "provider": "Open Source",
        "name": "Mistral Codestral 2501",
        "id": "codestral-2501",
        "openrouter_id": "mistralai/codestral-2501",
        "context": "256K",
        "input_cost": 0.30,
        "output_cost": 0.90,
        "cached_cost": None,
        "bullets": "• Best for: Fast code completion, fills-in-the-middle (FIM), and multi-file refactoring across 80+ languages.\n• When to use: Budget-friendly code generation and rapid test writing across diverse programming stacks."
    }
])

def fetch_live_openrouter_pricing():
    """Attempt to fetch live pricing from OpenRouter API."""
    url = "https://openrouter.ai/api/v1/models"
    req = urllib.request.Request(url, headers={"User-Agent": "ClineModelPricing/1.0"})
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            return {m["id"]: m for m in data.get("data", [])}
    except Exception as e:
        print(f"[Warning] Could not fetch live OpenRouter prices ({e}). Using verified fallback prices.")
        return {}


def update_catalog_with_live_prices(catalog, live_models):
    """Update catalog items where live data exists in OpenRouter."""
    if not live_models:
        return catalog

    updated = []
    for entry in catalog:
        item = dict(entry)
        oid = item.get("openrouter_id")
        if oid and oid in live_models:
            m = live_models[oid]
            p = m.get("pricing", {})
            try:
                if p.get("prompt") is not None:
                    item["input_cost"] = round(float(p["prompt"]) * 1_000_000, 4)
                if p.get("completion") is not None:
                    item["output_cost"] = round(float(p["completion"]) * 1_000_000, 4)
                if p.get("input_cache_read") is not None:
                    item["cached_cost"] = round(float(p["input_cache_read"]) * 1_000_000, 4)
            except (ValueError, TypeError):
                pass
        updated.append(item)
    return updated

def generate_excel(catalog, output_path):
    """Build and format the Excel sheet."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cline AI Models"
    ws.views.sheetView[0].showGridLines = True

    headers = [
        "Provider / Category",
        "Model Display Name",
        "Model ID in Cline",
        "Context Window",
        "Input Cost ($ / 1M)",
        "Output Cost ($ / 1M)",
        "Cached Input ($ / 1M)",
        "Best For & When to Use (Max 2 Bullets)"
    ]

    ws.append(headers)

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    data_font = Font(name="Calibri", size=10)
    bold_font = Font(name="Calibri", size=10, bold=True)
    num_font = Font(name="Consolas", size=10)

    category_fills = {
        "Anthropic": PatternFill(start_color="F2F7FA", end_color="F2F7FA", fill_type="solid"),
        "OpenAI": PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"),
        "DeepSeek": PatternFill(start_color="F4F6F9", end_color="F4F6F9", fill_type="solid"),
        "Google": PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"),
        "Open Source": PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid"),
    }

    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )

    ws.row_dimensions[1].height = 28
    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(
            left=Side(style="thin", color="1F4E79"),
            right=Side(style="thin", color="1F4E79"),
            top=Side(style="medium", color="0D233A"),
            bottom=Side(style="medium", color="0D233A")
        )

    for row_idx, item in enumerate(catalog, start=2):
        row_values = [
            item["provider"],
            item["name"],
            item["id"],
            item["context"],
            item["input_cost"],
            item["output_cost"],
            item["cached_cost"] if item["cached_cost"] is not None else "N/A",
            item["bullets"]
        ]
        ws.append(row_values)
        ws.row_dimensions[row_idx].height = 42

        cat = item["provider"]
        fill_to_use = category_fills.get(cat, PatternFill(fill_type=None))

        for col_idx in range(1, len(row_values) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = data_font
            cell.fill = fill_to_use
            cell.border = thin_border

            if col_idx in (1, 2):
                cell.alignment = Alignment(horizontal="left", vertical="center")
                if col_idx == 2:
                    cell.font = bold_font
            elif col_idx in (3, 4):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in (5, 6):
                cell.font = num_font
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "$#,##0.00;($#,##0.00);\"-\""
            elif col_idx == 7:
                cell.font = num_font
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if isinstance(cell.value, (int, float)):
                    cell.number_format = "$#,##0.000;($#,##0.000);\"-\""
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 8:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    column_widths = {
        1: 22,
        2: 28,
        3: 32,
        4: 16,
        5: 22,
        6: 22,
        7: 24,
        8: 75
    }

    for col_num, width in column_widths.items():
        col_letter = get_column_letter(col_num)
        ws.column_dimensions[col_letter].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(catalog) + 1}"

    wb.save(output_path)
    print(f"[Success] Generated comparison spreadsheet: {output_path}")


def main():
    print("Fetching latest pricing information from OpenRouter...")
    live_models = fetch_live_openrouter_pricing()
    updated_catalog = update_catalog_with_live_prices(MODEL_CATALOG, live_models)
    generate_excel(updated_catalog, EXCEL_OUTPUT_PATH)


if __name__ == "__main__":
    main()

