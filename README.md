# Cline AI Models Pricing & Comparison

Python tool that builds an Excel spreadsheet (`Cline_AI_Models_Comparison.xlsx`) of the models you can select in Cline's **OpenRouter** provider, with live pricing and a two-bullet "what is it good for / when to use it" guide for each.

## Features
- **Matches Cline's model picker:** nothing is hardcoded. Every run fetches the OpenRouter catalogue and applies the same rules Cline's OpenRouter picker uses: all chat (text-output) models, including free ones. Cline-internal `cline/` IDs, routers/aliases, expired models and invalid prices are left out. Routing variants (`:batch`, `:tee`, `:nitro`, ...) are hidden unless you ask for them.
- **Live pricing:** Input, Output and Cached-Input cost per 1M tokens are stored as numbers, so they sort and filter in Excel (free = "Free", no cache price = "N/A").
- **Correct Cline model ID:** the ID column is the OpenRouter ID you paste into Cline.
- **Tool Calling column:** shows whether OpenRouter lists tool support (Cline works best with models that have it). Use the Excel filter to hide the "No" rows.
- **Two bullets per model:** "Best for" and "When to use". Written by Google Gemini and cached in `bullets_cache.json` (each model is only summarised once). Without a key, or if Gemini fails, rule-based bullets are used. The "Bullets Source" column shows which.
- **Fails safely:** if OpenRouter cannot be reached, nothing is written and your existing spreadsheet is kept. If the `.xlsx` is open in Excel, a timestamped copy is saved instead.
- **"About this run" sheet:** timestamp, source, selection rules and bullet sources.

## Setup
1. `pip install openpyxl`
2. (Optional, for AI-written bullets) create a free key in Google AI Studio and put it in a git-ignored file in this folder, e.g. `Gemini_api_key.env`:
   ```
   GEMINI_API_KEY=your-key-here
   ```
   Any `.env` / `*.env` file next to the script is read automatically, or set `GEMINI_API_KEY` as an environment variable. Never commit the key; `.gitignore` already excludes these files.
   Optionally set `GEMINI_MODEL` to use a different Gemini model (default `gemini-flash-lite-latest`).

## Usage
```powershell
python update_model_pricing.py
```
The first run generates bullets for every model and takes a few minutes; later runs only process new models.

Options:

| Option | Meaning |
|---|---|
| `--limit N` | Only include the newest N models (default 0 = all) |
| `--exclude-free` | Leave out free (`:free` / $0) models |
| `--include-variants` | Also list routing variants such as `:batch`, `:tee`, `:nitro` |
| `--no-ai` | Do not call Gemini; use rule-based bullets for new models |
| `--refresh-bullets` | Ignore the cache and regenerate all bullets |
| `--output PATH` | Write to a different `.xlsx` file |

## Notes
- The list matches Cline's **OpenRouter** provider. Other Cline providers (Anthropic direct, Cline account, Bedrock, ...) have their own model lists and IDs.
- Only public model names, descriptions and prices are sent to Gemini - never your code or data. On the free Gemini tier Google may use prompts to improve its products.
- Prices are those listed by OpenRouter at generation time and can change.
