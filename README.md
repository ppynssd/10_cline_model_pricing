# Cline AI Models Pricing & Comparison

Automated Python tool to generate and refresh an Excel spreadsheet (`Cline_AI_Models_Comparison.xlsx`) listing all primary models selectable in Cline.

## Features
- **Live Pricing Integration:** Fetches up-to-the-minute token costs from OpenRouter's live API with fallback to verified benchmark pricing.
- **Sortable Columns:** Input Cost, Output Cost, and Cached Input Cost are stored as raw numeric values formatted as currency (`$#,##0.00`), enabling sorting and filtering in Excel.
- **Actionable Guidance:** Maximum 2 concise bullets per model describing best use case and when to pick it.
- **Excel Auto-Filter & Freeze Panes:** Header row is frozen and column filters are enabled by default.

## Usage
To refresh the Excel sheet with latest pricing:
```powershell
python update_model_pricing.py
```
