# GPT-5.2 Structured Artifacts Demo: Data → Spreadsheet → Slides

**The real upgrade isn't "it can make slides." It's that you can force the model to produce machine-usable artifacts with traceability.**

This project demonstrates the breakthrough capabilities of GPT-5.2 + Structured Outputs for professional knowledge work:

## 🎯 What Makes This Different

### 1. **Schema-Locked Outputs**
Instead of "here are some suggested charts," you get a JSON plan that **must** include:
- Exact sheet names (`Raw`, `Model`, `Charts`)
- Precise cell ranges (`Model!B2:B13`)
- Chart specifications (type, title, series)
- Slide structure with mandatory citations

**No missing keys. No invalid enums. No hand-fixing required.**

### 2. **End-to-End Workflow via Structured Outputs**
The pipeline runs automatically:
```
CSV Data → Excel (formulas + charts) → PowerPoint (with embedded charts + citations)
```

Every step is traceable:
- **Excel Model sheet**: Contains formulas that derive metrics from raw data
- **Excel Charts sheet**: Visual representations linked to exact cell ranges  
- **PowerPoint slides**: Bullets with citations back to spreadsheet cells, plus actual embedded charts

### 3. **Professional "Analyst-Grade" Artifacts**
GPT-5.2 is materially better at:
- ✅ Spreadsheet modeling (formulas, not just static data)
- ✅ Multi-step workflows (this is a 3-artifact pipeline)
- ✅ Professional deliverables (investment banking / KPI updates)

**The output is reproducible**: Every claim in the deck traces back to cells you can inspect.

---

## 🏗️ Architecture

```
┌─────────────┐
│  kpis.csv   │  Input: Monthly KPI data
└──────┬──────┘
       │
       ▼
┌─────────────────────────────────────────────────────────────┐
│  Step 1: Build Excel Workbook                               │
│  ┌──────────┐  ┌──────────┐  ┌──────────┐                  │
│  │   Raw    │  │  Model   │  │  Charts  │                  │
│  │  Sheet   │  │  Sheet   │  │  Sheet   │                  │
│  │ (static) │  │(formulas)│  │(pending) │                  │
│  └──────────┘  └──────────┘  └──────────┘                  │
└─────────────────────────┬───────────────────────────────────┘
                          │
                          ▼
┌─────────────────────────────────────────────────────────────┐
│  Step 2: Get Schema-Locked Plan from GPT-5.2               │
│                                                              │
│  Input: Allowed ranges + Goal                              │
│  Output: JSON with exact cell ranges                        │
│                                                              │
│  {                                                           │
│    "charts": [{"kind": "line", "x_range": "Model!A2:A13",  │
│                 "series": [{"name": "MRR", ...}]}],         │
│    "slides": [{"title": "Revenue", "bullets": [...]}]       │
│  }                                                           │
│                                                              │
│  ✅ Validated by Pydantic schema                            │
│  ✅ All ranges checked against actual spreadsheet           │
└─────────────────────────┬───────────────────────────────────┘
                          │
                          ▼
┌─────────────────────────────────────────────────────────────┐
│  Step 3: Render Artifacts                                   │
│                                                              │
│  Excel:  Add charts to Charts sheet                         │
│  PPT:    Create slides with embedded charts + citations     │
│                                                              │
│  investor_update.xlsx  ──┐                                  │
│  investor_update.pptx  ──┼──► Fully traceable artifacts     │
│  plan.json             ──┘                                  │
└─────────────────────────────────────────────────────────────┘
```

## 🏗️ What This Builds

Given a CSV of monthly KPIs, the system:

1. **Creates an Excel workbook** with:
   - `Raw` sheet: Original CSV data
   - `Model` sheet: Derived metrics with Excel formulas (net MRR, gross margin, burn rate, runway, etc.)
   - `Charts` sheet: 4-6 charts generated from the model data

2. **Generates a structured plan** (JSON) via GPT-5.2:
   - Chart specifications (type, ranges, series)
   - Slide structure (title, bullets, citations)
   - All validated against a strict schema

3. **Produces a PowerPoint deck** where:
   - Every slide has bullets with **cell range citations**
   - Relevant slides have **embedded charts** pulled from the Excel data
   - Claims are traceable (click citation → see source cells)

---

## 🚀 Quick Start

### Prerequisites
- Python 3.9+
- OpenRouter API key (for GPT-5.2 access)

### Setup

```bash
# 1. Clone/download this project
cd GPT5_2

# 2. Install dependencies
pip install -r requirements.txt

# 3. Set up your API key
cp env.example .env
# Edit .env and add your OPENROUTER_API_KEY
```

### Run Options

**Option A: Streamlit UI (Best Preview)** 🎨 **NEW!**

```bash
./run_streamlit.sh
# Opens at http://localhost:8501
# ⭐ Preview PowerPoint slides directly in browser!
# ⭐ See Excel data tables inline!
```

**Option B: Gradio UI (Simple & Fast)** ⭐

```bash
./run_ui.sh
# Opens at http://localhost:7860
# Upload CSV, enter goal, click Generate!
```

**Option C: Command Line**

```bash
python App.py \
  --csv kpis.csv \
  --goal "Create a 6-slide investor update for Apr–Sep 2025. Focus on growth, retention, unit economics, and runway." \
  --outdir out \
  --model openai/gpt-5.2
```

**Option D: Automated Test**

```bash
./test.sh
```

### UI Comparison

| Feature | Streamlit 🎨 | Gradio | CLI |
|---------|-------------|--------|-----|
| **PowerPoint Preview** | ✅ In browser | ❌ Download only | ❌ Download only |
| **Excel Preview** | ✅ Data tables | ❌ Download only | ❌ Download only |
| **JSON Display** | ✅ Formatted + metrics | ✅ Basic | ❌ File only |
| **Interface** | Tabbed, modern | Compact, simple | Terminal |
| **Best For** | Reviewing before presenting | Quick generation | Automation/scripts |

**Recommendation:** Use **Streamlit** for best experience! See [STREAMLIT_GUIDE.md](STREAMLIT_GUIDE.md)

### Output

You'll get three files in `out/`:

```
out/
├── investor_update.xlsx    # Interactive Excel with formulas + charts
├── investor_update.pptx    # PowerPoint with embedded charts + citations
└── plan.json               # The schema-locked JSON plan from GPT-5.2
```

---

## 📊 Example Input CSV

Your CSV must include these columns:

```csv
month,new_mrr,expansion_mrr,churned_mrr,active_customers,arpa,cogs,opex,cash_balance
2025-01,91828,18165,20501,4193,78.8,38095,204483,1737348
2025-02,92851,23000,23495,4422,79.4,43247,219801,1570552
...
```

**Required columns**: `month`, `new_mrr`, `churned_mrr`, `active_customers`, `arpa`, `cogs`, `opex`, `cash_balance`

---

## 🧠 How It Works

### Step 1: Build Excel with Formulas

The `Model` sheet isn't just copied data—it has **working formulas**:

```excel
net_new_mrr     = new_mrr - churned_mrr
gross_margin    = IF(new_mrr=0, 0, (new_mrr-cogs)/new_mrr)
burn            = opex - (new_mrr - cogs)
runway_months   = IF(burn<=0, NA(), cash_balance/burn)
```

This is a real **financial model**, not static output.

### Step 2: Get Schema-Locked Plan from GPT-5.2

Instead of free-form text, we request JSON that conforms to this schema:

```python
class ChartSpec(BaseModel):
    kind: Literal["line", "bar"]
    title: str
    x_range: str              # e.g. "Model!A2:A13"
    series: List[ChartSeriesSpec]
    anchor: str               # e.g. "A2" on Charts sheet

class SlideSpec(BaseModel):
    title: str
    bullets: List[SlideBullet]

class SlideBullet(BaseModel):
    text: str
    citations: List[str]      # e.g. ["Model!D2:D7"]
```

**The model must provide**:
- Exact cell ranges for every chart series
- Citations for every bullet point
- Valid enum values (chart types)

If the model fails validation, we **send the errors back** and ask it to fix them. This ensures 100% compliance.

### Step 3: Render Charts & Deck

- **Excel**: Charts are rendered in the `Charts` sheet using `openpyxl`
- **PowerPoint**: Charts are **embedded natively** using the actual data from Excel (not screenshots)

Every slide shows:
- Bullet points with insights
- Cell range citations (e.g., `[Source: Model!B2:B13]`)
- Embedded chart (for data-heavy slides like Revenue, Retention, etc.)

---

## 🎓 Why This Matters

### Before (GPT-4 era):
- Model suggests some charts → you copy ranges by hand
- Model writes some bullets → you verify claims manually
- Inconsistent formats, missing fields, broken links
- **Output requires human post-processing**

### After (GPT-5.2 + Structured Outputs):
- Model produces JSON that **must** match schema
- JSON specifies exact ranges → charts render automatically
- Deck bullets **must** include citations → full traceability
- **Output is machine-usable and reproducible**

This unlocks:
- ✅ **Automated workflows** (no human fixups)
- ✅ **Audit trails** (every claim sourced to cells)
- ✅ **Higher quality** (schema prevents common errors)

---

## 🛡️ CSV Schema Validation Agent

### Overview

This project includes a **CSV Schema Validation Agent** that ensures all CSV files have a clear, well-defined schema before allowing code modifications. This prevents issues with unclear or malformed data that could lead to bugs or incorrect behavior.

### Why Validation Matters

Bad CSV data can cause:
- Runtime errors in the pipeline
- Incorrect charts and slides
- Missing or malformed output
- Wasted API tokens on invalid data

The validation agent **blocks code modifications** until CSV schemas are fixed, ensuring high-quality inputs.

### Quick Validation

```bash
# Validate a specific CSV file
python csv_schema_validator.py kpis.csv

# Validate all CSVs in project
python .claude/csv_validation_hook.py
```

### What Gets Validated

The agent checks:
- ✅ File structure (minimum rows, columns)
- ✅ Column naming (unique, valid, meaningful)
- ✅ Required columns (date/time or identifiers)
- ✅ Data types and consistency
- ✅ Data quality (missing values < 80%)
- ✅ Variance (no all-same-value columns)

### Example Output

```
CSV SCHEMA VALIDATION REPORT
======================================================================

✓ VALIDATION PASSED

The CSV schema is clear and well-defined.
Code modifications can proceed.

SCHEMA ANALYSIS:
Column: month
  Type: date
  Non-null: 12 (100.0%)
  Unique values: 12
  Sample: ['2025-01', '2025-02', '2025-03']
```

### Validation Rules

**Critical (Must Pass):**
1. At least 2 rows (header + data)
2. At least 2 columns
3. Unique, non-empty column names
4. At least one date/time OR identifier column
5. Less than 80% missing data per column

**Warnings:**
- No numeric columns
- Columns with no variance
- Inconsistent naming conventions

### Fixing Common Errors

**Error: No date/time column**
```csv
# Add a date column
month,revenue,cost
2025-01,1000,500
2025-02,1100,550
```

**Error: Duplicate column names**
```csv
# Make column names unique
date,value1,value2,total  # Not: date,value,value,total
```

**Error: High missing data**
```csv
# Remove or fill columns with >80% missing values
```

See [.claude/CSV_SCHEMA_AGENT.md](.claude/CSV_SCHEMA_AGENT.md) for complete documentation.

---

## 🔧 Customization

### Use a Different Model

```bash
python App.py --model anthropic/claude-3.5-sonnet --csv kpis.csv --goal "..."
```

(Note: GPT-5.2 is recommended for best results on spreadsheet tasks)

### Adjust Schema Constraints

Edit `App.py` to change:
- Number of charts: `min_length=3, max_length=6`
- Number of slides: `min_length=4, max_length=10`
- Required columns in CSV

### Add More Derived Metrics

In `build_workbook_base()`, add formulas to the `Model` sheet:

```python
# Example: Add "churn_rate" column
ws_model.cell(row=r, column=13, value=f"=IF(E{r-1}=0,0,C{r}/E{r-1})")
```

Then add to `allowed_ranges` so the model can reference it.

---

## 📁 Project Structure

```
GPT5_2/
├── app.py                      # Main pipeline: CSV → Excel → JSON plan → PPTX
├── csv_schema_validator.py    # CSV schema validation agent
├── test_csv_validator.py      # Validation agent test suite
├── .claude/
│   ├── csv_validation_hook.py # Pre-edit validation hook
│   └── CSV_SCHEMA_AGENT.md    # Complete agent documentation
├── kpis.csv                    # Example input data (validated)
├── makerspace_fun.csv          # Example input data (validated)
├── requirements.txt            # Python dependencies
├── env.example                 # Template for API keys (copy to .env)
├── README.md                   # This file
└── out/
    ├── investor_update.xlsx
    ├── investor_update.pptx
    └── plan.json               # Schema-locked output from GPT-5.2
```

---

## 🌟 Key Takeaways

1. **Structured Outputs** = No more "hallucinated" field names or missing keys
2. **Multi-step workflows** = Data → Model → Charts → Slides (all automated)
3. **Traceability** = Every claim in slides points to exact cells in Excel
4. **Interactive artifacts** = Excel has formulas, PowerPoint has real charts

**This is the future of AI-assisted knowledge work:** machine-usable, auditable, reproducible deliverables.

---

## 📚 Learn More

- [OpenAI Structured Outputs](https://platform.openai.com/docs/guides/structured-outputs)
- [OpenRouter API Docs](https://openrouter.ai/docs)
- [python-pptx Documentation](https://python-pptx.readthedocs.io/)
- [openpyxl Documentation](https://openpyxl.readthedocs.io/)

---

## 📄 License

MIT License - feel free to use this as a template for your own projects!

---

## 🤝 Contributing

This is a demo project showing GPT-5.2's capabilities. Feel free to:
- Add more chart types (scatter, pie, etc.)
- Enhance the PowerPoint layouts
- Add more derived metrics to the Model sheet
- Improve error handling and validation

**The core pattern** (schema-locked JSON → machine-usable artifacts) applies to many domains beyond finance:
- Marketing dashboards
- Product analytics
- Sales forecasts
- HR reports

Happy building! 🚀

