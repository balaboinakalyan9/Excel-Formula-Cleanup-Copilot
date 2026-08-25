# Excel Formula & Cleanup Copilot
> **Tagline:** *"Upload. Ask. Clean. Analyze. Export."*

A full-stack, AI-powered spreadsheet copilot and automated data-cleaning workstation built with **Python 3.11+, FastAPI, Pandas, OpenPyXL, SQLAlchemy, and interactive UI**.

---

## 🌟 Key Features

1. **User Spreadsheet Upload & Protection**
   - Upload any `.xlsx`, `.xls`, or `.csv` spreadsheet file (up to 50MB).
   - **Original File Immutability:** Raw uploads are permanently preserved in isolated storage (`storage/uploads/raw/`) and are never overwritten. All cleaning and formula operations run on a versioned working copy.
2. **Spreadsheet Quality Scorer & Flaw Detector (0–100%)**
   - Automatically inspects every worksheet for:
     - Duplicate rows (exact & key-based)
     - Missing / null values across columns
     - Irregular leading/trailing and duplicate whitespace
     - Inconsistent capitalization (`john smith` vs `JOHN SMITH` vs `John Smith`)
     - Inconsistent categorical values (`male`, `m`, `Male` -> `Male`)
     - Invalid / mixed date formatting (`YYYY-MM-DD`, `DD/MM/YYYY`, `Jan 15, 2026`)
     - Numbers formatted with text / currency symbols (`$150,000`, `12%`)
     - Excel formula errors (`#DIV/0!`, `#REF!`, `#VALUE!`, `#NAME?`)
   - Computes a transparent 0–100% Quality Score with an actionable issue breakdown.
3. **Natural Language Formula Generator & Explainer**
   - Understands prompts like:
     - *"Calculate total revenue using quantity and price"* -> Generates `=D2*E2`
     - *"Show Pass if marks are 40 or above"* -> Generates `=IF(D2>=40,"Pass","Fail")`
     - *"Sum of sales"*, *"Count customers"*, *"XLOOKUP"*, *"IFERROR"*
   - **Formula Explainer:** Decomposes any Excel formula into plain-English beginner-friendly steps.
   - **Formula Validator & Safety Guard:** Protects against CSV formula injection and checks syntax.
4. **Before/After Diff Preview & User Approval**
   - Every operation produces a structured Before/After comparison diff showing affected rows and values.
   - **Safety First:** Data is never modified without explicit user review and confirmation.
5. **Undo System (Rollback Stack)**
   - Takes a pre-operation state snapshot before every change.
   - 1-click **Undo** safely restores the previous state at any time.
6. **Deterministic Data Analyst & Visual Charts**
   - Computes real mathematical results using Pandas (sums, averages, top N, min/max).
   - Generates interactive Chart.js charts (Bar, Line, Pie) directly from spreadsheet data.
7. **Dual-Mode AI Service (Pluggable Cloud LLM + Local Deterministic Engine)**
   - **Local Engine (Default):** Runs 100% offline with zero external API dependencies or API keys needed.
   - **Cloud LLM Support:** Easily plug in Google Gemini, OpenAI, or Groq via environment variables.
8. **Export Center**
   - Download finalized cleaned `.xlsx` workbooks and `.csv` files.

---

## 🏗️ Architecture

```
Excel Formula & Cleanup Copilot/
├── app/
│   ├── main.py                  # FastAPI app entrypoint & middleware
│   ├── config.py                # App configuration & storage paths
│   ├── database.py              # SQLAlchemy engine & session factory
│   ├── models/                  # User, Project, FileRecord, Operation models
│   ├── schemas/                 # Pydantic schemas (auth, spreadsheet, AI intents)
│   ├── core/                    # Security (JWT, bcrypt) & Storage isolation manager
│   ├── engine/                  # Excel reader, semantic detector, quality analyzer,
│   │                            # cleanup engine, formula engine, undo manager
│   ├── ai/                      # AI Service layer (Local NLP provider + Gemini + OpenAI)
│   ├── api/                     # REST API routers (auth, projects, files, analysis, cleanup, formulas, ai, export)
│   ├── static/                  # CSS styles, JS modules (workspace, copilot, charts, api)
│   └── templates/               # SPA index.html
├── sample_data/                 # Built-in test datasets (messy_sales_data, employee_records, student_grades)
├── tests/                       # Complete pytest suite (20 unit & integration tests)
├── run.py                       # One-click startup runner
└── requirements.txt             # Project dependencies
```

---

## 🚀 Quick Start Guide

### 1. Prerequisites
- Python 3.11+

### 2. Installation
Clone the repository and install requirements:
```bash
pip install -r requirements.txt
```

### 3. Run the Application
Start the server using the one-click runner:
```bash
python run.py
```
Open your browser and navigate to:
```
http://127.0.0.1:8000
```

### 4. Instant Demo Login
Click **"⚡ One-Click Instant Demo Login"** on the sign-in screen to immediately access the workspace with the pre-loaded demo account.

---

### 5. Running with Docker
You can also build and run the entire application container with Docker Compose:
```bash
docker compose up --build
```

---

## 🧪 Running the Test Suite

Run all automated unit and integration tests with `pytest`:
```bash
python -m pytest tests/ -v
```

---

## 🔑 Optional Cloud AI Configuration

By default, the application uses its built-in **Local Rule-Based & NLP Engine** (no API key required).

To connect Google Gemini or OpenAI:
1. Create a `.env` file from `.env.example`:
   ```bash
   cp .env.example .env
   ```
2. Configure your provider:
   ```env
   # Google Gemini Example
   AI_PROVIDER=gemini
   AI_API_KEY=your_gemini_api_key_here
   AI_MODEL=gemini-1.5-flash

   # Or OpenAI Example
   # AI_PROVIDER=openai
   # AI_API_KEY=your_openai_api_key_here
   # AI_MODEL=gpt-4o-mini
   ```

---

## 🎓 College Project Viva & Technical Defense

For a complete set of answers to examiner questions on architecture, security, algorithms, and design choices, see [VIVA_DEFENSE_GUIDE.md](file:///c:/Users/LENOVO/OneDrive/Desktop/Excel%20Formula%20&%20Cleanup%20Copilot/VIVA_DEFENSE_GUIDE.md).
