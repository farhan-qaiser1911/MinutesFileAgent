# Minutes Project Editor (Streamlit + Google Gemini API)

A Claude-Projects-style Python Streamlit application for deterministic, format-preserving editing of meeting minutes (`.docx`, `.md`, and `.txt`). Define reusable Project Profiles with standing instructions, format rules, and optional reference templates, then issue surgical edit prompts backed by Google Gemini Structured Outputs.

## Core Capabilities

- **Persistent Project Workspaces (`projects.json`):** Create, edit, duplicate, switch, and delete reusable projects storing custom instructions, format specifications, and optional reference templates.
- **In-Place `.docx` Format Preservation:** Indexes existing paragraphs (`P0`, `P1`, ...) and table cells (`T0_R0_C0`, ...) and mutates a copy of the original document XML in place—preserving fonts, colors, paragraph styles, numbering/bullets, tables, borders, headers, footers, and margins.
- **Zero-Addition Guardrails & Structured Outputs:** Uses the official `google-genai` SDK with Pydantic `EditPlan` schema enforcement (`temperature=0.0` by default) and XML-delimited prompts. Requests requiring missing facts are flagged in warnings instead of fabricated.
- **Diff Audit & Iterative Revision History:** Review every applied edit in a Change Audit Table and Unified Diff (`difflib`), iterate across multiple prompts, undo/reset revisions, and download `<original_name>_edited.<ext>` in the exact original format.

## Prerequisites

- Python 3.10 or higher
- A Google Gemini API key from [Google AI Studio](https://www.google.com/search?q=https%3A%2F%2Faistudio.google.com%2F)

## Installation

1. Place `app.py`, `requirements.txt`, and `readme.md` in your project directory.
2. Create and activate a virtual environment (recommended):
   ```bash
   python -m venv .venv
   # macOS / Linux
   source .venv/bin/activate
   # Windows (PowerShell)
   .venv\Scripts\Activate.ps1
   ```
3. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

## API Key Configuration

Choose any one of these three options (never hardcode keys in `app.py`):

1. **Environment variable (recommended):**
   ```bash
   # macOS / Linux
   export GEMINI_API_KEY="your-api-key-here"
   # Windows (PowerShell)
   $env:GEMINI_API_KEY="your-api-key-here"
   ```
2. **Streamlit secrets:** Create `.streamlit/secrets.toml` in the project directory:
   ```toml
   GEMINI_API_KEY = "your-api-key-here"
   ```
3. **Sidebar fallback:** Paste your key into the masked **Gemini API Key** field in the app sidebar at runtime.

## Run the Application

```bash
streamlit run app.py
```

## Typical Workflow

1. Open the **Project Configuration** tab to define your standing **Custom Instructions**, **Format Specification**, and optional **Reference Template**, then click **Save Project Settings**.
2. Switch to **Minutes Editor** and upload a `.docx`, `.md`, or `.txt` minutes file.
3. Enter a targeted **Edit Prompt** and click **Apply Surgical Edits**.
4. Inspect the **Change Audit Table**, **Unified Diff**, and any **Blocked / Missing Information** warnings.
5. Run follow-up edits or click **Undo Last Edit** / **Reset to Original**, then download the edited document in its exact original format.
