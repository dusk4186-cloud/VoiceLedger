# VoiceLedger — TallyPrime Voice & PDF Stock Entry Agent

![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Google Gemini](https://img.shields.io/badge/Google%20Gemini-3.5%20Flash%20Lite-4285F4?style=for-the-badge&logo=googlegemini&logoColor=white)
![Google ADK](https://img.shields.io/badge/Google%20ADK-Agent%20Orchestration-0F9D58?style=for-the-badge&logo=google&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-1.63-FF4B4B?style=for-the-badge&logo=streamlit&logoColor=white)
![Pydantic](https://img.shields.io/badge/Pydantic-Guardrails-E92063?style=for-the-badge&logo=pydantic&logoColor=white)
![TallyPrime](https://img.shields.io/badge/TallyPrime-XML%20HTTP%20%3A9000-1E3A8A?style=for-the-badge)
![Docker](https://img.shields.io/badge/Docker-Cloud%20Run%20Ready-2496ED?style=for-the-badge&logo=docker&logoColor=white)

**VoiceLedger** is a voice-driven agentic accounting assistant for **TallyPrime** built with **Google Gemini**, **Google ADK**, and **Streamlit**. It eliminates manual 5–15 minute voucher data entry by extracting invoice PDFs and spoken/Hinglish stock entries into validated TallyPrime XML vouchers behind a strict deterministic guardrail layer and human-in-the-loop approval gate.

---

## Key Features

- **Dual-Input Gemini Extraction (`gemini_extractor.py`)**
  - **Flow A (PDF):** Extracts single-item and **multi-item** `Purchase` / `Sales` stock vouchers (including optional HSN/SAC codes and extra charges/levies) from uploaded invoice PDFs, with automatic Gemini model failover (`gemini-3.5-flash-lite` primary) and 1-click sample bills.
  - **Flow B (Voice / Text):** Parses direct 16 kHz WAV microphone recordings or text entries—including natural **English and Hinglish**—into structured voucher drafts.
- **Deterministic Python Guardrails (`tally_engine.py`)**
  - Fuzzy-matches party ledgers, stock items (per line item), and units against `masters.json`.
  - Enforces per-line `quantity × rate == amount` and multi-item grand total arithmetic checks.
  - Checks `audit_log.xlsx` to block duplicate invoice numbers.
  - Optional **TallyPrime Educational Mode** date normalization (`1st`, `2nd`, or `31st` of the month).
  - Emits multi-line `<ALLINVENTORYENTRIES.LIST>` XML with XML-safe entity escaping and optional charges Journal voucher.
- **ADK Agent & Human Approval Gate (`agent.py`)**
  - Orchestrates `extract_voucher`, `validate_voucher_tool`, `apply_voice_correction`, and `approve_and_push_tally`.
  - Locks `approve_and_push_tally` until all guardrails pass and the user explicitly confirms via voice or UI button.
- **Voice Read-Back & Live Correction (`gemini_live.py`, `app.py`)**
  - Summarizes flagged/missing fields or ready-to-post vouchers and supports spoken/text corrections (e.g., *"invoice hai INV-101 aur date hai 1st of December 2026"*) with automatic browser Web Speech fallback when WebSocket Live is unavailable.
- **Live TallyPrime Push + Cloud Preview Mode**
  - Pushes `Invoice Voucher View` XML directly to TallyPrime at `http://localhost:9000` when running locally.
  - Automatically switches to **Cloud Preview Mode** when TallyPrime is unreachable (e.g., on Streamlit Community Cloud or Cloud Run), letting you inspect and download `voucher.xml` and `audit_log.xlsx`.
- **Masters Sync (`sync_masters.py`)**
  - Converts any exported TallyPrime `All Masters` XML into `masters.json`.

---

## Repository Structure

```text
voice_ledger/
├── app.py                  # Streamlit UI (4-stage workflow, mic/PDF capture, ADK trace, XML/Excel export)
├── agent.py                # Google ADK root_agent & tool definitions with approval gate
├── gemini_extractor.py     # Structured Gemini extraction for PDF, audio/text, and voice corrections
├── gemini_live.py          # Gemini Live audio read-back wrapper with text fallback
├── tally_engine.py         # Pydantic models, fuzzy master matching, guardrails, XML builder, HTTP push
├── sync_masters.py         # Converts TallyPrime All Masters XML -> masters.json
├── sample_bills.py         # Generates sample_clean_purchase.pdf & sample_unclear_rate.pdf
├── masters.json            # Active TallyPrime ledgers, units, and stock items
├── masters.xml             # Starter TallyPrime masters import file
├── requirements.txt        # Python dependencies
├── Dockerfile              # Cloud Run / container deployment
├── .env.example            # Environment variable template
└── tests/
    └── test_voice_ledger.py
```

---

## Quickstart (Local)

### 1. Install dependencies
```bash
pip install -r requirements.txt
```

### 2. Configure environment
Copy `.env.example` to `.env` and add your Gemini API key:
```bash
cp .env.example .env
```
```env
GEMINI_API_KEY=your_gemini_api_key_here
TALLY_URL=http://localhost:9000
TALLY_COMPANY=TEST2
```

### 3. Prepare TallyPrime (for live local push)
1. Enable TallyPrime HTTP/ODBC server on port `9000` (**F1 Help → Settings → Connectivity → Client/Server configuration** → `Both`, port `9000`).
2. Open your target company (e.g., `TEST2`) and leave TallyPrime on the **Gateway of Tally** screen.
3. *(First time only)* Import `masters.xml` via **Alt+O (Import) → Masters** so the starter ledgers (`Metro Hardware`, `Sharma Traders`, `Purchase Account`, `Sales Account`, `Copper Wire`, etc.) exist in your company.

### 4. Run the Streamlit app
```bash
streamlit run app.py
```

### Optional: Run with Google ADK Web UI
From the parent directory containing `voice_ledger/`:
```bash
adk web
```

---

## Cloud Deployment (Streamlit Cloud / Google Cloud Run)

### Streamlit Community Cloud
1. Connect this GitHub repository and set the main file path to `app.py`.
2. Add your secret in **App Settings → Secrets** using valid TOML:
   ```toml
   GEMINI_API_KEY = "your_gemini_api_key_here"
   ```
3. The app will run in **Cloud Preview Mode**, generating downloadable `voucher.xml` and `audit_log.xlsx` files that you can import into TallyPrime via **Alt+O → Transactions**.

### Google Cloud Run
A production `Dockerfile` is included:
```bash
gcloud run deploy voiceledger --source . --port 8080 --allow-unauthenticated \
  --set-env-vars GEMINI_API_KEY=your_gemini_api_key_here
```

---

## Running Tests

```bash
python tests/test_voice_ledger.py
```
