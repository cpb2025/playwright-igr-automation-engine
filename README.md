# Resilient Playwright Automation Engine with Local OCR

An enterprise-grade, event-driven web automation framework engineered using Python and Playwright to automate high-friction, bulk data extractions and official Index II PDF generation from the volatile IGR Maharashtra portal.

## 🛠️ Key Architectural Highlights
- **Cognitive CAPTCHA Handling:** Integrates a localized machine-vision pipeline (`EasyOCR`) that captures, slices, and processes alphanumeric authentication strings entirely within local system memory—completely eliminating runtime costs from external third-party solving APIs.
- **Dynamic State Polling Engine:** Replaced fragile, hardcoded wait timers with a smart 90-second UI polling loop that continuously monitors DOM rendering states every 2 seconds. The tool handles severe backend latency spike limits while executing the millisecond data grids become available.
- **Defensive Type & Schema Alignment:** Features a position-independent workbook reader utilizing `openpyxl` that applies rigid type-casting boundaries (`int(float(str()))`) to safely map fluid spreadsheet indices, filtering spacer rows and handling trailing float anomalies without fatal execution crashes.
- **Flexible Deployment Chassis:** Delivered across two interchangeable deployment architectures:
  1. *Standalone Execution Daemon:* A streamlined script driven by raw `asyncio` for fast desktop execution inside PyCharm.
  2. *Quality Engineering Suite:* A formal test automation project container utilizing `pytest-playwright` and virtual environment sandboxing.

## 📦 Project Footprint
├── .gitignore               # Strict file security mask ensuring zero leaks of sensitive data/PDFs
├── IGR_INDEXII_MAHA.py      # The core standalone asynchronous extraction engine
└── requirements.txt         # Immutable version lock snapshot for zero-configuration deployments


## 🚀 Local Quickstart

1. **Clone the project and initialize an isolated virtual environment:**
   ```bash
   git clone [https://github.com/cpb2025/playwright-igr-automation-engine.git](https://github.com/cpb2025/playwright-igr-automation-engine.git)
   cd playwright-igr-automation-engine
   python -m venv .venv
   source .venv/Scripts/activate


   Install the frozen dependency profile and browser binaries:

Bash
pip install -r requirements.txt
playwright install chromium
Configure your local tracking workbook path inside the script parameters and run:

Bash
python IGR_INDEXII_MAHA.py
