# eiji-shutterstock-assistant
Eiji Asisten AI lokal untuk riset tren video Shutterstock berbasis Gemini 4 Hydrogen, ekstraksi metadata otomatis dari clipboard, dan manajemen database produksi Excel anti-duplikat.
# Eiji — AI-Powered Shutterstock Trend & Metadata Studio

![Python](https://shields.io)
![Google Gemini API](https://shields.io)
![OpenPyXL](https://shields.io)
![License](https://shields.io)

**Eiji** is a lightweight, dual-interface (Local Web UI & Terminal CLI) AI assistant built to automate the microstock video footage workflow on Shutterstock. Powered by **Google Gemini (`gemini-4-hydrogen`)** with configurable thinking depths, it handles real-time trend discovery, clipboard metadata parsing from Google AI Studio, similarity filtering, and atomic Excel production tracking.

---

## How It Works

Eiji acts as an automated bridge between AI-driven market research, creative coding workflows (60fps rendering), and bulk CSV submissions:

```text
[1. Live Trend Discovery]    ──> Web & news search (DDGS) + Gemini Thinking (`low` / `medium` / `high`)
              │
              ▼
[2. Anti-Duplicate Filter]   ──> Compares against existing Excel `Description` history (`SequenceMatcher` >= 65%)
              │
              ▼
[3. Clipboard Radar]         ──> Background watcher strips raw code & extracts SEO metadata from AI Studio
              │
              ▼
[4. Local Studio & Excel]    ──> Human-in-the-loop review (`Siap Produksi` -> `Uploaded`)
```

---

## Core Capabilities

* **Dual Interface (Local Web Dashboard & Terminal CLI):**
  * **Local Web Studio (`web.py` + `index.html`):** Runs a local HTTP server (`127.0.0.1:8765`) providing a browser-based workspace to research trends, review clipboard drafts, select categories, and update upload statuses.
  * **Interactive Terminal (`assistant.py`):** Non-blocking CLI with real-time background clipboard interception.
* **Adjustable Gemini Thinking Levels:** Uses `gemini-4-hydrogen` via the official `google-genai` SDK—allowing `high` thinking depth for creative trend ideation and `low` thinking depth for rapid clipboard extraction.
* **Autonomous Clipboard Watcher:** Runs a background thread (`pyperclip`) that detects copied responses from Google AI Studio, discards raw animation code, and extracts clean `Description` (max 200 chars), `Keywords` (7–50 tags), and official Shutterstock `Categories` (max 2).
* **Dual-Layer Similarity Guard:** Prevents repetitive portfolio uploads by passing historical `Description` records into the LLM prompt context and enforcing a strict `difflib.SequenceMatcher` threshold (`< 65%`) before writing to Excel.
* **Corruption-Safe Excel Management:** Automatically creates and updates `database_shutterstock.xlsx` with auto-incremented filenames (`VID_001.mp4`, `VID_002.mp4`, etc.) using atomic file replacement (`os.replace`).

---

## Repository Structure

```text
eiji-shutterstock-assistant/
├── assistant.py               # Core AI engine, Gemini integration, clipboard radar & CLI
├── web.py                     # Local HTTP server & API endpoints for the Web UI (Port 8765)
├── index.html                 # Frontend interface for the local footage production studio
├── .env.example               # Template for environment variables (API Key & AI Name)
├── requirements.txt           # Python dependencies
└── README.md                  # Project documentation
```

---

## Getting Started

### 1. Clone the Repository
```bash
git clone https://github.com
cd eiji-shutterstock-assistant
```

### 2. Install Dependencies
```bash
pip install google-genai python-dotenv openpyxl pyperclip pydantic ddgs
```

### 3. Set Up Environment Variables
Create a `.env` file in the root folder (or rename `.env.example` to `.env`) and insert your Google AI Studio API key:
```env
GEMINI_API_KEY=your_google_ai_studio_api_key_here
AI_NAME=Eiji
```

### 4. Run the Studio

* **Launch Local Web Interface (Recommended):**
  ```bash
  python web.py
  ```
  *Automatically opens `http://127.0.0.1:8765` in your default web browser.*

* **Launch Terminal CLI Mode:**
  ```bash
  python assistant.py
  ```
  *(Run `python assistant.py --cek` to verify dependencies and API key status).*

---

## CLI Command Reference (`assistant.py`)

| Command | Description |
| :--- | :--- |
| `cari tren [topic]` / `riset tren` | Researches live trends and generates 5 unique, non-duplicate footage ideas. |
| `Ctrl + C` *(in browser)* | Automatically triggers metadata extraction when copying from Google AI Studio. |
| `tempel` | Forces immediate parsing of the current clipboard content. |
| `cek antrean` / `status` | Lists assets currently queued as `Siap Produksi` vs. `Uploaded`. |
| `uploaded VID_001, VID_002` | Updates specified files to `Uploaded` in Excel with an automatic timestamp. |
| `bantuan` / `keluar` | Displays available commands or exits the program safely. |

---

## Packaging as a Standalone Executable (`.exe`)

To build a portable Windows executable using PyInstaller:
```bash
pyinstaller --noconsole --onefile --add-data "index.html;." --collect-all ddgs --name="EijiStudio" web.py
```
*(Ensure your `.env` file is placed in the same directory as `EijiStudio.exe` when launching).*

---

## License

This project is licensed under the MIT License.
