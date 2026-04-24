# 📊 Turkish IPO Tracker & Excel Report Automation

> A Python automation tool that scrapes live IPO (public offering) announcements from Borsa İstanbul and generates professional, formatted Excel reports — with a **3-layer resilience architecture** that guarantees the script always produces output, even when data sources fail.

![Python](https://img.shields.io/badge/Python-3.8+-blue.svg)
![Status](https://img.shields.io/badge/Status-Production-success.svg)
![License](https://img.shields.io/badge/License-MIT-green.svg)

---

## 💡 The Problem

Retail investors in Turkey manually track upcoming IPOs across multiple websites (KAP, Borsa İstanbul, news portals). This is repetitive, error-prone, and time-consuming. Anti-bot protections on official sources make naive scraping unreliable.

## ✅ The Solution

A single command produces a polished Excel report with **200+ live IPO records**, color-coded by status, with summary statistics — sourced from live data in under 2 seconds.

```bash
python halkarz_takip.py
```

---

## 🧱 Architecture: 3-Layer Resilience

Real-world scraping projects fail when source websites change structure, add bot protection, or go offline. This project addresses that with a **graceful degradation** pattern:

```
┌─────────────────────────────────────────────────┐
│ LAYER 1 — halkarz.com (requests + BeautifulSoup)│  Fast, lightweight
└─────────────────────────────────────────────────┘
               │ on failure ▼
┌─────────────────────────────────────────────────┐
│ LAYER 2 — Playwright headless browser           │  For JS-rendered pages
└─────────────────────────────────────────────────┘
               │ on failure ▼
┌─────────────────────────────────────────────────┐
│ LAYER 3 — Offline demo data                     │  Always succeeds
└─────────────────────────────────────────────────┘
```

The orchestrator never throws an exception to the caller — the user always gets a report.

---

## 🛠️ Tech Stack

| Technology | Purpose |
|------------|---------|
| **requests** | HTTP client for static page fetching |
| **BeautifulSoup4** | HTML parsing & data extraction |
| **Playwright** *(optional)* | Headless browser fallback for JS-rendered sites |
| **pandas** | Tabular data transformation |
| **openpyxl** | Styled Excel output (conditional colors, auto-filters, freeze panes) |
| **logging** | Structured log output |

---

## 🚀 Installation

```bash
git clone https://github.com/<your-username>/turkish-ipo-tracker.git
cd turkish-ipo-tracker

python3 -m venv venv
source venv/bin/activate          # Windows: venv\Scripts\activate

pip install -r requirements.txt

# Optional — enable Layer 2 (Playwright fallback)
pip install playwright
playwright install chromium
```

---

## 📖 Usage

```bash
python halkarz_takip.py
```

Sample output:

```
16:37:11 | INFO    | 🚀 IPO Tracker started
16:37:11 | INFO    | 🌐 Fetching live data from halkarz.com...
16:37:11 | INFO    | ✅ 223 records retrieved from halkarz.com.
16:37:12 | INFO    | 📄 Excel report created: HalkaArzRaporu_20260424_1637.xlsx
16:37:12 | INFO    | 🎉 Done.
```

---

## 📑 Output Format

The generated Excel workbook has **two sheets**:

### Sheet 1 — IPO List
| Ticker | Company | Date | Status | Source |
|--------|---------|------|--------|--------|
| ENPRA  | Enpara Bank A.Ş. | 7 Nisan 2026 | Upcoming | halkarz.com |
| MCARD  | MetropolCard A.Ş. | 2-3-4 Mart 2026 | Completed | halkarz.com |

- **Conditional color-coding** on Status column (green / blue / cream / peach)
- **Auto-filters** on every column
- **Freeze panes** on header row
- **Auto-sized** columns

### Sheet 2 — Summary
Report timestamp, total record count, per-status breakdown, data source.

---

## 🧪 Validation

Tested across all three fallback paths:
- ✅ Live scraping successful (production path)
- ✅ Playwright fallback (simulated network restriction)
- ✅ Offline demo mode (full isolation)

---

## 🗺️ Roadmap

- [ ] Multi-source cross-validation (KAP + halkarz.com + Bigpara)
- [ ] Email notifications for new IPO announcements
- [ ] SQLite historical archive
- [ ] Streamlit web UI
- [ ] GitHub Actions daily automated report

---

## 📄 License

MIT License — see [LICENSE](LICENSE) file.

---

## 👤 Author

**Mustafa** — Python Automation & Web Scraping Developer

Available for custom data scraping, automation, and reporting solutions. Feel free to reach out via GitHub Issues.
