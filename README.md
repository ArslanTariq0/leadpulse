# ⚡ LeadPulse

> Business lead generation tool — scrapes business directories, harvests emails, and exports clean Excel reports.

Built with Django · Python · openpyxl · BeautifulSoup

---

## Features

- 🔍 Scrapes business listings by **category + city**
- 📧 **3-phase email harvesting** — detail pages → business websites → contact pages
- 📊 Exports to **Excel with 6 sheets** (All Results, Info Emails, Media Emails, Personal Emails, No Email, Summary)
- 🖥️ Live terminal output streamed to browser in real time
- ✕ Cancel button to stop mid-scrape
- 🗂️ Multiple search pairs in one run

---

## Quick Start

```bash
# 1. Clone the repo
git clone https://github.com/YOUR_USERNAME/leadpulse.git
cd leadpulse

# 2. Create virtual environment
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Run the server
python manage.py runserver
```

Open your browser at **http://127.0.0.1:8000**

---

## How It Works

| Phase | What Happens |
|-------|-------------|
| **Phase 1** | Scrapes search result pages for name, address, phone, website |
| **Phase 2** | Visits each detail page → extracts email from `mailto:` link |
| **Phase 3** | For records still missing email → visits the business website directly |
| **Phase 4** | Saves formatted Excel file with Results + Summary sheets |

---

## Excel Output

Each scrape generates a `.xlsx` file with **6 colour-coded sheets**:

| Sheet | Description |
|-------|-------------|
| 📗 All Results | Every record scraped |
| 📘 Info Emails | Generic mailboxes (`info@`, `contact@`, `enquiries@`) |
| 📙 Media Emails | PR & marketing (`press@`, `media@`, `marketing@`) |
| 📕 Personal Emails | Direct addresses (`john@`, `sales@`) |
| ⬜ No Email | Records where no email was found |
| 🟧 Summary | Full stats — counts, percentages, email type breakdown |

---

## Project Structure

```
leadpulse/
├── manage.py
├── requirements.txt
├── .gitignore
├── media/exports/          ← generated Excel files (gitignored)
├── leadpulse_project/
│   ├── settings.py
│   ├── urls.py
│   └── wsgi.py
└── scraper/
    ├── core.py             ← scraping + email harvesting logic
    ├── views.py            ← Django views + SSE streaming
    ├── urls.py
    └── templates/scraper/
        └── index.html      ← UI
```

---

## Requirements

- Python 3.9+
- See `requirements.txt`

---

## License

MIT
