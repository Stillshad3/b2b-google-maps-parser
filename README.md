# B2B Google Maps Parser

Automated B2B lead generation tool that scrapes business data from Google Maps and exports it to a clean, ready-to-use Excel spreadsheet.

Built with **Python 3.10+**, **Playwright** (async), and **openpyxl**.

---

## Features

- Search Google Maps by any keyword + city (e.g. *"Dentists Kyiv"*, *"Car repair shops Lviv"*)
- Automatically scrolls the results panel until all listings are loaded
- Extracts key business data from every listing:
  - Company name
  - Phone number
  - Website
  - Full address
  - Google rating and review count
- Exports results to a formatted `.xlsx` file — bold headers, auto-sized columns, frozen header row
- Human-like random delays between actions to reduce the risk of blocking
- Structured logging instead of raw `print()` calls
- Clean two-file architecture: config/entry point separated from scraping logic

---

## Project Structure

```
.
├── main.py       # Entry point: configuration, logging setup, orchestration
├── scraper.py    # Core scraping logic and Excel export
└── README.md
```

## Requirements

- Python 3.10+
- Google Chrome / Chromium (installed automatically by Playwright)

## Installation

```bash
# 1. (Recommended) create a virtual environment
python3 -m venv venv
source venv/bin/activate      # Windows: venv\Scripts\activate

# 2. Install dependencies
pip install playwright openpyxl

# 3. Install the Playwright browser binaries (one-time setup)
playwright install chromium
```

## Configuration

Open `main.py` and edit the constants at the top of the file:

```python
SEARCH_QUERY = "Стоматологии Киев"   # your keyword + city
OUTPUT_FILE = "leads.xlsx"           # output file name
HEADLESS = False                     # False = show the browser window
MAX_RESULTS = None                   # limit the number of listings (None = collect all)
```

## Usage

```bash
python main.py
```

Progress is printed to the console via the logging module:

```
14:32:07 [INFO] Открываю Google Maps и ищу: Стоматологии Киев
14:32:15 [INFO] Найдено карточек в списке: 22
14:32:16 [INFO] [1/22] Обрабатываю карточку...
14:32:41 [WARNING] Ошибка при парсинге карточки 'Astra Dent': Element is not attached to the DOM
14:35:02 [INFO] Готово! Данные сохранены в файл: leads.xlsx
```

Once finished, an `.xlsx` file will appear in the project folder with the following columns:

| Название | Телефон | Веб-сайт | Адрес | Рейтинг | Кол-во отзывов |
|----------|---------|----------|-------|---------|-----------------|

## Notes & Limitations

- Google Maps' page structure changes periodically. If the scraper stops finding elements, the CSS selectors in `scraper.py` (`open_card_and_extract`, `scroll_results_panel`) may need to be updated — inspect the current markup via browser DevTools.
- `HEADLESS = False` is recommended for the first few runs, so you can visually confirm the scraper is behaving correctly and spot CAPTCHAs early.
- Only publicly available business data is collected (company name, public phone/website/address) — no personal data of individuals.
- For large-scale or recurring scraping, consider the official [Google Places API](https://developers.google.com/maps/documentation/places/web-service/overview) instead — it's more stable and doesn't carry the same risk of being blocked, though it is a paid service.
- Use responsibly and in accordance with Google's Terms of Service and applicable data protection laws.

## License

This project is provided as-is for educational and personal use.
