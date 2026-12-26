# Google Maps Lead Scraper

An asynchronous Python tool that collects publicly available business information from Google Maps and exports it to Excel.

## Features

- Search Google Maps using custom queries.
- Extract business names, phone numbers, websites, addresses, ratings and review counts.
- Automatically scroll through search results.
- Skip duplicate business entries.
- Export collected data to formatted Excel (`.xlsx`) files.
- Configurable search query, output file and result limit.
- Headless browser mode.
- Input validation and error handling.
- Logging for execution monitoring.
- Automatic creation of output directories.

## Tech Stack

- Python 3.10+
- Playwright
- Asyncio
- OpenPyXL

## Project Structure

```text
b2b-google-maps-parser/
│
├── main.py          # Application entry point and CLI
├── scraper.py       # Data extraction and Excel export
├── requirements.txt # Project dependencies
└── README.md
```

## Installation

1. Clone the repository:

```bash
git clone https://github.com/Stillshad3/b2b-google-maps-parser.git
cd b2b-google-maps-parser
```

2. Install dependencies:

```bash
pip install -r requirements.txt
```

3. Install Chromium:

```bash
playwright install chromium
```

## Usage

Run with default settings:

```bash
python main.py
```

Search for businesses using a custom query:

```bash
python main.py --query "Restaurants in London"
```

Set the maximum number of results:

```bash
python main.py --query "Dentists in Kyiv" --limit 50
```

Specify the output file:

```bash
python main.py --query "Coffee shops in Berlin" --output leads.xlsx
```

Run without opening a browser window:

```bash
python main.py --headless
```

### Command-line Arguments

| Argument | Description | Default |
|---|---|---|
| `-q, --query` | Google Maps search query | Стоматологии Киев |
| `-o, --output` | Output Excel file | leads.xlsx |
| `-n, --limit` | Maximum number of businesses | 10 |
| `--headless` | Run browser without GUI | Disabled |

## Exported Data

The scraper collects the following information:

- Business name
- Phone number
- Website
- Address
- Rating
- Number of reviews

The results are saved in an Excel spreadsheet with formatted headers, adjusted column widths, filters and frozen header rows.

## Error Handling

- Validates command-line arguments before execution.
- Handles browser and page interaction errors.
- Logs scraping errors and execution progress.
- Closes browser resources after execution.
- Reports Excel export failures.
- Uses exit codes to indicate execution status.

## Limitations

- Google Maps may change its page structure, which can break selectors.
- Some business listings may not contain all requested information.
- Duplicate detection depends on available business details.
- Scraping speed and available results depend on Google Maps.
- CAPTCHA and anti-automation mechanisms may interrupt execution.

## Disclaimer

This project is intended for educational purposes and legitimate business research using publicly available information.

Users are responsible for complying with applicable laws, privacy requirements and the terms of service of the websites they access.

## Author

Developed as a Python learning project focused on asynchronous programming, browser automation, web scraping and data export.
