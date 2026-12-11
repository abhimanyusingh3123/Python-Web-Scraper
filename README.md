# Web Scraper Pro

A Python-based web scraping application with a graphical user interface (GUI). It extracts website data and exports the results into CSV, Excel, and JSON formats.
![Web Scraper Pro GUI](screenshots/main-gui.png)

## Features

- User-friendly Tkinter GUI
- Website URL input
- Custom CSS Selector support
- Automatic data extraction
- CSV export
- Excel export
- JSON export
- Scraping progress indicator
- Multi-page scraping support in the separate scraper module

## Technologies Used

- Python
- Tkinter
- Requests
- BeautifulSoup4
- OpenPyXL

## Project Structure

```text
Python-Web-Scraper/
│
├── gui.py
├── scraper.py
├── multi_scraper.py
├── README.md
├── scraped_data.csv
├── scraped_data.xlsx
├── scraped_data.json
└── venv/
```

## Installation

1. Clone or download this repository.
2. Open the project folder in VS Code.
3. Create and activate a virtual environment.

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
```

4. Install the required packages:

```powershell
python -m pip install requests beautifulsoup4 openpyxl
```

## Run the Application

```powershell
python gui.py
```

## Sample Website for Testing

https://books.toscrape.com/

## Output Formats

- CSV
- Excel (.xlsx)
- JSON

## Disclaimer

Use this application responsibly. Always respect website terms of service, robots.txt policies, and applicable data privacy rules.

## Author

Python Portfolio Project
