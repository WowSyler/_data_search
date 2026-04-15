# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

A web scraping tool that collects movie data from two sources:
1. **Film listings** from wildaboutmovies.com (organized by release date)
2. **Detailed film information** from IMDB (director, cast, genres, ratings, box office)

The collected data is saved into Excel files for analysis and storage.

## Architecture

The project follows a simple two-stage pipeline:

```
Main.py (orchestrator)
├── FilmList.py → FilmListXml class
│   └── Scrapes film titles/dates from wildaboutmovies.com
│   └── Outputs: films.xlsx
│
└── FilmListDetay.py → Crawler class
    └── Reads films.xlsx
    └── Queries IMDB for each film
    └── Extracts: director, cast (10 slots), genres (4 slots), rating, gross revenue
    └── Outputs: filmsDetail.xlsx
```

### Key Files

- **Main.py**: Entry point. Instantiates `FilmListXml` and `Crawler`, calls their methods in sequence.
- **FilmList.py**: `FilmListXml` class handles scraping from wildaboutmovies.com. Checks if `films.xlsx` exists; only runs if missing (idempotent design).
- **FilmListDetay.py**: `Crawler` class reads `films.xlsx`, searches IMDB for each film, extracts detailed data, appends to `filmsDetail.xlsx`.

### Important Implementation Details

- **Data extraction**: Uses BeautifulSoup for HTML parsing; relies on specific HTML class names (e.g., `'result_text'`, `'itemprop=ratingValue'`). Selector changes on source websites will break scraping.
- **Padding logic**: Both cast and genres are padded to fixed-width arrays (10 and 4 items respectively) with spaces if fewer items are found. This is essential for Excel consistency.
- **Error handling**: Uses broad `except:` blocks that silently skip problematic records. This masks parsing failures; check console output to diagnose issues.
- **Hardcoded ranges**: 
  - FilmList.py: years 6, 7, 8 (2016-2018) are hardcoded in the URL loop
  - FilmListDetay.py: max 1852 rows are hardcoded; adjust if `films.xlsx` grows
- **Request delays**: No explicit delays between HTTP requests. High-frequency scraping may trigger rate limiting or IP bans.
- **Excel file interaction**: Files are read/written during execution; ensure they're closed before re-running to avoid file lock issues.

## Setup & Dependencies

Install required packages:
```bash
pip install requests beautifulsoup4 openpyxl matplotlib numpy
```

Or create a virtual environment:
```bash
python3 -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
pip install requests beautifulsoup4 openpyxl matplotlib numpy
```

## Running the Project

Execute the main pipeline:
```bash
python3 Main.py
```

This will:
1. Create `films.xlsx` if it doesn't exist (else skip this step)
2. Create/update `filmsDetail.xlsx` with detailed data for all films in `films.xlsx`

## Typical Modifications

- **Change scraping range**: Edit the `range(6, 9, 1)` loop in FilmList.py to adjust years/pages
- **Change max rows processed**: Modify `max_row=1852` in FilmListDetay.py if needed
- **Adjust padding fields**: Modify the padding logic in FilmListDetay.py (lines 162-207) if you want different array sizes
- **Add request delays**: Insert `time.sleep(seconds)` after `requests.get()` calls to avoid rate limiting
- **Change output columns**: Modify the header row in FilmListDetay.py line 21-25 and the `sheetDetail.append()` call at line 219-223
