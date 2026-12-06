# Word of the Day Scraper

A simple, extensible Python scraper that collects **Word of the Day** entries from multiple dictionary websites and saves them into an Excel file.

## Features

- Scrapes multiple sources in one run
- Appends only **new** entries (no duplicates for the same day + word + source)
- Saves everything to a clean Excel file (`data/word_of_the_day.xlsx`)
- Easy to add new websites
- Polite (delays + retries)
- Ready for GitHub + GitHub Actions (daily automation)

## Supported sites (out of the box)

| Site                  | Source key            |
|-----------------------|-----------------------|
| Dictionary.com        | `dictionary.com`      |
| Merriam-Webster       | `merriam-webster.com` |
| Wordsmith.org (AWAD)  | `wordsmith.org`       |
| Cambridge Dictionary  | `cambridge.org`       |

## Quick Start

```bash
# 1. Clone the repo
git clone https://github.com/skchinna7/word-of-the-day-scraper.git
cd word-of-the-day-scraper

# 2. Create virtual environment (recommended)
python -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Run the scraper
python scraper.py
```

After the first run you will have:

```
data/
└── word_of_the_day.xlsx
```

## How to add a new website

1. Open `scraper.py`
2. Write a new function, for example:

```python
def scrape_your_site() -> Optional[Dict]:
    url = "https://example.com/word-of-the-day"
    soup = fetch(url)
    if not soup:
        return None

    # Extract the fields you need
    word = clean_text(...)
    # ...

    return {
        "Date": today_str(),
        "Word": word.lower(),
        "Pronunciation": "...",
        "Part of Speech": "...",
        "Definition": "...",
        "Example": "...",
        "Source": "example.com",
        "Scraped At": datetime.now().isoformat(timespec="seconds"),
    }
```

3. Register it in the `SOURCES` dictionary at the bottom of the file:

```python
SOURCES = {
    "dictionary.com": scrape_dictionary_com,
    "merriam-webster.com": scrape_merriam_webster,
    "wordsmith.org": scrape_wordsmith,
    "cambridge.org": scrape_cambridge,
    "example.com": scrape_your_site,          # ← add this line
}
```

That’s it. Next time you run `python scraper.py` it will also collect from the new site.

## Daily automation with GitHub Actions

The workflow file `.github/workflows/daily.yml` is already included.

It runs every day at **02:30 UTC** (≈ **08:00 IST**) and automatically commits the updated Excel file.

You can also trigger it manually from the **Actions** tab on GitHub.

## Output format

| Date       | Word        | Pronunciation     | Part of Speech | Definition                  | Example                     | Source              | Scraped At          |
|------------|-------------|-------------------|----------------|-----------------------------|-----------------------------|---------------------|---------------------|
| 2026-12-06 | example     | /ɡɡˈzɑːmpəl/      | noun           | a thing characteristic...   | This is an example.         | dictionary.com      | 2026-12-06T08:01:22 |

## Notes

- The scrapers are best-effort. Websites change their HTML occasionally — you may need to update the CSS selectors.
- Always respect the websites’ robots.txt and terms of service.
- Add a reasonable delay between requests (already set to 1.5 s).

## License

MIT – feel free to use and modify.
