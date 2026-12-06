#!/usr/bin/env python3
"""
Word of the Day Scraper
=======================
Collects Word of the Day entries from multiple dictionary websites
and appends them to an Excel file.

Easy to extend: just add a new scraper function and register it in SOURCES.
"""

import os
import re
import time
from datetime import datetime, date
from typing import Optional, Dict, List, Callable
from pathlib import Path

import requests
from bs4 import BeautifulSoup
import pandas as pd
from tenacity import retry, stop_after_attempt, wait_exponential

# ============================================================
# CONFIGURATION
# ============================================================

# Output Excel file (will be created if it doesn't exist)
OUTPUT_FILE = Path("data/word_of_the_day.xlsx")

# How long to wait between requests (be polite)
REQUEST_DELAY = 1.5  # seconds

# User-Agent to avoid being blocked
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}

# Columns we always store
COLUMNS = [
    "Date",
    "Word",
    "Pronunciation",
    "Part of Speech",
    "Definition",
    "Example",
    "Source",
    "Scraped At",
]


# ============================================================
# HELPERS
# ============================================================

@retry(stop=stop_after_attempt(3), wait=wait_exponential(multiplier=1, min=2, max=10))
def fetch(url: str) -> Optional[BeautifulSoup]:
    """Fetch a page and return BeautifulSoup object."""
    try:
        resp = requests.get(url, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        return BeautifulSoup(resp.text, "lxml")
    except Exception as e:
        print(f"  ✗ Failed to fetch {url}: {e}")
        return None


def clean_text(text: Optional[str]) -> str:
    """Clean and normalize text."""
    if not text:
        return ""
    text = re.sub(r"\s+", " ", text).strip()
    return text


def today_str() -> str:
    return date.today().isoformat()


# ============================================================
# INDIVIDUAL SITE SCRAPERS
# Each function returns a dict with the standard keys or None
# ============================================================

def scrape_dictionary_com() -> Optional[Dict]:
    """Scrape today's Word of the Day from Dictionary.com"""
    url = "https://www.dictionary.com/word-of-the-day"
    soup = fetch(url)
    if not soup:
        return None

    try:
        word_el = soup.select_one("h1 a, .word-and-pronunciation h1, [data-testid='word']")
        if not word_el:
            word_el = soup.find("h1")
        word = clean_text(word_el.get_text() if word_el else "")

        pron_el = soup.select_one(".pron-spell-content, .pronunciation, [class*='pron']")
        pronunciation = clean_text(pron_el.get_text() if pron_el else "")

        pos_el = soup.select_one(".pos, .luna-pos, [class*='part-of-speech']")
        pos = clean_text(pos_el.get_text() if pos_el else "")

        def_el = soup.select_one(".wotd-def, .definition, .explanation, [class*='definition']")
        definition = clean_text(def_el.get_text() if def_el else "")

        ex_el = soup.select_one(".example, .wotd-example, blockquote")
        example = clean_text(ex_el.get_text() if ex_el else "")

        if not word:
            return None

        return {
            "Date": today_str(),
            "Word": word.lower(),
            "Pronunciation": pronunciation,
            "Part of Speech": pos,
            "Definition": definition,
            "Example": example,
            "Source": "dictionary.com",
            "Scraped At": datetime.now().isoformat(timespec="seconds"),
        }
    except Exception as e:
        print(f"  ✗ Parsing error (dictionary.com): {e}")
        return None


def scrape_merriam_webster() -> Optional[Dict]:
    """Scrape today's Word of the Day from Merriam-Webster"""
    url = "https://www.merriam-webster.com/word-of-the-day"
    soup = fetch(url)
    if not soup:
        return None

    try:
        word_el = soup.select_one("h1, .word-header h1")
        word = clean_text(word_el.get_text() if word_el else "")

        pron_el = soup.select_one(".word-syllables, .prs .pr")
        pronunciation = clean_text(pron_el.get_text() if pron_el else "")

        pos_el = soup.select_one(".main-attr, .fl")
        pos = clean_text(pos_el.get_text() if pos_el else "")

        def_el = soup.select_one(".wod-definition-container p, .wod-definition p")
        definition = clean_text(def_el.get_text() if def_el else "")

        ex_el = soup.select_one(".wod-definition-container .left-content-box p, .examples p")
        example = clean_text(ex_el.get_text() if ex_el else "")

        if not word:
            return None

        return {
            "Date": today_str(),
            "Word": word.lower(),
            "Pronunciation": pronunciation,
            "Part of Speech": pos,
            "Definition": definition,
            "Example": example,
            "Source": "merriam-webster.com",
            "Scraped At": datetime.now().isoformat(timespec="seconds"),
        }
    except Exception as e:
        print(f"  ✗ Parsing error (merriam-webster): {e}")
        return None


def scrape_wordsmith() -> Optional[Dict]:
    """Scrape today's word from Wordsmith.org (A.Word.A.Day)"""
    url = "https://www.wordsmith.org/words/today.html"
    soup = fetch(url)
    if not soup:
        return None

    try:
        word_el = soup.find("h3") or soup.select_one("b")
        word = clean_text(word_el.get_text() if word_el else "")

        text = soup.get_text()
        pron_match = re.search(r"PRONUNCIATION:\s*(.+?)(?:\n|MEANING)", text, re.I)
        pronunciation = clean_text(pron_match.group(1) if pron_match else "")

        meaning_match = re.search(r"MEANING:\s*(.+?)(?:ETYMOLOGY|USAGE)", text, re.I | re.S)
        meaning_block = meaning_match.group(1).strip() if meaning_match else ""

        pos = ""
        definition = meaning_block
        if meaning_block.lower().startswith(("noun", "verb", "adjective", "adverb")):
            parts = meaning_block.split(":", 1)
            if len(parts) == 2:
                pos = clean_text(parts[0])
                definition = clean_text(parts[1])

        usage_match = re.search(r"USAGE:\s*(.+?)(?:A THOUGHT|We need)", text, re.I | re.S)
        example = clean_text(usage_match.group(1) if usage_match else "")

        if not word:
            return None

        return {
            "Date": today_str(),
            "Word": word.lower(),
            "Pronunciation": pronunciation,
            "Part of Speech": pos,
            "Definition": definition,
            "Example": example,
            "Source": "wordsmith.org",
            "Scraped At": datetime.now().isoformat(timespec="seconds"),
        }
    except Exception as e:
        print(f"  ✗ Parsing error (wordsmith): {e}")
        return None


def scrape_cambridge() -> Optional[Dict]:
    """Scrape Word of the Day from Cambridge Dictionary homepage"""
    url = "https://dictionary.cambridge.org/"
    soup = fetch(url)
    if not soup:
        return None

    try:
        word_el = soup.select_one(".wotd-word a, .hw, .word-of-the-day a")
        word = clean_text(word_el.get_text() if word_el else "")

        pron_el = soup.select_one(".ipa, .pron")
        pronunciation = clean_text(pron_el.get_text() if pron_el else "")

        def_el = soup.select_one(".def, .ddef_d")
        definition = clean_text(def_el.get_text() if def_el else "")

        if not word:
            return None

        return {
            "Date": today_str(),
            "Word": word.lower(),
            "Pronunciation": pronunciation,
            "Part of Speech": "",
            "Definition": definition,
            "Example": "",
            "Source": "cambridge.org",
            "Scraped At": datetime.now().isoformat(timespec="seconds"),
        }
    except Exception as e:
        print(f"  ✗ Parsing error (cambridge): {e}")
        return None


def scrape_collins() -> Optional[Dict]:
    """Scrape today's Word of the Day from Collins Dictionary"""
    url = "https://www.collinsdictionary.com/word-of-the-day"
    soup = fetch(url)
    if not soup:
        return None

    try:
        word_el = soup.select_one("h2 a, .wod-title a, h2")
        if not word_el:
            word_el = soup.find(string=re.compile(r"Word of the day", re.I))
            if word_el:
                word_el = word_el.find_next(["h2", "a", "strong"])
        word = clean_text(word_el.get_text() if word_el else "")

        def_el = None
        if word_el:
            def_el = word_el.find_next("p")
        definition = clean_text(def_el.get_text() if def_el else "")

        if not word or word.lower() in ("word of the day", "collins word of the day"):
            return None

        return {
            "Date": today_str(),
            "Word": word.lower(),
            "Pronunciation": "",
            "Part of Speech": "",
            "Definition": definition,
            "Example": "",
            "Source": "collinsdictionary.com",
            "Scraped At": datetime.now().isoformat(timespec="seconds"),
        }
    except Exception as e:
        print(f"  ✗ Parsing error (collins): {e}")
        return None


def scrape_vocabulary_com() -> Optional[Dict]:
    """Scrape today's Word of the Day from Vocabulary.com"""
    url = "https://www.vocabulary.com/word-of-the-day/"
    soup = fetch(url)
    if not soup:
        return None

    try:
        word_el = soup.select_one("h1 a, .word-of-the-day h1 a, h1")
        word = clean_text(word_el.get_text() if word_el else "")

        def_el = soup.select_one(".wod-definition, .definition, p")
        definition = clean_text(def_el.get_text() if def_el else "")

        if not word:
            return None

        return {
            "Date": today_str(),
            "Word": word.lower(),
            "Pronunciation": "",
            "Part of Speech": "",
            "Definition": definition[:500] if definition else "",
            "Example": "",
            "Source": "vocabulary.com",
            "Scraped At": datetime.now().isoformat(timespec="seconds"),
        }
    except Exception as e:
        print(f"  ✗ Parsing error (vocabulary.com): {e}")
        return None


def scrape_stub(source_name: str, url: str):
    """Generic placeholder for sites that need custom selectors."""
    def _scraper() -> Optional[Dict]:
        print(f"  • {source_name}: placeholder – please implement custom scraper for {url}")
        return None
    return _scraper


# ============================================================
# REGISTER YOUR SOURCES HERE
# ============================================================

SOURCES: Dict[str, Callable[[], Optional[Dict]]] = {
    # Working scrapers
    "dictionary.com": scrape_dictionary_com,
    "merriam-webster.com": scrape_merriam_webster,
    "wordsmith.org": scrape_wordsmith,
    "cambridge.org": scrape_cambridge,
    "collinsdictionary.com": scrape_collins,
    "vocabulary.com": scrape_vocabulary_com,

    # Placeholders – implement custom logic later
    "oxfordlearnersdictionaries.com": scrape_stub("oxfordlearnersdictionaries.com", "https://www.oxfordlearnersdictionaries.com/"),
    "brians.wsu.edu": scrape_stub("brians.wsu.edu", "https://brians.wsu.edu/"),
    "thesaurus.com": scrape_stub("thesaurus.com", "https://www.thesaurus.com/"),
    "britannica.com": scrape_stub("britannica.com", "https://www.britannica.com/"),
    "ahdictionary.com": scrape_stub("ahdictionary.com", "https://www.ahdictionary.com/"),
    "yourdictionary.com": scrape_stub("yourdictionary.com", "https://www.yourdictionary.com/"),
    "wordsmyth.net": scrape_stub("wordsmyth.net", "https://www.wordsmyth.net/"),
    "dictionary.reverso.net": scrape_stub("dictionary.reverso.net", "https://dictionary.reverso.net/"),
    "powerthesaurus.org": scrape_stub("powerthesaurus.org", "https://www.powerthesaurus.org/"),
    "english.stackexchange.com": scrape_stub("english.stackexchange.com", "https://english.stackexchange.com/"),
}


# ============================================================
# MAIN LOGIC
# ============================================================

def load_existing() -> pd.DataFrame:
    """Load existing Excel or create empty DataFrame."""
    if OUTPUT_FILE.exists():
        df = pd.read_excel(OUTPUT_FILE)
        for col in COLUMNS:
            if col not in df.columns:
                df[col] = ""
        return df[COLUMNS]
    return pd.DataFrame(columns=COLUMNS)


def save_df(df: pd.DataFrame):
    """Save DataFrame to Excel, creating parent folders if needed."""
    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(OUTPUT_FILE, index=False)
    print(f"\n✓ Saved {len(df)} total rows → {OUTPUT_FILE}")


def already_exists(df: pd.DataFrame, word: str, source: str, day: str) -> bool:
    """Check if we already have this entry for today."""
    if df.empty:
        return False
    mask = (
        (df["Date"].astype(str) == day)
        & (df["Word"].str.lower() == word.lower())
        & (df["Source"] == source)
    )
    return mask.any()


def run():
    print(f"=== Word of the Day Scraper ===")
    print(f"Date: {today_str()}")
    print(f"Sources: {list(SOURCES.keys())}\n")

    df = load_existing()
    new_rows = []

    for name, scraper_fn in SOURCES.items():
        print(f"→ Scraping {name} ...")
        result = scraper_fn()
        time.sleep(REQUEST_DELAY)

        if not result:
            print(f"  ✗ No data from {name}")
            continue

        if already_exists(df, result["Word"], result["Source"], result["Date"]):
            print(f"  • Already have '{result['Word']}' from {name} today – skipping")
            continue

        new_rows.append(result)
        print(f"  ✓ Got: {result['Word']} ({result['Part of Speech']})")

    if new_rows:
        df_new = pd.DataFrame(new_rows)
        df = pd.concat([df, df_new], ignore_index=True)
        df = df.sort_values(["Date", "Source"], ascending=[False, True])
        save_df(df)
        print(f"\nAdded {len(new_rows)} new entries.")
    else:
        print("\nNo new entries to add.")

    print("\nDone.")


if __name__ == "__main__":
    run()
