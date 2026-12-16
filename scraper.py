#!/usr/bin/env python3
"""
Word of the Day + Idiom + Quote Scraper (Advanced)
=================================================
Collects Word of the Day, Idiom of the Day and Quote of the Day
from multiple websites and saves them into one Excel file.

Features:
- Modern realistic headers
- Optional Playwright support for harder sites (auto-fallback to requests)
- Retries with exponential backoff
- Duplicate prevention
- Easy to extend
"""

from __future__ import annotations

import os
import re
import time
import random
from datetime import datetime, date
from typing import Optional, Dict, Callable
from pathlib import Path

import requests
from bs4 import BeautifulSoup
import pandas as pd
from tenacity import retry, stop_after_attempt, wait_exponential

# Optional Playwright
try:
    from playwright.sync_api import sync_playwright
    HAS_PLAYWRIGHT = True
except ImportError:
    HAS_PLAYWRIGHT = False

OUTPUT_FILE = Path("data/word_of_the_day.xlsx")
REQUEST_DELAY = 1.8
REQUEST_DELAY_JITTER = 0.7

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "none",
    "Sec-Fetch-User": "?1",
    "Sec-CH-UA": '"Google Chrome";v="131", "Chromium";v="131", "Not_A Brand";v="24"',
    "Sec-CH-UA-Mobile": "?0",
    "Sec-CH-UA-Platform": '"Windows"',
    "Cache-Control": "max-age=0",
}

COLUMNS = [
    "Date", "Type", "Word", "Pronunciation", "Part of Speech",
    "Definition", "Example", "Author", "Source", "Scraped At",
]

session = requests.Session()
session.headers.update(HEADERS)


@retry(stop=stop_after_attempt(3), wait=wait_exponential(multiplier=1, min=2, max=12))
def fetch_requests(url: str) -> Optional[BeautifulSoup]:
    try:
        resp = session.get(url, timeout=18)
        resp.raise_for_status()
        return BeautifulSoup(resp.text, "lxml")
    except Exception as e:
        print(f"  ✗ requests failed for {url}: {e}")
        return None


def fetch_playwright(url: str, wait_selector: str | None = None) -> Optional[BeautifulSoup]:
    if not HAS_PLAYWRIGHT:
        return None
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(
                headless=True,
                args=["--disable-blink-features=AutomationControlled", "--no-sandbox", "--disable-dev-shm-usage"],
            )
            context = browser.new_context(
                user_agent=HEADERS["User-Agent"],
                viewport={"width": 1920, "height": 1080},
                locale="en-US",
            )
            context.add_init_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined});")
            page = context.new_page()
            page.goto(url, wait_until="domcontentloaded", timeout=25000)
            if wait_selector:
                try:
                    page.wait_for_selector(wait_selector, timeout=8000)
                except Exception:
                    pass
            else:
                page.wait_for_timeout(1500)
            html = page.content()
            browser.close()
            return BeautifulSoup(html, "lxml")
    except Exception as e:
        print(f"  ✗ Playwright failed for {url}: {e}")
        return None


def fetch(url: str, prefer_browser: bool = False, wait_selector: str | None = None) -> Optional[BeautifulSoup]:
    if prefer_browser and HAS_PLAYWRIGHT:
        soup = fetch_playwright(url, wait_selector=wait_selector)
        if soup:
            return soup
        print("  → Falling back to requests...")
    return fetch_requests(url)


def clean_text(text: Optional[str]) -> str:
    if not text:
        return ""
    return re.sub(r"\s+", " ", text).strip()


def today_str() -> str:
    return date.today().isoformat()


def polite_delay():
    delay = REQUEST_DELAY + random.uniform(0, REQUEST_DELAY_JITTER)
    time.sleep(delay)


def scrape_dictionary_com() -> Optional[Dict]:
    url = "https://www.dictionary.com/word-of-the-day"
    soup = fetch(url)
    if not soup: return None
    try:
        word_el = soup.select_one("h1 a, .word-and-pronunciation h1, [data-testid='word']") or soup.find("h1")
        word = clean_text(word_el.get_text() if word_el else "")
        pron_el = soup.select_one(".pron-spell-content, .pronunciation, [class*='pron']")
        pronunciation = clean_text(pron_el.get_text() if pron_el else "")
        pos_el = soup.select_one(".pos, .luna-pos, [class*='part-of-speech']")
        pos = clean_text(pos_el.get_text() if pos_el else "")
        def_el = soup.select_one(".wotd-def, .definition, .explanation, [class*='definition']")
        definition = clean_text(def_el.get_text() if def_el else "")
        ex_el = soup.select_one(".example, .wotd-example, blockquote")
        example = clean_text(ex_el.get_text() if ex_el else "")
        if not word: return None
        return {"Date": today_str(), "Type": "Word", "Word": word.lower(), "Pronunciation": pronunciation,
                "Part of Speech": pos, "Definition": definition, "Example": example, "Author": "",
                "Source": "dictionary.com", "Scraped At": datetime.now().isoformat(timespec="seconds")}
    except Exception as e:
        print(f"  ✗ Parsing error (dictionary.com): {e}")
        return None


def scrape_merriam_webster() -> Optional[Dict]:
    url = "https://www.merriam-webster.com/word-of-the-day"
    soup = fetch(url)
    if not soup: return None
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
        if not word: return None
        return {"Date": today_str(), "Type": "Word", "Word": word.lower(), "Pronunciation": pronunciation,
                "Part of Speech": pos, "Definition": definition, "Example": example, "Author": "",
                "Source": "merriam-webster.com", "Scraped At": datetime.now().isoformat(timespec="seconds")}
    except Exception as e:
        print(f"  ✗ Parsing error (merriam-webster): {e}")
        return None


def scrape_wordsmith() -> Optional[Dict]:
    url = "https://www.wordsmith.org/words/today.html"
    soup = fetch(url)
    if not soup: return None
    try:
        word_el = soup.find("h3") or soup.select_one("b")
        word = clean_text(word_el.get_text() if word_el else "")
        text = soup.get_text()
        pron_match = re.search(r"PRONUNCIATION:\s*(.+?)(?:\n|MEANING)", text, re.I)
        pronunciation = clean_text(pron_match.group(1) if pron_match else "")
        meaning_match = re.search(r"MEANING:\s*(.+?)(?:ETYMOLOGY|USAGE)", text, re.I | re.S)
        meaning_block = meaning_match.group(1).strip() if meaning_match else ""
        pos, definition = "", meaning_block
        if meaning_block.lower().startswith(("noun", "verb", "adjective", "adverb")):
            parts = meaning_block.split(":", 1)
            if len(parts) == 2:
                pos, definition = clean_text(parts[0]), clean_text(parts[1])
        usage_match = re.search(r"USAGE:\s*(.+?)(?:A THOUGHT|We need)", text, re.I | re.S)
        example = clean_text(usage_match.group(1) if usage_match else "")
        if not word: return None
        return {"Date": today_str(), "Type": "Word", "Word": word.lower(), "Pronunciation": pronunciation,
                "Part of Speech": pos, "Definition": definition, "Example": example, "Author": "",
                "Source": "wordsmith.org", "Scraped At": datetime.now().isoformat(timespec="seconds")}
    except Exception as e:
        print(f"  ✗ Parsing error (wordsmith): {e}")
        return None


def scrape_cambridge() -> Optional[Dict]:
    url = "https://dictionary.cambridge.org/"
    soup = fetch(url)
    if not soup: return None
    try:
        word_el = soup.select_one(".wotd-word a, .hw, .word-of-the-day a")
        word = clean_text(word_el.get_text() if word_el else "")
        pron_el = soup.select_one(".ipa, .pron")
        pronunciation = clean_text(pron_el.get_text() if pron_el else "")
        def_el = soup.select_one(".def, .ddef_d")
        definition = clean_text(def_el.get_text() if def_el else "")
        if not word: return None
        return {"Date": today_str(), "Type": "Word", "Word": word.lower(), "Pronunciation": pronunciation,
                "Part of Speech": "", "Definition": definition, "Example": "", "Author": "",
                "Source": "cambridge.org", "Scraped At": datetime.now().isoformat(timespec="seconds")}
    except Exception as e:
        print(f"  ✗ Parsing error (cambridge): {e}")
        return None


def scrape_collins() -> Optional[Dict]:
    url = "https://www.collinsdictionary.com/word-of-the-day"
    soup = fetch(url, prefer_browser=True)
    if not soup: return None
    try:
        word_el = soup.select_one("h2 a, .wod-title a, h2")
        if not word_el:
            word_el = soup.find(string=re.compile(r"Word of the day", re.I))
            if word_el:
                word_el = word_el.find_next(["h2", "a", "strong"])
        word = clean_text(word_el.get_text() if word_el else "")
        def_el = word_el.find_next("p") if word_el else None
        definition = clean_text(def_el.get_text() if def_el else "")
        if not word or word.lower() in ("word of the day", "collins word of the day"): return None
        return {"Date": today_str(), "Type": "Word", "Word": word.lower(), "Pronunciation": "",
                "Part of Speech": "", "Definition": definition, "Example": "", "Author": "",
                "Source": "collinsdictionary.com", "Scraped At": datetime.now().isoformat(timespec="seconds")}
    except Exception as e:
        print(f"  ✗ Parsing error (collins): {e}")
        return None


def scrape_vocabulary_com() -> Optional[Dict]:
    url = "https://www.vocabulary.com/word-of-the-day/"
    soup = fetch(url, prefer_browser=True)
    if not soup: return None
    try:
        word_el = soup.select_one("h1 a, .word-of-the-day h1 a, h1")
        word = clean_text(word_el.get_text() if word_el else "")
        def_el = soup.select_one(".wod-definition, .definition, p")
        definition = clean_text(def_el.get_text() if def_el else "")
        if not word: return None
        return {"Date": today_str(), "Type": "Word", "Word": word.lower(), "Pronunciation": "",
                "Part of Speech": "", "Definition": definition[:500] if definition else "", "Example": "", "Author": "",
                "Source": "vocabulary.com", "Scraped At": datetime.now().isoformat(timespec="seconds")}
    except Exception as e:
        print(f"  ✗ Parsing error (vocabulary.com): {e}")
        return None


def scrape_britannica() -> Optional[Dict]:
    url = "https://www.britannica.com/dictionary"
    soup = fetch(url)
    if not soup: return None
    try:
        text = soup.get_text(" ", strip=True)
        word = definition = ""
        word_el = soup.select_one(".wotd-word, .word-of-the-day a, h2 a, .hw")
        if word_el: word = clean_text(word_el.get_text())
        if not word:
            m = re.search(r"Word of the Day.*?(\d{1,2}/\d{1,2}/\d{4})\s+([a-zA-Z\-]+)", text)
            if m: word = m.group(2)
        def_el = soup.select_one(".wotd-definition, .definition, p")
        if def_el: definition = clean_text(def_el.get_text())
        else:
            m = re.search(r":\s*(.+?)(?:Learn More|Ask the Editor)", text)
            if m: definition = clean_text(m.group(1))
        if not word or len(word) < 2: return None
        return {"Date": today_str(), "Type": "Word", "Word": word.lower(), "Pronunciation": "",
                "Part of Speech": "", "Definition": definition, "Example": "", "Author": "",
                "Source": "britannica.com", "Scraped At": datetime.now().isoformat(timespec="seconds")}
    except Exception as e:
        print(f"  ✗ Parsing error (britannica): {e}")
        return None


def scrape_wordsmyth() -> Optional[Dict]:
    url = "https://blog.wordsmyth.net/category/word-of-the-day-ii/"
    soup = fetch(url)
    if not soup: return None
    try:
        articles = soup.select("article, .post, h2 a")
        word = definition = pos = ""
        for art in articles:
            title = clean_text(art.get_text() if hasattr(art, "get_text") else str(art))
            if "quiz" in title.lower() or "weekly" in title.lower(): continue
            if title and len(title.split()) <= 3:
                word = title.split()[0].lower()
                parent = art.find_parent() if hasattr(art, "find_parent") else None
                if parent:
                    full = clean_text(parent.get_text())
                    m = re.search(r"(noun|verb|adjective|adverb|transitive verb)\s+(.+?)(?:Full Entry|$)", full, re.I)
                    if m:
                        pos = m.group(1).lower()
                        definition = clean_text(m.group(2))
                break
        if not word: return None
        return {"Date": today_str(), "Type": "Word", "Word": word, "Pronunciation": "",
                "Part of Speech": pos, "Definition": definition, "Example": "", "Author": "",
                "Source": "wordsmyth.net", "Scraped At": datetime.now().isoformat(timespec="seconds")}
    except Exception as e:
        print(f"  ✗ Parsing error (wordsmyth): {e}")
        return None


def scrape_idiom_freedictionary() -> Optional[Dict]:
    url = "https://idioms.thefreedictionary.com/"
    soup = fetch(url)
    if not soup: return None
    try:
        idiom = definition = ""
        for a in soup.select("a"):
            href = a.get("href", "")
            if "idioms.thefreedictionary.com" in href and a.get_text(strip=True):
                candidate = clean_text(a.get_text())
                if candidate and len(candidate.split()) <= 8 and "Idiom" not in candidate:
                    idiom = candidate
                    parent_text = clean_text(a.parent.get_text() if a.parent else "")
                    if "—" in parent_text or "-" in parent_text:
                        parts = parent_text.replace("—", "-").split("-", 1)
                        if len(parts) > 1: definition = clean_text(parts[1])
                    break
        if not idiom: return None
        return {"Date": today_str(), "Type": "Idiom", "Word": idiom, "Pronunciation": "",
                "Part of Speech": "", "Definition": definition, "Example": "", "Author": "",
                "Source": "idioms.thefreedictionary.com", "Scraped At": datetime.now().isoformat(timespec="seconds")}
    except Exception as e:
        print(f"  ✗ Parsing error (idiom): {e}")
        return None


def scrape_quote_brainyquote() -> Optional[Dict]:
    url = "https://www.brainyquote.com/quote_of_the_day"
    soup = fetch(url, prefer_browser=True)
    if not soup: return None
    try:
        quote_el = soup.select_one(".bqQuoteLink a, .quote a, h2 a, .oncl_q")
        author_el = soup.select_one(".bq-author a, .author a, .oncl_a")
        quote = clean_text(quote_el.get_text() if quote_el else "")
        author = clean_text(author_el.get_text() if author_el else "")
        if not quote:
            text = soup.get_text(" ", strip=True)
            m = re.search(r"Quote of the Day\s+(.+?)\s+([A-Z][a-z]+(?:\s+[A-Z][a-z\.]+)+)", text)
            if m:
                quote = clean_text(m.group(1))
                author = clean_text(m.group(2))
        if not quote: return None
        return {"Date": today_str(), "Type": "Quote", "Word": quote[:80] + ("..." if len(quote) > 80 else ""),
                "Pronunciation": "", "Part of Speech": "", "Definition": quote, "Example": "", "Author": author,
                "Source": "brainyquote.com", "Scraped At": datetime.now().isoformat(timespec="seconds")}
    except Exception as e:
        print(f"  ✗ Parsing error (brainyquote): {e}")
        return None


def scrape_stub(source_name: str, url: str):
    def _scraper() -> Optional[Dict]:
        print(f"  • {source_name}: no reliable daily content – skipped")
        return None
    return _scraper


SOURCES: Dict[str, Callable[[], Optional[Dict]]] = {
    "dictionary.com": scrape_dictionary_com,
    "merriam-webster.com": scrape_merriam_webster,
    "wordsmith.org": scrape_wordsmith,
    "cambridge.org": scrape_cambridge,
    "collinsdictionary.com": scrape_collins,
    "vocabulary.com": scrape_vocabulary_com,
    "britannica.com": scrape_britannica,
    "wordsmyth.net": scrape_wordsmyth,
    "idioms.thefreedictionary.com": scrape_idiom_freedictionary,
    "brainyquote.com": scrape_quote_brainyquote,
    "oxfordlearnersdictionaries.com": scrape_stub("oxfordlearnersdictionaries.com", "https://www.oxfordlearnersdictionaries.com/"),
    "thesaurus.com": scrape_stub("thesaurus.com", "https://www.thesaurus.com/"),
    "ahdictionary.com": scrape_stub("ahdictionary.com", "https://www.ahdictionary.com/"),
    "yourdictionary.com": scrape_stub("yourdictionary.com", "https://www.yourdictionary.com/"),
    "dictionary.reverso.net": scrape_stub("dictionary.reverso.net", "https://dictionary.reverso.net/"),
    "powerthesaurus.org": scrape_stub("powerthesaurus.org", "https://www.powerthesaurus.org/"),
    "brians.wsu.edu": scrape_stub("brians.wsu.edu", "https://brians.wsu.edu/"),
    "english.stackexchange.com": scrape_stub("english.stackexchange.com", "https://english.stackexchange.com/"),
}


def load_existing() -> pd.DataFrame:
    if OUTPUT_FILE.exists():
        df = pd.read_excel(OUTPUT_FILE)
        for col in COLUMNS:
            if col not in df.columns: df[col] = ""
        return df[COLUMNS]
    return pd.DataFrame(columns=COLUMNS)


def save_df(df: pd.DataFrame):
    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(OUTPUT_FILE, index=False)
    print(f"\n✓ Saved {len(df)} total rows → {OUTPUT_FILE}")


def already_exists(df: pd.DataFrame, word: str, source: str, day: str) -> bool:
    if df.empty: return False
    mask = ((df["Date"].astype(str) == day) & (df["Word"].str.lower() == word.lower()) & (df["Source"] == source))
    return mask.any()


def run():
    print("=== Word + Idiom + Quote Scraper (Advanced) ===")
    print(f"Date          : {today_str()}")
    print(f"Playwright    : {'available' if HAS_PLAYWRIGHT else 'not installed (using requests only)'}")
    print(f"Sources       : {len(SOURCES)}\n")

    df = load_existing()
    new_rows = []

    for name, scraper_fn in SOURCES.items():
        print(f"→ Scraping {name} ...")
        result = scraper_fn()
        polite_delay()

        if not result:
            print(f"  ✗ No data from {name}")
            continue

        if already_exists(df, result["Word"], result["Source"], result["Date"]):
            print(f"  • Already have '{result['Word']}' from {name} today – skipping")
            continue

        new_rows.append(result)
        print(f"  ✓ Got [{result.get('Type', '?')}]: {result['Word']}")

    if new_rows:
        df_new = pd.DataFrame(new_rows)
        df = pd.concat([df, df_new], ignore_index=True)
        df = df.sort_values(["Date", "Type", "Source"], ascending=[False, True, True])
        save_df(df)
        print(f"\nAdded {len(new_rows)} new entries.")
    else:
        print("\nNo new entries to add.")
    print("\nDone.")


if __name__ == "__main__":
    run()
