# India Education-Sector Company Scraper

Scrapes the public web for small-scale **EdTech companies**, **EdTech startups**, and **Coaching Centers** in India, then writes everything into a single Excel workbook with one sheet per category.

## Columns per sheet
`name`, `website`, `phone_numbers`, `emails`, `location`, `state`, `category`, `source`, `notes`

## Install
```powershell
pip install -r requirements.txt
```

## Run
```powershell
python scraper.py
```

Output file: `india_education_companies.xlsx` in the project folder.

## How it works
1. For each category the script runs several DuckDuckGo HTML searches.
2. From each result page it picks candidate company websites (skipping aggregators like LinkedIn, Wikipedia, YouStory, etc.).
3. It fetches each site's homepage and up to 3 contact/about pages and extracts:
   - emails via regex
   - Indian phone numbers (mobile + landline) via regex, normalised to `+91-XXXXXXXXXX`
   - city + state inferred from page text using a curated India city→state map
4. Polite delay (1–2.5 s) between requests; results de-duplicated by host.

## Tuning
Open `scraper.py` and edit:
- `CATEGORY_QUERIES` — add/remove search phrases per category to broaden coverage
- `MAX_RESULTS_PER_QUERY` — how many candidates per search
- `MAX_CONTACT_PAGES_PER_SITE` — inner pages crawled per site
- `SLEEP_BETWEEN_REQUESTS` — politeness window

## Notes & limitations
- Web-scraped data is only as good as what sites publish. Many sites hide contact info behind JS / forms — those entries get skipped (no email **and** no phone → dropped).
- Search engines rotate results, so re-runs may yield slightly different rows.
- Respect each target site's `robots.txt` and ToS before bulk-scraping. This script is intended for small, ad-hoc lead-gen and research use.
- If DuckDuckGo rate-limits you, slow down `SLEEP_BETWEEN_REQUESTS` or switch search providers.
