"""Tiny smoke test: 1 query per category, 4 results each."""
import scraper

scraper.MAX_RESULTS_PER_QUERY = 4
scraper.MAX_CONTACT_PAGES_PER_SITE = 1
scraper.SLEEP_BETWEEN_REQUESTS = (0.4, 0.8)
scraper.OUTPUT_FILE = "smoketest_output.xlsx"

scraper.CATEGORY_QUERIES = {
    "EdTech Companies": ["small edtech company India contact email"],
    "Startups": ["edtech startup India contact email"],
    "Coaching Centers": ["IIT JEE coaching center India contact email phone"],
}

scraper.main()
