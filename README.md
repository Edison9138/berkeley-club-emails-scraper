# Berkeley Club Email Scraper

Scrapes the public contact email of every student organisation listed on [CalLink](https://callink.berkeley.edu/Organizations) and exports the results to an Excel file.

## Output

`berkeley_clubs_emails.xlsx` — one row per club, sorted A–Z, with three columns:

| Name | Email | Scrape Date |
|---|---|---|
| Berkeley Chess Club | chess@example.com | 2026-02-24 |
| … | … | … |

Emails are rendered as `mailto:` hyperlinks. Clubs that have no public email are included with a blank Email cell. As of early 2026, roughly 84% of the ~1,480 clubs have a public email.

## How it works

CalLink exposes a public JSON API (no authentication required):

- **List** — `GET /api/discovery/search/organizations?top=100&skip=N` — paginated OData endpoint that returns all org IDs and names.
- **Detail** — `GET /api/discovery/organization/{id}` — per-org endpoint; the public contact email is in the top-level `email` field.

The scraper paginates the list endpoint, then fires up to 10 concurrent detail requests (with exponential-backoff retry) to collect every email, and writes the result to Excel.

A full run over ~1,480 clubs takes roughly 20–30 seconds.

## Requirements

- Python 3.12+
- [uv](https://docs.astral.sh/uv/)

## Usage

```bash
# Install dependencies and run
uv run python3 scraper.py
```

Output is written to `berkeley_clubs_emails.xlsx` in the current directory. A `scraper.log` file is also created with a timestamped run log.

To re-scrape at any time, just run the command again — the output file is overwritten with fresh data and today's date.
