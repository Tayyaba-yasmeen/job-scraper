# Job Scraper

Scrapes job listings from Rozee.pk (software developer, data analyst, digital marketing).

## Setup
pip install -r requirements.txt
python -m playwright install chromium

## Run
python scraper.py

Output: rozee_jobs.csv

## Status
- Platform: Rozee.pk (done)
- Roles: software developer, data analyst, digital marketing
- Fields: title, company, location, requirements, posted date, apply link
- Duplicate removal: by job ID, merged with existing CSV on each run

## Next
- Add second platform
- Cross-platform duplicate removal