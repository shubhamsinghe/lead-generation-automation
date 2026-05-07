# Simple Lead Generation Automation

This project collects public organization data, cleans it, and writes a lead list to Excel.

## What It Does

- Fetches university/organization records from the public Hipolabs Universities API.
- Extracts name, website, location, and domain.
- Normalizes website URLs to HTTPS.
- Generates a basic outreach email pattern such as `info@example.edu` from the website domain.
- Marks generated emails with an `Email Source` field for clarity.
- Removes duplicate organizations and fills unavailable fields with `Not available`.
- Exports the cleaned data to `output/leads.xlsx`.
- Includes a bonus daily trigger through `--schedule-daily`.

## Run

```bash
python lead_generation_automation.py
```

Optional examples:

```bash
python lead_generation_automation.py --country "United States" --limit 30
python lead_generation_automation.py --country India --limit 25 --output output/india_leads.xlsx
python lead_generation_automation.py --schedule-daily
```

## Submission Note

I built a Python automation script that collects public organization data from the Hipolabs Universities API and exports it into an Excel file. The script extracts name, website, location, and domain, then generates a likely contact email using the website domain and labels it as generated. It also removes duplicates, handles missing values with `Not available`, and includes a simple daily scheduled-run option as a bonus automation trigger.
