# 📧 B2B Website Email & Contact Enrichment Pipeline

**Architect:** Mamun | Lead Architect, **MAMUNIX Studios**  
**Tech Stack:** Python 3.14, Playwright, BeautifulSoup4, Pandas, OpenPyXL, Requests, DNSPython  
**Category:** B2B Lead Generation, Data Cleaning & Contact Enrichment

---

## 📌 Project Overview

Raw business leads scraped from maps or directories often lack direct email addresses and social media profiles. Engineered by **MAMUNIX Studios**, this high-speed B2B enrichment pipeline takes raw lead spreadsheets as input, deduplicates website URLs, crawls homepages and internal contact pages, and outputs a clean, client-ready Excel file enriched with verified contact intelligence.

---

## ✨ Key Engineering Features

* **Hybrid Crawling Engine (HTTP + Headless Browser):** Uses multi-threaded `requests` for rapid scanning and automatically falls back to **Playwright (Chromium)** for JavaScript-rendered websites or bot-protected pages.
* **Smart Email Extraction & Cloudflare Decoding:** Extracts `mailto:` links, visible text emails, obfuscated `[at]` / `[dot]` formats, and decodes Cloudflare `data-cfemail` protection.
* **Intelligent Email Ranking (`Best Email`):** Prioritizes emails matching the business's own root domain and standard corporate prefixes (`info@`, `contact@`, `appointments@`, `office@`, `sales@`).
* **Social Media & Phone Discovery:** Automatically captures verified **Facebook**, **LinkedIn**, and **Instagram** business pages alongside JSON-LD and `tel:` phone numbers while filtering out share/login links and directory URLs.
* **DNS MX Record Validation:** Optional `dnspython` verification to ensure extracted email domains actively accept incoming mail.
* **Client-Ready Excel Formatting:** Generates auto-width formatted `.xlsx` spreadsheets with clear enrichment status flags (`Enriched`, `Duplicate Website`, `Directory/Social URL`).

---

## 📂 Repository Contents

* `email_enricher.py` — Production multi-threaded Python enrichment script with Playwright fallback.
* `enriched_b2b_leads.xlsx` — Sample international B2B lead output demonstrating deduplication, email extraction, and Excel formatting.

---

## 🚀 Quick Start Guide

1. **Install Dependencies:**
   ```bash
   pip install requests beautifulsoup4 pandas openpyxl playwright dnspython
   python -m playwright install chromium
   ```
2. **Prepare Input Data:** Place your lead spreadsheet in the project directory named `input_leads.xlsx` (must contain a `Website` or `URL` column).
3. **Run the Pipeline:**
   ```bash
   python email_enricher.py
   ```
4. **Collect Output:** Open the generated `enriched_b2b_leads.xlsx` file for client delivery.

---

*Engineered with precision by **MAMUNIX Studios** — Data Scraping, Lead Generation & Workflow Automation Solutions.*
