# Gurugram Real Estate Business Lead Scraper

## About the Project

This project is a Python-based business lead scraping and management tool that collects real estate business information listed on OpenStreetMap within a selected Gurugram boundary.

It extracts business details, cleans the collected data, identifies available contact information, and exports the results into Excel and CSV files.

The Excel workbook also provides a Lead Management system to track business contacts, verification status, and follow-ups.

## Technologies Used

- Python
- Requests
- OpenStreetMap Overpass API
- Pandas
- OpenPyXL

## Features

- Fetch real estate business listings from OpenStreetMap.
- Extract business names, phone numbers, emails, websites, and addresses.
- Collect geographical coordinates and source links.
- Remove duplicate business records.
- Identify businesses with available contact information.
- Export data into CSV and Excel formats.
- Maintain an Excel-based Lead Management system.
- Add dropdown menus for lead status, contact method, and verification status.
- Generate an Excel Summary Dashboard with automatic formulas.
- Preserve manually entered information when the scraper runs again.
- Identify new, updated, and retained business records.

## Lead Management System

The Excel workbook includes two sheets:

### 1. Lead Management
- Business information
- Contact details
- Lead status
- Contact method
- Verification status
- Follow-up date
- Remarks

### 2. Summary
- Total businesses
- Businesses with phone numbers
- Businesses with email addresses
- Businesses with websites
- Businesses with contact details
- New, contacted, interested, and converted leads

## Data Preservation

The scraper uses the OpenStreetMap Type and ID combination to identify existing records.

When the scraper runs again:

- Existing business information is refreshed.
- Manually entered lead information is preserved.
- Previously collected businesses are retained if missing from the latest scrape.
- Newly discovered businesses are added without duplicating existing records.

## Project Structure

```text
Python-Business-Lead-Scrapper/
│
├── broker_scraper.py
├── requirements.txt
├── README.md
├── .gitignore
│
└── output/
    ├── gurugram_real_estate_leads.csv
    └── gurugram_real_estate_leads.xlsx
```

## How to Run

### 1. Clone the Repository

```bash
git clone https://github.com/iabhinavchauhan/Python-Web-Scraping-Project.git
```

### 2. Open the Project Folder

```bash
cd Python-Web-Scraping-Project
```

### 3. Install Dependencies

```bash
pip install -r requirements.txt
```

### 4. Run the Scraper

```bash
python broker_scraper.py
```

The generated Excel and CSV files will be saved inside the `output` folder.

## Data Source

OpenStreetMap (OSM) through the Overpass API.

Data availability and accuracy depend on information contributed by OpenStreetMap users. Business contact details may be incomplete or outdated and should be verified before outreach.

Map data © OpenStreetMap contributors, available under the Open Database License (ODbL).

https://www.openstreetmap.org/copyright

## Project Purpose

This project demonstrates practical Python skills in API-based data collection, data cleaning, duplicate handling, Excel automation, and business lead management.