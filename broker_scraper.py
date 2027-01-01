import requests
import pandas as pd

from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation


# --------------------------------
# 1. Project Settings
# --------------------------------

OUTPUT_DIR = Path("output")
OUTPUT_DIR.mkdir(exist_ok=True)

EXCEL_PATH = OUTPUT_DIR / "gurugram_real_estate_leads.xlsx"
CSV_PATH = OUTPUT_DIR / "gurugram_real_estate_leads.csv"

OVERPASS_URL = "https://overpass-api.de/api/interpreter"

GURUGRAM_RELATION_ID = 10398244
GURUGRAM_AREA_ID = 3600000000 + GURUGRAM_RELATION_ID

HEADERS = {
    "User-Agent": "AbhinavBusinessLeadScraper/1.0"
}

MANUAL_COLUMNS = [
    "Lead Status",
    "Contact Method",
    "Verification Status",
    "Follow-up Date",
    "Remarks"
]


# --------------------------------
# 2. Fetch Business Data
# --------------------------------

print("Using Gurugram boundary...")

query = f"""
[out:json][timeout:90];

area({GURUGRAM_AREA_ID})->.gurugram;

(
  nwr["office"="estate_agent"](area.gurugram);
  nwr["shop"="estate_agent"](area.gurugram);
);

out center;
"""

print("\nConnecting to OpenStreetMap...")

try:

    response = requests.post(
        OVERPASS_URL,
        data={"data": query},
        headers=HEADERS,
        timeout=120
    )

    response.raise_for_status()
    data = response.json()

except requests.RequestException as error:

    print("Scraping error:", error)
    raise SystemExit(1)

except ValueError:

    print("Invalid response received.")
    raise SystemExit(1)


elements = data.get("elements", [])

print("Total records received:", len(elements))


# --------------------------------
# 3. Extract Business Information
# --------------------------------

leads = []

for element in elements:

    tags = element.get("tags", {})

    name = tags.get("name", "").strip()

    if not name:
        continue

    if element["type"] == "node":

        latitude = element.get("lat")
        longitude = element.get("lon")

    else:

        center = element.get("center", {})

        latitude = center.get("lat")
        longitude = center.get("lon")

    phone = (
        tags.get("contact:phone")
        or tags.get("phone")
        or tags.get("mobile")
        or ""
    )

    email = (
        tags.get("contact:email")
        or tags.get("email")
        or ""
    )

    website = (
        tags.get("contact:website")
        or tags.get("website")
        or ""
    )

    address_parts = [
        tags.get("addr:housenumber", ""),
        tags.get("addr:street", ""),
        tags.get("addr:suburb", ""),
        tags.get("addr:city", ""),
        tags.get("addr:postcode", "")
    ]

    address = ", ".join(
        part for part in address_parts if part
    )

    if not address:
        address = tags.get("addr:full", "")

    category = (
        tags.get("office")
        or tags.get("shop")
        or "Real Estate"
    )

    osm_type = element.get("type")
    osm_id = element.get("id")

    source_link = (
        f"https://www.openstreetmap.org/{osm_type}/{osm_id}"
    )

    leads.append({

        "Business Name": name,
        "Category": category,
        "Phone": phone,
        "Email": email,
        "Website": website,
        "Address": address,
        "Latitude": latitude,
        "Longitude": longitude,
        "OSM Type": osm_type,
        "OSM ID": osm_id,
        "Source Link": source_link,

        "Scraped Date": datetime.now().strftime(
            "%Y-%m-%d %H:%M:%S"
        )

    })


# --------------------------------
# 4. Create New DataFrame
# --------------------------------

new_df = pd.DataFrame(leads)

if new_df.empty:

    print("No named businesses found.")
    raise SystemExit(0)


new_df = new_df.drop_duplicates(
    subset=["OSM Type", "OSM ID"]
)

new_df = new_df.drop_duplicates(
    subset=["Business Name", "Latitude", "Longitude"]
)

new_df = new_df.reset_index(drop=True)


# --------------------------------
# 5. Contact Availability
# --------------------------------

new_df["Has Phone"] = new_df["Phone"].ne("")
new_df["Has Email"] = new_df["Email"].ne("")
new_df["Has Website"] = new_df["Website"].ne("")

new_df["Contact Available"] = new_df.apply(

    lambda row: (
        "Yes"
        if row["Has Phone"]
        or row["Has Email"]
        or row["Has Website"]
        else "No"
    ),

    axis=1

)


# --------------------------------
# 6. Load Existing Leads
# --------------------------------

if EXCEL_PATH.exists():

    print("\nExisting Excel file found.")

    old_df = pd.read_excel(
        EXCEL_PATH,
        sheet_name="Lead Management"
    )

    print("Existing leads:", len(old_df))

else:

    print("\nNo existing Excel file found.")

    old_df = pd.DataFrame()


# --------------------------------
# 7. Count New, Updated, and Retained Businesses
# --------------------------------

# OSM Type + OSM ID together identify one OpenStreetMap record.
new_df["_key"] = (
    new_df["OSM Type"].astype(str)
    + "_"
    + new_df["OSM ID"].astype(str)
)

new_keys = set(new_df["_key"])

if not old_df.empty:
    old_keys = set(
        old_df["OSM Type"].astype(str)
        + "_"
        + old_df["OSM ID"].astype(str)
    )

    new_businesses_count = len(new_keys - old_keys)
    updated_businesses_count = len(new_keys & old_keys)
    retained_businesses_count = len(old_keys - new_keys)
else:
    old_keys = set()
    new_businesses_count = len(new_keys)
    updated_businesses_count = 0
    retained_businesses_count = 0


# --------------------------------
# 8. Preserve Existing Information
# --------------------------------

if not old_df.empty:

    # Add missing columns if required

    for column in MANUAL_COLUMNS:

        if column not in old_df.columns:
            old_df[column] = ""

    for column in new_df.columns:

        if column not in old_df.columns:
            old_df[column] = ""

    # Create unique business key

    old_df["_key"] = (
        old_df["OSM Type"].astype(str)
        + "_"
        + old_df["OSM ID"].astype(str)
    )

    new_df["_key"] = (
        new_df["OSM Type"].astype(str)
        + "_"
        + new_df["OSM ID"].astype(str)
    )

    old_records = old_df.set_index("_key").to_dict("index")

    new_records = new_df.set_index("_key").to_dict("index")

    final_records = []

    # Update existing records and preserve manual information

    for key, old_record in old_records.items():

        if key in new_records:

            updated_record = new_records[key].copy()

            for column in MANUAL_COLUMNS:

                updated_record[column] = old_record.get(
                    column, ""
                )

            final_records.append(updated_record)

        else:

            # Keep old business even if missing in latest scraping

            final_records.append(old_record)

    # Add newly discovered businesses

    for key, new_record in new_records.items():

        if key not in old_records:

            for column in MANUAL_COLUMNS:

                new_record[column] = (
                    "New" if column == "Lead Status"
                    else "Pending" if column == "Verification Status"
                    else ""
                )

            final_records.append(new_record)

    final_df = pd.DataFrame(final_records)

else:

    final_df = new_df.copy()

    final_df["Lead Status"] = "New"
    final_df["Contact Method"] = ""
    final_df["Verification Status"] = "Pending"
    final_df["Follow-up Date"] = ""
    final_df["Remarks"] = ""


# --------------------------------
# 9. Final Data Cleanup
# --------------------------------

final_df = final_df.drop(
    columns=["_key"],
    errors="ignore"
)

final_df = final_df.drop_duplicates(
    subset=["OSM Type", "OSM ID"]
)

final_df = final_df.reset_index(drop=True)


# --------------------------------
# 10. Export CSV
# --------------------------------

final_df.to_csv(
    CSV_PATH,
    index=False,
    encoding="utf-8-sig"
)


# --------------------------------
# 11. Export Excel
# --------------------------------

final_df.to_excel(
    EXCEL_PATH,
    index=False,
    sheet_name="Lead Management"
)

workbook = load_workbook(EXCEL_PATH)

sheet = workbook["Lead Management"]


# --------------------------------
# 12. Excel Formatting
# --------------------------------

header_fill = PatternFill(
    fill_type="solid",
    fgColor="1F4E78"
)

header_font = Font(
    bold=True,
    color="FFFFFF",
    size=11
)

for cell in sheet[1]:

    cell.fill = header_fill
    cell.font = header_font

    cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )


sheet.freeze_panes = "A2"
sheet.auto_filter.ref = sheet.dimensions

sheet.row_dimensions[1].height = 30


for column_cells in sheet.columns:

    max_length = 0

    column_letter = column_cells[0].column_letter

    for cell in column_cells:

        if cell.value is not None:

            max_length = max(
                max_length,
                len(str(cell.value))
            )

    sheet.column_dimensions[column_letter].width = min(
        max_length + 4,
        45
    )


for row in sheet.iter_rows(min_row=2):

    for cell in row:

        cell.alignment = Alignment(
            vertical="center",
            wrap_text=True
        )


# --------------------------------
# 13. Dropdown Menus
# --------------------------------

lead_status = DataValidation(
    type="list",
    formula1='"New,Contacted,Interested,Not Interested,Converted"',
    allow_blank=True
)

contact_method = DataValidation(
    type="list",
    formula1='"Phone,Email,Website,WhatsApp"',
    allow_blank=True
)

verification_status = DataValidation(
    type="list",
    formula1='"Pending,Verified,Invalid"',
    allow_blank=True
)

sheet.add_data_validation(lead_status)
sheet.add_data_validation(contact_method)
sheet.add_data_validation(verification_status)


column_positions = {
    cell.value: cell.column_letter
    for cell in sheet[1]
}

last_row = sheet.max_row

lead_status.add(
    f"{column_positions['Lead Status']}2:"
    f"{column_positions['Lead Status']}{last_row}"
)

contact_method.add(
    f"{column_positions['Contact Method']}2:"
    f"{column_positions['Contact Method']}{last_row}"
)

verification_status.add(
    f"{column_positions['Verification Status']}2:"
    f"{column_positions['Verification Status']}{last_row}"
)


# --------------------------------
# 14. Summary Sheet
# --------------------------------

if "Summary" in workbook.sheetnames:

    del workbook["Summary"]

summary = workbook.create_sheet("Summary")

summary["A1"] = "GURUGRAM BUSINESS LEAD REPORT"

summary["A1"].font = Font(
    bold=True,
    size=16,
    color="FFFFFF"
)

summary["A1"].fill = header_fill

summary.merge_cells("A1:B1")


# Get dynamic column references

def get_column_letter(column_name):

    return column_positions[column_name]


phone_col = get_column_letter("Has Phone")
email_col = get_column_letter("Has Email")
website_col = get_column_letter("Has Website")
contact_col = get_column_letter("Contact Available")
status_col = get_column_letter("Lead Status")


summary_data = [

    ["Metric", "Count"],

    ["Total Businesses",
     f"=COUNTA('Lead Management'!A2:A{last_row})"],

    ["Businesses with Phone",
     f'=COUNTIF(\'Lead Management\'!{phone_col}2:{phone_col}{last_row},TRUE)'],

    ["Businesses with Email",
     f'=COUNTIF(\'Lead Management\'!{email_col}2:{email_col}{last_row},TRUE)'],

    ["Businesses with Website",
     f'=COUNTIF(\'Lead Management\'!{website_col}2:{website_col}{last_row},TRUE)'],

    ["Businesses with Contact Details",
     f'=COUNTIF(\'Lead Management\'!{contact_col}2:{contact_col}{last_row},"Yes")'],

    ["New Leads",
     f'=COUNTIF(\'Lead Management\'!{status_col}2:{status_col}{last_row},"New")'],

    ["Contacted Leads",
     f'=COUNTIF(\'Lead Management\'!{status_col}2:{status_col}{last_row},"Contacted")'],

    ["Interested Leads",
     f'=COUNTIF(\'Lead Management\'!{status_col}2:{status_col}{last_row},"Interested")'],

    ["Not Interested Leads",
     f'=COUNTIF(\'Lead Management\'!{status_col}2:{status_col}{last_row},"Not Interested")'],

    ["Converted Leads",
     f'=COUNTIF(\'Lead Management\'!{status_col}2:{status_col}{last_row},"Converted")']

]


for row in summary_data:

    summary.append(row)


for cell in summary[2]:

    cell.fill = header_fill
    cell.font = header_font


summary.column_dimensions["A"].width = 35
summary.column_dimensions["B"].width = 20

summary.freeze_panes = "A3"


# --------------------------------
# 15. Save Workbook
# --------------------------------

workbook.save(EXCEL_PATH)


# --------------------------------
# 16. Final Report
# --------------------------------

total_businesses = len(final_df)

print("\n========== SCRAPING REPORT ==========")

print("Location: Gurugram")

print("New businesses:", new_businesses_count)

print("Updated businesses:", updated_businesses_count)

print("Retained businesses:", retained_businesses_count)

print("Total businesses in Excel:", total_businesses)

print("Businesses with phone:", final_df["Has Phone"].sum())

print("Businesses with email:", final_df["Has Email"].sum())

print("Businesses with website:", final_df["Has Website"].sum())

print(
    "Businesses with contact details:",
    (final_df["Contact Available"] == "Yes").sum()
)

print("\nExcel saved:", EXCEL_PATH)

print("CSV saved:", CSV_PATH)

print("\nLead data preservation completed!")

print("Existing manual information preserved.")

print("Data source: OpenStreetMap")