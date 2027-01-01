import requests
from bs4 import BeautifulSoup
import pandas as pd

url = "https://books.toscrape.com/"

print("Connecting to website...")

response = requests.get(url, timeout=15)

if response.status_code == 200:

    print("Website connected successfully!")

    soup = BeautifulSoup(response.text, "html.parser")

    products = soup.find_all("article", class_="product_pod")

    data = []

    for product in products:

        name = product.h3.a["title"]
        price = product.find("p", class_="price_color").text

        data.append({
            "Business Name": name,
            "Price": price
        })

    # Convert into DataFrame
    df = pd.DataFrame(data)

    # Remove duplicate records
    df = df.drop_duplicates()

    # Remove empty records
    df = df.dropna()

    # Clean price column
    df["Price"] = (
    df["Price"]
    .str.replace("Â", "", regex=False)
    .str.replace("£", "", regex=False)
    .str.strip()
    )

    df["Price"] = pd.to_numeric(df["Price"])

    # Sort data
    df = df.sort_values(by="Price", ascending=False)

    # Export CSV and Excel
    df.to_csv("business_leads.csv", index=False)
    df.to_excel("business_leads.xlsx", index=False)

    # Display summary
    print("\n========== SCRAPING REPORT ==========")

    print("Total Records:", len(df))
    print("Duplicate Records Removed: Yes")
    print("Empty Values Removed: Yes")

    print("\nTop 5 Records:")
    print(df.head())

    print("\nFiles exported successfully!")

else:
    print("Website connection failed:", response.status_code)