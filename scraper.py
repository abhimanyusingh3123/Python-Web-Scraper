from openpyxl import Workbook
import requests
from bs4 import BeautifulSoup
import csv
import re
import time
from urllib.parse import urljoin

url = "https://books.toscrape.com/"

headers = {
    "User-Agent": "Mozilla/5.0"
}

book_data = []

print("Web Scraper Started...")

try:
    while url:
        print("Scraping:", url)

        response = requests.get(
            url,
            headers=headers,
            timeout=20
        )
        response.raise_for_status()

        soup = BeautifulSoup(response.text, "html.parser")

        books = soup.find_all("article", class_="product_pod")

        for book in books:
            title = book.h3.a["title"]

            price_text = book.find(
                "p", class_="price_color"
            ).get_text(strip=True)

            price_gbp = float(
                re.sub(r"[^0-9.]", "", price_text)
            )

            price_inr = f"₹{price_gbp * 120:.2f}"

            availability = book.find(
                "p", class_="instock availability"
            ).get_text(strip=True)

            book_data.append({
                "Title": title,
                "Price": price_inr,
                "Availability": availability
            })

        next_page = soup.find("li", class_="next")

        if next_page:
            next_link = next_page.a["href"]
            url = urljoin(url, next_link)
        else:
            url = None

        time.sleep(0.5)

    with open(
        "books_data.csv",
        "w",
        newline="",
        encoding="utf-8-sig"
    ) as file:

        writer = csv.DictWriter(
            file,
            fieldnames=[
                "Title",
                "Price",
                "Availability"
            ]
        )

        writer.writeheader()
        writer.writerows(book_data)

    print("\nScraping Completed!")
    print("Total Books Found:", len(book_data))
    print("Data saved in books_data.csv")
        # Excel file save
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Books Data"

    sheet.append(["Title", "Price", "Availability"])

    for book in book_data:
        sheet.append([
            book["Title"],
            book["Price"],
            book["Availability"]
        ])

    workbook.save("books_data.xlsx")

    print("Excel file saved in books_data.xlsx")

except requests.RequestException as error:
    print("Website connection error:", error)

except Exception as error:
    print("Error:", error)
