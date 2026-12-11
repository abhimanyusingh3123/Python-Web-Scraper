
import requests
from bs4 import BeautifulSoup
from urllib.parse import urljoin
from openpyxl import Workbook
import csv
import json
import re


HEADERS = {
    "User-Agent": "Mozilla/5.0"
}


def scrape_website(url, selector=""):
    response = requests.get(
        url,
        headers=HEADERS,
        timeout=20
    )
    response.raise_for_status()

    soup = BeautifulSoup(
        response.text,
        "html.parser"
    )

    results = []

    # Remove unnecessary elements
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()

    # Custom CSS selector mode
    if selector:
        elements = soup.select(selector)

        for element in elements:
            results.append({
                "Type": "Custom Data",
                "Title": element.get_text(" ", strip=True),
                "URL": ""
            })

    # Automatic extraction mode
    else:
        # Page title
        if soup.title:
            results.append({
                "Type": "Page Title",
                "Title": soup.title.get_text(strip=True),
                "URL": url
            })

        # Headings
        for heading in soup.find_all(
            ["h1", "h2", "h3"]
        ):
            text = heading.get_text(" ", strip=True)

            if text:
                results.append({
                    "Type": heading.name.upper(),
                    "Title": text,
                    "URL": url
                })

        # Links
        for link in soup.find_all("a", href=True):
            text = link.get_text(" ", strip=True)
            link_url = urljoin(url, link["href"])

            if text:
                results.append({
                    "Type": "Link",
                    "Title": text,
                    "URL": link_url
                })

        # Paragraphs
        for paragraph in soup.find_all("p"):
            text = paragraph.get_text(" ", strip=True)

            if text:
                results.append({
                    "Type": "Paragraph",
                    "Title": text,
                    "URL": url
                })

    return results


def save_files(data):
    if not data:
        print("No data found.")
        return

    # CSV
    with open(
        "scraped_data.csv",
        "w",
        newline="",
        encoding="utf-8-sig"
    ) as file:
        writer = csv.DictWriter(
            file,
            fieldnames=["Type", "Title", "URL"]
        )
        writer.writeheader()
        writer.writerows(data)

    # Excel
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Scraped Data"

    sheet.append(["Type", "Title", "URL"])

    for item in data:
        sheet.append([
            item["Type"],
            item["Title"],
            item["URL"]
        ])

    workbook.save("scraped_data.xlsx")

    # JSON
    with open(
        "scraped_data.json",
        "w",
        encoding="utf-8"
    ) as file:
        json.dump(
            data,
            file,
            indent=4,
            ensure_ascii=False
        )

    print("\nFiles saved successfully!")
    print("CSV: scraped_data.csv")
    print("Excel: scraped_data.xlsx")
    print("JSON: scraped_data.json")


if __name__ == "__main__":

    print("=" * 40)
    print("MULTI-PURPOSE WEB SCRAPER")
    print("=" * 40)

    website_url = input(
        "\nEnter website URL: "
    ).strip()

    selector = input(
        "Enter CSS selector (leave blank for automatic extraction): "
    ).strip()

    try:
        print("\nScraping started...")

        data = scrape_website(
            website_url,
            selector
        )

        print("Scraping completed!")
        print("Total records:", len(data))

        save_files(data)

    except requests.RequestException as error:
        print("Website connection error:", error)

    except Exception as error:
        print("Error:", error)
