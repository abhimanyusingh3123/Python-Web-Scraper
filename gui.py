import os
import csv
import re
import json
import time
import threading
import tkinter as tk
from tkinter import ttk, messagebox
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook


# ---------------- COLORS ----------------

BG = "#F3F6FB"
NAVY = "#142D4E"
BLUE = "#2878D0"
LIGHT_BLUE = "#E8F1FC"
WHITE = "#FFFFFF"
TEXT = "#26364A"
MUTED = "#718096"
GREEN = "#15966B"
RED = "#D64545"

CSV_FILE = "scraped_data.csv"
EXCEL_FILE = "scraped_data.xlsx"
JSON_FILE = "scraped_data.json"

book_data = []
page_count = 0


# ---------------- MAIN WINDOW ----------------

root = tk.Tk()
root.title("Web Scraper Pro")
root.geometry("950x680")
root.minsize(850, 620)
root.configure(bg=BG)


# ---------------- FUNCTIONS ----------------

def open_csv():
    if os.path.exists(CSV_FILE):
        os.startfile(os.path.abspath(CSV_FILE))
    else:
        messagebox.showerror("Error", "CSV file not found!")



def open_excel():
    if os.path.exists(EXCEL_FILE):
        os.startfile(os.path.abspath(EXCEL_FILE))
    else:
        messagebox.showerror("Error", "Excel file not found!")


def open_json():
    if os.path.exists(JSON_FILE):
        os.startfile(os.path.abspath(JSON_FILE))
    else:
        messagebox.showwarning(
            "File Not Found",
            "Please scrape a website first."
        )

    progress_label.config(
        text=f"Pages scanned: {pages}     |     Books collected: {books}"
    )



def finish_success(total, pages):
    progress_bar.stop()
    progress_bar["value"] = 100

    status_label.config(
        text="Scraping completed successfully",
        fg=GREEN
    )

    progress_label.config(
        text=f"Completed: {pages} page and {total} records"
    )

    books_value.config(text=str(total))
    pages_value.config(text=str(pages))

    start_button.config(state="normal")
    csv_button.config(state="normal")
    excel_button.config(state="normal")
    json_button.config(state="normal")

    messagebox.showinfo(
        "Success",
        f"Scraping completed!\n\n"
        f"Total Records: {total}\n"
        f"Pages Scraped: {pages}\n\n"
        f"CSV, Excel and JSON files saved successfully."
    )



def finish_error(error):
    progress_bar.stop()
    progress_bar["value"] = 0

    status_label.config(
        text="Scraping failed",
        fg=RED
    )

    progress_label.config(text=str(error))
    start_button.config(state="normal")

    messagebox.showerror("Scraping Error", str(error))

def update_progress_percent(current_page, total_pages, total_books):
    percent = int((current_page / total_pages) * 100)

    progress_bar["value"] = percent
    percentage_label.config(text=f"{percent}%")

    books_value.config(text=str(total_books))
    pages_value.config(text=str(current_page))

    status_label.config(
        text=f"Scraping in progress... {percent}%",
        fg=BLUE
    )

    progress_label.config(
        text=f"Page {current_page} of {total_pages}"
    )

def scrape_website(website_url, css_selector=""):
    global book_data, page_count

    book_data = []
    page_count = 0

    headers = {"User-Agent": "Mozilla/5.0"}

    try:
        # Step 1: Connect to website
        root.after(0, lambda: progress_bar.config(value=10))
        root.after(0, lambda: percentage_label.config(text="10%"))

        response = requests.get(
            website_url,
            headers=headers,
            timeout=20
        )
        response.raise_for_status()

        # Step 2: Read website HTML
        root.after(0, lambda: progress_bar.config(value=25))
        root.after(0, lambda: percentage_label.config(text="25%"))

        soup = BeautifulSoup(response.text, "html.parser")

        for element in soup(["script", "style", "noscript"]):
            element.decompose()

        # Step 3: Custom CSS Selector
        if css_selector:
            selected_elements = soup.select(css_selector)

            for element in selected_elements:
                text = element.get_text(" ", strip=True)

                link = element if element.name == "a" else element.find("a", href=True)

                link_url = ""
                if link and link.get("href"):
                    link_url = urljoin(website_url, link["href"])

                if text:
                    book_data.append({
                        "Type": "Custom Data",
                        "Title": text,
                        "URL": link_url
                    })

        # Step 4: Automatic extraction
        else:
            if soup.title:
                book_data.append({
                    "Type": "Page Title",
                    "Title": soup.title.get_text(strip=True),
                    "URL": website_url
                })

            for heading in soup.find_all(["h1", "h2", "h3"]):
                text = heading.get_text(" ", strip=True)

                if text:
                    book_data.append({
                        "Type": heading.name.upper(),
                        "Title": text,
                        "URL": website_url
                    })

            for link in soup.find_all("a", href=True):
                text = link.get_text(" ", strip=True)

                if text:
                    book_data.append({
                        "Type": "Link",
                        "Title": text,
                        "URL": urljoin(website_url, link["href"])
                    })

            for paragraph in soup.find_all("p"):
                text = paragraph.get_text(" ", strip=True)

                if text:
                    book_data.append({
                        "Type": "Paragraph",
                        "Title": text,
                        "URL": website_url
                    })

        if not book_data:
            raise ValueError("No data found. Check URL or CSS Selector.")

        page_count = 1

        # Step 5: Save CSV
        root.after(0, lambda: progress_bar.config(value=40))
        root.after(0, lambda: percentage_label.config(text="40%"))

        fieldnames = ["Type", "Title", "URL"]

        with open(
            CSV_FILE,
            "w",
            newline="",
            encoding="utf-8-sig"
        ) as file:
            writer = csv.DictWriter(file, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(book_data)

        # Step 6: Save Excel
        root.after(0, lambda: progress_bar.config(value=60))
        root.after(0, lambda: percentage_label.config(text="60%"))

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Scraped Data"
        sheet.append(fieldnames)

        for record in book_data:
            sheet.append([
                record["Type"],
                record["Title"],
                record["URL"]
            ])

        workbook.save(EXCEL_FILE)

        # Step 7: Save JSON
        root.after(0, lambda: progress_bar.config(value=80))
        root.after(0, lambda: percentage_label.config(text="80%"))

        with open(JSON_FILE, "w", encoding="utf-8") as file:
            json.dump(book_data, file, indent=4, ensure_ascii=False)

        # Step 8: Complete
        root.after(0, lambda: progress_bar.config(value=100))
        root.after(0, lambda: percentage_label.config(text="100%"))

        root.after(
            0,
            finish_success,
            len(book_data),
            page_count
        )

    except Exception as error:
        root.after(0, finish_error, str(error))





def start_scraping():
    website_url = url_entry.get().strip()
    css_selector = selector_entry.get().strip()

    if not website_url.startswith(("http://", "https://")):
        messagebox.showerror(
            "Invalid URL",
            "Please enter a valid website URL."
        )
        return

    if css_selector == "Leave blank for automatic extraction":
        css_selector = ""

    start_button.config(state="disabled")
    csv_button.config(state="disabled")
    excel_button.config(state="disabled")
    json_button.config(state="disabled")

    status_label.config(
        text="Scraping in progress...",
        fg=BLUE
    )

    progress_label.config(
        text="Connecting to website..."
    )

    books_value.config(text="0")
    pages_value.config(text="0")

    progress_bar["value"] = 0
    percentage_label.config(text="0%")

    thread = threading.Thread(
        target=scrape_website,
        args=(website_url, css_selector),
        daemon=True
    )

    thread.start()


# ---------------- HEADER ----------------

header = tk.Frame(
    root,
    bg=NAVY,
    height=105
)
header.pack(fill="x")
header.pack_propagate(False)

logo = tk.Label(
    header,
    text="WEB",
    font=("Arial", 17, "bold"),
    bg=BLUE,
    fg=WHITE,
    width=5,
    height=2
)
logo.pack(side="left", padx=28, pady=18)

header_text = tk.Frame(header, bg=NAVY)
header_text.pack(side="left", pady=19)

tk.Label(
    header_text,
    text="WEB SCRAPER PRO",
    font=("Arial", 21, "bold"),
    bg=NAVY,
    fg=WHITE
).pack(anchor="w")

tk.Label(
    header_text,
    text="Website Data Extraction & Export Tool",
    font=("Arial", 10),
    bg=NAVY,
    fg="#C5D5E8"
).pack(anchor="w")


# ---------------- MAIN CONTENT ----------------

main = tk.Frame(root, bg=BG)
main.pack(fill="both", expand=True, padx=30, pady=22)

tk.Label(
    main,
    text="Dashboard",
    font=("Arial", 22, "bold"),
    bg=BG,
    fg=TEXT
).pack(anchor="w")

tk.Label(
    main,
    text="Manage your website scraping activities",
    font=("Arial", 10),
    bg=BG,
    fg=MUTED
).pack(anchor="w", pady=(3, 18))


# ---------------- STATISTICS CARDS ----------------

cards = tk.Frame(main, bg=BG)
cards.pack(fill="x", pady=(0, 22))


def create_card(parent, heading, initial, accent):
    card = tk.Frame(
        parent,
        bg=WHITE,
        highlightbackground="#E0E7F0",
        highlightthickness=1
    )

    card.pack(
        side="left",
        fill="both",
        expand=True,
        padx=(0, 12)
    )

    tk.Frame(
        card,
        bg=accent,
        height=4
    ).pack(fill="x")

    tk.Label(
        card,
        text=heading,
        font=("Arial", 10),
        bg=WHITE,
        fg=MUTED
    ).pack(anchor="w", padx=18, pady=(15, 5))

    value = tk.Label(
        card,
        text=initial,
        font=("Arial", 25, "bold"),
        bg=WHITE,
        fg=TEXT
    )
    value.pack(anchor="w", padx=18, pady=(0, 16))

    return value


books_value = create_card(
    cards, "TOTAL RECORDS", "0", BLUE
)

pages_value = create_card(
    cards, "PAGES SCRAPED", "0", GREEN
)

status_value = create_card(
    cards, "APPLICATION", "READY", "#E2A23B"
)


# ---------------- SCRAPER PANEL ----------------

panel = tk.Frame(
    main,
    bg=WHITE,
    highlightbackground="#E0E7F0",
    highlightthickness=1
)
panel.pack(fill="x", pady=(0, 18))

tk.Label(
    panel,
    text="Website Scraper",
    font=("Arial", 15, "bold"),
    bg=WHITE,
    fg=TEXT
).pack(anchor="w", padx=22, pady=(18, 4))

tk.Label(
    panel,
    text="Enter the website URL you want to scrape",
    font=("Arial", 9),
    bg=WHITE,
    fg=MUTED
).pack(anchor="w", padx=22)

url_entry = tk.Entry(
    panel,
    font=("Arial", 11),
    bg="#F7F9FC",
    fg=TEXT,
    relief="flat",
    highlightthickness=1,
    highlightbackground="#D8E1ED",
    highlightcolor=BLUE
)
url_entry.pack(fill="x", padx=22, pady=14, ipady=10)

url_entry.insert(
    0,
    "https://books.toscrape.com/"
)
# ---------------- CSS SELECTOR ----------------

selector_label = tk.Label(
    panel,
    text="Custom CSS Selector (Optional)",
    font=("Arial", 10, "bold"),
    bg=WHITE,
    fg=TEXT
)
selector_label.pack(anchor="w", padx=22, pady=(5, 0))

selector_entry = tk.Entry(
    panel,
    font=("Arial", 11),
    bg="#F7F9FC",
    fg=TEXT,
    relief="flat",
    highlightthickness=1,
    highlightbackground="#D8E1ED",
    highlightcolor=BLUE
)
selector_entry.pack(fill="x", padx=22, pady=(8, 14), ipady=10)

selector_entry.insert(0, "Leave blank for automatic extraction")

# ---------------- BUTTONS ----------------

button_row = tk.Frame(panel, bg=WHITE)
button_row.pack(fill="x", padx=22, pady=(0, 20))

start_button = tk.Button(
    button_row,
    text="START SCRAPING",
    command=start_scraping,
    font=("Arial", 10, "bold"),
    bg=BLUE,
    fg=WHITE,
    activebackground="#1D63AE",
    activeforeground=WHITE,
    relief="flat",
    cursor="hand2",
    padx=22,
    pady=11
)
start_button.pack(side="left")

csv_button = tk.Button(
    button_row,
    text="OPEN CSV",
    command=open_csv,
    font=("Arial", 9, "bold"),
    bg=LIGHT_BLUE,
    fg=BLUE,
    relief="flat",
    cursor="hand2",
    padx=18,
    pady=11,
    state="disabled"
)
csv_button.pack(side="left", padx=10)

excel_button = tk.Button(
    button_row,
    text="OPEN EXCEL",
    command=open_excel,
    font=("Arial", 9, "bold"),
    bg="#E6F5EF",
    fg=GREEN,
    relief="flat",
    cursor="hand2",
    padx=18,
    pady=11,
    state="disabled"
)
excel_button.pack(side="left")
json_button = tk.Button(
    button_row,
    text="OPEN JSON",
    command=open_json,
    font=("Arial", 9, "bold"),
    bg="#FFF3E0",
    fg="#B26A00",
    relief="flat",
    cursor="hand2",
    padx=18,
    pady=11,
    state="disabled"
)
json_button.pack(side="left", padx=10)


# ---------------- PROGRESS SECTION ----------------

progress_panel = tk.Frame(
    main,
    bg=WHITE,
    highlightbackground="#E0E7F0",
    highlightthickness=1
)
progress_panel.pack(fill="x")

tk.Label(
    progress_panel,
    text="Scraping Progress",
    font=("Arial", 12, "bold"),
    bg=WHITE,
    fg=TEXT
).pack(anchor="w", padx=20, pady=(15, 8))

style = ttk.Style()
style.theme_use("clam")

style.configure(
    "Custom.Horizontal.TProgressbar",
    troughcolor="#E7EDF5",
    background=BLUE,
    thickness=15,
    bordercolor=WHITE
)

progress_bar = ttk.Progressbar(
    progress_panel,
    mode="determinate",
    maximum=100,
    length=400,
    style="Custom.Horizontal.TProgressbar"
)
progress_bar.pack(fill="x", padx=20, pady=5)

status_label = tk.Label(
    progress_panel,
    text="Ready to start scraping",
    font=("Arial", 10, "bold"),
    bg=WHITE,
    fg=GREEN
)
status_label.pack(anchor="w", padx=20, pady=(10, 2))

progress_label = tk.Label(
    progress_panel,
    text="Your scraping results will appear here",
    font=("Arial", 9),
    bg=WHITE,
    fg=MUTED
)
progress_label.pack(anchor="w", padx=20, pady=(2, 16))
percentage_label = tk.Label(
    progress_panel,
    text="0%",
    font=("Arial", 12, "bold"),
    bg=WHITE,
    fg=BLUE
)
percentage_label.pack(anchor="e", padx=20, pady=(0, 10))


# ---------------- FOOTER ----------------

footer = tk.Label(
    root,
    text="WEB SCRAPER PRO  |  CSV, EXCEL & JSON EXPORT  |  Python Project",
    font=("Arial", 9),
    bg=NAVY,
    fg="#D5E2F1",
    pady=12
)
footer.pack(fill="x")


# ---------------- RUN APPLICATION ----------------

root.mainloop()