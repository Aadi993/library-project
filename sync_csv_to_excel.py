
import csv
import openpyxl

CSV_FILE = "books_data.csv"
EXCEL_FILE = "library_inventory.xlsx"
SHEET_NAME = "Inventory"

HEADERS = [
    "Book ID", "Title", "Author", "Category",
    "Total Quantity", "Available Quantity", "Shelf Location",
    "Price", "Rating",
]


def load_csv_books():
    books = {}
    with open(CSV_FILE, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            books[row["title"].strip()] = {
                "price": row["price"],
                "rating": row["rating"],
            }
    return books


def main():
    csv_books = load_csv_books()

    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]

    
    header_cells = [c.value for c in ws[1]]
    if "Price" not in header_cells:
        ws.cell(row=1, column=8, value="Price")
    if "Rating" not in header_cells:
        ws.cell(row=1, column=9, value="Rating")

    
    existing_titles = {}
    last_data_row = 1
    max_book_id = 0
    for row_idx in range(2, ws.max_row + 1):
        title = ws.cell(row=row_idx, column=2).value
        if title is None:
            break
        existing_titles[str(title).strip()] = row_idx
        book_id = ws.cell(row=row_idx, column=1).value
        if isinstance(book_id, int):
            max_book_id = max(max_book_id, book_id)
        last_data_row = row_idx

    
    for title, row_idx in existing_titles.items():
        if title in csv_books:
            ws.cell(row=row_idx, column=8, value=float(csv_books[title]["price"]))
            ws.cell(row=row_idx, column=9, value=csv_books[title]["rating"])

    
    new_titles = [t for t in csv_books if t not in existing_titles]

    if new_titles:
        ws.insert_rows(last_data_row + 1, amount=len(new_titles))
        next_book_id = max_book_id + 1
        for offset, title in enumerate(new_titles):
            row_idx = last_data_row + 1 + offset
            info = csv_books[title]
            ws.cell(row=row_idx, column=1, value=next_book_id)
            ws.cell(row=row_idx, column=2, value=title)
            ws.cell(row=row_idx, column=3, value="")  
            ws.cell(row=row_idx, column=4, value="")   
            ws.cell(row=row_idx, column=5, value=1)    
            ws.cell(row=row_idx, column=6, value=1)    
            ws.cell(row=row_idx, column=7, value="")   
            ws.cell(row=row_idx, column=8, value=float(info["price"]))
            ws.cell(row=row_idx, column=9, value=info["rating"])
            next_book_id += 1

    wb.save(EXCEL_FILE)

    print(f"{len(new_titles)} nayi book(s) Excel mein add ho gayi.")
    if new_titles:
        print("Yaad rakhna: naye rows mein Author, Category, Shelf Location khaali hain -- Excel kholke manually bhar do.")
    total_books = len(existing_titles) + len(new_titles)
    print(f"Ab total {total_books} books Excel mein hain.")


if __name__ == "__main__":
    main()