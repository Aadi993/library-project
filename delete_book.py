

import csv
import os
import openpyxl

CSV_FILE = "books_data.csv"
EXCEL_FILE = "library_inventory.xlsx"
SHEET_NAME = "Inventory"


def delete_from_csv(query):
    if not os.path.exists(CSV_FILE):
        print(f"{CSV_FILE} nahi mili.")
        return []

    with open(CSV_FILE, newline="", encoding="utf-8") as f:
        rows = list(csv.DictReader(f))

    matched = [r for r in rows if query in r["title"].lower()]
    remaining = [r for r in rows if r not in matched]

    if not matched:
        return []

    with open(CSV_FILE, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=["title", "price", "rating"])
        writer.writeheader()
        writer.writerows(remaining)

    return [r["title"] for r in matched]


def delete_from_excel(query):
    if not os.path.exists(EXCEL_FILE):
        print(f"{EXCEL_FILE} nahi mili.")
        return []

    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]

    rows_to_delete = []
    for row_idx in range(2, ws.max_row + 1):
        title = ws.cell(row=row_idx, column=2).value
        if title is None:
            break  
        if query in str(title).lower():
            rows_to_delete.append((row_idx, title))

   
    for row_idx, _ in sorted(rows_to_delete, reverse=True):
        ws.delete_rows(row_idx)

    if rows_to_delete:
        wb.save(EXCEL_FILE)

    return [title for _, title in rows_to_delete]


def main():
    query = input("Kaunsi book delete karni hai (title likho): ").strip().lower()
    if not query:
        print("Kuch type nahi kiya, cancel kar raha hoon.")
        return

    csv_deleted = delete_from_csv(query)
    excel_deleted = delete_from_excel(query)

    if not csv_deleted and not excel_deleted:
        print(f"\n'{query}' naam ki koi book kahi nahi mili, kuch delete nahi hua.")
        return

    print()
    for title in csv_deleted:
        print(f"CSV se delete: {title}")
    for title in excel_deleted:
        print(f"Excel se delete: {title}")
    print(f"\nTotal {len(set(csv_deleted) | set(excel_deleted))} book(s) delete ho gayi.")


if __name__ == "__main__":
    main()