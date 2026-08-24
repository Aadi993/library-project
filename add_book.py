

import csv
import os

CSV_FILE = "books_data.csv"


def add_book(title, price, rating):
    file_exists = os.path.exists(CSV_FILE)

    with open(CSV_FILE, "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        if not file_exists:
            writer.writerow(["title", "price", "rating"])
        writer.writerow([title, price, rating])

    print(f"'{title}' add ho gayi books_data.csv mein.")


if __name__ == "__main__":
    title = input("Book ka title: ")
    price = input("Price: ")
    rating = input("Rating (One/Two/Three/Four/Five): ")
    add_book(title, price, rating)