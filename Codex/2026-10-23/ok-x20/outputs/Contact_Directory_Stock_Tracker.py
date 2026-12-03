"""Contact Directory & Stock Tracker - Python IT Workshop project.

Records are nested dictionaries persisted to a local JSON file.
"""
import json
from pathlib import Path

DATA_FILE = Path(__file__).with_name("contact_stock_data.json")


def starter_data():
    return {
        "contacts": {
            "riya.sharma@example.com": {"name": "Riya Sharma", "phone": "+91-90000-10001", "category": "Supplier"},
            "arjun.sen@example.com": {"name": "Arjun Sen", "phone": "+91-90000-10002", "category": "Customer"},
        },
        "products": {
            "PEN-001": {"name": "Blue Ball Pen", "price": 10.0, "quantity": 40, "reorder_level": 15},
            "NOTE-010": {"name": "A4 Notebook", "price": 55.0, "quantity": 12, "reorder_level": 10},
            "USB-016": {"name": "16 GB USB Drive", "price": 450.0, "quantity": 4, "reorder_level": 5},
        },
    }


def load_data():
    """Load saved dictionaries or use starter data on the first run."""
    try:
        with DATA_FILE.open("r", encoding="utf-8") as file:
            data = json.load(file)
        if not isinstance(data.get("contacts"), dict) or not isinstance(data.get("products"), dict):
            raise ValueError("Saved data must contain contact and product dictionaries.")
        return data
    except FileNotFoundError:
        return starter_data()
    except (json.JSONDecodeError, ValueError) as error:
        print(f"Saved data could not be read ({error}). Starting with sample records.")
        return starter_data()


def save_data(data):
    with DATA_FILE.open("w", encoding="utf-8") as file:
        json.dump(data, file, indent=2, ensure_ascii=False)


def read_nonempty(prompt):
    while True:
        value = input(prompt).strip()
        if value:
            return value
        print("This field cannot be blank.")


def read_nonnegative_int(prompt):
    while True:
        try:
            value = int(input(prompt).strip())
            if value >= 0:
                return value
        except ValueError:
            pass
        print("Enter a whole number greater than or equal to zero.")


def read_price(prompt):
    while True:
        try:
            value = float(input(prompt).strip())
            if value >= 0:
                return round(value, 2)
        except ValueError:
            pass
        print("Enter a valid price greater than or equal to zero.")


def show_contacts(data):
    contacts = data.get("contacts", {})
    if not contacts:
        print("No contacts are stored.")
        return
    print("\nCONTACT DIRECTORY")
    print(f"{'NAME':<22} {'PHONE':<18} {'CATEGORY':<14} EMAIL")
    for email, record in contacts.items():
        print(f"{record.get('name',''):<22} {record.get('phone',''):<18} {record.get('category',''):<14} {email}")


def add_contact(data):
    contacts = data.setdefault("contacts", {})
    email = read_nonempty("Email (unique ID): ").casefold()
    if email in contacts:
        print("A contact with that email already exists.")
        return
    contacts[email] = {"name": read_nonempty("Name: "), "phone": read_nonempty("Phone: "),
                       "category": read_nonempty("Category (customer/supplier/other): ")}
    save_data(data)
    print("Contact added and saved.")


def search_contact(data):
    email = input("Email to search: ").strip().casefold()
    record = data.get("contacts", {}).get(email)
    if record is None:
        print("Contact not found.")
    else:
        print(f"Found: {record.get('name')} | {record.get('phone')} | {record.get('category')} | {email}")


def update_contact(data):
    email = input("Email of contact to update: ").strip().casefold()
    record = data.get("contacts", {}).get(email)
    if record is None:
        print("Contact not found.")
        return
    name = input(f"Name [{record.get('name','')}]: ").strip()
    phone = input(f"Phone [{record.get('phone','')}]: ").strip()
    category = input(f"Category [{record.get('category','')}]: ").strip()
    changes = {key: value for key, value in (("name", name), ("phone", phone), ("category", category)) if value}
    record.update(changes)
    save_data(data)
    print("Contact updated and saved.")


def delete_contact(data):
    email = input("Email of contact to delete: ").strip().casefold()
    removed = data.get("contacts", {}).pop(email, None)
    if removed is None:
        print("Contact not found.")
    else:
        save_data(data)
        print(f"Deleted contact: {removed.get('name')}.")


def show_products(data):
    products = data.get("products", {})
    if not products:
        print("No products are stored.")
        return
    print("\nSTOCK REGISTER")
    print(f"{'SKU':<12} {'PRODUCT':<22} {'PRICE':>10} {'QTY':>7} {'REORDER':>9} {'VALUE':>11} STATUS")
    for sku, item in products.items():
        value = item.get("price", 0) * item.get("quantity", 0)
        status = "LOW STOCK" if item.get("quantity", 0) <= item.get("reorder_level", 0) else "OK"
        row = (f"{sku:<12} {item.get('name',''):<22} {item.get('price',0):>10.2f} "
               f"{item.get('quantity',0):>7} {item.get('reorder_level',0):>9} {value:>11.2f} {status}")
        print(row)
    total = sum(item.get("price", 0) * item.get("quantity", 0) for item in products.values())
    print(f"Inventory value: Rs. {total:.2f}")


def add_product(data):
    products = data.setdefault("products", {})
    sku = read_nonempty("SKU (unique product ID): ").upper()
    if sku in products:
        print("A product with that SKU already exists.")
        return
    products[sku] = {"name": read_nonempty("Product name: "), "price": read_price("Unit price (Rs.): "),
                     "quantity": read_nonnegative_int("Opening quantity: "),
                     "reorder_level": read_nonnegative_int("Reorder level: ")}
    save_data(data)
    print("Product added and saved.")


def update_product(data):
    sku = input("SKU of product to update: ").strip().upper()
    item = data.get("products", {}).get(sku)
    if item is None:
        print("Product not found.")
        return
    name = input(f"Name [{item.get('name','')}]: ").strip()
    price_text = input(f"Unit price [{item.get('price',0):.2f}]: ").strip()
    level_text = input(f"Reorder level [{item.get('reorder_level',0)}]: ").strip()
    changes = {}
    try:
        if name:
            changes["name"] = name
        if price_text:
            price = float(price_text)
            if price < 0:
                raise ValueError
            changes["price"] = round(price, 2)
        if level_text:
            level = int(level_text)
            if level < 0:
                raise ValueError
            changes["reorder_level"] = level
    except ValueError:
        print("Invalid numeric value; no changes were saved.")
        return
    item.update(changes)
    save_data(data)
    print("Product details updated and saved.")


def adjust_stock(data):
    sku = input("SKU to adjust: ").strip().upper()
    item = data.get("products", {}).get(sku)
    if item is None:
        print("Product not found.")
        return
    try:
        change = int(input("Quantity change (use a minus sign for a sale): ").strip())
    except ValueError:
        print("Enter a whole-number quantity change.")
        return
    new_quantity = item.get("quantity", 0) + change
    if new_quantity < 0:
        print("Adjustment rejected: stock cannot become negative.")
        return
    item["quantity"] = new_quantity
    save_data(data)
    print(f"Stock updated: {item.get('name')} now has {new_quantity} units.")


def low_stock_report(data):
    low_items = [(sku, item) for sku, item in data.get("products", {}).items()
                 if item.get("quantity", 0) <= item.get("reorder_level", 0)]
    print("\nLOW-STOCK REPORT")
    if not low_items:
        print("No products are at or below their reorder level.")
        return
    for sku, item in low_items:
        print(f"{sku}: {item.get('name')} - {item.get('quantity')} units (reorder at {item.get('reorder_level')})")


def submenu(title, options):
    print(f"\n{title}")
    for key, label in options:
        print(f"{key}. {label}")


def main():
    data = load_data()
    print("CONTACT DIRECTORY & STOCK TRACKER")
    print("Python console application | local JSON storage")
    while True:
        submenu("MAIN MENU", [("1", "Contact directory"), ("2", "Stock tracker"), ("0", "Save and exit")])
        choice = input("Choose an option: ").strip()
        if choice == "1":
            while True:
                submenu("CONTACTS", [("1", "List contacts"), ("2", "Add contact"), ("3", "Search contact"),
                                      ("4", "Update contact"), ("5", "Delete contact"), ("0", "Back")])
                action = input("Choose an option: ").strip()
                actions = {"1": show_contacts, "2": add_contact, "3": search_contact,
                           "4": update_contact, "5": delete_contact}
                if action == "0":
                    break
                if action in actions:
                    actions[action](data)
                else:
                    print("Invalid choice; select 0 to 5.")
        elif choice == "2":
            while True:
                submenu("STOCK TRACKER", [("1", "List products"), ("2", "Add product"), ("3", "Update product details"),
                                          ("4", "Adjust stock quantity"), ("5", "Low-stock report"), ("0", "Back")])
                action = input("Choose an option: ").strip()
                actions = {"1": show_products, "2": add_product, "3": update_product,
                           "4": adjust_stock, "5": low_stock_report}
                if action == "0":
                    break
                if action in actions:
                    actions[action](data)
                else:
                    print("Invalid choice; select 0 to 5.")
        elif choice == "0":
            save_data(data)
            print("Data saved. Thank you for using the tracker.")
            break
        else:
            print("Invalid choice; select 0, 1, or 2.")


if __name__ == "__main__":
    main()
