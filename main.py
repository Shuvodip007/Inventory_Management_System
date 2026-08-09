import os
from openpyxl import Workbook, load_workbook

if os.path.exists("inventory.xlsx"):
    workbook = load_workbook("inventory.xlsx")
    sheet = workbook.active
else:
    workbook = Workbook()
    sheet = workbook.active

    sheet.append([
        "Product ID",
        "Product Name",
        "Category",
        "Quantity",
        "Price",
        "Supplier"
    ])

    workbook.save("inventory.xlsx")

def add_product():

    try:
        product_id = int(input("Enter Product ID: "))

        # Check duplicate Product ID
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if row[0] == product_id:
                print("Product ID already exists!")
                return

        product_name = input("Enter Product Name: ").strip()

        if product_name == "":
            print("Product Name cannot be empty!")
            return

        category = input("Enter Category: ").strip()

        if category == "":
            print("Category cannot be empty!")
            return

        quantity = int(input("Enter Quantity: "))

        if quantity < 0:
            print("Quantity cannot be negative!")
            return

        price = float(input("Enter Price: "))

        if price < 0:
            print("Price cannot be negative!")
            return

        supplier = input("Enter Supplier: ").strip()

        if supplier == "":
            print("Supplier cannot be empty!")
            return

        sheet.append([
            product_id,
            product_name,
            category,
            quantity,
            price,
            supplier
        ])

        workbook.save("inventory.xlsx")

        print("Product Added Successfully!")

    except ValueError:
        print("Invalid Input! Please enter the correct data type.")


def view_products():

    print("\n==================== ALL PRODUCTS ====================")

    print(
        f"{'ID':<10}"
        f"{'Product Name':<20}"
        f"{'Category':<15}"
        f"{'Quantity':<10}"
        f"{'Price':<12}"
        f"{'Supplier':<20}"
    )

    print("-" * 87)

    for row in sheet.iter_rows(min_row=2, values_only=True):

        print(
            f"{str(row[0]):<10}"
            f"{str(row[1]):<20}"
            f"{str(row[2]):<15}"
            f"{str(row[3]):<10}"
            f"₹{str(row[4]):<11}"
            f"{str(row[5]):<20}"
        )

    print("=" * 87)

def search_product():

    try:
        product_id = int(input("Enter Product ID to Search: "))

        found = False

        for row in sheet.iter_rows(min_row=2, values_only=True):

            if row[0] == product_id:

                print("\n========== PRODUCT FOUND ==========")
                print(f"Product ID: {row[0]}")
                print(f"Product Name: {row[1]}")
                print(f"Category: {row[2]}")
                print(f"Quantity: {row[3]}")
                print(f"Price: ₹{row[4]}")
                print(f"Supplier: {row[5]}")

                found = True
                break

        if not found:
            print("Product Not Found!")

    except ValueError:
        print("Invalid Product ID! Please enter a number.")

def update_product():

    try:
        product_id = int(input("Enter Product ID to Update: "))

        found = False

        for row in sheet.iter_rows(min_row=2):

            if row[0].value == product_id:

                found = True

                print("\n========== CURRENT DETAILS ==========")
                print(f"Product ID: {row[0].value}")
                print(f"Product Name: {row[1].value}")
                print(f"Category: {row[2].value}")
                print(f"Quantity: {row[3].value}")
                print(f"Price: ₹{row[4].value}")
                print(f"Supplier: {row[5].value}")

                print("\n========== ENTER NEW DETAILS ==========")

                new_name = input("Enter Product Name: ").strip()

                if new_name == "":
                    print("Product Name cannot be empty!")
                    return

                new_category = input("Enter Category: ").strip()

                if new_category == "":
                    print("Category cannot be empty!")
                    return

                new_quantity = int(input("Enter Quantity: "))

                if new_quantity < 0:
                    print("Quantity cannot be negative!")
                    return

                new_price = float(input("Enter Price: "))

                if new_price < 0:
                    print("Price cannot be negative!")
                    return

                new_supplier = input("Enter Supplier: ").strip()

                if new_supplier == "":
                    print("Supplier cannot be empty!")
                    return

                row[1].value = new_name
                row[2].value = new_category
                row[3].value = new_quantity
                row[4].value = new_price
                row[5].value = new_supplier

                workbook.save("inventory.xlsx")

                print("\nProduct Updated Successfully!")

                break

        if not found:
            print("Product Not Found!")

    except ValueError:
        print("Invalid Input! Please enter the correct data.")

def delete_product():

    try:
        product_id = int(input("Enter Product ID to Delete: "))

        found = False

        for row in sheet.iter_rows(min_row=2):

            if row[0].value == product_id:

                print("\n========== PRODUCT FOUND ==========")
                print(f"Product ID: {row[0].value}")
                print(f"Product Name: {row[1].value}")
                print(f"Category: {row[2].value}")
                print(f"Quantity: {row[3].value}")
                print(f"Price: ₹{row[4].value}")
                print(f"Supplier: {row[5].value}")

                choice = input(
                    "\nAre you sure you want to delete this product? (y/n): "
                )

                if choice.lower() == "y":

                    sheet.delete_rows(row[0].row, 1)

                    workbook.save("inventory.xlsx")

                    print("Product Deleted Successfully!")

                elif choice.lower() == "n":

                    print("Delete Cancelled.")

                else:

                    print("Invalid choice! Delete Cancelled.")

                found = True
                break

        if not found:
            print("Product Not Found!")

    except ValueError:
        print("Invalid Product ID! Please enter a number.")

def low_stock_alert():

    found = False

    print("\n========== LOW STOCK ALERT ==========")

    for row in sheet.iter_rows(min_row=2, values_only=True):

        if row[3] <= 10:

            print(
                f"ID: {row[0]} | "
                f"Product: {row[1]} | "
                f"Quantity: {row[3]}"
            )

            found = True

    if not found:
        print("No Low Stock Products!")

def sell_product():

    try:
        product_id = int(input("Enter Product ID: "))
        sell_quantity = int(input("Enter Quantity Sold: "))

        if sell_quantity <= 0:
            print("Selling quantity must be greater than 0!")
            return

        found = False

        for row in sheet.iter_rows(min_row=2):

            if row[0].value == product_id:

                found = True

                current_quantity = row[3].value

                if sell_quantity > current_quantity:
                    print("Not enough stock available!")
                    print(f"Available Quantity: {current_quantity}")
                    return

                new_quantity = current_quantity - sell_quantity

                row[3].value = new_quantity

                workbook.save("inventory.xlsx")

                print("\nProduct Sold Successfully!")
                print(f"Product: {row[1].value}")
                print(f"Quantity Sold: {sell_quantity}")
                print(f"Remaining Quantity: {new_quantity}")

                break

        if not found:
            print("Product Not Found!")

    except ValueError:
        print("Invalid Input! Please enter numbers only.")

def restock_product():

    try:
        product_id = int(input("Enter Product ID: "))
        restock_quantity = int(input("Enter Quantity to Add: "))

        if restock_quantity <= 0:
            print("Restock quantity must be greater than 0!")
            return

        found = False

        for row in sheet.iter_rows(min_row=2):

            if row[0].value == product_id:

                found = True

                current_quantity = row[3].value
                new_quantity = current_quantity + restock_quantity

                row[3].value = new_quantity

                workbook.save("inventory.xlsx")

                print("\nProduct Restocked Successfully!")
                print(f"Product: {row[1].value}")
                print(f"Quantity Added: {restock_quantity}")
                print(f"New Quantity: {new_quantity}")

                break

        if not found:
            print("Product Not Found!")

    except ValueError:
        print("Invalid Input! Please enter numbers only.")

def total_inventory_value():

    total_value = 0

    for row in sheet.iter_rows(min_row=2, values_only=True):

        quantity = row[3]
        price = row[4]

        total_value = total_value + (quantity * price)

    print("\n========== INVENTORY VALUE ==========")
    print(f"Total Inventory Value: ₹{total_value:.2f}")

while True:

    print("\n")
    print("=" * 50)
    print("          INVENTORY MANAGEMENT SYSTEM")
    print("=" * 50)

    print("1.  Add Product")
    print("2.  View Products")
    print("3.  Search Product")
    print("4.  Update Product")
    print("5.  Delete Product")
    print("6.  Sell Product")
    print("7.  Restock Product")
    print("8.  Low Stock Alert")
    print("9.  Total Inventory Value")
    print("10. Exit")

    print("=" * 50)

    choice = input("Enter Your Choice: ")

    if choice == "1":
        add_product()

    elif choice == "2":
        view_products()

    elif choice == "3":
        search_product()

    elif choice == "4":
        update_product()

    elif choice == "5":
        delete_product()

    elif choice == "6":
        sell_product()

    elif choice == "7":
        restock_product()

    elif choice == "8":
        low_stock_alert()

    elif choice == "9":
        total_inventory_value()

    elif choice == "10":
        print("\nThank You for using Inventory Management System!")
        break

    else:
        print("\nInvalid Choice! Please try again.")