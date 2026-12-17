import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import Workbook, load_workbook
import os

FILE_NAME = "restaurant_billing.xlsx"

HEADERS = [
    "Customer Name",
    "Food Item",
    "Quantity",
    "Price",
    "Total Bill"
]


# Create Excel File
def create_excel():
    if not os.path.exists(FILE_NAME):
        wb = Workbook()
        ws = wb.active
        ws.title = "Billing Records"
        ws.append(HEADERS)
        wb.save(FILE_NAME)


# Add Record
def add_record():
    name = entry_name.get()
    item = entry_item.get()
    quantity = entry_quantity.get()
    price = entry_price.get()

    if not name or not item or not quantity or not price:
        messagebox.showerror("Error", "Please fill all fields")
        return

    try:
        quantity = int(quantity)
        price = float(price)

        if quantity <= 0 or price < 0:
            messagebox.showerror(
                "Error", "Quantity must be positive and price cannot be negative"
            )
            return

        total = quantity * price

    except ValueError:
        messagebox.showerror(
            "Error", "Quantity must be an integer and price must be numeric"
        )
        return

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    ws.append([name, item, quantity, price, total])
    wb.save(FILE_NAME)

    messagebox.showinfo(
        "Success", f"Record Added Successfully!\nTotal Bill: ₹{total:.2f}"
    )

    clear_fields()
    view_records()


def view_records():
    for row in tree.get_children():
        tree.delete(row)

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is not None:
            tree.insert("", tk.END, values=row)


def search_record():
    search_name = entry_name.get().strip().lower()

    if not search_name:
        messagebox.showwarning(
            "Warning", "Enter customer name to search"
        )
        return

    for row in tree.get_children():
        tree.delete(row)

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    found = False

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and search_name in str(row[0]).lower():
            tree.insert("", tk.END, values=row)
            found = True

    if not found:
        messagebox.showinfo("Search", "Record Not Found")



def select_record(event):
    selected = tree.focus()

    if selected:
        values = tree.item(selected, "values")

        entry_name.delete(0, tk.END)
        entry_name.insert(0, values[0])

        entry_item.delete(0, tk.END)
        entry_item.insert(0, values[1])

        entry_quantity.delete(0, tk.END)
        entry_quantity.insert(0, values[2])

        entry_price.delete(0, tk.END)
        entry_price.insert(0, values[3])


def update_record():
    selected = tree.focus()

    if not selected:
        messagebox.showwarning(
            "Warning", "Select a record to update"
        )
        return

    name = entry_name.get()
    item = entry_item.get()
    quantity = entry_quantity.get()
    price = entry_price.get()

    if not name or not item or not quantity or not price:
        messagebox.showerror("Error", "Please fill all fields")
        return

    try:
        quantity = int(quantity)
        price = float(price)

        if quantity <= 0 or price < 0:
            messagebox.showerror(
                "Error", "Quantity must be positive and price cannot be negative"
            )
            return

        total = quantity * price

    except ValueError:
        messagebox.showerror(
            "Error", "Enter valid quantity and price"
        )
        return

    selected_values = tree.item(selected, "values")

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    for row in range(2, ws.max_row + 1):
        if (
            str(ws.cell(row, 1).value) == str(selected_values[0])
            and str(ws.cell(row, 2).value) == str(selected_values[1])
            and str(ws.cell(row, 3).value) == str(selected_values[2])
            and str(ws.cell(row, 4).value) == str(selected_values[3])
            and str(ws.cell(row, 5).value) == str(selected_values[4])
        ):
            ws.cell(row, 1).value = name
            ws.cell(row, 2).value = item
            ws.cell(row, 3).value = quantity
            ws.cell(row, 4).value = price
            ws.cell(row, 5).value = total
            break

    wb.save(FILE_NAME)

    messagebox.showinfo("Success", "Record Updated Successfully")

    clear_fields()
    view_records()



def delete_record():
    selected = tree.focus()

    if not selected:
        messagebox.showwarning(
            "Warning", "Select a record to delete"
        )
        return

    confirm = messagebox.askyesno(
        "Confirm", "Do you want to delete this record?"
    )

    if not confirm:
        return

    selected_values = tree.item(selected, "values")

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    for row in range(2, ws.max_row + 1):
        if (
            str(ws.cell(row, 1).value) == str(selected_values[0])
            and str(ws.cell(row, 2).value) == str(selected_values[1])
            and str(ws.cell(row, 3).value) == str(selected_values[2])
            and str(ws.cell(row, 4).value) == str(selected_values[3])
            and str(ws.cell(row, 5).value) == str(selected_values[4])
        ):
            ws.delete_rows(row, 1)
            break

    wb.save(FILE_NAME)

    messagebox.showinfo("Success", "Record Deleted Successfully")

    clear_fields()
    view_records()



def clear_fields():
    entry_name.delete(0, tk.END)
    entry_item.delete(0, tk.END)
    entry_quantity.delete(0, tk.END)
    entry_price.delete(0, tk.END)


create_excel()

root = tk.Tk()
root.title("Restaurant Billing System")
root.geometry("950x600")
root.configure(bg="#E8F0F8")

title = tk.Label(
    root,
    text="RESTAURANT BILLING SYSTEM",
    font=("Arial", 22, "bold"),
    bg="#E8F0F8",
    fg="#1A237E"
)
title.pack(pady=15)

 
frame = tk.Frame(root, bg="#E8F0F8")
frame.pack(pady=10)

tk.Label(frame, text="Customer Name", font=("Arial", 12),
         bg="#E8F0F8").grid(row=0, column=0, padx=10, pady=8)

entry_name = tk.Entry(frame, font=("Arial", 12), width=25)
entry_name.grid(row=0, column=1, padx=10, pady=8)

tk.Label(frame, text="Food Item", font=("Arial", 12),
         bg="#E8F0F8").grid(row=1, column=0, padx=10, pady=8)

entry_item = tk.Entry(frame, font=("Arial", 12), width=25)
entry_item.grid(row=1, column=1, padx=10, pady=8)

tk.Label(frame, text="Quantity", font=("Arial", 12),
         bg="#E8F0F8").grid(row=2, column=0, padx=10, pady=8)

entry_quantity = tk.Entry(frame, font=("Arial", 12), width=25)
entry_quantity.grid(row=2, column=1, padx=10, pady=8)

tk.Label(frame, text="Price (₹)", font=("Arial", 12),
         bg="#E8F0F8").grid(row=3, column=0, padx=10, pady=8)

entry_price = tk.Entry(frame, font=("Arial", 12), width=25)
entry_price.grid(row=3, column=1, padx=10, pady=8)


button_frame = tk.Frame(root, bg="#E8F0F8")
button_frame.pack(pady=15)

tk.Button(button_frame, text="Add Record",
          command=add_record, width=14,
          bg="#4CAF50", fg="white").grid(row=0, column=0, padx=5)

tk.Button(button_frame, text="View Records",
          command=view_records, width=14,
          bg="#2196F3", fg="white").grid(row=0, column=1, padx=5)

tk.Button(button_frame, text="Search Record",
          command=search_record, width=14,
          bg="#FF9800", fg="white").grid(row=0, column=2, padx=5)

tk.Button(button_frame, text="Update Record",
          command=update_record, width=14,
          bg="#9C27B0", fg="white").grid(row=0, column=3, padx=5)

tk.Button(button_frame, text="Delete Record",
          command=delete_record, width=14,
          bg="#F44336", fg="white").grid(row=0, column=4, padx=5)

tk.Button(button_frame, text="Clear Fields",
          command=clear_fields, width=14,
          bg="#607D8B", fg="white").grid(row=0, column=5, padx=5)


columns = (
    "Customer Name",
    "Food Item",
    "Quantity",
    "Price",
    "Total Bill"
)

tree = ttk.Treeview(root, columns=columns, show="headings")

for col in columns:
    tree.heading(col, text=col)
    tree.column(col, width=160)

tree.pack(fill="both", expand=True, padx=20, pady=15)

tree.bind("<<TreeviewSelect>>", select_record)


view_records()

root.mainloop()
