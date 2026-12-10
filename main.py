
import tkinter as tk
from tkinter import messagebox
from tkinter import ttk
import sqlite3
from datetime import datetime
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill
# Dark Theme Colors
BG_COLOR = "#101827"
CARD_COLOR = "#1E293B"
ACCENT_COLOR = "#8B5CF6"
TEXT_COLOR = "#F8FAFC"
SECONDARY_TEXT = "#94A3B8"
SUCCESS_COLOR = "#22C55E"
DANGER_COLOR = "#EF4444"
TABLE_COLOR = "#273449"

# Connect to database
conn = sqlite3.connect("expenses.db")
cursor = conn.cursor()

# Create expenses table
cursor.execute("""
    CREATE TABLE IF NOT EXISTS expenses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        amount REAL NOT NULL,
        category TEXT NOT NULL,
        description TEXT NOT NULL,
        date TEXT DEFAULT CURRENT_TIMESTAMP
    )
""")

conn.commit()


# Main window
root = tk.Tk()
root.title("Personal Expense Tracker")
root.geometry("900x650")
root.configure(bg=BG_COLOR)


# Heading
heading = tk.Label(
    root,
    text="PERSONAL EXPENSE TRACKER",
    font=("Arial", 22, "bold"),
    bg="#F2F4F7",
    fg="#222222"
)
heading.pack(pady=25)


# Dashboard frame
dashboard = tk.Frame(root, bg="#F2F4F7")
dashboard.pack(pady=20)


# Total expense card
card = tk.Frame(
    dashboard,
    bg="white",
    width=300,
    height=130
)
card.pack(side="left", padx=15)
card.pack_propagate(False)

tk.Label(
    card,
    text="TOTAL EXPENSES",
    font=("Arial", 13, "bold"),
    bg="white"
).pack(pady=15)

total_label = tk.Label(
    card,
    text="₹ 0.00",
    font=("Arial", 24, "bold"),
    fg="#2563EB",
    bg="white"
)
total_label.pack()


# Monthly expense card
card2 = tk.Frame(
    dashboard,
    bg="white",
    width=300,
    height=130
)
card2.pack(side="left", padx=15)
card2.pack_propagate(False)

tk.Label(
    card2,
    text="THIS MONTH",
    font=("Arial", 13, "bold"),
    bg="white"
).pack(pady=15)

monthly_label = tk.Label(
    card2,
    text="₹ 0.00",
    font=("Arial", 24, "bold"),
    fg="#16A34A",
    bg="white"
)
monthly_label.pack()
# Automatically synchronize SQLite data with Excel
def sync_excel():

    cursor.execute("""
        SELECT id, amount, category, description, date
        FROM expenses
        ORDER BY id DESC
    """)

    records = cursor.fetchall()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Expense Report"

    # Excel headings
    headers = ["ID", "Amount (INR)", "Category",
               "Description", "Date"]

    sheet.append(headers)

    # Style headings
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="1E293B",
            end_color="1E293B",
            fill_type="solid"
        )

    # Add expense records
    for record in records:
        sheet.append(list(record))

    # Adjust column widths
    for column in sheet.columns:
        max_length = max(
            len(str(cell.value or "")) for cell in column
        )
        sheet.column_dimensions[
            column[0].column_letter
        ].width = max_length + 4

    # Save Excel report
    workbook.save("expenses_report.xlsx")

# Update dashboard
def update_dashboard():

    cursor.execute("SELECT SUM(amount) FROM expenses")
    total = cursor.fetchone()[0]

    if total is None:
        total = 0

    total_label.config(text=f"₹ {total:.2f}")

    current_month = datetime.now().strftime("%Y-%m")

    cursor.execute("""
        SELECT SUM(amount)
        FROM expenses
        WHERE strftime('%Y-%m', date) = ?
    """, (current_month,))

    monthly = cursor.fetchone()[0]

    if monthly is None:
        monthly = 0

    monthly_label.config(text=f"₹ {monthly:.2f}")


# Update recent transactions
def update_transactions():

    for item in transaction_table.get_children():
        transaction_table.delete(item)

    cursor.execute("""
        SELECT id, amount, category, description, date
        FROM expenses
        ORDER BY id DESC
    """)

    records = cursor.fetchall()

    for record in records:
        transaction_table.insert("", "end", values=record)


# Function to open expense window
def open_expense_window():

    expense_window = tk.Toplevel(root)
    expense_window.title("Add New Expense")
    expense_window.geometry("400x450")
    expense_window.configure(bg="white")

    tk.Label(
        expense_window,
        text="Add New Expense",
        font=("Arial", 18, "bold"),
        bg="white"
    ).pack(pady=20)

    # Amount
    tk.Label(
        expense_window,
        text="Amount (₹)",
        bg="white"
    ).pack()

    amount_entry = tk.Entry(
        expense_window,
        font=("Arial", 12)
    )
    amount_entry.pack(pady=8)

    # Category
    tk.Label(
        expense_window,
        text="Category",
        bg="white"
    ).pack()

    category_box = ttk.Combobox(
        expense_window,
        values=["Food", "Travel", "Shopping", "Bills", "Other"],
        state="readonly",
        font=("Arial", 12)
    )
    category_box.pack(pady=8)
    category_box.set("Food")

    # Description
    tk.Label(
        expense_window,
        text="Description",
        bg="white"
    ).pack()

    description_entry = tk.Entry(
        expense_window,
        font=("Arial", 12)
    )
    description_entry.pack(pady=8)

    # Save function
    def save_expense():

        amount = amount_entry.get().strip()
        category = category_box.get()
        description = description_entry.get().strip()

        if not amount or not description:
            messagebox.showerror(
                "Error",
                "Please fill all fields!"
            )
            return

        try:
            amount = float(amount)

            if amount <= 0:
                raise ValueError

        except ValueError:
            messagebox.showerror(
                "Error",
                "Enter a valid positive amount!"
            )
            return

        # Save expense into database
        cursor.execute("""
            INSERT INTO expenses (amount, category, description)
            VALUES (?, ?, ?)
        """, (amount, category, description))

        conn.commit()
        sync_excel()
        messagebox.showinfo(
            "Success",
            "Expense saved successfully!"
        )

        expense_window.destroy()

        # Refresh dashboard and transactions
        update_dashboard()
        update_transactions()

    # Save button
    tk.Button(
        expense_window,
        text="Save Expense",
        command=save_expense,
        bg="#16A34A",
        fg="white",
        font=("Arial", 12, "bold"),
        padx=15,
        pady=8
    ).pack(pady=25)
# Show category-wise expense chart
def show_expense_chart():

    cursor.execute("""
        SELECT category, SUM(amount)
        FROM expenses
        GROUP BY category
    """)

    records = cursor.fetchall()

    if not records:
        messagebox.showinfo(
            "No Data",
            "Add some expenses first!"
        )
        return

    categories = [row[0] for row in records]
    amounts = [row[1] for row in records]

    plt.figure(figsize=(7, 7))

    plt.pie(
        amounts,
        labels=categories,
        autopct="%1.1f%%",
        startangle=90
    )

    plt.title("Expense Distribution by Category")
    plt.show()


# Add expense button
# Edit selected expense
def edit_expense():

    selected = transaction_table.selection()

    if not selected:
        messagebox.showwarning(
            "Warning",
            "Please select an expense to edit!"
        )
        return

    values = transaction_table.item(selected[0], "values")
    expense_id = values[0]

    edit_window = tk.Toplevel(root)
    edit_window.title("Edit Expense")
    edit_window.geometry("400x400")
    edit_window.configure(bg="white")

    tk.Label(
        edit_window,
        text="Edit Expense",
        font=("Arial", 18, "bold"),
        bg="white"
    ).pack(pady=20)

    tk.Label(edit_window, text="Amount (₹)", bg="white").pack()

    amount_entry = tk.Entry(edit_window)
    amount_entry.pack(pady=8)
    amount_entry.insert(0, values[1])

    tk.Label(edit_window, text="Category", bg="white").pack()

    category_box = ttk.Combobox(
        edit_window,
        values=["Food", "Travel", "Shopping", "Bills", "Other"],
        state="readonly"
    )
    category_box.pack(pady=8)
    category_box.set(values[2])

    tk.Label(edit_window, text="Description", bg="white").pack()

    description_entry = tk.Entry(edit_window)
    description_entry.pack(pady=8)
    description_entry.insert(0, values[3])

    def update_expense():

        try:
            amount = float(amount_entry.get())

            if amount <= 0:
                raise ValueError

        except ValueError:
            messagebox.showerror("Error", "Enter a valid amount!")
            return

        category = category_box.get()
        description = description_entry.get().strip()

        if not category or not description:
            messagebox.showerror("Error", "Fill all fields!")
            return

        cursor.execute("""
            UPDATE expenses
            SET amount=?, category=?, description=?
            WHERE id=?
        """, (amount, category, description, expense_id))

        conn.commit()
        sync_excel()
        edit_window.destroy()
        update_dashboard()
        update_transactions()

        messagebox.showinfo("Success", "Expense updated!")

    tk.Button(
        edit_window,
        text="Update Expense",
        command=update_expense,
        bg="#2563EB",
        fg="white"
    ).pack(pady=20)


# Delete selected expense
def delete_expense():

    selected = transaction_table.selection()

    if not selected:
        messagebox.showwarning(
            "Warning",
            "Please select an expense to delete!"
        )
        return

    values = transaction_table.item(selected[0], "values")
    expense_id = values[0]

    confirm = messagebox.askyesno(
        "Confirm Delete",
        "Are you sure you want to delete this expense?"
    )

    if confirm:

        cursor.execute(
            "DELETE FROM expenses WHERE id=?",
            (expense_id,)
        )

        conn.commit()
        sync_excel()
        update_dashboard()
        update_transactions()

        messagebox.showinfo("Success", "Expense deleted!")
add_button = tk.Button(
    root,
    text=" + Add New Expense ",
    font=("Arial", 14, "bold"),
    bg="#2563EB",
    fg="white",
    padx=15,
    pady=10,
    command=open_expense_window
)

add_button.pack(pady=20)
# Expense chart button
chart_button = tk.Button(
    root,
    text="View Expense Chart",
    command=show_expense_chart,
    bg="#7C3AED",
    fg="white",
    font=("Arial", 12, "bold"),
    padx=15,
    pady=8
)

chart_button.pack(pady=10)


# Transaction heading
tk.Label(
    root,
    text="Recent Transactions",
    font=("Arial", 17, "bold"),
    bg="#F2F4F7"
).pack(pady=10)


# Transaction table
columns = ("ID", "Amount", "Category", "Description", "Date")
# Dark table styling
style = ttk.Style()
style.theme_use("clam")

style.configure(
    "Treeview",
    background=TABLE_COLOR,
    foreground=TEXT_COLOR,
    fieldbackground=TABLE_COLOR,
    rowheight=35,
    font=("Arial", 10)
)

style.configure(
    "Treeview.Heading",
    background=CARD_COLOR,
    foreground=TEXT_COLOR,
    font=("Arial", 10, "bold")
)

style.map(
    "Treeview",
    background=[("selected", ACCENT_COLOR)],
    foreground=[("selected", "white")]
)


transaction_table = ttk.Treeview(
    root,
    columns=columns,
    show="headings",
    height=8
)

for col in columns:
    transaction_table.heading(col, text=col)
    transaction_table.column(col, width=160)

transaction_table.pack(padx=20, pady=10, fill="x")
# Edit and Delete buttons
button_frame = tk.Frame(root, bg="#F2F4F7")
button_frame.pack(pady=15)

tk.Button(
    button_frame,
    text="Edit Expense",
    command=edit_expense,
    bg="#2563EB",
    fg="white",
    padx=15,
    pady=8
).pack(side="left", padx=10)

tk.Button(
    button_frame,
    text="Delete Expense",
    command=delete_expense,
    bg="#DC2626",
    fg="white",
    padx=15,
    pady=8
).pack(side="left", padx=10)


# Load existing data
update_dashboard()
update_transactions()
sync_excel()

# Run application
root.mainloop()

# Close database connection
conn.close()

