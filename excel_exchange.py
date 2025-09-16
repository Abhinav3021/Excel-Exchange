import requests
import tkinter as tk
from tkinter import messagebox
import xlwings as xw
import os

API_URL = "https://api.frankfurter.app"


# Fetch exchange rate function
def get_exchange_rate(base_currency, target_currency):
    try:
        url = f"{API_URL}/latest?amount=1&from={base_currency}&to={target_currency}"
        response = requests.get(url, timeout=5)
        data = response.json()

        if "rates" in data and target_currency in data["rates"]:
            return data["rates"][target_currency]
        else:
            raise ValueError("Invalid response from API")
    except Exception as e:
        print("Error fetching exchange rate:", e)
        return None



# Conversion logic
def convert_currency(amount, base_currency, target_currency):
    rate = get_exchange_rate(base_currency, target_currency)
    if rate:
        return amount * rate
    else:
        return None


# Excel update logic
def update_excel(amount, base, target, result):
    try:
        file_path = os.path.abspath("Results.xlsx")

        if not os.path.exists(file_path):
            app = xw.App(visible=False) 
            wb = app.books.add()
            sheet = wb.sheets[0]
            sheet.range("A1").value = ["Amount", "From", "To", "Result"]
            wb.save(file_path)
            wb.close()
            app.quit()

        if xw.apps:  
            try:
                wb = xw.books[os.path.basename(file_path)]
            except KeyError:
                wb = xw.Book(file_path)  
            close_after = False
        else:
            app = xw.App(visible=False)
            wb = app.books.open(file_path)
            close_after = True

        sheet = wb.sheets[0]

        last_row = sheet.range("A" + str(sheet.cells.last_cell.row)).end("up").row + 1
        sheet.range(f"A{last_row}").value = [amount, base, target, result]

        wb.save()

        if close_after:
            wb.close()
            app.quit()

    except Exception as e:
        print("Excel update failed:", e)



# GUI logic
def on_convert():
    amount = entry_amount.get()
    base = entry_from.get().upper().strip()
    target = entry_to.get().upper().strip()

    if not amount or not base or not target:
        messagebox.showerror("Error", "Please fill in all fields")
        return

    try:
        amount = float(amount)
        result = convert_currency(amount, base, target)
        if result is not None:
            label_result.config(text=f"{amount} {base} = {result:.2f} {target}")
            update_excel(amount, base, target, result)
        else:
            messagebox.showerror("Error", "Failed to fetch exchange rate")
    except ValueError:
        messagebox.showerror("Error", "Invalid amount entered")



# GUI setup
root = tk.Tk()
root.title("Excel Exchange")


tk.Label(root, text="Amount",font=("Arial", 12)).grid(row=0, column=0, padx=5, pady=5)
entry_amount = tk.Entry(root)
entry_amount.grid(row=0, column=1, padx=5, pady=5)

tk.Label(root, text="From Currency (e.g. USD)",font=("Arial", 12)).grid(row=1, column=0, padx=5, pady=5)
entry_from = tk.Entry(root)
entry_from.grid(row=1, column=1, padx=5, pady=5)

tk.Label(root, text="To Currency (e.g. EUR)",font=("Arial", 12)).grid(row=2, column=0, padx=5, pady=5)
entry_to = tk.Entry(root)
entry_to.grid(row=2, column=1, padx=5, pady=5)

btn = tk.Button(root, text="🔄 Convert", command=on_convert,bg="#3498db", 
    fg="white",            
    activebackground="#2980b9",  
    activeforeground="white",    
    font=("Arial", 12, "bold"))
btn.grid(row=3, column=0, columnspan=2, pady=10)

label_result = tk.Label(root, text="", font=("Arial", 12,"bold"), fg="green")
label_result.grid(row=4, column=0, columnspan=2, pady=10)

root.mainloop()
