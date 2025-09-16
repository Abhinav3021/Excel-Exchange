# 💱 Excel Exchange

Excel Exchange is a Python-based currency converter with a simple GUI and Excel integration.  
It fetches **live exchange rates** from the [Frankfurter API](https://www.frankfurter.app/) and logs every conversion into an Excel sheet (`Results.xlsx`) in real time.  

## ✨ Features
- Convert between any two currencies.
- Live exchange rates using Frankfurter API.
- Easy-to-use **Tkinter GUI**.
- Automatic Excel logging with headers.
- Works whether Excel is open or closed.

## 🚀 How to Run
1. Install dependencies:
   ```bash
   pip install requests xlwings
   ```
2. Run the script:
   ```bash
   python excel_exchange.py
   ```
3. Enter the amount, select currencies, and click Convert.
   Results are saved in Results.xlsx.
  ## 📝 Example
   ```bash
   Amount | From | To  | Result
   100    | USD  | EUR | 92.34
  ```