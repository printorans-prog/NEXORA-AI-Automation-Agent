"""Creates sample_data/messy_sales.xlsx - a deliberately dirty sales file for testing."""
from pathlib import Path
import openpyxl

rows = [
    ["Order ID", " Customer Name ", "Order Date", "Category", "Region", "Quantity", "Amount", "Email"],
    [1001, "  ravi kumar", "05/01/2024", "electronics", "chennai", 2, "₹1,200", "RAVI@Mail.com "],
    [1002, "ANITA  sharma", "2024-01-07", "Clothing", "Mumbai", 1, "850", "anita@mail.com"],
    [1003, "john   DOE", "08-Jan-2024", "electronics", "delhi", 3, "$ 2,400.50", "john@mail.com"],
    [1004, "priya nair", "10/01/2024", "Home", "chennai", None, "640", None],
    [1005, "suresh babu", "not a date", "Clothing", "Chennai", 4, "1,100", "suresh@mail.com"],
    [None, None, None, None, None, None, None, None],
    [1002, "ANITA  sharma", "2024-01-07", "Clothing", "Mumbai", 1, "850", "anita@mail.com"],
    [1006, "meena iyer", "15/01/2024", "ELECTRONICS", "Delhi", 1, "abc", "meena@mail.com"],
    [1007, "karthik raja", "18/01/2024", "Home", None, 5, "2,250", "karthik@mail.com"],
    [1008, "divya menon", "20/01/2024", "Clothing", "Mumbai", 2, "1,500", "divya@mail.com"],
    [1009, "arun prakash", "22/01/2024", "home", "Chennai", 1, "300", "ARUN@mail.com"],
    [1010, "latha s", None, "Electronics", "Delhi", 2, "3,100", "latha@mail.com"],
    [1001, " Ravi  Kumar ", "05/01/2024", "Electronics", "Chennai", 2, "₹1,200", "ravi@mail.com"],
]

out = Path(__file__).parent / "messy_sales.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Sales"
for r in rows:
    ws.append(r)
wb.save(out)
print("Created", out)
