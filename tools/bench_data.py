"""Benchmark workbook for tools/bench_skill.py: a fixed, seeded sales dataset (no formulas).

    python3 tools/bench_data.py OUT.xlsx

Sheets:
- Sales: Date, Region, Product, Rep, Units, UnitPrice, Revenue (=Units*UnitPrice as a value), Cost
  600 rows over 2024-2025.
- Customers: Name (messy spacing / case), Email (some duplicates), City.
`truth()` returns the same rows as Python data, so the checks compute the expected answers.
"""
import datetime as dt
import random
import sys

REGIONS = ["East", "West", "North", "South"]
PRODUCTS = ["Laptop", "Monitor", "Keyboard", "Mouse", "Dock"]
PRICE = {"Laptop": 1200, "Monitor": 300, "Keyboard": 60, "Mouse": 25, "Dock": 180}
REPS = ["Kim", "Lee", "Park", "Choi", "Jung", "Kang", "Cho", "Yoon"]
NAMES = ["kim minsu", "LEE JIHO", "park  seoyeon", " choi yuna", "jung hana ", "kang doyun", "cho ara", "yoon sumin",
         "han jiwoo", "lim taeho"]


def truth():
    r = random.Random(20261208)
    sales = []
    for i in range(600):
        d = dt.date(2024, 1, 1) + dt.timedelta(days=r.randrange(731))
        p = r.choice(PRODUCTS)
        units = r.randint(1, 40)
        price = round(PRICE[p] * r.uniform(0.85, 1.15), 2)
        rev = round(units * price, 2)
        sales.append({"Date": d, "Region": r.choice(REGIONS), "Product": p, "Rep": r.choice(REPS), "Units": units,
                      "UnitPrice": price, "Revenue": rev, "Cost": round(rev * r.uniform(0.55, 0.8), 2)})
    sales.sort(key=lambda s: s["Date"])
    customers = []
    for i in range(40):
        n = r.choice(NAMES)
        email = n.strip().replace("  ", " ").lower().replace(" ", ".") + f"{r.randint(1, 12)}@example.com"
        customers.append({"Name": n, "Email": email, "City": r.choice(["Seoul", "Busan", "Incheon", "Daegu"])})
    return sales, customers


def write(path):
    from openpyxl import Workbook
    sales, customers = truth()
    wb = Workbook()
    ws = wb.active
    ws.title = "Sales"
    cols = ["Date", "Region", "Product", "Rep", "Units", "UnitPrice", "Revenue", "Cost"]
    ws.append(cols)
    for s in sales:
        ws.append([s[c] for c in cols])
    for row in ws.iter_rows(min_row=2, min_col=1, max_col=1):
        row[0].number_format = "yyyy-mm-dd"
    cs = wb.create_sheet("Customers")
    cs.append(["Name", "Email", "City"])
    for c in customers:
        cs.append([c["Name"], c["Email"], c["City"]])
    wb.save(path)


if __name__ == "__main__":
    write(sys.argv[1])
