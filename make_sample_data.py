"""Create 3 deliberately messy monthly sales files (the kind clients send)."""
import os
import random
from openpyxl import Workbook

random.seed(7)
os.makedirs("input", exist_ok=True)
CITIES = ["Bogotá", "bogota", "BOGOTA D.C.", "Medellín", "medellin ", "Cali", "CALI", "Barranquilla"]
PRODUCTS = ["Plan Básico", "plan basico", "Plan Pro", "PLAN PRO ", "Plan Empresa"]
SELLERS = ["Ana Gómez", "ana gomez", "Luis Pérez", "Carlos Ruiz", "carlos  ruiz"]
HEADERS = [  # every month uses different column names and order
    ["Fecha", "Ciudad", "Producto", "Vendedor", "Valor"],
    ["date", "city", "product", "seller", "amount (COP)"],
    ["Valor venta", "FECHA VENTA", "Cliente ciudad", "Item", "Asesor"],
]

def fmt_date(d, m, style):
    return [f"{d:02d}/{m:02d}/2026", f"2026-{m:02d}-{d:02d}", f"{d}-{m}-26"][style]

def fmt_amount(v, style):
    return [v, f"${v:,.0f}".replace(",", "."), f"{v/1000:.0f}k", f"COP {v}"][style]

for month, headers in zip((9, 10, 11), HEADERS):
    wb = Workbook(); ws = wb.active; ws.title = "ventas"
    ws.append([f"Reporte ventas {month}/2026"]); ws.append([])  # junk title rows
    ws.append(headers)
    rows = []
    for _ in range(60):
        rec = {"Fecha": fmt_date(random.randint(1, 28), month, random.randint(0, 2)),
               "Ciudad": random.choice(CITIES), "Producto": random.choice(PRODUCTS),
               "Vendedor": random.choice(SELLERS),
               "Valor": fmt_amount(random.choice([89000, 249000, 990000]), random.randint(0, 3))}
        rows.append(rec)
    rows += random.sample(rows, 5)  # exact duplicates
    rows.append({"Fecha": "", "Ciudad": "", "Producto": "", "Vendedor": "", "Valor": ""})  # blank row
    order = {0: ["Fecha", "Ciudad", "Producto", "Vendedor", "Valor"],
             1: ["Fecha", "Ciudad", "Producto", "Vendedor", "Valor"],
             2: ["Valor", "Fecha", "Ciudad", "Producto", "Vendedor"]}[HEADERS.index(headers)]
    for r in rows:
        ws.append([r[k] for k in order])
    wb.save(f"input/ventas_{month:02d}_2026.xlsx")
print("wrote input/ventas_09..11_2026.xlsx")
