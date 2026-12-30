import random
from openpyxl import Workbook

random.seed(1)
wb = Workbook()
ws = wb.active
ws.append(["Region", "Revenue"])
for _ in range(1000):
    ws.append([random.choice(["North", "South", "East", "West"]), random.randint(100, 5000)])
wb.save("sales.xlsx")
