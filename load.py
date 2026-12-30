import pyarrow as pa
import pyarrow.parquet as pq
from python_calamine import CalamineWorkbook

def load_excel(xlsx_path="sales.xlsx", parquet_path="sales.parquet"):
    book = CalamineWorkbook.from_path(xlsx_path)
    rows = book.get_sheet_by_index(0).to_python()
    if not rows or rows[0] != ["Region", "Revenue"]:
        raise ValueError("Columns must be exactly: Region, Revenue")
    data = rows[1:]
    if not data:
        raise ValueError("The sheet has no data rows")
    for number, (region, revenue) in enumerate(data, start=2):
        if not str(region).strip() or not isinstance(revenue, (int, float)):
            raise ValueError(f"Bad value in Excel row {number}")
    table = pa.table({
        "Region": [str(r[0]).strip() for r in data],
        "Revenue": [float(r[1]) for r in data],
    })
    pq.write_table(table, parquet_path)
    return len(data), sum(float(r[1]) for r in data)

if __name__ == "__main__":
    count, total = load_excel()
    print("Rows:", count, "Total:", total)