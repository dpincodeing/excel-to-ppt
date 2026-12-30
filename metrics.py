import duckdb

def run(sql, parquet_path):
    con = duckdb.connect()
    result = con.execute(sql, [parquet_path]).fetchall()
    con.close()
    return result

def revenue_by_region(parquet_path="sales.parquet"):
    return run("SELECT Region, SUM(Revenue) AS total FROM read_parquet(?) "
               "GROUP BY Region ORDER BY total DESC", parquet_path)

def orders_by_region(parquet_path="sales.parquet"):
    return run("SELECT Region, COUNT(*) AS total FROM read_parquet(?) "
               "GROUP BY Region ORDER BY total DESC", parquet_path)

METRICS = {
    "revenue_by_region": revenue_by_region,
    "orders_by_region": orders_by_region,
}

if __name__ == "__main__":
    for region, total in revenue_by_region():
        print(region, total)
