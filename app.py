import tempfile
from pathlib import Path

import streamlit as st

from agent import choose_metric, write_title
from load import load_excel
from metrics import METRICS
from slides import make_deck

st.title("Excel to PPT")
file = st.file_uploader("Upload an Excel file", type="xlsx")
question = st.text_input("What should the slide show?", "Revenue by region")

if file and st.button("Create slide"):
    try:
        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            (folder / "input.xlsx").write_bytes(file.getvalue())
            data_path = str(folder / "data.parquet")
            count, total = load_excel(str(folder / "input.xlsx"), data_path)
            metric = choose_metric(question)
            rows = METRICS[metric](data_path)
            title = write_title(metric, rows)
            make_deck(rows, title, str(folder / "deck.pptx"))
            deck = (folder / "deck.pptx").read_bytes()
        st.success(f"Read {count} rows. Total revenue: {total:,.0f}")
        st.table([{"Region": r, "Value": v} for r, v in rows])
        st.write("Title:", title)
        st.download_button("Download PPT", deck, "deck.pptx")
    except (ValueError, OSError) as error:
        st.error(str(error))