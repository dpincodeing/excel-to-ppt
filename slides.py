from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

from metrics import revenue_by_region

GREY = RGBColor(190, 190, 190)
BLUE = RGBColor(31, 78, 200)

def tidy(chart):
    chart.has_title = False
    chart.has_legend = False
    chart.value_axis.has_major_gridlines = False
    chart.value_axis.visible = False
    plot = chart.plots[0]
    plot.gap_width = 60
    plot.has_data_labels = True
    plot.data_labels.number_format = "#,##0"
    plot.data_labels.number_format_is_linked = False
    bars = plot.series[0]
    bars.format.fill.solid()
    bars.format.fill.fore_color.rgb = GREY
    top = bars.points[0]
    top.format.fill.solid()
    top.format.fill.fore_color.rgb = BLUE

def make_deck(rows, title, out_path="deck.pptx"):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = title
    slide.shapes.title.text_frame.paragraphs[0].font.size = Pt(28)
    data = CategoryChartData()
    data.categories = [name for name, _ in rows]
    data.add_series("Total", [value for _, value in rows])
    graphic = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(0.75), Inches(1.8), Inches(8.5), Inches(5), data)
    tidy(graphic.chart)
    prs.save(out_path)

if __name__ == "__main__":
    rows = revenue_by_region()
    make_deck(rows, f"{rows[0][0]} leads regional revenue")
    print("Saved deck.pptx")