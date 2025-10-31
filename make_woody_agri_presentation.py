from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.chart import XL_LEGEND_POSITION

# Create a presentation object
prs = Presentation()

# Global styling
TITLE_COLOR = RGBColor(0xFF, 0x66, 0x00)  # Orange
CONTENT_COLOR = RGBColor(0x33, 0x33, 0x33)  # Dark gray

# Helper: add a slide with title and content
def add_slide(title, content):
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = title
    body_shape = slide.placeholders[1]
    body_shape.text = content

    # Apply basic color styling
    slide.shapes.title.text_frame.paragraphs[0].font.color.rgb = TITLE_COLOR
    for paragraph in body_shape.text_frame.paragraphs:
        paragraph.font.color.rgb = CONTENT_COLOR

# Helper: add a logo placeholder
def add_logo_placeholder(slide):
    slide.shapes.add_picture("company_logo_placeholder.png", Inches(8.5), Inches(0.3), Inches(1.2), Inches(1.2))

# --- Cover Slide ---
slide_layout = prs.slide_layouts[0]
slide = prs.slides.add_slide(slide_layout)
slide.shapes.title.text = "Micax Agricultural Ltd"
slide.placeholders[1].text = (
    "50-Hectare Cocoa & Plantain Production & Processing Project\n"
    "“Growing Nature into Gold”\n\n"
    "info@woodyagrifarms.com | www.woodyagrifarms.com | +254 712 345 678"
)
add_logo_placeholder(slide)

# --- Standard Info Slides ---
add_slide("Executive Summary",
          "Micax Agricultural Ltd is a sustainable agribusiness company focused on cocoa "
          "and plantain cultivation and processing into powdered products for export.")

add_slide("Company Overview",
          "Registered in Kenya • 50 ha farm • HQ Nairobi • Sustainable operations")

add_slide("Vision & Mission",
          "Vision – To become a leading exporter of premium, sustainable cocoa & plantain products.\n"
          "Mission – To empower rural communities through innovation & value addition.")

add_slide("Board of Directors",
          "James Woody – Chairman\nElżbieta Nowak – Managing Director\n"
          "David K. Mwangi – Finance Director\nGrace Atieno – Technical Director\n"
          "John Okello – Legal & Compliance")

add_slide("Shareholder Portfolio",
          "James Woody 35 %\nElżbieta Nowak 20 %\nGreenGrow Partners Ltd 15 %\n"
          "Village Cooperative Trust 10 %\nWoody Agri Farms Ltd (Holding) 20 %")

add_slide("Stakeholders & Partners",
          "Local farmers • Govt Agencies • ABSA Bank Kenya PLC • Export buyers • NGOs")

add_slide("Organizational Structure",
          "Board → Management → Supervisors → Field Teams & Technicians")

add_slide("The 50-Hectare Project",
          "Cocoa + Plantain intercropped • 30 t cocoa & 100 t plantain annually • Organic methods")

add_slide("Processing & Value Addition",
          "Cocoa drying, fermentation, powdering • Plantain slicing & milling • Export-grade output")

# --- Chart: Production Overview ---
slide = prs.slides.add_slide(prs.slide_layouts[5])
slide.shapes.title.text = "Production Overview (Annual)"
chart_data = CategoryChartData()
chart_data.categories = ['Cocoa (t)', 'Plantain (t)']
chart_data.add_series('2024', (30, 100))
chart_data.add_series('2025 Target', (40, 130))
x, y, cx, cy = Inches(1), Inches(1.8), Inches(8), Inches(4.5)
chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data).chart
chart.has_legend = True
chart.legend.position = XL_LEGEND_POSITION.BOTTOM
add_logo_placeholder(slide)

# --- Chart: Financial Projection ---
slide = prs.slides.add_slide(prs.slide_layouts[5])
slide.shapes.title.text = "Financial Projection"
chart_data = CategoryChartData()
chart_data.categories = ['Revenue ($k)', 'Profit Margin (%)']
chart_data.add_series('2024', (750, 26))
chart_data.add_series('2025 Target', (900, 30))
x, y, cx, cy = Inches(1), Inches(1.8), Inches(8), Inches(4.5)
chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data).chart
chart.has_legend = True
chart.legend.position = XL_LEGEND_POSITION.BOTTOM
add_logo_placeholder(slide)

# --- Financial Overview ---
add_slide("Financial Overview",
          "Initial Capital $250 k\nLand $80 k  | Machinery $95 k\n"
          "Annual Revenue $750 k  | Net Margin 26 %\n"
          "50 + Jobs Created\n\n"
          "Financials audited by ABSA Bank Kenya PLC – balance available upon request.")

# --- Partnership Proposal ---
add_slide("Partnership Agreement Proposal",
          "Joint Venture / Equity Investment (up to 25 %)\nProfit share pro-rata\n"
          "Partner funds factory & export logistics\nCompany handles operations & licenses\n"
          "ROI 3 yrs • Exit after 5 yrs • Governed by Kenya Investment Act")

# --- Contact ---
add_slide("Conclusion & Contact",
          "Micax Agricultural Ltd offers a profitable, sustainable agro-processing opportunity.\n"
          "Contact us to partner in growing nature into gold.\n\n"
          "info@woodyagrifarms.com | www.woodyagrifarms.com | +254 712 345 678")

# --- Save ---
prs.save("Woody_Agri_Farms_Project_Presentation.pptx")
print("✅ Presentation created successfully with charts and logo placeholders!")
