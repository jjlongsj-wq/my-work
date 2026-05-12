# my-work
Business 
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.dml.color import RGBColor

prs = Presentation()

slides_content = [
    ("GOLDLINE EQUITY", "Private School Investment Opportunity\nBuilding the Future of Education in the United States"),
    ("The Opportunity", "Growing demand for premium private education across the U.S.\nStrong recurring revenue and long-term asset appreciation."),
    ("Our Vision", "To establish a modern, technology-driven educational institution with international standards."),
    ("Investment Highlights", "• Stable education sector\n• Multiple revenue streams\n• Real estate appreciation\n• Long-term scalability"),
    ("Financial Projections", "Projected revenue growth from $4M to $16M within 5 years.\nStrong net profit margins and investor returns."),
    ("Growth Strategy", "Launch flagship campus, expand enrollment, and scale into multiple campuses nationwide."),
    ("Why Goldline Equity", "Professional leadership, premium branding, transparent operations, and investor-focused growth."),
    ("Contact Us", "Goldline Equity\nValue. Trust. Growth.\nEmail: info@goldlineequity.com\nPhone: +1 (000) 000-0000"),
]

for title, body in slides_content:
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(10, 10, 10)

    gold_bar = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE, 0, 0, Inches(0.4), Inches(7.5)
    )
    gold_bar.fill.solid()
    gold_bar.fill.fore_color.rgb = RGBColor(212, 175, 55)
    gold_bar.line.color.rgb = RGBColor(212, 175, 55)

    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.7), Inches(8.5), Inches(1))
    title_tf = title_box.text_frame
    title_p = title_tf.paragraphs[0]
    title_run = title_p.add_run()
    title_run.text = title
    title_run.font.size = Pt(28)
    title_run.font.bold = True
    title_run.font.color.rgb = RGBColor(212, 175, 55)

    body_box = slide.shapes.add_textbox(Inches(1.0), Inches(2.0), Inches(8.0), Inches(3.5))
    body_tf = body_box.text_frame
    body_p = body_tf.paragraphs[0]
    body_run = body_p.add_run()
    body_run.text = body
    body_run.font.size = Pt(20)
    body_run.font.color.rgb = RGBColor(240, 240, 240)

    footer_box = slide.shapes.add_textbox(Inches(0.8), Inches(6.8), Inches(4), Inches(0.4))
    footer_tf = footer_box.text_frame
    footer_run = footer_tf.paragraphs[0].add_run()
    footer_run.text = "Goldline Equity • Value. Trust. Growth."
    footer_run.font.size = Pt(10)
    footer_run.font.color.rgb = RGBColor(180, 180, 180)

output_path = "/mnt/data/Goldline_Equity_Luxury_Pitch_Deck.pptx"
prs.save(output_path)

print(f"Presentation saved to: {output_path}")