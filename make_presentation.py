from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.dml.color import RGBColor

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLUE = RGBColor(0x0A, 0x6E, 0xBD)
DARK = RGBColor(0x1F, 0x2A, 0x44)
LIGHT_BLUE = RGBColor(0xE8, 0xF3, 0xFB)
ORANGE = RGBColor(0xFF, 0x6B, 0x35)
GREEN = RGBColor(0x2E, 0x8B, 0x57)
GRAY = RGBColor(0x6B, 0x7A, 0x8A)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def add_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_header(slide, title, subtitle=None):
    title_box = slide.shapes.add_textbox(Inches(0.6), Inches(0.35), Inches(8.0), Inches(0.7))
    tf = title_box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = 'Calibri'
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = DARK
    p.alignment = PP_ALIGN.LEFT
    if subtitle:
        sub_box = slide.shapes.add_textbox(Inches(0.6), Inches(0.95), Inches(10.0), Inches(0.4))
        tf2 = sub_box.text_frame
        tf2.clear()
        p2 = tf2.paragraphs[0]
        p2.text = subtitle
        p2.font.name = 'Calibri'
        p2.font.size = Pt(11)
        p2.font.color.rgb = GRAY
        p2.alignment = PP_ALIGN.LEFT


def add_card(slide, left, top, width, height, title, bullets, color=BLUE):
    rect = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top, width, height)
    rect.fill.solid()
    rect.fill.fore_color.rgb = WHITE
    rect.line.color.rgb = color
    rect.line.width = Pt(1.2)
    tb = slide.shapes.add_textbox(left + Inches(0.15), top + Inches(0.12), width - Inches(0.3), Inches(0.35))
    tf = tb.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = 'Calibri'
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = color
    p.alignment = PP_ALIGN.LEFT
    body = slide.shapes.add_textbox(left + Inches(0.15), top + Inches(0.45), width - Inches(0.3), height - Inches(0.55))
    tf2 = body.text_frame
    tf2.word_wrap = True
    tf2.clear()
    for idx, bullet in enumerate(bullets):
        p = tf2.paragraphs[0] if idx == 0 else tf2.add_paragraph()
        p.text = bullet
        p.level = 0
        p.font.name = 'Calibri'
        p.font.size = Pt(11)
        p.font.color.rgb = DARK
        p.alignment = PP_ALIGN.LEFT
        p.bullet = True


def add_footer(slide, text):
    box = slide.shapes.add_textbox(Inches(0.6), Inches(7.0), Inches(12.0), Inches(0.25))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = text
    p.font.name = 'Calibri'
    p.font.size = Pt(9)
    p.font.color.rgb = GRAY
    p.alignment = PP_ALIGN.RIGHT

slides = [
    ('Real-Time Weather Intelligence Platform', 'Live heat monitoring, alerts, forecasts, and global heat distribution for smarter climate decisions.', [
        ('Core Value', ['Real-time monitoring', 'Actionable heat insights'], BLUE),
        ('Solution Scope', ['14 global cities', '10-day forecasts'], GREEN),
        ('Technology', ['React + Flask', 'OpenWeatherMap API'], ORANGE),
    ]),
    ('The Problem', 'Why real-time weather intelligence matters for cities, communities, and decision-makers', [
        ('Challenge', ['Weather data needs to be current, reliable, and easy to interpret.', 'Traditional monitoring often relies on delayed or static information.'], BLUE),
        ('Risk', ['Heat stress can escalate quickly without early warnings.', 'Public safety, mobility, and health planning require rapid visibility.'], ORANGE),
        ('Opportunity', ['A live dashboard can deliver alerts, forecasts, and heat distribution in one place.', 'The solution can scale to additional cities and regions.'], GREEN),
    ]),
    ('What We Built', 'A responsive platform that combines live weather intelligence with alerting and forecasting', [
        ('Real-Time Dashboard', ['Displays current temperature, humidity, wind, and feels-like conditions.', 'Updates live from the OpenWeatherMap API.'], BLUE),
        ('Heatwave Alerts', ['Generates severity-based alerts for dangerous heat conditions.', 'Highlights critical, high, medium, and low risk levels.'], ORANGE),
        ('Forecast and Heat Maps', ['Provides 10-day forecasts and global heat distribution views.', 'Supports city search and regional monitoring.'], GREEN),
    ]),
    ('Key Features', 'A complete product experience for live environmental awareness', [
        ('Live Data', ['Current temperature', 'Humidity and wind', 'Feels-like readings'], BLUE),
        ('Alerting', ['Heatwave severity levels', 'City-based alert summaries', 'Immediate visual indicators'], ORANGE),
        ('Forecasting', ['10-day outlook', 'Temperature trends', 'Confidence-aware insights'], GREEN),
        ('Search', ['Search any city worldwide', 'Fast, dynamic interactions'], DARK),
    ]),
    ('System Architecture', 'A simple and scalable flow between the user interface, backend API, and weather data provider', [
        ('User Interface\nReact + TypeScript', [], BLUE),
        ('Application Logic\nFlask Backend', [], GREEN),
        ('Weather Data\nOpenWeatherMap API', [], ORANGE),
    ]),
    ('User Workflow', 'How the system moves from data collection to customer-ready insights', [
        ('1. Request', ['The app requests live weather data for a city or region.'], BLUE),
        ('2. Process', ['The backend validates inputs and calls the weather API.'], ORANGE),
        ('3. Analyze', ['Temperature, humidity, and heat conditions are interpreted.'], GREEN),
        ('4. Present', ['Insights appear as charts, maps, and alerts.'], DARK),
    ]),
    ('Technology Stack', 'Built with modern web and backend tools for flexibility and maintainability', [
        ('Frontend', ['React 18', 'TypeScript', 'Tailwind CSS', 'Recharts for visualization'], BLUE),
        ('Backend', ['Flask (Python)', 'OpenWeatherMap API integration', 'CORS and error handling', 'REST endpoints for weather, alerts, and forecasts'], GREEN),
    ]),
    ('Coverage and Impact', 'The platform supports broad coverage and meaningful operational insight', [
        ('Why It Matters', ['14 major cities monitored by default', 'Search functionality for any worldwide location', 'Real-time updates every 2–5 minutes', 'Reliable support for public awareness and planning'], GREEN),
    ]),
    ('Setup and Deployment', 'Fast to launch and simple to extend for future deployments', [
        ('Quick Start', ['Backend setup with Python and Flask', 'Frontend launch with Vite and npm', 'OpenWeatherMap API key required'], BLUE),
        ('Production Readiness', ['Environment-based configuration', 'Graceful error handling', 'CORS setup and secure API usage'], ORANGE),
        ('Extensibility', ['Add more cities easily', 'Adapt refresh intervals', 'Expand to mobile or alert notification services'], GREEN),
    ]),
    ('Conclusion', 'A practical, real-time weather solution for modern decision-making', [
        ('What the project delivers', ['Live weather monitoring', 'Heatwave alerts', 'Forecasts and heat distribution', 'A polished, interactive web experience'], BLUE),
        ('Why it stands out', ['Combines data, usability, and outreach in one platform', 'Designed for a hackathon jury with clarity and impact'], GREEN),
    ]),
]

for title, subtitle, cards in slides:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, WHITE)
    add_header(slide, title, subtitle)
    y = 1.55
    for idx, (card_title, bullets, color) in enumerate(cards):
        x = 0.7 + (idx % 3) * 4.05
        if idx >= 3:
            x = 0.7
            y = 4.4
        add_card(slide, Inches(x), Inches(y), Inches(3.8 if idx < 3 else 9.0), Inches(2.4 if idx < 3 else 1.4), card_title, bullets, color)
        if idx == 2:
            y = 4.4
    add_footer(slide, 'Weather monitoring platform | Built for real-time environmental awareness')

prs.save('Weather_Intelligence_Presentation.pptx')
print('created')
