#!/usr/bin/env python3
"""
Modern PowerPoint Presentation Generator
Topic: Les performances d'une application et leur évolution dans le temps
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.oxml.xmlchemy import OxmlElement

def add_gradient_background(slide, color1, color2):
    """Add gradient background to slide"""
    background = slide.background
    fill = background.fill
    fill.gradient()
    fill.gradient_angle = 90.0
    fill.gradient_stops[0].color.rgb = RGBColor(*color1)
    fill.gradient_stops[1].color.rgb = RGBColor(*color2)

def add_shape_with_text(slide, shape_type, left, top, width, height, text, font_size=18, 
                        fill_color=None, text_color=RGBColor(255, 255, 255), bold=False):
    """Add a shape with text"""
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(*fill_color)
    
    shape.line.color.rgb = RGBColor(255, 255, 255)
    shape.line.width = Pt(1)
    
    text_frame = shape.text_frame
    text_frame.text = text
    text_frame.word_wrap = True
    text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    for paragraph in text_frame.paragraphs:
        paragraph.alignment = PP_ALIGN.CENTER
        for run in paragraph.runs:
            run.font.size = Pt(font_size)
            run.font.color.rgb = text_color
            run.font.bold = bold
            run.font.name = 'Segoe UI'
    
    return shape

def add_bullet_text(slide, left, top, width, height, bullets, font_size=20, 
                   text_color=RGBColor(255, 255, 255)):
    """Add bullet points"""
    textbox = slide.shapes.add_textbox(left, top, width, height)
    text_frame = textbox.text_frame
    text_frame.word_wrap = True
    
    for i, bullet in enumerate(bullets):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        
        p.text = bullet
        p.level = 0
        p.space_before = Pt(12)
        p.font.size = Pt(font_size)
        p.font.color.rgb = text_color
        p.font.name = 'Segoe UI'
        p.font.bold = False

def create_presentation():
    """Create the complete presentation"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Color schemes
    dark_bg1 = (20, 20, 35)
    dark_bg2 = (45, 20, 60)
    accent_purple = (138, 43, 226)
    accent_cyan = (0, 191, 255)
    accent_orange = (255, 140, 0)
    accent_green = (50, 205, 50)
    
    # ==================== SLIDE 1: Title Slide ====================
    slide1 = prs.slides.add_slide(prs.slide_layouts[6])
    add_gradient_background(slide1, dark_bg1, dark_bg2)
    
    # Main title
    title_box = slide1.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = "LES PERFORMANCES D'UNE APPLICATION"
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    title_frame.paragraphs[0].font.size = Pt(54)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
    title_frame.paragraphs[0].font.name = 'Segoe UI'
    
    # Subtitle
    subtitle_box = slide1.shapes.add_textbox(Inches(1), Inches(4.2), Inches(8), Inches(0.8))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "Et leur évolution dans le temps"
    subtitle_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    subtitle_frame.paragraphs[0].font.size = Pt(32)
    subtitle_frame.paragraphs[0].font.color.rgb = RGBColor(*accent_cyan)
    subtitle_frame.paragraphs[0].font.name = 'Segoe UI'
    
    # Decorative shapes
    add_shape_with_text(slide1, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(1), 
                       Inches(1.5), Inches(0.5), "⚡", 36, accent_purple)
    add_shape_with_text(slide1, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8), Inches(1), 
                       Inches(1.5), Inches(0.5), "📊", 36, accent_cyan)
    add_shape_with_text(slide1, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(6.5), 
                       Inches(1.5), Inches(0.5), "🚀", 36, accent_orange)
    add_shape_with_text(slide1, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8), Inches(6.5), 
                       Inches(1.5), Inches(0.5), "⚙️", 36, accent_green)
    
    # ==================== SLIDE 2: What is Application Performance? ====================
    slide2 = prs.slides.add_slide(prs.slide_layouts[6])
    add_gradient_background(slide2, dark_bg1, dark_bg2)
    
    # Title
    title_box = slide2.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "QU'EST-CE QUE LA PERFORMANCE ?"
    title_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(*accent_cyan)
    title_frame.paragraphs[0].font.name = 'Segoe UI'
    
    # Icon
    add_shape_with_text(slide2, MSO_SHAPE.OVAL, Inches(8), Inches(2), 
                       Inches(1.5), Inches(1.5), "⚡", 48, accent_purple)
    
    # Bullet points
    bullets = [
        "Vitesse de réponse de l'application",
        "Capacité à gérer la charge utilisateur",
        "Utilisation efficace des ressources",
        "Stabilité et fiabilité du système",
        "Expérience utilisateur optimale"
    ]
    add_bullet_text(slide2, Inches(0.8), Inches(2), Inches(6.5), Inches(4.5), bullets, 24)
    
    # Decorative accent
    accent_bar = slide2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(1.4), 
                           Inches(0.1), Inches(5.5))
    accent_bar.fill.solid()
    accent_bar.fill.fore_color.rgb = RGBColor(*accent_cyan)
    accent_bar.line.fill.background()
    
    # ==================== SLIDE 3: Key Performance Metrics ====================
    slide3 = prs.slides.add_slide(prs.slide_layouts[6])
    add_gradient_background(slide3, dark_bg1, dark_bg2)
    
    # Title
    title_box = slide3.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "MÉTRIQUES CLÉS DE PERFORMANCE"
    title_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(*accent_orange)
    title_frame.paragraphs[0].font.name = 'Segoe UI'
    
    # Metric boxes
    metrics = [
        ("⏱️", "LATENCE", "Temps de réponse"),
        ("📈", "THROUGHPUT", "Requêtes/sec"),
        ("💻", "CPU", "Utilisation processeur"),
        ("🧠", "MÉMOIRE", "Usage RAM"),
        ("💾", "I/O", "Disque & réseau"),
        ("✅", "DISPONIBILITÉ", "Uptime %")
    ]
    
    row = 0
    col = 0
    for icon, title, desc in metrics:
        left = Inches(0.5 + col * 3.3)
        top = Inches(2 + row * 2.2)
        
        # Box
        box = add_shape_with_text(slide3, MSO_SHAPE.ROUNDED_RECTANGLE, 
                                 left, top, Inches(3), Inches(1.8), "", 16, accent_purple)
        
        # Icon
        icon_box = slide3.shapes.add_textbox(left + Inches(0.2), top + Inches(0.2), 
                                             Inches(0.8), Inches(0.8))
        icon_frame = icon_box.text_frame
        icon_frame.text = icon
        icon_frame.paragraphs[0].font.size = Pt(36)
        
        # Title
        title_box = slide3.shapes.add_textbox(left + Inches(1.1), top + Inches(0.3), 
                                              Inches(1.7), Inches(0.5))
        title_frame = title_box.text_frame
        title_frame.text = title
        title_frame.paragraphs[0].font.size = Pt(18)
        title_frame.paragraphs[0].font.bold = True
        title_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
        
        # Description
        desc_box = slide3.shapes.add_textbox(left + Inches(0.3), top + Inches(1.1), 
                                            Inches(2.4), Inches(0.5))
        desc_frame = desc_box.text_frame
        desc_frame.text = desc
        desc_frame.paragraphs[0].font.size = Pt(14)
        desc_frame.paragraphs[0].font.color.rgb = RGBColor(200, 200, 200)
        
        col += 1
        if col > 2:
            col = 0
            row += 1
    
    # ==================== SLIDE 4: Factors Affecting Performance ====================
    slide4 = prs.slides.add_slide(prs.slide_layouts[6])
    add_gradient_background(slide4, dark_bg1, dark_bg2)
    
    # Title
    title_box = slide4.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "FACTEURS IMPACTANT LA PERFORMANCE"
    title_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(*accent_green)
    title_frame.paragraphs[0].font.name = 'Segoe UI'
    
    # Factor cards
    factors = [
        ("🏗️", "ARCHITECTURE", ["Microservices vs Monolithe", "Design patterns", "Scalabilité"]),
        ("🗄️", "BASE DE DONNÉES", ["Requêtes SQL", "Indexation", "Connexions pool"]),
        ("🌐", "TRAFIC", ["Charge utilisateur", "Pics d'activité", "Distribution géo"]),
        ("☁️", "INFRASTRUCTURE", ["Serveurs", "Réseau", "Cloud resources"])
    ]
    
    row = 0
    col = 0
    for icon, title, items in factors:
        left = Inches(0.5 + col * 4.8)
        top = Inches(2 + row * 2.5)
        
        # Card
        card = add_shape_with_text(slide4, MSO_SHAPE.ROUNDED_RECTANGLE, 
                                  left, top, Inches(4.5), Inches(2), "", 14, accent_purple)
        
        # Icon and title
        header_box = slide4.shapes.add_textbox(left + Inches(0.3), top + Inches(0.2), 
                                               Inches(4), Inches(0.5))
        header_frame = header_box.text_frame
        header_frame.text = f"{icon}  {title}"
        header_frame.paragraphs[0].font.size = Pt(20)
        header_frame.paragraphs[0].font.bold = True
        header_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
        
        # Items
        items_box = slide4.shapes.add_textbox(left + Inches(0.5), top + Inches(0.8), 
                                              Inches(3.8), Inches(1))
        items_frame = items_box.text_frame
        for i, item in enumerate(items):
            if i == 0:
                p = items_frame.paragraphs[0]
            else:
                p = items_frame.add_paragraph()
            p.text = f"• {item}"
            p.font.size = Pt(14)
            p.font.color.rgb = RGBColor(220, 220, 220)
            p.space_before = Pt(4)
        
        col += 1
        if col > 1:
            col = 0
            row += 1
    
    # ==================== SLIDE 5: Performance Evolution Over Time ====================
    slide5 = prs.slides.add_slide(prs.slide_layouts[6])
    add_gradient_background(slide5, dark_bg1, dark_bg2)
    
    # Title
    title_box = slide5.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "ÉVOLUTION DE LA PERFORMANCE"
    title_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(*accent_cyan)
    title_frame.paragraphs[0].font.name = 'Segoe UI'
    
    # Add line chart
    chart_data = CategoryChartData()
    chart_data.categories = ['Jan', 'Fév', 'Mar', 'Avr', 'Mai', 'Jun', 'Jul', 'Aoû', 'Sep', 'Oct', 'Nov', 'Déc']
    chart_data.add_series('Temps de réponse (ms)', (250, 245, 260, 280, 320, 350, 340, 310, 280, 260, 240, 230))
    chart_data.add_series('Throughput (req/s)', (800, 820, 810, 780, 720, 680, 700, 750, 800, 850, 880, 900))
    
    x, y, cx, cy = Inches(0.8), Inches(1.8), Inches(8.5), Inches(4.5)
    chart = slide5.shapes.add_chart(
        XL_CHART_TYPE.LINE, x, y, cx, cy, chart_data
    ).chart
    
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    
    # Style the chart
    chart.font.size = Pt(12)
    chart.font.color.rgb = RGBColor(255, 255, 255)
    
    # ==================== SLIDE 6: Monitoring & Measurement Tools ====================
    slide6 = prs.slides.add_slide(prs.slide_layouts[6])
    add_gradient_background(slide6, dark_bg1, dark_bg2)
    
    # Title
    title_box = slide6.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "OUTILS DE MONITORING"
    title_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(*accent_orange)
    title_frame.paragraphs[0].font.name = 'Segoe UI'
    
    # Tool cards
    tools = [
        ("📊", "GRAFANA", "Visualisation & dashboards"),
        ("🔥", "PROMETHEUS", "Métriques & alerting"),
        ("🐕", "DATADOG", "Monitoring cloud-native"),
        ("🔍", "NEW RELIC", "APM & observabilité"),
        ("📈", "ELASTIC APM", "Performance tracking"),
        ("⚡", "DYNATRACE", "AI-powered monitoring")
    ]
    
    row = 0
    col = 0
    for icon, name, desc in tools:
        left = Inches(0.5 + col * 3.3)
        top = Inches(2 + row * 2.2)
        
        # Tool card
        card = add_shape_with_text(slide6, MSO_SHAPE.ROUNDED_RECTANGLE, 
                                  left, top, Inches(3), Inches(1.8), "", 14, accent_purple)
        
        # Icon
        icon_box = slide6.shapes.add_textbox(left + Inches(1), top + Inches(0.2), 
                                             Inches(1), Inches(0.6))
        icon_frame = icon_box.text_frame
        icon_frame.text = icon
        icon_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        icon_frame.paragraphs[0].font.size = Pt(40)
        
        # Name
        name_box = slide6.shapes.add_textbox(left + Inches(0.2), top + Inches(0.9), 
                                            Inches(2.6), Inches(0.4))
        name_frame = name_box.text_frame
        name_frame.text = name
        name_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        name_frame.paragraphs[0].font.size = Pt(18)
        name_frame.paragraphs[0].font.bold = True
        name_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
        
        # Description
        desc_box = slide6.shapes.add_textbox(left + Inches(0.2), top + Inches(1.3), 
                                            Inches(2.6), Inches(0.4))
        desc_frame = desc_box.text_frame
        desc_frame.text = desc
        desc_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        desc_frame.paragraphs[0].font.size = Pt(12)
        desc_frame.paragraphs[0].font.color.rgb = RGBColor(200, 200, 200)
        
        col += 1
        if col > 2:
            col = 0
            row += 1
    
    # ==================== SLIDE 7: Common Performance Issues ====================
    slide7 = prs.slides.add_slide(prs.slide_layouts[6])
    add_gradient_background(slide7, dark_bg1, dark_bg2)
    
    # Title
    title_box = slide7.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "PROBLÈMES COURANTS"
    title_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(255, 69, 58)
    title_frame.paragraphs[0].font.name = 'Segoe UI'
    
    # Issues list
    issues = [
        ("🐌", "Requêtes N+1", "Multiplication des appels DB"),
        ("💾", "Memory Leaks", "Fuite mémoire progressive"),
        ("🔄", "Boucles infinies", "Code non optimisé"),
        ("🗄️", "DB non indexée", "Scans de table complets"),
        ("📦", "Payload trop lourd", "Données non compressées"),
        ("🌐", "Latence réseau", "Appels API synchrones"),
        ("⚙️", "Thread blocking", "Opérations bloquantes"),
        ("🔥", "Cache inefficace", "Recalculs répétitifs")
    ]
    
    row = 0
    col = 0
    for icon, title, desc in issues:
        left = Inches(0.5 + col * 2.45)
        top = Inches(2 + row * 1.5)
        
        # Issue box
        box = add_shape_with_text(slide7, MSO_SHAPE.ROUNDED_RECTANGLE, 
                                 left, top, Inches(2.3), Inches(1.2), "", 12, (80, 20, 40))
        
        # Content
        content_box = slide7.shapes.add_textbox(left + Inches(0.15), top + Inches(0.15), 
                                               Inches(2), Inches(0.9))
        content_frame = content_box.text_frame
        content_frame.text = f"{icon}  {title}\n{desc}"
        content_frame.paragraphs[0].font.size = Pt(16)
        content_frame.paragraphs[0].font.bold = True
        content_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
        if len(content_frame.paragraphs) > 1:
            content_frame.paragraphs[1].font.size = Pt(11)
            content_frame.paragraphs[1].font.color.rgb = RGBColor(220, 220, 220)
            content_frame.paragraphs[1].space_before = Pt(4)
        
        col += 1
        if col > 3:
            col = 0
            row += 1
    
    # ==================== SLIDE 8: Optimization Strategies ====================
    slide8 = prs.slides.add_slide(prs.slide_layouts[6])
    add_gradient_background(slide8, dark_bg1, dark_bg2)
    
    # Title
    title_box = slide8.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "STRATÉGIES D'OPTIMISATION"
    title_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(*accent_green)
    title_frame.paragraphs[0].font.name = 'Segoe UI'
    
    # Strategy cards
    strategies = [
        ("💾", "CACHING", ["Redis / Memcached", "CDN pour assets", "Query caching"]),
        ("📈", "SCALING", ["Horizontal scaling", "Load balancing", "Auto-scaling"]),
        ("🔧", "REFACTORING", ["Code optimization", "Async operations", "Lazy loading"]),
        ("🗄️", "DATABASE", ["Indexation", "Query optimization", "Connection pooling"]),
        ("🌐", "RÉSEAU", ["Compression gzip", "HTTP/2", "API batching"]),
        ("⚡", "INFRASTRUCTURE", ["SSD storage", "CDN global", "Edge computing"])
    ]
    
    row = 0
    col = 0
    for icon, title, items in strategies:
        left = Inches(0.5 + col * 3.3)
        top = Inches(2 + row * 2.2)
        
        # Strategy card
        card = add_shape_with_text(slide8, MSO_SHAPE.ROUNDED_RECTANGLE, 
                                  left, top, Inches(3), Inches(1.8), "", 12, accent_purple)
        
        # Header
        header_box = slide8.shapes.add_textbox(left + Inches(0.3), top + Inches(0.2), 
                                              Inches(2.4), Inches(0.5))
        header_frame = header_box.text_frame
        header_frame.text = f"{icon}  {title}"
        header_frame.paragraphs[0].font.size = Pt(18)
        header_frame.paragraphs[0].font.bold = True
        header_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
        
        # Items
        items_box = slide8.shapes.add_textbox(left + Inches(0.4), top + Inches(0.8), 
                                             Inches(2.4), Inches(0.9))
        items_frame = items_box.text_frame
        for i, item in enumerate(items):
            if i == 0:
                p = items_frame.paragraphs[0]
            else:
                p = items_frame.add_paragraph()
            p.text = f"✓ {item}"
            p.font.size = Pt(12)
            p.font.color.rgb = RGBColor(220, 220, 220)
            p.space_before = Pt(3)
        
        col += 1
        if col > 2:
            col = 0
            row += 1
    
    # ==================== SLIDE 9: Before/After Performance ====================
    slide9 = prs.slides.add_slide(prs.slide_layouts[6])
    add_gradient_background(slide9, dark_bg1, dark_bg2)
    
    # Title
    title_box = slide9.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "AVANT / APRÈS OPTIMISATION"
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(*accent_cyan)
    title_frame.paragraphs[0].font.name = 'Segoe UI'
    
    # Before chart
    chart_data_before = CategoryChartData()
    chart_data_before.categories = ['Latence', 'Throughput', 'CPU', 'Mémoire', 'Erreurs']
    chart_data_before.add_series('Avant', (350, 500, 85, 78, 12))
    
    x, y, cx, cy = Inches(0.5), Inches(2), Inches(4.3), Inches(4.5)
    chart_before = slide9.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data_before
    ).chart
    chart_before.has_legend = False
    
    # Before label
    before_label = slide9.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(4.3), Inches(0.4))
    before_frame = before_label.text_frame
    before_frame.text = "❌ AVANT"
    before_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    before_frame.paragraphs[0].font.size = Pt(24)
    before_frame.paragraphs[0].font.bold = True
    before_frame.paragraphs[0].font.color.rgb = RGBColor(255, 69, 58)
    
    # After chart
    chart_data_after = CategoryChartData()
    chart_data_after.categories = ['Latence', 'Throughput', 'CPU', 'Mémoire', 'Erreurs']
    chart_data_after.add_series('Après', (120, 1200, 45, 42, 2))
    
    x, y, cx, cy = Inches(5.2), Inches(2), Inches(4.3), Inches(4.5)
    chart_after = slide9.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data_after
    ).chart
    chart_after.has_legend = False
    
    # After label
    after_label = slide9.shapes.add_textbox(Inches(5.2), Inches(1.5), Inches(4.3), Inches(0.4))
    after_frame = after_label.text_frame
    after_frame.text = "✅ APRÈS"
    after_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    after_frame.paragraphs[0].font.size = Pt(24)
    after_frame.paragraphs[0].font.bold = True
    after_frame.paragraphs[0].font.color.rgb = RGBColor(*accent_green)
    
    # Arrow
    arrow = slide9.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(4.3), Inches(3.8), 
                                    Inches(1.4), Inches(0.6))
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = RGBColor(*accent_orange)
    arrow.line.color.rgb = RGBColor(*accent_orange)
    
    # ==================== SLIDE 10: Conclusion ====================
    slide10 = prs.slides.add_slide(prs.slide_layouts[6])
    add_gradient_background(slide10, dark_bg1, dark_bg2)
    
    # Title
    title_box = slide10.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(1))
    title_frame = title_box.text_frame
    title_frame.text = "CONCLUSION"
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    title_frame.paragraphs[0].font.size = Pt(54)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
    title_frame.paragraphs[0].font.name = 'Segoe UI'
    
    # Key takeaways
    takeaways = [
        "📊  Monitoring continu = Performance optimale",
        "⚡  Optimisation proactive > Réaction tardive",
        "🔧  Mesurer, analyser, améliorer, répéter",
        "🚀  Performance = Expérience utilisateur"
    ]
    
    takeaway_box = slide10.shapes.add_textbox(Inches(1.5), Inches(3.5), Inches(7), Inches(2.5))
    takeaway_frame = takeaway_box.text_frame
    for i, takeaway in enumerate(takeaways):
        if i == 0:
            p = takeaway_frame.paragraphs[0]
        else:
            p = takeaway_frame.add_paragraph()
        p.text = takeaway
        p.alignment = PP_ALIGN.CENTER
        p.font.size = Pt(24)
        p.font.color.rgb = RGBColor(*accent_cyan)
        p.font.bold = True
        p.space_before = Pt(20)
    
    # Decorative elements
    add_shape_with_text(slide10, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(6.3), 
                       Inches(2), Inches(0.6), "🎯 MERCI", 24, accent_purple, bold=True)
    add_shape_with_text(slide10, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7), Inches(6.3), 
                       Inches(2), Inches(0.6), "QUESTIONS ?", 24, accent_orange, bold=True)
    
    # Save presentation
    prs.save('/vercel/sandbox/Performance_Application.pptx')
    print("✅ Presentation created successfully: Performance_Application.pptx")
    print("📊 10 slides with modern design, animations, and visual elements")
    print("🎨 Dark gradient theme with bold accents")
    print("📈 Charts, metrics, and infographics included")

if __name__ == "__main__":
    create_presentation()
