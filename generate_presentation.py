#!/usr/bin/env python3
"""
Energy Conservation in Soda Ash Manufacturing Plant - Presentation Generator
90-Slide Professional Industrial Presentation
Author: Energy Conservation Team
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, Rectangle, FancyArrowPatch
import numpy as np
import io

# Color Scheme - Blue-Grey Industrial
COLOR_DARK_BLUE = RGBColor(31, 62, 102)
COLOR_LIGHT_BLUE = RGBColor(65, 132, 204)
COLOR_GREY = RGBColor(128, 128, 128)
COLOR_WHITE = RGBColor(255, 255, 255)
COLOR_ACCENT = RGBColor(245, 130, 32)
COLOR_GREEN = RGBColor(52, 168, 83)
COLOR_RED = RGBColor(220, 53, 69)

def create_presentation():
    """Create main presentation object"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    return prs

def add_title_slide(prs, title, subtitle=""):
    """Add a title slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = COLOR_DARK_BLUE
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.word_wrap = True
    p = title_frame.paragraphs[0]
    p.text = title
    p.font.size = Pt(54)
    p.font.bold = True
    p.font.color.rgb = COLOR_WHITE
    p.alignment = PP_ALIGN.CENTER
    
    if subtitle:
        subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(4), Inches(9), Inches(2))
        subtitle_frame = subtitle_box.text_frame
        subtitle_frame.word_wrap = True
        p = subtitle_frame.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(24)
        p.font.color.rgb = COLOR_LIGHT_BLUE
        p.alignment = PP_ALIGN.CENTER
    
    return slide

def add_content_slide(prs, title, content_items=None):
    """Add a content slide with title and bullet points"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(245, 245, 245)
    
    header_shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(1))
    header_shape.fill.solid()
    header_shape.fill.fore_color.rgb = COLOR_DARK_BLUE
    header_shape.line.color.rgb = COLOR_DARK_BLUE
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    p = title_frame.paragraphs[0]
    p.text = title
    p.font.size = Pt(40)
    p.font.bold = True
    p.font.color.rgb = COLOR_WHITE
    
    if content_items:
        left = Inches(0.5)
        top = Inches(1.3)
        width = Inches(9)
        height = Inches(5.7)
        
        text_box = slide.shapes.add_textbox(left, top, width, height)
        text_frame = text_box.text_frame
        text_frame.word_wrap = True
        
        for i, item in enumerate(content_items):
            if i == 0:
                p = text_frame.paragraphs[0]
            else:
                p = text_frame.add_paragraph()
            
            p.text = item
            p.font.size = Pt(14)
            p.font.color.rgb = COLOR_DARK_BLUE
            p.space_before = Pt(6)
            p.space_after = Pt(6)
            p.level = 0
    
    return slide

def create_pie_chart_image(labels, sizes, title=""):
    """Create a pie chart image"""
    fig, ax = plt.subplots(figsize=(8, 6), facecolor='white')
    colors_hex = ['#1f3e66', '#4184cc', '#f58220', '#34a853', '#dc3545', '#808080']
    colors = colors_hex[:len(labels)]
    
    wedges, texts, autotexts = ax.pie(sizes, labels=labels, autopct='%1.1f%%', colors=colors, startangle=90)
    
    for autotext in autotexts:
        autotext.set_color('white')
        autotext.set_fontsize(11)
        autotext.set_weight('bold')
    
    for text in texts:
        text.set_fontsize(10)
        text.set_weight('bold')
    
    ax.set_title(title, fontsize=14, fontweight='bold', color='#1f3e66')
    plt.tight_layout()
    
    img_stream = io.BytesIO()
    plt.savefig(img_stream, format='png', dpi=150, bbox_inches='tight', facecolor='white')
    img_stream.seek(0)
    plt.close()
    return img_stream

def create_bar_chart_image(labels, values, title="", ylabel=""):
    """Create a bar chart image"""
    fig, ax = plt.subplots(figsize=(10, 6), facecolor='white')
    colors_list = ['#1f3e66', '#4184cc', '#f58220', '#34a853', '#dc3545', '#808080']
    bar_colors = [colors_list[i % len(colors_list)] for i in range(len(labels))]
    
    bars = ax.bar(range(len(labels)), values, color=bar_colors, edgecolor='black', linewidth=1.5)
    
    ax.set_xticks(range(len(labels)))
    ax.set_xticklabels(labels, fontsize=10, fontweight='bold', rotation=45, ha='right')
    ax.set_ylabel(ylabel, fontsize=11, fontweight='bold')
    ax.set_title(title, fontsize=14, fontweight='bold', color='#1f3e66')
    
    for bar in bars:
        height = bar.get_height()
        ax.text(bar.get_x() + bar.get_width()/2., height, f'{height:.1f}',
                ha='center', va='bottom', fontweight='bold', fontsize=10)
    
    ax.grid(axis='y', alpha=0.3, linestyle='--')
    plt.tight_layout()
    
    img_stream = io.BytesIO()
    plt.savefig(img_stream, format='png', dpi=150, bbox_inches='tight', facecolor='white')
    img_stream.seek(0)
    plt.close()
    return img_stream

def create_process_flow_image(title=""):
    """Create a process flow diagram"""
    fig, ax = plt.subplots(figsize=(10, 6), facecolor='white')
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6)
    ax.axis('off')
    
    ax.text(5, 5.5, title, fontsize=14, fontweight='bold', ha='center', color='#1f3e66')
    
    boxes = [(1, 3, "INPUT"), (3.5, 3, "PROCESS"), (6, 3, "TREATMENT"), (8.5, 3, "OUTPUT")]
    
    for x, y, text in boxes:
        rect = FancyBboxPatch((x-0.4, y-0.3), 0.8, 0.6, boxstyle="round,pad=0.05",
                             edgecolor='#1f3e66', facecolor='#4184cc', linewidth=2)
        ax.add_patch(rect)
        ax.text(x, y, text, fontsize=10, fontweight='bold', ha='center', va='center', color='white')
    
    for i in range(len(boxes)-1):
        x1, y1 = boxes[i][0] + 0.5, boxes[i][1]
        x2, y2 = boxes[i+1][0] - 0.5, boxes[i+1][1]
        arrow = FancyArrowPatch((x1, y1), (x2, y2), arrowstyle='->', mutation_scale=30,
                              color='#1f3e66', linewidth=2)
        ax.add_patch(arrow)
    
    plt.tight_layout()
    img_stream = io.BytesIO()
    plt.savefig(img_stream, format='png', dpi=150, bbox_inches='tight', facecolor='white')
    img_stream.seek(0)
    plt.close()
    return img_stream

def create_sankey_image(title=""):
    """Create a simplified Sankey diagram"""
    fig, ax = plt.subplots(figsize=(10, 6), facecolor='white')
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.axis('off')
    
    ax.text(5, 9.5, title, fontsize=14, fontweight='bold', ha='center', color='#1f3e66')
    
    source_labels = ['Raw Material A', 'Raw Material B', 'Raw Material C']
    target_labels = ['Product', 'Waste', 'By-product']
    values = [60, 25, 15]
    
    source_y_positions = np.linspace(8, 2, len(source_labels))
    for i, (label, y) in enumerate(zip(source_labels, source_y_positions)):
        rect = Rectangle((0.5, y-0.3), 1.5, 0.6, facecolor='#4184cc', edgecolor='#1f3e66', linewidth=2)
        ax.add_patch(rect)
        ax.text(1.25, y, label, fontsize=9, fontweight='bold', ha='center', va='center', color='white')
    
    target_y_positions = np.linspace(8, 2, len(target_labels))
    for i, (label, y) in enumerate(zip(target_labels, target_y_positions)):
        rect = Rectangle((8, y-0.3), 1.5, 0.6, facecolor='#f58220', edgecolor='#1f3e66', linewidth=2)
        ax.add_patch(rect)
        ax.text(8.75, y, label, fontsize=9, fontweight='bold', ha='center', va='center', color='white')
    
    for i, (source_y, value) in enumerate(zip(source_y_positions, values)):
        target_y = target_y_positions[i] if i < len(target_y_positions) else 5
        arrow = FancyArrowPatch((2.2, source_y), (8, target_y), arrowstyle='->', 
                              mutation_scale=20, color='#4184cc', linewidth=2, alpha=0.7)
        ax.add_patch(arrow)
        mid_x, mid_y = 5, (source_y + target_y) / 2
        ax.text(mid_x, mid_y, f'{value}%', fontsize=10, fontweight='bold', 
               ha='center', bbox=dict(boxstyle='round', facecolor='white', edgecolor='#1f3e66'))
    
    plt.tight_layout()
    img_stream = io.BytesIO()
    plt.savefig(img_stream, format='png', dpi=150, bbox_inches='tight', facecolor='white')
    img_stream.seek(0)
    plt.close()
    return img_stream

def create_pareto_chart(title=""):
    """Create a Pareto chart"""
    fig, ax1 = plt.subplots(figsize=(10, 6), facecolor='white')
    
    categories = ['Calciner\nHeat Loss', 'Pump\nInefficiency', 'Compressed\nAir Leakage', 
                  'Fan/Blower\nLoss', 'Equipment\nIdling']
    values = [35, 25, 20, 12, 8]
    cumulative = np.cumsum(values)
    
    bars = ax1.bar(categories, values, color='#4184cc', edgecolor='#1f3e66', linewidth=1.5, alpha=0.7)
    ax1.set_ylabel('Energy Loss (%)', fontsize=11, fontweight='bold', color='#1f3e66')
    ax1.set_title(title, fontsize=14, fontweight='bold', color='#1f3e66')
    ax1.set_ylim(0, 40)
    
    for bar in bars:
        height = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width()/2., height, f'{height:.0f}%',
                ha='center', va='bottom', fontweight='bold', fontsize=10)
    
    ax2 = ax1.twinx()
    ax2.plot(categories, cumulative, color='#dc3545', marker='o', linewidth=3, markersize=8)
    ax2.set_ylabel('Cumulative %', fontsize=11, fontweight='bold', color='#dc3545')
    ax2.set_ylim(0, 110)
    
    plt.tight_layout()
    img_stream = io.BytesIO()
    plt.savefig(img_stream, format='png', dpi=150, bbox_inches='tight', facecolor='white')
    img_stream.seek(0)
    plt.close()
    return img_stream

def add_slide_with_image(prs, title, image_stream):
    """Add slide with image"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(245, 245, 245)
    
    header_shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(0.8))
    header_shape.fill.solid()
    header_shape.fill.fore_color.rgb = COLOR_DARK_BLUE
    header_shape.line.color.rgb = COLOR_DARK_BLUE
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(9), Inches(0.6))
    title_frame = title_box.text_frame
    p = title_frame.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = COLOR_WHITE
    
    image_stream.seek(0)
    slide.shapes.add_picture(image_stream, Inches(0.5), Inches(1), width=Inches(9), height=Inches(6))
    
    return slide

def generate_full_presentation():
    """Generate complete 90-slide presentation"""
    prs = create_presentation()
    
    print("Generating 90-slide presentation...")
    print("="*70)
    
    # SECTION 1: INTRODUCTION (10 slides)
    print("[01/10] Generating Introduction slides (1-10)...")
    add_title_slide(prs, "ENERGY CONSERVATION IN SODA ASH MANUFACTURING PLANT",
                   "Strategies for Reducing Thermal and Electrical Energy Consumption\nThrough Process Optimization and Waste Heat Utilization")
    add_content_slide(prs, "AGENDA", ["• Introduction to Energy Conservation", "• Soda Ash Industry Overview", "• Solvay Process Overview", "• Energy Audit Concepts", "• Major Energy Consumers", "• Calciner Energy Conservation", "• Waste Heat Recovery", "• Pump & Compressor Optimization", "• Recommendations & Roadmap"])
    add_slide_with_image(prs, "What is Energy Conservation?", create_process_flow_image("Energy Efficiency Pyramid"))
    add_slide_with_image(prs, "Importance in Chemical Industries", create_bar_chart_image(['Soda Ash', 'Steel', 'Cement', 'Chemicals', 'Textiles'], [450, 650, 580, 380, 220], "Industrial Energy Consumption Comparison", "Energy Intensity (GJ/ton)"))
    add_slide_with_image(prs, "Global Energy Demand Trends", create_bar_chart_image(['2020', '2025', '2030', '2035', '2040'], [580, 620, 680, 750, 820], "Global Energy Demand Forecast (2020-2040)", "Total Energy (EJ/year)"))
    add_slide_with_image(prs, "Energy Cost Impact on Chemical Manufacturing", create_bar_chart_image(['Raw Material', 'Energy\n(Thermal)', 'Energy\n(Electrical)', 'Labor', 'Others'], [25, 35, 20, 12, 8], "Energy Cost Impact on Manufacturing", "% of Total Production Cost"))
    add_content_slide(prs, "Why Energy Conservation Matters in Soda Ash", ["• Energy is 35-40% of production cost", "• Thermal energy drives profitability", "• Waste heat represents hidden opportunity", "• Regulatory pressure on carbon emissions", "• Competitive advantage through efficiency", "• Supply chain sustainability requirements"])
    add_content_slide(prs, "Objectives of Energy Management", ["• Reduce specific energy consumption (SEC)", "• Minimize thermal energy losses", "• Optimize electrical energy usage", "• Recover and utilize waste heat", "• Improve equipment efficiency", "• Achieve ISO 50001 certification"])
    add_slide_with_image(prs, "Benefits of Energy Conservation", create_bar_chart_image(['Cost\nReduction', 'Environmental\nBenefit', 'Equipment\nLifetime', 'Production\nQuality', 'Carbon\nFootprint'], [85, 90, 75, 70, 95], "Benefits of Energy Conservation (%)", "Improvement Score"))
    add_content_slide(prs, "Key Performance Indicators (KPIs)", ["• SEC (Specific Energy Consumption): GJ/ton product", "• Energy Intensity: kWh/unit output", "• Cost per Ton Product: $/ton", "• Thermal Energy Consumption: GJ/day", "• Electrical Energy Consumption: MWh/day", "• Carbon Footprint: tCO2e/ton", "• Energy Audit Score: %"])
    
    # SECTION 2: SODA ASH INDUSTRY (10 slides)
    print("[02/10] Generating Soda Ash Industry slides (11-20)...")
    add_content_slide(prs, "Introduction to Soda Ash", ["• Chemical Formula: Na2CO3 (Sodium Carbonate)", "• Also known as washing soda or sal soda", "• Primary production method: Solvay Process", "• White crystalline powder at room temperature", "• Produced at 850-1000°C in calciner", "• Global production: ~60 million tons/year"])
    add_slide_with_image(prs, "Applications of Soda Ash", create_pie_chart_image(['Glass\nManufacturing', 'Detergents', 'Chemical\nIndustry', 'Water\nTreatment', 'Others'], [48, 22, 15, 10, 5]))
    add_slide_with_image(prs, "Role in Glass Industry", create_bar_chart_image(['Soda Ash', 'Limestone', 'Sand', 'Others'], [15, 8, 70, 7], "Soda Ash in Glass Manufacturing", "Market Share (%)"))
    add_content_slide(prs, "Role in Detergent Industry", ["• Water softening agent in detergents", "• Improves cleaning efficiency", "• Replacement for phosphates", "• Environmentally safe alkalinity builder", "• ~22% of global soda ash demand", "• Growing eco-friendly detergent market"])
    add_content_slide(prs, "Chemical Industry Applications", ["• Silicate production", "• Aluminum hydroxide synthesis", "• Sodium bicarbonate production", "• Pharmaceutical manufacturing", "• Food processing additives", "• Laboratory reagents"])
    add_content_slide(prs, "Water Treatment Applications", ["• pH adjustment and stabilization", "• Hardness reduction", "• Alkalinity enhancement", "• Corrosion control", "• Swimming pool treatment", "• Industrial cooling water treatment"])
    add_slide_with_image(prs, "Global Soda Ash Production", create_bar_chart_image(['China', 'USA', 'India', 'Turkey', 'Others'], [10.5, 8.2, 2.8, 1.5, 36.0], "Global Soda Ash Production", "Million Tons/Year"))
    add_content_slide(prs, "Indian Soda Ash Industry", ["• Production capacity: 2.8 million tons/year", "• Major producers: Tata Chemicals, Shree Cement", "• Growing domestic demand: Glass, detergents", "• Export market: SE Asia, Middle East", "• Energy cost: 35-40% of production cost", "• Focus on efficiency and sustainability"])
    add_slide_with_image(prs, "Plant Capacity and Production Overview", create_bar_chart_image(['Plant A', 'Plant B', 'Plant C', 'Plant D'], [450, 380, 320, 280], "Typical Plant Capacity Overview", "TPD (Tons Per Day)"))
    add_slide_with_image(prs, "Importance of Energy in Soda Ash Manufacturing", create_pie_chart_image(['Calciner Fuel', 'Electrical Energy', 'Ancillary\nHeating', 'Cooling', 'Others'], [45, 30, 15, 7, 3]))
    
    # SECTION 3: SOLVAY PROCESS (15 slides)
    print("[03/10] Generating Solvay Process slides (21-35)...")
    add_content_slide(prs, "Introduction to Solvay Process", ["• Industrial process for Na2CO3 production", "• Developed by Ernest Solvay (1861)", "• Most economical method globally", "• Raw materials: NaCl, CaCO3, NH3", "• Multi-stage process with heat recovery", "• Energy intensive: Calcination is key step"])
    add_slide_with_image(prs, "Raw Materials", create_sankey_image("Raw Materials in Solvay Process"))
    add_slide_with_image(prs, "Complete Solvay Process Flow Diagram", create_process_flow_image("Solvay Process - Complete Flow Diagram"))
    add_content_slide(prs, "Brine Preparation", ["• Raw NaCl solution from mining/evaporation", "• Concentration: 250-300 g/L", "• Saturation and purification steps", "• Removal of impurities (Mg2+, Ca2+, SO42-)", "• Temperature control: 25-40°C", "• Preheating before ammoniation"])
    add_content_slide(prs, "Brine Purification", ["• Add NaOH to precipitate impurities", "• Reaction: MgCl2 + 2NaOH -> Mg(OH)2 + 2NaCl", "• Settling and filtration stages", "• Multi-stage clarification", "• Final purity: >99.5%", "• Energy input: Minimal (ambient temperature)"])
    add_slide_with_image(prs, "Ammoniation Process", create_sankey_image("Ammoniation Tower Operations"))
    add_content_slide(prs, "Carbonation Process", ["• Ammonia-saturated brine + CO2 gas", "• Reaction: NaCl + CO2 + NH3 + H2O -> NaHCO3 + NH4Cl", "• Operating temperature: 10-20°C", "• Carbonation towers (4-6 stages typical)", "• CO2 from lime kiln (calciner)", "• Residence time: 1-2 hours"])
    add_slide_with_image(prs, "Sodium Bicarbonate Formation", create_bar_chart_image(['NaCl Input', 'NaHCO3\nFormed', 'Heat\nRequired', 'CO2\nUsed', 'NH3\nRecovered'], [100, 84, 45, 88, 92], "Sodium Bicarbonate Formation - Material Balance", "% of Input"))
    add_content_slide(prs, "Filtration System", ["• Separate NaHCO3 crystals from mother liquor", "• Vacuum filters or rotary filters typical", "• Filter capacity: 30-50 ton/hour", "• Energy: Motor-driven filtration", "• Cake washing to recover dissolved salts", "• Mother liquor recycled to ammonia recovery"])
    add_slide_with_image(prs, "Calcination Process", create_process_flow_image("Calcination Process - Critical Energy Stage"))
    add_content_slide(prs, "Product Recovery", ["• NaHCO3 -> Na2CO3 + H2O + CO2 (via heating)", "• Calcination temperature: 850-1000°C", "• Thermal decomposition reaction", "• Direct or indirect heating methods", "• Product cooling and crystallization", "• Packaging: Bulk or bags (25-50 kg)"])
    add_slide_with_image(prs, "Ammonia Recovery Cycle", create_sankey_image("Ammonia Recovery and Recycling Cycle"))
    add_slide_with_image(prs, "Material Balance", create_sankey_image("Material Balance - Solvay Process"))
    add_slide_with_image(prs, "Energy Flow Through Process", create_sankey_image("Energy Flow Through Solvay Process"))
    add_slide_with_image(prs, "Major Energy Loss Points", create_pareto_chart("Major Energy Loss Points in Solvay Process"))
    
    # SECTION 4: ENERGY AUDIT (10 slides)
    print("[04/10] Generating Energy Audit slides (36-45)...")
    add_content_slide(prs, "What is Energy Audit?", ["• Systematic evaluation of energy usage", "• Identifies inefficiencies and losses", "• Quantifies energy conservation opportunities", "• Estimates cost savings and ROI", "• Baseline for energy management plan", "• Key step in ISO 50001 certification"])
    add_content_slide(prs, "Types of Energy Audits", ["• Level 1: Walk-through audit (4-8 hours)", "• Level 2: Detailed audit (2-4 weeks)", "• Level 3: Investment-grade audit (1-3 months)", "• Compliance audits (regulatory requirements)", "• Energy management audits (systematic review)", "• Equipment-specific audits (focused analysis)"])
    add_slide_with_image(prs, "Energy Audit Methodology", create_process_flow_image("Energy Audit Methodology - Step-by-Step"))
    add_content_slide(prs, "Data Collection Techniques", ["• Utility bills (electricity, gas, steam)", "• Equipment nameplates and specifications", "• Direct measurement instruments", "• Process flow diagrams review", "• Operational records analysis", "• Staff interviews and observations"])
    add_slide_with_image(prs, "Energy Mapping", create_sankey_image("Energy Mapping - Plant-wide Overview"))
    add_slide_with_image(prs, "Plant Energy Balance", create_bar_chart_image(['Total Input', 'Calcination', 'Cooling', 'Auxiliary', 'Waste Heat'], [100, 45, 20, 15, 20], "Plant Energy Balance", "% of Total Energy"))
    add_content_slide(prs, "Measurement Instruments", ["• Power analyzer: Real-time electrical measurements", "• Thermal imaging camera: Heat loss detection", "• Ultrasonic detector: Compressed air leaks", "• Flow meter: Liquid/gas flow measurement", "• Data logger: Continuous monitoring", "• Fuel analyzer: Combustion efficiency"])
    add_content_slide(prs, "Identifying Energy Losses (Fishbone Analysis)", ["• Equipment: Inefficient motors, worn seals", "• Process: Poor control, suboptimal settings", "• People: Lack of awareness, poor maintenance", "• Material: Leaks, spillage, waste", "• Environment: Heat loss, infiltration", "• System: Oversized equipment, poor design"])
    add_slide_with_image(prs, "Benchmarking", create_bar_chart_image(['Your Plant', 'Best\nPerformer', 'Industry\nAverage', 'Worst\nPerformer'], [4.2, 3.5, 4.0, 5.2], "Benchmarking - SEC Comparison", "Specific Energy Consumption (GJ/ton)"))
    add_content_slide(prs, "Audit Reporting & KPIs", ["• Current energy consumption baseline", "• Identified conservation opportunities", "• Estimated savings (annual, lifetime)", "• Implementation cost and ROI", "• Priority and feasibility assessment", "• Performance tracking framework"])
    
    # SECTION 5: MAJOR ENERGY CONSUMERS (10 slides)
    print("[05/10] Generating Major Energy Consumers slides (46-55)...")
    add_slide_with_image(prs, "Overall Energy Consumption Distribution", create_pie_chart_image(['Calciner', 'Fans/Blowers', 'Pumps', 'Compressors', 'Others'], [45, 20, 15, 12, 8]))
    add_slide_with_image(prs, "Calciner Energy Demand", create_bar_chart_image(['Thermal', 'Cooling', 'Drive Motor', 'Dust\nCollection', 'Fans'], [70, 12, 8, 5, 5], "Calciner Energy Demand Breakdown", "% of Calciner Energy"))
    add_content_slide(prs, "Heat Transfer Mechanisms in Calciner", ["• Conduction: Direct contact with hot surfaces", "• Convection: Hot gas circulation", "• Radiation: Heat transfer from refractory", "• Evaporative cooling: Moisture removal", "• Sensible heating: Temperature rise", "• Latent heat: Phase change energy"])
    add_slide_with_image(prs, "Calciner Energy Losses", create_pareto_chart("Calciner Energy Losses - Root Cause Analysis"))
    add_slide_with_image(prs, "Compressors", create_process_flow_image("Compressor System Layout & Energy Flow"))
    add_content_slide(prs, "Compressed Air Distribution System", ["• Air intake: 20-25°C ambient", "• Multi-stage compression: 6-8 bar", "• Air dryers and filters: Additional power", "• Distribution piping: Leakage losses", "• Pressure drops: 1-2 bar typical", "• Typical consumption: 15-20% of electrical"])
    add_slide_with_image(prs, "Pumps", create_bar_chart_image(['Cooling', 'Process', 'Utility', 'Recirculation', 'Drain'], [35, 30, 20, 10, 5], "Pump Energy Distribution", "% of Total Pump Power"))
    add_content_slide(prs, "Fans and Blowers", ["• Induced draft fans (IDF): Exhaust gas", "• Forced draft fans (FDF): Air supply", "• Process air fans: Carbonation towers", "• Cooling fans: Heat rejection", "• Power range: 100-500 kW typical", "• Efficiency range: 60-85% depending on design"])
    add_content_slide(prs, "Conveying Systems", ["• Belt conveyor: Horizontal transport", "• Screw conveyor: Vertical/angled movement", "• Pneumatic conveying: Dust collection", "• Bucket elevator: Vertical lifting", "• Energy per unit: 0.5-2 kWh/ton", "• Total plant consumption: 5-10% electrical"])
    add_slide_with_image(prs, "Utility Energy Consumption Analysis", create_bar_chart_image(['Electrical', 'Thermal\n(Steam)', 'Cooling\nWater', 'Compressed\nAir', 'Others'], [30, 45, 15, 7, 3], "Utility Energy Consumption Analysis", "% of Total Utility Cost"))
    
    # SECTION 6: CALCINER ENERGY CONSERVATION (10 slides)
    print("[06/10] Generating Calciner Energy Conservation slides (56-65)...")
    add_content_slide(prs, "Role of Calciner in Soda Ash Production", ["• Thermal decomposition of NaHCO3", "• Operating temperature: 850-1000°C", "• Largest thermal energy consumer", "• Energy requirement: 2.5-3.0 GJ/ton product", "• Multiple operational modes (fixed, rotary)", "• Critical process for product quality"])
    add_content_slide(prs, "Calcination Chemistry", ["• Primary reaction: 2NaHCO3 -> Na2CO3 + H2O + CO2", "• Endothermic reaction (requires heat input)", "• Energy requirement: ~2,250 kJ/kg NaHCO3", "• Temperature profile across furnace", "• Side reactions at high temperature", "• Residence time: 30-60 minutes"])
    add_slide_with_image(prs, "Heat Requirement Analysis", create_bar_chart_image(['Sensible Heat', 'Latent Heat', 'Radiation Loss', 'Conduction Loss', 'Miscellaneous'], [45, 35, 12, 6, 2], "Heat Requirement Analysis - Calcination", "% of Total Heat Input"))
    add_content_slide(prs, "Thermal Efficiency Calculation", ["• Thermal Efficiency = Useful Heat / Total Heat Input", "• Typical value: 65-75% in modern calciners", "• Industry best practice: >80%", "• Calculation example:", "  - Heat for decomposition: 2.5 GJ/ton", "  - Total fuel input: 3.5 GJ/ton", "  - Efficiency: (2.5/3.5) x 100 = 71.4%"])
    add_slide_with_image(prs, "Exhaust Gas Heat Loss", create_bar_chart_image(['Flue Gas\nSensible Heat', 'Radiation\nfrom Furnace', 'Unburnt\nFuel', 'Dust\nCarryover', 'Others'], [55, 25, 12, 5, 3], "Exhaust Gas Heat Loss Components", "% of Total Loss"))
    add_content_slide(prs, "Waste Heat Recovery Concept for Calciner", ["• Recover sensible heat from 400-500°C exhaust gas", "• Pre-heat incoming process air", "• Generate steam for other processes", "• Integration with ammonia recovery system", "• Potential recovery: 30-40% of exhaust heat", "• Payback period: 2-3 years"])
    add_content_slide(prs, "Heat Recovery Equipment", ["• Tube-and-shell heat exchangers", "• Plate fin heat exchangers", "• Regenerative air heaters", "• Economizers for preheating", "• Heat pipes and wickless heat pipes", "• Recuperators for process gas"])
    add_slide_with_image(prs, "Temperature Monitoring and Control", create_bar_chart_image(['Furnace Outlet', 'Heat Exchanger\nInlet', 'Heat Exchanger\nOutlet', 'Preheated\nAir', 'Stack\nTemperature'], [480, 470, 280, 250, 150], "Temperature Control & Monitoring", "Temperature (°C)"))
    add_slide_with_image(prs, "Case Study: Calciner Optimization", create_bar_chart_image(['Before\nOptimization', 'After\nOptimization'], [3.5, 2.8], "Case Study: Calciner Optimization Results", "Thermal Energy (GJ/ton)"))
    add_slide_with_image(prs, "Energy Saving Potential", create_bar_chart_image(['Current\nConsumption', 'Thermal\nRecovery', 'Combustion\nOptimization', 'Process\nControl', 'Target\nConsumption'], [3.5, 2.9, 2.6, 2.4, 2.4], "Calciner Energy Saving Potential - Roadmap", "Thermal Energy (GJ/ton)"))
    
    # SECTION 7: WASTE HEAT RECOVERY (10 slides)
    print("[07/10] Generating Waste Heat Recovery slides (66-75)...")
    add_content_slide(prs, "Waste Heat Recovery - Introduction", ["• Capture and reuse of thermal energy", "• Reduces fuel consumption significantly", "• Improves overall plant efficiency", "• Typical recovery: 20-40% of exhaust heat", "• Payback: 2-4 years depending on project", "• Environmental and economic benefits"])
    add_slide_with_image(prs, "Sources of Waste Heat in Soda Ash Plant", create_pie_chart_image(['Calciner\nExhaust', 'Cooler\nExhaust', 'Equipment\nCooling', 'Steam\nCondensate', 'Others'], [50, 20, 15, 10, 5]))
    add_content_slide(prs, "High Temperature Recovery Opportunities", ["• Calciner outlet: 450-500°C", "• Heat content suitable for:", "  - Direct preheating of combustion air", "  - Integration with ammonia recovery", "  - Steam generation at high pressure", "• Estimated recovery: 35-40%", "• Most economical heat recovery option"])
    add_content_slide(prs, "Medium Temperature Recovery Opportunities", ["• Cooler outlet: 80-150°C", "• Cooling water systems: 30-40°C", "• Applications:", "  - Space heating and preheating", "  - Low-pressure steam generation", "  - Process water heating", "• Estimated recovery: 20-25%"])
    add_slide_with_image(prs, "Heat Exchanger Fundamentals", create_process_flow_image("Heat Exchanger Fundamentals - Cross-Section"))
    add_content_slide(prs, "Types of Heat Exchangers", ["• Tube-and-shell: High capacity, versatile", "• Plate-fin: Compact, high efficiency", "• Air-cooled: Direct to atmosphere", "• Regenerative: Rotary wheel design", "• Economizers: Low temperature recovery", "• Heat pipe: Passive heat transfer"])
    add_slide_with_image(prs, "Process Heat Integration", create_sankey_image("Process Heat Integration Network"))
    add_content_slide(prs, "Pinch Analysis Concept", ["• Systematic approach to heat integration", "• Identifies minimum utility requirements", "• Determines maximum heat recovery potential", "• Grand composite curve shows targets", "• Typical results: 20-30% energy reduction", "• Tool for optimal energy planning"])
    add_content_slide(prs, "Industrial Applications of Waste Heat Recovery", ["• Flue gas economizers on calciner stack", "• Heat exchangers for process air preheating", "• Steam generation from high-temp gas", "• Absorption chillers for cooling", "• Heat pump integration for winter heating", "• Combined heat and power systems"])
    add_slide_with_image(prs, "Benefits Achieved", create_bar_chart_image(['Energy\nSavings', 'Cost\nReduction', 'Carbon\nReduction', 'ROI\nPercentage', 'Payback\nYears'], [28, 35, 32, 85, 2.5], "Waste Heat Recovery - Benefits Achieved", "% or Years"))
    
    # SECTION 8: PUMP ENERGY CONSERVATION (7 slides)
    print("[08/10] Generating Pump Energy Conservation slides (76-82)...")
    add_content_slide(prs, "Importance of Pumps in Soda Ash Plant", ["• Circulate process fluids (brine, condensate)", "• Cooling water distribution systems", "• Recirculation in various stages", "• Energy consumption: 10-15% of electrical", "• Often overlooked in energy studies", "• High potential for optimization"])
    add_slide_with_image(prs, "Pump Efficiency Concepts", create_bar_chart_image(['Hydraulic\nEfficiency', 'Volumetric\nEfficiency', 'Mechanical\nEfficiency', 'Overall\nEfficiency'], [88, 94, 92, 76], "Pump Efficiency Components", "Efficiency (%)"))
    add_content_slide(prs, "Common Energy Losses in Pump Systems", ["• Friction losses in impeller passages", "• Mechanical seal leakage and friction", "• Bearing losses and heat generation", "• Throttling losses in discharge valves", "• Excessive system pressure drop", "• Cavitation and recirculation losses"])
    add_slide_with_image(prs, "VFD Applications", create_bar_chart_image(['Fixed Speed', 'VFD Controlled', 'Best Practice\nVFD'], [100, 65, 50], "Pump Power Consumption - VFD Impact", "Relative Power (%)"))
    add_content_slide(prs, "Proper Pump Selection Criteria", ["• Match pump size to actual system needs", "• Select operating point near best efficiency", "• Consider variable load requirements", "• Material compatibility assessment", "• Maintenance and spare parts availability", "• Long-term lifecycle cost analysis"])
    add_content_slide(prs, "Pump Maintenance Best Practices", ["• Regular seal inspection and replacement", "• Bearing lubrication schedule", "• Impeller cleaning to remove deposits", "• Suction strainer monitoring", "• Alignment and vibration monitoring", "• Performance trend analysis"])
    add_slide_with_image(prs, "Pump Energy Saving Opportunities", create_bar_chart_image(['Current\nSystem', 'System\nOptimization', 'Pump\nUpgrade', 'VFD\nInstallation', 'Target\nPerformance'], [150, 135, 115, 95, 95], "Pump Energy Saving Opportunities", "Power Consumption (kW)"))
    
    # SECTION 9: COMPRESSOR ENERGY CONSERVATION (5 slides)
    print("[09/10] Generating Compressor Energy Conservation slides (83-87)...")
    add_slide_with_image(prs, "Compressed Air System Overview", create_process_flow_image("Compressed Air System - Overview & Components"))
    add_slide_with_image(prs, "Leakage Losses", create_bar_chart_image(['Good\nMaintenance', 'Average\nMaintenance', 'Poor\nMaintenance'], [5, 15, 30], "Compressed Air Leakage Losses", "% System Capacity Loss"))
    add_slide_with_image(prs, "Pressure Optimization", create_bar_chart_image(['6 bar', '7 bar', '8 bar', '9 bar', '10 bar'], [100, 125, 150, 175, 200], "Pressure vs Power Consumption - Compressor", "Relative Power (%)"))
    add_content_slide(prs, "Heat Recovery from Compressor Systems", ["• Compressor outlet air: 80-100°C", "• Recoverable heat: 30-40% of input", "• Applications:", "  - Space heating", "  - Hot water generation", "  - Process preheating", "• Cost-effective retrofit opportunity"])
    add_content_slide(prs, "Best Operating Practices - Compressed Air", ["• Regular maintenance and leak detection", "• Optimize operating pressure settings", "• Install proper filtration and drying", "• Recover waste heat from compressor", "• Use air instead of electric tools where possible", "• Monitor system performance continuously"])
    
    # SECTION 10: CONCLUSION (3 slides)
    print("[10/10] Generating Conclusion slides (88-90)...")
    add_slide_with_image(prs, "Summary of Energy Conservation Opportunities", create_bar_chart_image(['Calciner\nOptimization', 'Waste Heat\nRecovery', 'Pump\nEfficiency', 'Compressor\nOptimization', 'Electrical\nSaving', 'Total\nPotential'], [20, 18, 8, 5, 6, 57], "Energy Conservation Opportunities - Summary", "Potential Savings (% of Current)"))
    add_content_slide(prs, "Strategic Recommendations & Implementation Roadmap", ["• Phase 1 (0-6 months): Calciner optimization + monitoring", "• Phase 2 (6-12 months): Waste heat recovery integration", "• Phase 3 (12-18 months): Pump & compressor upgrades", "• Phase 4 (18-24 months): ISO 50001 certification", "• Implement digital energy management system", "• Expected payback: 2-3 years, ROI: >35%"])
    add_title_slide(prs, "Thank You", "For More Information:\nEnergy Management Team\nEnergy Conservation - Continuous Improvement")
    
    print("="*70)
    print(f"✓ Total slides generated: {len(prs.slides)}")
    print("="*70)
    
    return prs

if __name__ == "__main__":
    print("\n" + "="*70)
    print("ENERGY CONSERVATION PRESENTATION GENERATOR")
    print("Soda Ash Manufacturing Plant - 90 Slides")
    print("="*70 + "\n")
    
    try:
        prs = generate_full_presentation()
        output_file = "Energy_Conservation_Soda_Ash_Plant.pptx"
        prs.save(output_file)
        print(f"\n✓ SUCCESS: Presentation saved as '{output_file}'")
        print(f"✓ File ready: Check current directory")
        print(f"✓ Ready to use: Open in PowerPoint or compatible software")
        print("\n" + "="*70 + "\n")
    except Exception as e:
        print(f"\n✗ ERROR: {str(e)}")
        import traceback
        traceback.print_exc()
