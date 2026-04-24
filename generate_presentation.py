from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

def add_title_slide(prs, title, subtitle1, subtitle2):
    """Add a title slide to the presentation"""
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Add background color
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(25, 55, 109)  # Dark blue
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.word_wrap = True
    title_frame.text = title
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(54)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Add subtitle 1
    subtitle1_box = slide.shapes.add_textbox(Inches(0.5), Inches(4.2), Inches(9), Inches(1))
    subtitle1_frame = subtitle1_box.text_frame
    subtitle1_frame.word_wrap = True
    subtitle1_frame.text = subtitle1
    subtitle1_para = subtitle1_frame.paragraphs[0]
    subtitle1_para.font.size = Pt(24)
    subtitle1_para.font.color.rgb = RGBColor(173, 216, 230)  # Light blue
    subtitle1_para.alignment = PP_ALIGN.CENTER
    
    # Add subtitle 2
    subtitle2_box = slide.shapes.add_textbox(Inches(0.5), Inches(5.5), Inches(9), Inches(1))
    subtitle2_frame = subtitle2_box.text_frame
    subtitle2_frame.word_wrap = True
    subtitle2_frame.text = subtitle2
    subtitle2_para = subtitle2_frame.paragraphs[0]
    subtitle2_para.font.size = Pt(20)
    subtitle2_para.font.color.rgb = RGBColor(200, 200, 200)
    subtitle2_para.alignment = PP_ALIGN.CENTER

def add_content_slide(prs, title, content_list):
    """Add a content slide with title and bullet points"""
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Add background color
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(245, 247, 250)  # Light gray-blue
    
    # Add title bar
    title_shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(1))
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = RGBColor(25, 55, 109)  # Dark blue
    title_shape.line.color.rgb = RGBColor(25, 55, 109)
    
    # Add title text
    title_frame = title_shape.text_frame
    title_frame.text = title
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(40)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.space_before = Pt(8)
    title_para.space_after = Pt(8)
    title_frame.margin_left = Inches(0.5)
    
    # Add content
    content_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.3), Inches(8.4), Inches(5.2))
    text_frame = content_box.text_frame
    text_frame.word_wrap = True
    
    for i, point in enumerate(content_list):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        
        p.text = point
        p.font.size = Pt(18)
        p.font.color.rgb = RGBColor(40, 40, 40)
        p.level = 0
        p.space_before = Pt(6)
        p.space_after = Pt(6)
        p.line_spacing = 1.15

def add_conclusion_slide(prs, title, intro_text, bullet_points, closing_text):
    """Add a conclusion slide with special formatting"""
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Add background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(245, 247, 250)
    
    # Add title bar
    title_shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(1))
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = RGBColor(25, 55, 109)
    title_shape.line.color.rgb = RGBColor(25, 55, 109)
    
    title_frame = title_shape.text_frame
    title_frame.text = title
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(40)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.space_before = Pt(8)
    title_frame.margin_left = Inches(0.5)
    
    # Add intro text
    intro_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.3), Inches(8.4), Inches(1))
    intro_frame = intro_box.text_frame
    intro_frame.word_wrap = True
    intro_p = intro_frame.paragraphs[0]
    intro_p.text = intro_text
    intro_p.font.size = Pt(18)
    intro_p.font.color.rgb = RGBColor(40, 40, 40)
    intro_p.line_spacing = 1.15
    
    # Add bullet points with checkmarks
    content_box = slide.shapes.add_textbox(Inches(2), Inches(2.5), Inches(6), Inches(3))
    text_frame = content_box.text_frame
    text_frame.word_wrap = True
    
    for i, point in enumerate(bullet_points):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        
        p.text = "✅ " + point
        p.font.size = Pt(20)
        p.font.bold = True
        p.font.color.rgb = RGBColor(25, 55, 109)
        p.space_before = Pt(8)
        p.space_after = Pt(8)
        p.line_spacing = 1.15
    
    # Add closing text
    closing_box = slide.shapes.add_textbox(Inches(0.8), Inches(5.5), Inches(8.4), Inches(1))
    closing_frame = closing_box.text_frame
    closing_frame.word_wrap = True
    closing_p = closing_frame.paragraphs[0]
    closing_p.text = closing_text
    closing_p.font.size = Pt(16)
    closing_p.font.italic = True
    closing_p.font.color.rgb = RGBColor(80, 80, 80)
    closing_p.alignment = PP_ALIGN.CENTER

def add_references_slide(prs, title, references):
    """Add a references slide"""
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Add background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(245, 247, 250)
    
    # Add title bar
    title_shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(1))
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = RGBColor(25, 55, 109)
    title_shape.line.color.rgb = RGBColor(25, 55, 109)
    
    title_frame = title_shape.text_frame
    title_frame.text = title
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(40)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.space_before = Pt(8)
    title_frame.margin_left = Inches(0.5)
    
    # Add references
    ref_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.3), Inches(8.4), Inches(5.2))
    text_frame = ref_box.text_frame
    text_frame.word_wrap = True
    
    for i, ref in enumerate(references):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        
        p.text = ref
        p.font.size = Pt(12)
        p.font.color.rgb = RGBColor(40, 40, 40)
        p.space_before = Pt(4)
        p.space_after = Pt(4)
        p.line_spacing = 1.1
        p.level = 0

def create_presentation():
    """Create the complete presentation"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Title Slide
    add_title_slide(
        prs,
        "Supporting Children's Wellbeing",
        "Quality Area 3 – Standard 3.1 & Quality Area 5 – Standard 5.1",
        "National Quality Standard Framework"
    )
    
    # Slide 2: Standard 3.1 Overview
    add_content_slide(
        prs,
        "Standard 3.1 – The Design and Location of Facilities",
        [
            "• Facilities must support children's learning, development, and wellbeing",
            "• Environment must be safe, inclusive, and thoughtfully organised",
            "• Known as the 'Third Teacher' — shapes experiences as powerfully as the educator",
            "• Connects to EYLF Outcome 3 – Children have a strong sense of wellbeing",
            "• Grounded in Bronfenbrenner's Ecological Theory — physical space is part of the child's microsystem"
        ]
    )
    
    # Slide 3: Standard 3.1 Intentional Practice
    add_content_slide(
        prs,
        "Standard 3.1 – Turning Design Into Action",
        [
            "• Flexible learning zones — literacy corners, sensory areas, construction zones",
            "• Open shelving at eye level — promotes independence, self-regulation, and decision-making",
            "• Outdoor loose parts (tyres, ropes, planks) — encourage problem-solving and collaboration",
            "• Stimulating environments reduce stress and support emotional wellbeing"
        ]
    )
    
    # Slide 4: Standard 5.1 Overview
    add_content_slide(
        prs,
        "Standard 5.1 – Respectful and Equitable Relationships",
        [
            "• Educators must build warm, caring, and equitable relationships with every child",
            "• Children treated as capable and valued individuals",
            "• Positive relationships are the foundation of quality early childhood practice",
            "• Grounded in Maslow's Hierarchy of Needs — safety, love, and belonging must come first",
            "• Connects to EYLF Outcome 1 – Children have a strong sense of identity"
        ]
    )
    
    # Slide 5: Standard 5.1 Intentional Practice
    add_content_slide(
        prs,
        "Standard 5.1 – Building Trust Every Day",
        [
            "• Eye-level communication — shows genuine respect and strengthens sense of belonging",
            "• Learning stories and documentation — observations and photos shared with children and families",
            "• Consistent, predictable interactions — individual acknowledgement during group time builds emotional safety"
        ]
    )
    
    # Slide 6: Conclusion
    add_conclusion_slide(
        prs,
        "A Framework for the Whole Child",
        "Standards 3.1 and 5.1 are deeply interconnected. Together with Quality Area 2 (health and safety), they form a comprehensive wellbeing framework.",
        ["Safe", "Valued", "Confident"],
        "Giving every child the strongest foundation for learning and development."
    )
    
    # Slide 7: References
    add_references_slide(
        prs,
        "References",
        [
            "Australian Children's Education and Care Quality Authority. (2020). Guide to the National Quality Standard. ACECQA. https://www.acecqa.gov.au",
            "",
            "Bronfenbrenner, U. (1979). The ecology of human development: Experiments by nature and design. Harvard University Press.",
            "",
            "Department of Education, Employment and Workplace Relations. (2009). Belonging, being and becoming: The Early Years Learning Framework for Australia. Australian Government. https://www.acecqa.gov.au/sites/default/files/2023-01/EYLF-2022-V2.0.pdf",
            "",
            "Maslow, A. H. (1943). A theory of human motivation. Psychological Review, 50(4), 370–396. https://doi.org/10.1037/h0054346"
        ]
    )
    
    # Save presentation
    prs.save('Supporting_Childrens_Wellbeing.pptx')
    print("✅ Presentation created successfully: Supporting_Childrens_Wellbeing.pptx")

if __name__ == "__main__":
    create_presentation()