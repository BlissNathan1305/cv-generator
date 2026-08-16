import streamlit as st
import io
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml

from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT, TA_JUSTIFY

st.set_page_config(
    page_title="Professional CV & Resume Generator",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom UI Styling
st.markdown("""
<style>
    .main-title {
        font-size: 2.2rem;
        font-weight: 700;
        color: #0F172A;
        margin-bottom: 0.2rem;
    }
    .sub-title {
        font-size: 1.05rem;
        color: #475569;
        margin-bottom: 1.5rem;
    }
    .stButton>button {
        border-radius: 6px;
        font-weight: 600;
    }
</style>
""", unsafe_allow_html=True)

# Theme Configurations
THEMES = {
    "Modern Navy": {
        "primary_hex": "#1E3A8A",      # Navy Blue
        "primary_rgb": (30, 58, 138),
        "text_hex": "#1E293B",
        "muted_hex": "#64748B",
        "muted_rgb": (100, 116, 139),
        "border_hex": "#1E3A8A",
        "font_family_pdf": "Helvetica",
        "font_family_pdf_bold": "Helvetica-Bold",
        "font_family_css": "'Segoe UI', Tahoma, Geneva, Verdana, sans-serif",
        "align": "center",
        "align_enum": WD_ALIGN_PARAGRAPH.CENTER,
        "ta_align": TA_CENTER,
        "border_style": "single",
        "uppercase_name": True
    },
    "Executive Slate": {
        "primary_hex": "#0F172A",      # Deep Slate / Charcoal
        "primary_rgb": (15, 23, 42),
        "text_hex": "#1E293B",
        "muted_hex": "#475569",
        "muted_rgb": (71, 85, 105),
        "border_hex": "#334155",
        "font_family_pdf": "Helvetica",
        "font_family_pdf_bold": "Helvetica-Bold",
        "font_family_css": "'Helvetica Neue', Arial, sans-serif",
        "align": "left",
        "align_enum": WD_ALIGN_PARAGRAPH.LEFT,
        "ta_align": TA_LEFT,
        "border_style": "single",
        "uppercase_name": True
    },
    "Emerald Professional": {
        "primary_hex": "#065F46",      # Emerald Green
        "primary_rgb": (6, 95, 70),
        "text_hex": "#1F2937",
        "muted_hex": "#4B5563",
        "muted_rgb": (75, 85, 99),
        "border_hex": "#065F46",
        "font_family_pdf": "Helvetica",
        "font_family_pdf_bold": "Helvetica-Bold",
        "font_family_css": "'Segoe UI', Roboto, sans-serif",
        "align": "center",
        "align_enum": WD_ALIGN_PARAGRAPH.CENTER,
        "ta_align": TA_CENTER,
        "border_style": "single",
        "uppercase_name": True
    },
    "Classic Academic (Serif)": {
        "primary_hex": "#831843",      # Classic Burgundy / Maroon
        "primary_rgb": (131, 24, 67),
        "text_hex": "#111827",
        "muted_hex": "#4B5563",
        "muted_rgb": (75, 85, 99),
        "border_hex": "#831843",
        "font_family_pdf": "Times-Roman",
        "font_family_pdf_bold": "Times-Bold",
        "font_family_css": "Georgia, 'Times New Roman', serif",
        "align": "center",
        "align_enum": WD_ALIGN_PARAGRAPH.CENTER,
        "ta_align": TA_CENTER,
        "border_style": "single",
        "uppercase_name": False
    },
    "Minimalist Monochrome": {
        "primary_hex": "#18181B",      # Crisp Neutral Black
        "primary_rgb": (24, 24, 27),
        "text_hex": "#27272A",
        "muted_hex": "#71717A",
        "muted_rgb": (113, 113, 122),
        "border_hex": "#E4E4E7",
        "font_family_pdf": "Helvetica",
        "font_family_pdf_bold": "Helvetica-Bold",
        "font_family_css": "-apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif",
        "align": "left",
        "align_enum": WD_ALIGN_PARAGRAPH.LEFT,
        "ta_align": TA_LEFT,
        "border_style": "single",
        "uppercase_name": False
    }
}

# Session State Initialization
if "experiences" not in st.session_state:
    st.session_state.experiences = [
        {
            "job_title": "Senior Software Engineer",
            "company": "Tech Solutions Inc.",
            "location": "San Francisco, CA",
            "start_date": "2021",
            "end_date": "Present",
            "description": "Led development of cloud-native microservices architecture.\nMentored junior engineers and improved CI/CD deployment cycle times by 40%."
        }
    ]

if "educations" not in st.session_state:
    st.session_state.educations = [
        {
            "degree": "B.Sc. in Computer Science",
            "institution": "University of Technology",
            "location": "Boston, MA",
            "year": "2017 - 2021",
            "details": "First Class Honors. Relevant Coursework: Data Structures, Distributed Systems."
        }
    ]

if "projects" not in st.session_state:
    st.session_state.projects = [
        {
            "name": "Cloud Platform Dashboard",
            "role_tech": "Lead Developer | Python, React, Docker",
            "description": "Architected a real-time analytics monitoring panel serving over 50,000 active users."
        }
    ]

if "certifications" not in st.session_state:
    st.session_state.certifications = [
        {"name": "AWS Certified Solutions Architect - Associate (2023)"}
    ]


def generate_docx(cv_data, theme):
    doc = Document()
    
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.7)
        section.bottom_margin = Inches(0.7)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    p_rgb = RGBColor(*theme["primary_rgb"])
    m_rgb = RGBColor(*theme["muted_rgb"])
    t_rgb = RGBColor(30, 41, 59)

    # Name Header
    name_para = doc.add_paragraph()
    name_para.alignment = theme["align_enum"]
    display_name = cv_data["full_name"].upper() if theme["uppercase_name"] else cv_data["full_name"]
    run_name = name_para.add_run(display_name)
    run_name.font.size = Pt(20)
    run_name.font.bold = True
    run_name.font.color.rgb = p_rgb

    # Headline
    if cv_data["headline"]:
        title_para = doc.add_paragraph()
        title_para.alignment = theme["align_enum"]
        run_title = title_para.add_run(cv_data["headline"])
        run_title.font.size = Pt(11.5)
        run_title.font.bold = True
        run_title.font.color.rgb = t_rgb

    # Contact Details
    contact_parts = []
    if cv_data["email"]: contact_parts.append(cv_data["email"])
    if cv_data["phone"]: contact_parts.append(cv_data["phone"])
    if cv_data["location"]: contact_parts.append(cv_data["location"])
    if cv_data["linkedin"]: contact_parts.append(cv_data["linkedin"])
    if cv_data["github"]: contact_parts.append(cv_data["github"])
    if cv_data["portfolio"]: contact_parts.append(cv_data["portfolio"])

    if contact_parts:
        contact_para = doc.add_paragraph()
        contact_para.alignment = theme["align_enum"]
        run_contact = contact_para.add_run("  •  ".join(contact_parts))
        run_contact.font.size = Pt(9.5)
        run_contact.font.color.rgb = m_rgb

    hex_clean = theme["primary_hex"].lstrip("#")
    
    def add_section_header(title):
        h_para = doc.add_paragraph()
        h_para.paragraph_format.space_before = Pt(10)
        h_para.paragraph_format.space_after = Pt(3)
        h_run = h_para.add_run(title.upper())
        h_run.font.size = Pt(11.5)
        h_run.font.bold = True
        h_run.font.color.rgb = p_rgb
        
        pBrd = parse_xml(f'<w:pBdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                         f'<w:bottom w:val="single" w:sz="6" w:space="1" w:color="{hex_clean}"/>'
                         f'</w:pBdr>')
        h_para._p.get_or_add_pPr().append(pBrd)

    # Summary
    if cv_data["summary"].strip():
        add_section_header("Professional Summary")
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        run_s = p.add_run(cv_data["summary"].strip())
        run_s.font.size = Pt(10)

    # Experience
    if cv_data["experiences"]:
        add_section_header("Work Experience")
        for exp in cv_data["experiences"]:
            if not exp["job_title"] and not exp["company"]:
                continue
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(1)
            
            r1 = p.add_run(f"{exp['job_title']}")
            r1.font.bold = True
            r1.font.size = Pt(10.5)
            
            comp_loc = []
            if exp["company"]: comp_loc.append(exp["company"])
            if exp["location"]: comp_loc.append(exp["location"])
            if comp_loc:
                r2 = p.add_run(f" — {', '.join(comp_loc)}")
                r2.font.italic = True
                r2.font.size = Pt(10)
                
            dates = []
            if exp["start_date"]: dates.append(exp["start_date"])
            if exp["end_date"]: dates.append(exp["end_date"])
            if dates:
                r3 = p.add_run(f" ({' - '.join(dates)})")
                r3.font.size = Pt(9.5)
                r3.font.color.rgb = m_rgb

            if exp["description"].strip():
                lines = exp["description"].strip().split("\n")
                for line in lines:
                    line_clean = line.strip().lstrip("•-*").strip()
                    if line_clean:
                        bp = doc.add_paragraph(line_clean, style='List Bullet')
                        bp.paragraph_format.space_after = Pt(2)
                        bp.paragraph_format.left_indent = Inches(0.25)
                        bp.runs[0].font.size = Pt(9.5)

    # Education
    if cv_data["educations"]:
        add_section_header("Education")
        for edu in cv_data["educations"]:
            if not edu["degree"] and not edu["institution"]:
                continue
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(1)
            
            r1 = p.add_run(edu["degree"])
            r1.font.bold = True
            r1.font.size = Pt(10.5)
            
            inst_loc = []
            if edu["institution"]: inst_loc.append(edu["institution"])
            if edu["location"]: inst_loc.append(edu["location"])
            if inst_loc:
                r2 = p.add_run(f" — {', '.join(inst_loc)}")
                r2.font.italic = True
                r2.font.size = Pt(10)
                
            if edu["year"]:
                r3 = p.add_run(f" ({edu['year']})")
                r3.font.size = Pt(9.5)
                r3.font.color.rgb = m_rgb

            if edu["details"].strip():
                dp = doc.add_paragraph()
                dp.paragraph_format.left_indent = Inches(0.2)
                dp.paragraph_format.space_after = Pt(2)
                rd = dp.add_run(edu["details"].strip())
                rd.font.size = Pt(9.5)

    # Projects
    if cv_data["projects"]:
        valid_projs = [pj for pj in cv_data["projects"] if pj["name"].strip()]
        if valid_projs:
            add_section_header("Projects")
            for proj in valid_projs:
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(1)
                
                rp_name = p.add_run(proj["name"])
                rp_name.font.bold = True
                rp_name.font.size = Pt(10)
                
                if proj["role_tech"]:
                    rp_tech = p.add_run(f" | {proj['role_tech']}")
                    rp_tech.font.italic = True
                    rp_tech.font.size = Pt(9.5)
                    
                if proj["description"].strip():
                    lines = proj["description"].strip().split("\n")
                    for line in lines:
                        line_clean = line.strip().lstrip("•-*").strip()
                        if line_clean:
                            bp = doc.add_paragraph(line_clean, style='List Bullet')
                            bp.paragraph_format.space_after = Pt(2)
                            bp.paragraph_format.left_indent = Inches(0.25)
                            bp.runs[0].font.size = Pt(9.5)

    # Skills
    if cv_data["skills"].strip():
        add_section_header("Key Skills & Competencies")
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        rs = p.add_run(cv_data["skills"].strip())
        rs.font.size = Pt(10)

    # Certifications
    if cv_data["certifications"]:
        valid_certs = [c["name"].strip() for c in cv_data["certifications"] if c["name"].strip()]
        if valid_certs:
            add_section_header("Certifications & Honors")
            for cert in valid_certs:
                bp = doc.add_paragraph(cert, style='List Bullet')
                bp.paragraph_format.space_after = Pt(2)
                bp.paragraph_format.left_indent = Inches(0.25)
                bp.runs[0].font.size = Pt(9.5)

    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio


def generate_pdf(cv_data, theme):
    bio = io.BytesIO()
    doc = SimpleDocTemplate(
        bio,
        pagesize=letter,
        leftMargin=45,
        rightMargin=45,
        topMargin=40,
        bottomMargin=40
    )
    
    styles = getSampleStyleSheet()
    
    primary_c = colors.HexColor(theme["primary_hex"])
    text_dark = colors.HexColor(theme["text_hex"])
    text_muted = colors.HexColor(theme["muted_hex"])

    f_norm = theme["font_family_pdf"]
    f_bold = theme["font_family_pdf_bold"]

    name_style = ParagraphStyle(
        'ThemeCVName',
        parent=styles['Normal'],
        fontName=f_bold,
        fontSize=20,
        leading=24,
        alignment=theme["ta_align"],
        textColor=primary_c
    )

    headline_style = ParagraphStyle(
        'ThemeCVHeadline',
        parent=styles['Normal'],
        fontName=f_bold,
        fontSize=11,
        leading=14,
        alignment=theme["ta_align"],
        textColor=text_dark
    )

    contact_style = ParagraphStyle(
        'ThemeCVContact',
        parent=styles['Normal'],
        fontName=f_norm,
        fontSize=8.5,
        leading=11,
        alignment=theme["ta_align"],
        textColor=text_muted
    )

    section_style = ParagraphStyle(
        'ThemeCVSection',
        parent=styles['Normal'],
        fontName=f_bold,
        fontSize=11,
        leading=14,
        textColor=primary_c,
        spaceBefore=10,
        spaceAfter=3
    )

    item_title_style = ParagraphStyle(
        'ThemeCVItemTitle',
        parent=styles['Normal'],
        fontName=f_bold,
        fontSize=10,
        leading=13,
        textColor=text_dark
    )

    body_style = ParagraphStyle(
        'ThemeCVBody',
        parent=styles['Normal'],
        fontName=f_norm,
        fontSize=9.5,
        leading=13,
        textColor=text_dark
    )

    bullet_style = ParagraphStyle(
        'ThemeCVBullet',
        parent=styles['Normal'],
        fontName=f_norm,
        fontSize=9,
        leading=12,
        leftIndent=15,
        textColor=text_dark,
        spaceAfter=2
    )

    story = []

    # Header Name
    display_name = cv_data["full_name"].upper() if theme["uppercase_name"] else cv_data["full_name"]
    story.append(Paragraph(display_name, name_style))
    story.append(Spacer(1, 3))

    # Headline
    if cv_data["headline"]:
        story.append(Paragraph(cv_data["headline"], headline_style))
        story.append(Spacer(1, 3))

    # Contact Info
    contact_parts = []
    if cv_data["email"]: contact_parts.append(cv_data["email"])
    if cv_data["phone"]: contact_parts.append(cv_data["phone"])
    if cv_data["location"]: contact_parts.append(cv_data["location"])
    if cv_data["linkedin"]: contact_parts.append(cv_data["linkedin"])
    if cv_data["github"]: contact_parts.append(cv_data["github"])
    if cv_data["portfolio"]: contact_parts.append(cv_data["portfolio"])

    if contact_parts:
        story.append(Paragraph(" &nbsp;•&nbsp; ".join(contact_parts), contact_style))
        story.append(Spacer(1, 6))

    def add_pdf_section(title):
        story.append(Paragraph(title.upper(), section_style))
        story.append(HRFlowable(width="100%", thickness=1, color=primary_c, spaceBefore=1, spaceAfter=5))

    # Summary
    if cv_data["summary"].strip():
        add_pdf_section("Professional Summary")
        story.append(Paragraph(cv_data["summary"].strip().replace("\n", "<br/>"), body_style))
        story.append(Spacer(1, 4))

    # Experience
    if cv_data["experiences"]:
        has_exp = any(e["job_title"] or e["company"] for e in cv_data["experiences"])
        if has_exp:
            add_pdf_section("Work Experience")
            for exp in cv_data["experiences"]:
                if not exp["job_title"] and not exp["company"]:
                    continue
                
                left_text = f"<b>{exp['job_title']}</b>"
                if exp["company"]:
                    left_text += f" — <i>{exp['company']}</i>"
                if exp["location"]:
                    left_text += f", {exp['location']}"
                
                date_str = ""
                if exp["start_date"] or exp["end_date"]:
                    date_str = f"{exp['start_date']} - {exp['end_date']}"

                title_p = Paragraph(left_text, item_title_style)
                date_p = Paragraph(f"<font color='{theme['muted_hex']}'>{date_str}</font>", ParagraphStyle('RightDate', parent=styles['Normal'], fontName=f_norm, alignment=TA_RIGHT, fontSize=9))
                
                t = Table([[title_p, date_p]], colWidths=['75%', '25%'])
                t.setStyle(TableStyle([
                    ('VALIGN', (0,0), (-1,-1), 'TOP'),
                    ('LEFTPADDING', (0,0), (-1,-1), 0),
                    ('RIGHTPADDING', (0,0), (-1,-1), 0),
                    ('BOTTOMPADDING', (0,0), (-1,-1), 1),
                    ('TOPPADDING', (0,0), (-1,-1), 2),
                ]))
                story.append(t)

                if exp["description"].strip():
                    lines = exp["description"].strip().split("\n")
                    for line in lines:
                        line_clean = line.strip().lstrip("•-*").strip()
                        if line_clean:
                            story.append(Paragraph(f"&bull; {line_clean}", bullet_style))
                story.append(Spacer(1, 3))

    # Education
    if cv_data["educations"]:
        has_edu = any(e["degree"] or e["institution"] for e in cv_data["educations"])
        if has_edu:
            add_pdf_section("Education")
            for edu in cv_data["educations"]:
                if not edu["degree"] and not edu["institution"]:
                    continue
                
                left_text = f"<b>{edu['degree']}</b>"
                if edu["institution"]:
                    left_text += f" — <i>{edu['institution']}</i>"
                if edu["location"]:
                    left_text += f", {edu['location']}"

                title_p = Paragraph(left_text, item_title_style)
                year_p = Paragraph(f"<font color='{theme['muted_hex']}'>{edu['year']}</font>", ParagraphStyle('RightYear', parent=styles['Normal'], fontName=f_norm, alignment=TA_RIGHT, fontSize=9))
                
                t = Table([[title_p, year_p]], colWidths=['80%', '20%'])
                t.setStyle(TableStyle([
                    ('VALIGN', (0,0), (-1,-1), 'TOP'),
                    ('LEFTPADDING', (0,0), (-1,-1), 0),
                    ('RIGHTPADDING', (0,0), (-1,-1), 0),
                    ('BOTTOMPADDING', (0,0), (-1,-1), 1),
                    ('TOPPADDING', (0,0), (-1,-1), 2),
                ]))
                story.append(t)

                if edu["details"].strip():
                    story.append(Paragraph(edu["details"].strip(), ParagraphStyle('EduDet', parent=body_style, leftIndent=8, fontSize=9)))
                story.append(Spacer(1, 3))

    # Projects
    if cv_data["projects"]:
        valid_projs = [pj for pj in cv_data["projects"] if pj["name"].strip()]
        if valid_projs:
            add_pdf_section("Projects")
            for proj in valid_projs:
                p_hdr = f"<b>{proj['name']}</b>"
                if proj["role_tech"]:
                    p_hdr += f" <font color='{theme['muted_hex']}'>| <i>{proj['role_tech']}</i></font>"
                story.append(Paragraph(p_hdr, item_title_style))
                
                if proj["description"].strip():
                    lines = proj["description"].strip().split("\n")
                    for line in lines:
                        line_clean = line.strip().lstrip("•-*").strip()
                        if line_clean:
                            story.append(Paragraph(f"&bull; {line_clean}", bullet_style))
                story.append(Spacer(1, 3))

    # Skills
    if cv_data["skills"].strip():
        add_pdf_section("Key Skills & Competencies")
        story.append(Paragraph(cv_data["skills"].strip().replace("\n", "<br/>"), body_style))
        story.append(Spacer(1, 4))

    # Certifications
    if cv_data["certifications"]:
        valid_certs = [c["name"].strip() for c in cv_data["certifications"] if c["name"].strip()]
        if valid_certs:
            add_pdf_section("Certifications & Honors")
            for cert in valid_certs:
                story.append(Paragraph(f"&bull; {cert}", bullet_style))
            story.append(Spacer(1, 4))

    doc.build(story)
    bio.seek(0)
    return bio


# ==========================================
# STREAMLIT UI
# ==========================================

st.markdown("<div class='main-title'>📄 Professional CV / Resume Builder</div>", unsafe_allow_html=True)
st.markdown("<div class='sub-title'>Craft tailored resumes with multiple design themes and export effortlessly to DOCX & PDF</div>", unsafe_allow_html=True)

# Top Bar / Design Picker
with st.container():
    st.markdown("### 🎨 Choose Resume Design Template")
    theme_choice = st.selectbox(
        "Design Theme",
        options=list(THEMES.keys()),
        index=0,
        help="Select a design theme. Both live preview and exported DOCX & PDF will adapt to this styling."
    )
    selected_theme = THEMES[theme_choice]
    st.markdown("---")

col_editor, col_preview = st.columns([1.1, 0.9], gap="large")

with col_editor:
    # Personal Info Accordion
    with st.expander("👤 Personal & Contact Information", expanded=True):
        full_name = st.text_input("Full Name", value="Alex Morgan", placeholder="e.g. John Doe")
        headline = st.text_input("Professional Headline / Target Role", value="Lead Cloud Solutions Architect & DevOps Engineer")
        
        c1, c2 = st.columns(2)
        with c1:
            email = st.text_input("Email", value="alex.morgan@example.com")
            phone = st.text_input("Phone Number", value="+1 (555) 019-2834")
            location = st.text_input("City, Country", value="San Francisco, CA")
        with c2:
            linkedin = st.text_input("LinkedIn", value="linkedin.com/in/alexmorgan")
            github = st.text_input("GitHub / Portfolio URL", value="github.com/alexmorgan")
            portfolio = st.text_input("Website / Blog", value="alexmorgan.dev")

    # Professional Summary
    with st.expander("📝 Professional Summary", expanded=True):
        summary = st.text_area(
            "Executive Summary",
            value="Results-driven Solutions Architect with 7+ years of experience designing scalable microservices, cloud migrations, and automated deployment pipelines. Proven track record of enhancing operational efficiency and leading high-performing technical teams.",
            height=110
        )

    # Work Experience
    with st.expander("💼 Work Experience", expanded=True):
        for idx, exp in enumerate(st.session_state.experiences):
            st.markdown(f"**Experience #{idx+1}**")
            ec1, ec2 = st.columns(2)
            with ec1:
                exp["job_title"] = st.text_input(f"Job Title #{idx+1}", value=exp["job_title"], key=f"title_{idx}")
                exp["company"] = st.text_input(f"Company #{idx+1}", value=exp["company"], key=f"comp_{idx}")
            with ec2:
                exp["start_date"] = st.text_input(f"Start Date #{idx+1}", value=exp["start_date"], key=f"start_{idx}")
                exp["end_date"] = st.text_input(f"End Date / Status #{idx+1}", value=exp["end_date"], key=f"end_{idx}")
            
            exp["location"] = st.text_input(f"Location #{idx+1}", value=exp.get("location", ""), key=f"loc_{idx}")
            exp["description"] = st.text_area(f"Key Achievements & Responsibilities #{idx+1} (Bullet points)", value=exp["description"], height=80, key=f"desc_{idx}")
            
            if len(st.session_state.experiences) > 1:
                if st.button(f"🗑️ Remove Experience #{idx+1}", key=f"del_exp_{idx}"):
                    st.session_state.experiences.pop(idx)
                    st.rerun()
            st.markdown("---")
            
        if st.button("➕ Add Another Experience"):
            st.session_state.experiences.append({
                "job_title": "", "company": "", "location": "", "start_date": "", "end_date": "", "description": ""
            })
            st.rerun()

    # Education
    with st.expander("🎓 Education", expanded=False):
        for idx, edu in enumerate(st.session_state.educations):
            st.markdown(f"**Education #{idx+1}**")
            ed1, ed2 = st.columns(2)
            with ed1:
                edu["degree"] = st.text_input(f"Degree / Program #{idx+1}", value=edu["degree"], key=f"deg_{idx}")
                edu["institution"] = st.text_input(f"Institution #{idx+1}", value=edu["institution"], key=f"inst_{idx}")
            with ed2:
                edu["year"] = st.text_input(f"Graduation Year / Duration #{idx+1}", value=edu["year"], key=f"yr_{idx}")
                edu["location"] = st.text_input(f"Location #{idx+1}", value=edu.get("location", ""), key=f"eduloc_{idx}")
            
            edu["details"] = st.text_input(f"Honors / Relevant Coursework #{idx+1}", value=edu["details"], key=f"det_{idx}")
            
            if len(st.session_state.educations) > 1:
                if st.button(f"🗑️ Remove Education #{idx+1}", key=f"del_edu_{idx}"):
                    st.session_state.educations.pop(idx)
                    st.rerun()
            st.markdown("---")

        if st.button("➕ Add Another Education"):
            st.session_state.educations.append({
                "degree": "", "institution": "", "location": "", "year": "", "details": ""
            })
            st.rerun()

    # Projects
    with st.expander("🚀 Notable Projects", expanded=False):
        for idx, proj in enumerate(st.session_state.projects):
            st.markdown(f"**Project #{idx+1}**")
            proj["name"] = st.text_input(f"Project Name #{idx+1}", value=proj["name"], key=f"proj_name_{idx}")
            proj["role_tech"] = st.text_input(f"Tech Stack / Role #{idx+1}", value=proj["role_tech"], key=f"proj_tech_{idx}")
            proj["description"] = st.text_area(f"Project Summary / Highlights #{idx+1}", value=proj["description"], height=70, key=f"proj_desc_{idx}")
            
            if len(st.session_state.projects) > 1:
                if st.button(f"🗑️ Remove Project #{idx+1}", key=f"del_proj_{idx}"):
                    st.session_state.projects.pop(idx)
                    st.rerun()
            st.markdown("---")

        if st.button("➕ Add Another Project"):
            st.session_state.projects.append({"name": "", "role_tech": "", "description": ""})
            st.rerun()

    # Skills & Certifications
    with st.expander("⚡ Skills & Certifications", expanded=False):
        skills = st.text_area(
            "Skills (Categories, Tools, Frameworks)",
            value="Languages & Frameworks: Python, Go, TypeScript, React, FastAPI\nCloud & DevOps: AWS, Kubernetes, Docker, Terraform, CI/CD pipelines\nDatabases: PostgreSQL, Redis, MongoDB",
            height=90
        )
        
        st.markdown("**Certifications & Honors**")
        for idx, cert in enumerate(st.session_state.certifications):
            cert["name"] = st.text_input(f"Certification #{idx+1}", value=cert["name"], key=f"cert_{idx}")
            if len(st.session_state.certifications) > 1:
                if st.button(f"🗑️ Remove Cert #{idx+1}", key=f"del_cert_{idx}"):
                    st.session_state.certifications.pop(idx)
                    st.rerun()
        if st.button("➕ Add Another Certification"):
            st.session_state.certifications.append({"name": ""})
            st.rerun()

# Data dictionary
cv_data = {
    "full_name": full_name or "Your Name",
    "headline": headline,
    "email": email,
    "phone": phone,
    "location": location,
    "linkedin": linkedin,
    "github": github,
    "portfolio": portfolio,
    "summary": summary,
    "experiences": st.session_state.experiences,
    "educations": st.session_state.educations,
    "projects": st.session_state.projects,
    "skills": skills,
    "certifications": st.session_state.certifications
}

# Live Preview & Export Column
with col_preview:
    st.subheader(f"📥 Export — {theme_choice}")
    
    clean_filename = "_".join(cv_data["full_name"].strip().split()) or "My_CV"
    
    docx_file = generate_docx(cv_data, selected_theme)
    pdf_file = generate_pdf(cv_data, selected_theme)

    dl_col1, dl_col2 = st.columns(2)
    with dl_col1:
        st.download_button(
            label="📄 Download DOCX (.docx)",
            data=docx_file,
            file_name=f"{clean_filename}_{theme_choice.replace(' ', '_')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
            type="primary"
        )
    with dl_col2:
        st.download_button(
            label="📑 Download PDF (.pdf)",
            data=pdf_file,
            file_name=f"{clean_filename}_{theme_choice.replace(' ', '_')}.pdf",
            mime="application/pdf",
            use_container_width=True,
            type="secondary"
        )

    st.markdown("---")
    st.subheader(f"👁️ Live Preview ({theme_choice})")
    
    # Styled HTML Preview
    align_css = selected_theme["align"]
    primary_color_css = selected_theme["primary_hex"]
    font_fam_css = selected_theme["font_family_css"]
    display_title = cv_data['full_name'].upper() if selected_theme['uppercase_name'] else cv_data['full_name']

    st.markdown(f"""
    <div style="background-color: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 8px; padding: 25px; font-family: {font_fam_css}; box-shadow: 0 4px 6px -1px rgba(0,0,0,0.06); color: #1E293B;">
        <div style="text-align: {align_css}; border-bottom: 2px solid {primary_color_css}; padding-bottom: 12px; margin-bottom: 16px;">
            <h1 style="margin: 0; color: {primary_color_css}; font-size: 24px; letter-spacing: 0.5px;">{display_title}</h1>
            <div style="font-weight: 600; font-size: 14px; color: #334155; margin-top: 4px;">{cv_data['headline']}</div>
            <div style="font-size: 11.5px; color: {selected_theme['muted_hex']}; margin-top: 6px;">
                {' • '.join([p for p in [cv_data['email'], cv_data['phone'], cv_data['location'], cv_data['linkedin'], cv_data['github']] if p])}
            </div>
        </div>
        
        {f'<div style="margin-bottom: 14px;"><h3 style="color: {primary_color_css}; font-size: 13px; text-transform: uppercase; margin: 0 0 4px 0; border-bottom: 1px solid #E2E8F0; padding-bottom: 2px;">Professional Summary</h3><p style="font-size: 12px; line-height: 1.5; margin: 0; color: #334155;">{cv_data["summary"]}</p></div>' if cv_data["summary"].strip() else ''}
        
        <div style="margin-bottom: 14px;">
            <h3 style="color: {primary_color_css}; font-size: 13px; text-transform: uppercase; margin: 0 0 6px 0; border-bottom: 1px solid #E2E8F0; padding-bottom: 2px;">Experience</h3>
            {''.join([f'''
            <div style="margin-bottom: 8px;">
                <div style="display: flex; justify-content: space-between; font-size: 12.5px; font-weight: 600;">
                    <span>{exp['job_title']} <span style="font-weight: normal; font-style: italic; color: #475569;">— {exp['company']} {f"({exp['location']})" if exp.get('location') else ""}</span></span>
                    <span style="font-size: 11px; color: {selected_theme['muted_hex']};">{exp['start_date']} - {exp['end_date']}</span>
                </div>
                <div style="font-size: 11.5px; color: #334155; margin-top: 2px; padding-left: 12px;">
                    {''.join([f'<div>• {line.strip().lstrip("•-* ")}</div>' for line in exp['description'].split(chr(10)) if line.strip()])}
                </div>
            </div>
            ''' for exp in cv_data['experiences'] if exp['job_title'] or exp['company']])}
        </div>

        <div style="margin-bottom: 14px;">
            <h3 style="color: {primary_color_css}; font-size: 13px; text-transform: uppercase; margin: 0 0 6px 0; border-bottom: 1px solid #E2E8F0; padding-bottom: 2px;">Education</h3>
            {''.join([f'''
            <div style="margin-bottom: 6px;">
                <div style="display: flex; justify-content: space-between; font-size: 12.5px; font-weight: 600;">
                    <span>{edu['degree']} <span style="font-weight: normal; font-style: italic; color: #475569;">— {edu['institution']}</span></span>
                    <span style="font-size: 11px; color: {selected_theme['muted_hex']};">{edu['year']}</span>
                </div>
                {f'<div style="font-size: 11px; color: #475569; padding-left: 10px;">{edu["details"]}</div>' if edu["details"].strip() else ''}
            </div>
            ''' for edu in cv_data['educations'] if edu['degree'] or edu['institution']])}
        </div>

        {f'''
        <div style="margin-bottom: 14px;">
            <h3 style="color: {primary_color_css}; font-size: 13px; text-transform: uppercase; margin: 0 0 6px 0; border-bottom: 1px solid #E2E8F0; padding-bottom: 2px;">Projects</h3>
            {''.join([f"""
            <div style="margin-bottom: 6px;">
                <div style="font-size: 12px; font-weight: 600;">{proj['name']} <span style="font-size: 11px; font-weight: normal; color: {selected_theme['muted_hex']};">| {proj['role_tech']}</span></div>
                <div style="font-size: 11.5px; color: #334155; padding-left: 10px;">{proj['description']}</div>
            </div>
            """ for proj in cv_data['projects'] if proj['name'].strip()])}
        </div>
        ''' if any(p['name'].strip() for p in cv_data['projects']) else ''}

        {f'''
        <div style="margin-bottom: 12px;">
            <h3 style="color: {primary_color_css}; font-size: 13px; text-transform: uppercase; margin: 0 0 4px 0; border-bottom: 1px solid #E2E8F0; padding-bottom: 2px;">Key Skills</h3>
            <div style="font-size: 11.5px; color: #334155; white-space: pre-line;">{cv_data["skills"]}</div>
        </div>
        ''' if cv_data["skills"].strip() else ''}

        {f'''
        <div style="margin-bottom: 8px;">
            <h3 style="color: {primary_color_css}; font-size: 13px; text-transform: uppercase; margin: 0 0 4px 0; border-bottom: 1px solid #E2E8F0; padding-bottom: 2px;">Certifications</h3>
            <div style="font-size: 11.5px; color: #334155; padding-left: 10px;">
                {''.join([f'<div>• {c["name"]}</div>' for c in cv_data['certifications'] if c['name'].strip()])}
            </div>
        </div>
        ''' if any(c['name'].strip() for c in cv_data['certifications']) else ''}
    </div>
    """, unsafe_allow_html=True)
