import os
import re
import json
import html
from io import BytesIO
from datetime import date

import streamlit as st
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from pypdf import PdfReader
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_RIGHT, TA_CENTER
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable, KeepTogether
from reportlab.lib.units import mm

# ------------------------------------------------------------
# DataPilot AI | Global CV Agent
# ------------------------------------------------------------
st.set_page_config(
    page_title="DataPilot AI | Global CV Agent",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded",
)

# A clear, high-contrast UI. Avoid styling Streamlit's internal labels globally.
st.markdown("""
<style>
:root { color-scheme: light; }
.stApp { background: #f4f7fb; color: #172b4d; }
[data-testid="stHeader"] { background: rgba(244,247,251,.94); }
[data-testid="stSidebar"] { background: #10243e; }
[data-testid="stSidebar"] * { color: #f5f8fc !important; }
.block-container { max-width: 1180px; padding-top: 2rem; padding-bottom: 3rem; }
.dp-hero {
  background: linear-gradient(120deg,#10243e 0%,#1e4774 65%,#2c668b 100%);
  border-radius: 22px; padding: 30px 34px; color: white; margin-bottom: 22px;
  box-shadow: 0 12px 32px rgba(16,36,62,.14);
}
.dp-kicker { text-transform: uppercase; letter-spacing: .15em; font-size: 11px;
  font-weight: 700; color: #b9d7f2; }
.dp-hero h1 { color: white !important; font-size: 36px; margin: 7px 0 8px 0; }
.dp-hero p { color: #e4eef8 !important; font-size: 16px; margin: 0; }
.dp-card {
  background: white; border: 1px solid #e4eaf2; border-radius: 16px;
  padding: 18px 20px; box-shadow: 0 4px 16px rgba(20,43,77,.045);
}
.dp-muted { color: #63748b; font-size: 13px; }
.dp-section { color: #173b63; font-size: 22px; font-weight: 750; margin: 12px 0 4px; }
div.stButton > button, div.stDownloadButton > button {
  border-radius: 10px; min-height: 43px; font-weight: 650;
}
div.stButton > button[kind="primary"] {
  background: #173f6b; border: 1px solid #173f6b; color: white;
}
div.stButton > button[kind="primary"]:hover {
  background: #245987; border-color: #245987; color: white;
}
[data-testid="stWidgetLabel"] p { color: #263b55 !important; font-weight: 600; }
.stTextInput input, .stTextArea textarea, [data-baseweb="select"] > div {
  background: white !important; color: #172b4d !important;
}
hr { border-color: #e0e7f0; }
</style>
""", unsafe_allow_html=True)

# ---------- Helpers ----------
def clean(value):
    return (value or "").strip()

def split_items(value):
    return [x.strip() for x in re.split(r"[,;\n]", value or "") if x.strip()]

def safe_text(value):
    return html.escape(clean(value)).replace("\n", "<br/>")

def extract_uploaded_cv(uploaded_file):
    if uploaded_file is None:
        return ""
    name = uploaded_file.name.lower()
    try:
        if name.endswith(".pdf"):
            reader = PdfReader(uploaded_file)
            return "\n".join((page.extract_text() or "") for page in reader.pages).strip()
        if name.endswith(".docx"):
            doc = Document(uploaded_file)
            parts = [p.text for p in doc.paragraphs if p.text.strip()]
            for table in doc.tables:
                for row in table.rows:
                    parts.append(" | ".join(cell.text for cell in row.cells))
            return "\n".join(parts).strip()
    except Exception as exc:
        return f"Could not read this file: {exc}"
    return "Please upload a PDF or DOCX file."

def get_openai_client():
    try:
        from openai import OpenAI
        api_key = st.secrets.get("OPENAI_API_KEY", os.getenv("OPENAI_API_KEY", ""))
        if not api_key:
            return None
        return OpenAI(api_key=api_key)
    except Exception:
        return None

def ask_ai(instruction, user_content, max_tokens=1800):
    client = get_openai_client()
    if client is None:
        return None, "AI is not connected yet. Add OPENAI_API_KEY in Streamlit App Settings → Secrets."
    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": instruction},
                {"role": "user", "content": user_content},
            ],
            temperature=0.25,
            max_tokens=max_tokens,
        )
        return response.choices[0].message.content.strip(), None
    except Exception as exc:
        return None, f"AI request failed: {exc}"

def cv_sections(data):
    return [
        ("Professional Profile", data.get("profile", "")),
        ("Work Experience", "\n".join(x for x in [
            data.get("job_title", ""), data.get("company", ""), data.get("job_dates", ""),
            data.get("job_description", "")
        ] if x)),
        ("Education", "\n".join(x for x in [
            data.get("degree", ""), data.get("institution", ""), data.get("education_dates", "")
        ] if x)),
        ("Key Skills", ", ".join(split_items(data.get("skills", "")))),
        ("Languages", data.get("languages", "")),
        ("Certificates & Training", data.get("certificates", "")),
        ("Additional Information", data.get("additional", "")),
    ]

def build_cv_text(data):
    lines = [data.get("name") or "Your Name", data.get("target_role") or "Professional"]
    contact = " | ".join(x for x in [
        data.get("email", ""), data.get("phone", ""), data.get("location", ""),
        data.get("linkedin", "")
    ] if clean(x))
    if contact:
        lines.append(contact)
    lines.append("")
    for title, body in cv_sections(data):
        if clean(body):
            lines += [title.upper(), clean(body), ""]
    return "\n".join(lines).strip()

def make_docx(data, template):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(.58 if template != "European CV" else .68)
    sec.bottom_margin = Inches(.58)
    sec.left_margin = Inches(.72)
    sec.right_margin = Inches(.72)

    styles = doc.styles
    styles["Normal"].font.name = "Aptos"
    styles["Normal"].font.size = Pt(9.5)
    styles["Normal"].font.color.rgb = RGBColor(45, 58, 74)

    accent_map = {
        "Professional CV": RGBColor(25, 67, 111),
        "ATS-Friendly Resume": RGBColor(35, 45, 58),
        "Modern CV": RGBColor(0, 112, 128),
        "Executive Premium CV": RGBColor(130, 94, 43),
        "European CV": RGBColor(34, 82, 120),
    }
    accent = accent_map.get(template, RGBColor(25, 67, 111))

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(data.get("name") or "Your Name")
    r.bold = True
    r.font.name = "Aptos Display"
    r.font.size = Pt(23 if template == "Executive Premium CV" else 21)
    r.font.color.rgb = accent

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(data.get("target_role") or "Professional")
    r.bold = True
    r.font.size = Pt(11)
    r.font.color.rgb = RGBColor(85, 101, 120)

    contact = "  •  ".join(x for x in [
        data.get("email", ""), data.get("phone", ""), data.get("location", ""),
        data.get("linkedin", "")
    ] if clean(x))
    if contact:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(10)
        r = p.add_run(contact)
        r.font.size = Pt(8)
        r.font.color.rgb = RGBColor(90, 105, 122)

    for title, body in cv_sections(data):
        if not clean(body):
            continue
        h = doc.add_paragraph()
        h.paragraph_format.space_before = Pt(8)
        h.paragraph_format.space_after = Pt(3)
        run = h.add_run(title.upper())
        run.bold = True
        run.font.size = Pt(10)
        run.font.color.rgb = accent
        # a restrained divider under section headings
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.space_before = Pt(0)
        rr = p.add_run(clean(body))
        rr.font.size = Pt(9.5)
        rr.font.color.rgb = RGBColor(45, 58, 74)

    output = BytesIO()
    doc.save(output)
    output.seek(0)
    return output

def make_pdf(data, template):
    output = BytesIO()
    pdf = SimpleDocTemplate(
        output, pagesize=A4, rightMargin=17*mm, leftMargin=17*mm,
        topMargin=15*mm, bottomMargin=15*mm
    )
    accent = {
        "Professional CV": colors.HexColor("#19436f"),
        "ATS-Friendly Resume": colors.HexColor("#273746"),
        "Modern CV": colors.HexColor("#007080"),
        "Executive Premium CV": colors.HexColor("#825e2b"),
        "European CV": colors.HexColor("#225278"),
    }.get(template, colors.HexColor("#19436f"))
    styles = getSampleStyleSheet()
    name_style = ParagraphStyle("NameDP", parent=styles["Title"], fontName="Helvetica-Bold",
                                fontSize=21, leading=25, textColor=accent, alignment=TA_CENTER, spaceAfter=3)
    role_style = ParagraphStyle("RoleDP", parent=styles["Normal"], fontSize=10, leading=13,
                                textColor=colors.HexColor("#56677c"), alignment=TA_CENTER, spaceAfter=5)
    contact_style = ParagraphStyle("ContactDP", parent=styles["Normal"], fontSize=8, leading=11,
                                   textColor=colors.HexColor("#5a697a"), alignment=TA_CENTER, spaceAfter=12)
    head_style = ParagraphStyle("HeadDP", parent=styles["Heading2"], fontName="Helvetica-Bold",
                                fontSize=10, leading=13, textColor=accent, spaceBefore=9, spaceAfter=3)
    body_style = ParagraphStyle("BodyDP", parent=styles["BodyText"], fontName="Helvetica",
                                fontSize=9, leading=13, textColor=colors.HexColor("#2d3a4a"), spaceAfter=3)
    story = [
        Paragraph(safe_text(data.get("name") or "Your Name"), name_style),
        Paragraph(safe_text(data.get("target_role") or "Professional"), role_style),
    ]
    contact = "  |  ".join(x for x in [
        data.get("email", ""), data.get("phone", ""), data.get("location", ""), data.get("linkedin", "")
    ] if clean(x))
    if contact:
        story.append(Paragraph(safe_text(contact), contact_style))
    story.append(HRFlowable(width="100%", thickness=1, color=accent, spaceAfter=5))
    for title, body in cv_sections(data):
        if clean(body):
            story.append(Paragraph(html.escape(title.upper()), head_style))
            story.append(Paragraph(safe_text(body), body_style))
    pdf.build(story)
    output.seek(0)
    return output

def render_template_sample(template):
    palette = {
        "Professional CV": ("#19436f", "#eef3f8", "Classic corporate"),
        "ATS-Friendly Resume": ("#263746", "#f2f4f6", "Simple single-column"),
        "Modern CV": ("#007080", "#eaf5f5", "Contemporary clean"),
        "Executive Premium CV": ("#825e2b", "#f7f2e9", "Executive elegant"),
        "European CV": ("#225278", "#edf3f8", "Structured European"),
    }
    accent, pale, label = palette[template]
    st.markdown(f"""
    <div style="background:white;border:1px solid #dce5ef;border-radius:14px;padding:18px;
                box-shadow:0 5px 18px rgba(20,43,77,.07);max-width:460px;">
      <div style="background:{accent};height:8px;border-radius:8px;margin-bottom:14px;"></div>
      <div style="font-size:21px;font-weight:800;color:#1d3048;text-align:center;">YOUR NAME</div>
      <div style="font-size:11px;color:#607187;text-align:center;margin:3px 0 10px;">TARGET JOB TITLE</div>
      <div style="font-size:8px;color:#6b7787;text-align:center;">email@example.com · +00 000 0000 · City, Country</div>
      <hr style="border:0;border-top:1px solid #dce5ef;margin:13px 0;">
      <div style="background:{pale};padding:7px 9px;color:{accent};font-size:10px;font-weight:800;">PROFESSIONAL PROFILE</div>
      <div style="height:7px;background:#e8edf3;border-radius:5px;margin:9px 0;width:94%;"></div>
      <div style="height:7px;background:#e8edf3;border-radius:5px;margin:7px 0;width:82%;"></div>
      <div style="background:{pale};padding:7px 9px;color:{accent};font-size:10px;font-weight:800;margin-top:13px;">WORK EXPERIENCE</div>
      <div style="height:7px;background:#e8edf3;border-radius:5px;margin:9px 0;width:90%;"></div>
      <div style="height:7px;background:#e8edf3;border-radius:5px;margin:7px 0;width:76%;"></div>
      <div style="background:{pale};padding:7px 9px;color:{accent};font-size:10px;font-weight:800;margin-top:13px;">EDUCATION · SKILLS</div>
      <div style="height:7px;background:#e8edf3;border-radius:5px;margin:9px 0;width:85%;"></div>
      <div style="font-size:10px;color:#66778c;text-align:right;margin-top:13px;">{label}</div>
    </div>
    """, unsafe_allow_html=True)

# ---------- Sidebar ----------
with st.sidebar:
    st.markdown("## DataPilot AI")
    st.caption("GLOBAL CV AGENT")
    page = st.radio(
        "WORKSPACE",
        ["CV Builder", "Upload Existing CV", "AI Career Assistant", "Job Match", "Cover Letter", "Download Center"],
        label_visibility="visible",
    )
    st.divider()
    st.markdown("**Build your career profile**")
    st.caption("Your information stays in this app session. Do not enter details you do not want to share.")

# ---------- Header ----------
st.markdown("""
<div class="dp-hero">
  <div class="dp-kicker">DATAPILOT AI · CAREER STUDIO</div>
  <h1>Global CV Agent</h1>
  <p>Create, improve and tailor a professional CV for opportunities around the world.</p>
</div>
""", unsafe_allow_html=True)

# ---------- State ----------
if "cv_data" not in st.session_state:
    st.session_state.cv_data = {}
if "uploaded_cv_text" not in st.session_state:
    st.session_state.uploaded_cv_text = ""
if "cover_letter" not in st.session_state:
    st.session_state.cover_letter = ""
if "job_match_result" not in st.session_state:
    st.session_state.job_match_result = ""

# ---------- CV Builder ----------
if page == "CV Builder":
    st.markdown('<div class="dp-section">1. Choose your CV design</div>', unsafe_allow_html=True)
    template_names = [
        "Professional CV", "ATS-Friendly Resume", "Modern CV",
        "Executive Premium CV", "European CV"
    ]
    selected_template = st.selectbox("Choose a template", template_names, key="template_choice")
    left, right = st.columns([1.05, 1])
    with left:
        st.markdown('<div class="dp-card">', unsafe_allow_html=True)
        render_template_sample(selected_template)
        st.markdown(f"**{selected_template}**")
        st.caption("Visual sample only. Your real CV preview will use the information entered below.")
        st.markdown('</div>', unsafe_allow_html=True)
    with right:
        st.markdown('<div class="dp-card">', unsafe_allow_html=True)
        st.markdown("**Template information**")
        st.write({
            "Professional CV": "Corporate style for administration, office and business roles.",
            "ATS-Friendly Resume": "Simple one-column structure with readable headings.",
            "Modern CV": "Contemporary accent styling with clear sections.",
            "Executive Premium CV": "Elegant accent styling for experienced professionals.",
            "European CV": "Structured format for international applications.",
        }[selected_template])
        st.info("Premium payment is not activated yet. All templates are currently available for testing.")
        st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="dp-section">2. Personal details</div>', unsafe_allow_html=True)
    with st.form("cv_form"):
        c1, c2 = st.columns(2)
        with c1:
            name = st.text_input("Full name", value=st.session_state.cv_data.get("name", ""))
            email = st.text_input("Email address", value=st.session_state.cv_data.get("email", ""))
            phone = st.text_input("Phone number", value=st.session_state.cv_data.get("phone", ""))
            location = st.text_input("City and country", value=st.session_state.cv_data.get("location", ""))
        with c2:
            target_role = st.text_input("Target job title", value=st.session_state.cv_data.get("target_role", ""))
            linkedin = st.text_input("LinkedIn URL (optional)", value=st.session_state.cv_data.get("linkedin", ""))
            country = st.selectbox("Target country", [
                "Pakistan", "Germany", "France", "United Kingdom", "United States",
                "Canada", "UAE", "Saudi Arabia", "Qatar", "Other"
            ], index=0)
            language = st.selectbox("CV language", [
                "English", "German", "French", "Arabic", "Urdu"
            ], index=0)
        st.markdown("#### Professional profile")
        profile = st.text_area("Short career summary", value=st.session_state.cv_data.get("profile", ""),
                               placeholder="Summarize your real experience, strengths and career goals.", height=100)
        st.markdown("#### Work experience")
        c1, c2 = st.columns(2)
        with c1:
            job_title = st.text_input("Job title", value=st.session_state.cv_data.get("job_title", ""))
            company = st.text_input("Employer / organization", value=st.session_state.cv_data.get("company", ""))
        with c2:
            job_dates = st.text_input("Dates worked", value=st.session_state.cv_data.get("job_dates", ""),
                                      placeholder="e.g. 2019 – Present")
        job_description = st.text_area("Responsibilities and achievements",
                                       value=st.session_state.cv_data.get("job_description", ""),
                                       placeholder="Describe duties and achievements. Do not add anything you did not do.",
                                       height=120)
        st.markdown("#### Education")
        c1, c2 = st.columns(2)
        with c1:
            degree = st.text_input("Degree / qualification", value=st.session_state.cv_data.get("degree", ""))
            institution = st.text_input("Institution", value=st.session_state.cv_data.get("institution", ""))
        with c2:
            education_dates = st.text_input("Year / dates", value=st.session_state.cv_data.get("education_dates", ""))
        st.markdown("#### Skills, languages and certificates")
        skills = st.text_area("Skills (comma separated)", value=st.session_state.cv_data.get("skills", ""))
        languages = st.text_input("Languages and proficiency", value=st.session_state.cv_data.get("languages", ""),
                                  placeholder="English (B2), Urdu (Fluent)")
        certificates = st.text_area("Certificates and training", value=st.session_state.cv_data.get("certificates", ""))
        additional = st.text_area("Additional information (optional)", value=st.session_state.cv_data.get("additional", ""))
        submitted = st.form_submit_button("Save profile and create CV", type="primary", use_container_width=True)

    if submitted:
        st.session_state.cv_data = {
            "name": name, "email": email, "phone": phone, "location": location,
            "target_role": target_role, "linkedin": linkedin, "country": country,
            "language": language, "profile": profile, "job_title": job_title,
            "company": company, "job_dates": job_dates, "job_description": job_description,
            "degree": degree, "institution": institution, "education_dates": education_dates,
            "skills": skills, "languages": languages, "certificates": certificates,
            "additional": additional, "template": selected_template,
        }
        st.success("Your CV profile has been saved in this session.")
        st.session_state.cv_created = True

    if st.session_state.get("cv_created") and st.session_state.cv_data:
        data = st.session_state.cv_data
        st.markdown('<div class="dp-section">3. CV preview</div>', unsafe_allow_html=True)
        preview_left, preview_right = st.columns([1, 1])
        with preview_left:
            st.markdown('<div class="dp-card">', unsafe_allow_html=True)
            st.markdown(f"### {clean(data.get('name')) or 'Your Name'}")
            st.caption(f"{clean(data.get('target_role'))} · {clean(data.get('location'))}")
            for title, body in cv_sections(data):
                if clean(body):
                    st.markdown(f"**{title}**")
                    st.write(body)
            st.markdown('</div>', unsafe_allow_html=True)
        with preview_right:
            st.markdown("**Your selected design**")
            render_template_sample(data.get("template", "Professional CV"))
            st.caption(f"Target market: {data.get('country')} · Language preference: {data.get('language')}")
        st.info("The selected language is currently a preference only. Actual AI translation/localization requires the AI connection and is not performed by this basic export.")
        st.download_button(
            "Download editable Word CV (.docx)",
            data=make_docx(data, data.get("template", "Professional CV")),
            file_name="DataPilot_Global_CV.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
        st.download_button(
            "Download PDF CV (.pdf)",
            data=make_pdf(data, data.get("template", "Professional CV")),
            file_name="DataPilot_Global_CV.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
        st.download_button(
            "Download plain text CV (.txt)",
            data=build_cv_text(data),
            file_name="DataPilot_Global_CV.txt",
            mime="text/plain",
            use_container_width=True,
        )

# ---------- Upload existing CV ----------
elif page == "Upload Existing CV":
    st.markdown('<div class="dp-section">Upload your current CV</div>', unsafe_allow_html=True)
    st.write("Upload a PDF or Word document. The app extracts readable text for review. It does not silently invent missing details.")
    uploaded = st.file_uploader("Choose an existing CV", type=["pdf", "docx"])
    if uploaded and st.button("Extract CV text", type="primary"):
        st.session_state.uploaded_cv_text = extract_uploaded_cv(uploaded)
    if st.session_state.uploaded_cv_text:
        st.text_area("Extracted CV text — review before reusing", value=st.session_state.uploaded_cv_text, height=350)
        st.caption("This is text extraction, not automatic field-by-field parsing yet. Check every detail before using it.")

# ---------- AI Career Assistant ----------
elif page == "AI Career Assistant":
    st.markdown('<div class="dp-section">AI Career Assistant</div>', unsafe_allow_html=True)
    st.write("Ask for help improving your CV, describing your real duties, or identifying missing information.")
    st.warning("The AI assistant needs an OpenAI API key in Streamlit Secrets. Without it, AI features remain unavailable.")
    question = st.text_area("What would you like help with?", placeholder="For example: Help me improve my professional profile for an Administrative Assistant role.")
    current_cv = build_cv_text(st.session_state.cv_data) if st.session_state.cv_data else ""
    if st.button("Ask Career Assistant", type="primary"):
        if not question.strip():
            st.error("Please enter a question.")
        else:
            answer, error = ask_ai(
                "You are a careful CV career assistant. Improve wording and explain suggestions. Never invent jobs, dates, qualifications, skills, achievements or language levels. Ask for confirmation when information is missing. Be concise and practical.",
                f"User question:\n{question}\n\nCurrent CV, if available:\n{current_cv}"
            )
            if error:
                st.error(error)
            else:
                st.markdown("### Assistant response")
                st.write(answer)

# ---------- Job Match ----------
elif page == "Job Match":
    st.markdown('<div class="dp-section">Job description matching</div>', unsafe_allow_html=True)
    st.write("Compare the CV you have entered with a job advertisement. The analysis must be based on your actual experience.")
    job_ad = st.text_area("Paste the job description", height=220)
    cv_text = build_cv_text(st.session_state.cv_data) if st.session_state.cv_data else ""
    if st.button("Analyze job match", type="primary"):
        if not cv_text:
            st.error("First save your CV profile in CV Builder.")
        elif not job_ad.strip():
            st.error("Paste a job description first.")
        else:
            result, error = ask_ai(
                "Compare a candidate CV to a job description. Return: matching evidence, missing or unproven requirements, relevant keywords the candidate can truthfully use, and questions to clarify. Never claim the candidate has a skill not present in the CV. Do not provide a numeric hiring probability.",
                f"CANDIDATE CV:\n{cv_text}\n\nJOB DESCRIPTION:\n{job_ad}",
                max_tokens=2200
            )
            if error:
                st.error(error)
            else:
                st.session_state.job_match_result = result
    if st.session_state.job_match_result:
        st.markdown("### Job match analysis")
        st.write(st.session_state.job_match_result)

# ---------- Cover Letter ----------
elif page == "Cover Letter":
    st.markdown('<div class="dp-section">Cover letter creator</div>', unsafe_allow_html=True)
    role = st.text_input("Job title")
    employer = st.text_input("Company / employer")
    job_description = st.text_area("Paste the job advertisement (optional)", height=160)
    cv_text = build_cv_text(st.session_state.cv_data) if st.session_state.cv_data else ""
    if st.button("Create cover letter", type="primary"):
        if not cv_text:
            st.error("First save your CV profile in CV Builder.")
        elif not role.strip():
            st.error("Enter the job title.")
        else:
            letter, error = ask_ai(
                "Write a tailored, professional cover letter using only facts from the candidate CV and supplied job details. Do not invent experience, achievements or qualifications. Use placeholders where information is missing.",
                f"Candidate CV:\n{cv_text}\n\nJob title: {role}\nEmployer: {employer}\nJob advertisement:\n{job_description}",
                max_tokens=1400
            )
            if error:
                st.error(error)
            else:
                st.session_state.cover_letter = letter
    if st.session_state.cover_letter:
        st.text_area("Edit your cover letter", value=st.session_state.cover_letter, height=350)
        st.download_button("Download cover letter (.txt)", st.session_state.cover_letter,
                           file_name="DataPilot_Cover_Letter.txt", mime="text/plain")

# ---------- Download Center ----------
elif page == "Download Center":
    st.markdown('<div class="dp-section">Download Center</div>', unsafe_allow_html=True)
    if not st.session_state.cv_data:
        st.info("Create and save your CV in CV Builder first. Your downloads will appear here.")
    else:
        data = st.session_state.cv_data
        st.write(f"Ready to export: **{data.get('name') or 'Your CV'}**")
        template = data.get("template", "Professional CV")
        st.download_button("Download Word (.docx)", make_docx(data, template),
                           file_name="DataPilot_Global_CV.docx",
                           mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                           use_container_width=True)
        st.download_button("Download PDF (.pdf)", make_pdf(data, template),
                           file_name="DataPilot_Global_CV.pdf", mime="application/pdf",
                           use_container_width=True)
        st.download_button("Download Text (.txt)", build_cv_text(data),
                           file_name="DataPilot_Global_CV.txt", mime="text/plain",
                           use_container_width=True)

st.divider()
st.caption("DataPilot AI · Global CV Agent | Early access build. Review all details before sending your CV to an employer.")
