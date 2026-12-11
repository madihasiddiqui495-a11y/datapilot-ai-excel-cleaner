
import streamlit as st
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from io import BytesIO

st.set_page_config(
    page_title="DataPilot AI - Global CV Agent",
    page_icon="📄",
    layout="wide"
)

# Professional styling
st.markdown("""
<style>
.stApp {
    background-color: #f5f7fb;
}
.main-title {
    font-size: 38px;
    font-weight: 800;
    color: #142b4a;
}
.subtitle {
    color: #64748b;
    font-size: 16px;
}
div.stButton > button {
    background-color: #173b68;
    color: white;
    border-radius: 9px;
    border: none;
    padding: 10px 22px;
    font-weight: 600;
}
div.stButton > button:hover {
    background-color: #24558d;
    color: white;
}
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-title">DataPilot AI</div>', unsafe_allow_html=True)
st.markdown("### Global CV Agent")
st.markdown(
    '<div class="subtitle">Build a professional CV for your next career opportunity.</div>',
    unsafe_allow_html=True
)

st.divider()

st.subheader("1. Choose Your CV Design")

templates = [
    "Professional CV",
    "ATS-Friendly Resume",
    "Modern CV",
    "Executive Premium CV",
    "European CV"
]

template = st.selectbox("Select your preferred template", templates)

template_info = {
    "Professional CV": "Clean and professional design for office and administrative jobs.",
    "ATS-Friendly Resume": "Simple structure designed for applicant tracking systems.",
    "Modern CV": "Modern layout with attractive section styling.",
    "Executive Premium CV": "Elegant design for experienced professionals.",
    "European CV": "Structured CV layout inspired by European CV formats."
}

st.info(template_info[template])

st.divider()

st.subheader("2. Personal Information")

col1, col2 = st.columns(2)

with col1:
    full_name = st.text_input("Full Name")
    email = st.text_input("Email Address")
    phone = st.text_input("Phone Number")

with col2:
    city = st.text_input("City / Country")
    target_role = st.text_input("Target Job Title")
    linkedin = st.text_input("LinkedIn Profile (Optional)")

st.divider()

st.subheader("3. Professional Profile")

profile = st.text_area(
    "Write a short introduction about yourself",
    placeholder="Describe your professional background, experience and career goals...",
    height=120
)

st.divider()

st.subheader("4. Work Experience")

job_title = st.text_input("Job Title")
company = st.text_input("Company / Organization")
job_duration = st.text_input("Employment Period", placeholder="e.g. 2020 - Present")
job_description = st.text_area(
    "Responsibilities and Achievements",
    placeholder="Describe your actual work responsibilities and achievements...",
    height=130
)

st.divider()

st.subheader("5. Education")

degree = st.text_input("Degree / Qualification")
institution = st.text_input("School / College / University")
education_year = st.text_input("Year of Completion")

st.divider()

st.subheader("6. Skills")

skills = st.text_area(
    "Your Skills",
    placeholder="Enter your skills separated by commas. Only include skills you actually have."
)

st.divider()

st.subheader("7. Languages")

languages = st.text_input(
    "Languages and Proficiency",
    placeholder="e.g. English (B2), Urdu (Fluent), German (A1)"
)

st.divider()

st.subheader("8. Additional Information")

certificates = st.text_area(
    "Certificates and Training",
    placeholder="Add your certificates, diplomas and training..."
)

country = st.selectbox(
    "Where are you planning to apply for jobs?",
    ["Pakistan", "Germany", "France", "United Kingdom",
     "United States", "Canada", "UAE", "Saudi Arabia",
     "Qatar", "Other"]
)

cv_language = st.selectbox(
    "CV Language",
    ["English", "German", "French", "Arabic", "Urdu"]
)

st.caption(
    "Language selection is saved as your preference. "
    "Automatic AI translation will be added in a future version."
)

st.divider()

# Create CV content
def create_cv_text():
    sections = []

    sections.append(full_name or "Your Name")
    sections.append(target_role or "Professional")
    
    contact = " | ".join(
        x for x in [email, phone, city, linkedin] if x
    )
    if contact:
        sections.append(contact)

    sections.append("")
    
    if profile:
        sections.extend(["PROFESSIONAL PROFILE", profile, ""])

    if job_title or company or job_description:
        sections.append("WORK EXPERIENCE")
        if job_title:
            sections.append(job_title)
        if company:
            sections.append(company)
        if job_duration:
            sections.append(job_duration)
        if job_description:
            sections.append(job_description)
        sections.append("")

    if degree or institution or education_year:
        sections.append("EDUCATION")
        sections.extend(
            x for x in [degree, institution, education_year] if x
        )
        sections.append("")

    if skills:
        sections.extend(["SKILLS", skills, ""])

    if languages:
        sections.extend(["LANGUAGES", languages, ""])

    if certificates:
        sections.extend(["CERTIFICATES & TRAINING", certificates, ""])

    sections.extend(["TARGET COUNTRY", country])
    sections.extend(["CV LANGUAGE", cv_language])
    sections.extend(["CV TEMPLATE", template])

    return "\n".join(sections)


def create_word_file():
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

    styles = doc.styles
    styles["Normal"].font.name = "Arial"
    styles["Normal"].font.size = Pt(10)

    heading = doc.add_heading(full_name or "Your Name", 0)
    heading.alignment = 1

    role = doc.add_paragraph(target_role or "Professional")
    role.alignment = 1

    contact = " | ".join(
        x for x in [email, phone, city, linkedin] if x
    )
    if contact:
        p = doc.add_paragraph(contact)
        p.alignment = 1

    def add_section(title, content):
        if content:
            doc.add_heading(title, level=1)
            doc.add_paragraph(content)

    add_section("Professional Profile", profile)

    work = "\n".join(
        x for x in [
            job_title, company, job_duration, job_description
        ] if x
    )
    add_section("Work Experience", work)

    education = "\n".join(
        x for x in [degree, institution, education_year] if x
    )
    add_section("Education", education)

    add_section("Skills", skills)
    add_section("Languages", languages)
    add_section("Certificates & Training", certificates)
    add_section("Target Country", country)

    output = BytesIO()
    doc.save(output)
    output.seek(0)
    return output


st.subheader("9. Generate Your CV")

if st.button("Create My CV", use_container_width=True):
    if not full_name.strip():
        st.error("Please enter your full name first.")
    else:
        st.session_state["generated_cv"] = create_cv_text()
        st.session_state["generated"] = True
        st.success("Your CV has been created successfully!")

if st.session_state.get("generated", False):
    st.divider()
    st.subheader("Your CV Preview")

    st.text_area(
        "Review your CV below",
        value=st.session_state["generated_cv"],
        height=420
    )

    st.download_button(
        "Download CV as Word (.docx)",
        data=create_word_file(),
        file_name="DataPilot_Professional_CV.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        use_container_width=True
    )

    st.download_button(
        "Download CV as Text (.txt)",
        data=st.session_state["generated_cv"],
        file_name="DataPilot_CV.txt",
        mime="text/plain",
        use_container_width=True
    )

st.divider()

st.markdown(
    "<center>© 2026 DataPilot AI | Your Career, Your Future</center>",
    unsafe_allow_html=True
)
