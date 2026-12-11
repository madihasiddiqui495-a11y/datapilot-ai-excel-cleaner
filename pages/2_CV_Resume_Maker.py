
import streamlit as st
from docx import Document
from io import BytesIO

st.set_page_config(
    page_title="DataPilot AI - Global CV Maker",
    page_icon="📄",
    layout="wide"
)

st.title("🌍 DataPilot AI - Global CV & Resume Maker")
st.write("Create and edit professional CVs for international job applications.")

st.divider()

# Country and CV language
st.header("1. Choose Your Destination")

country = st.selectbox(
    "Select Country / Region",
    [
        "Germany",
        "France",
        "Other Europe",
        "Canada",
        "United States",
        "UAE",
        "Saudi Arabia",
        "Qatar",
        "Other Gulf Country"
    ]
)

language = st.selectbox(
    "Select CV Language",
    ["English", "German", "French", "Arabic"]
)

format_type = st.selectbox(
    "Choose CV Format",
    [
        "Professional CV",
        "ATS-Friendly Resume",
        "Europass-Inspired CV"
    ]
)

st.info(
    "Tip: Choose the language and format requested by your employer. "
    "Europass is a format option, not a requirement for every European job."
)

st.divider()

# Personal information
st.header("2. Personal Information")

col1, col2 = st.columns(2)

with col1:
    full_name = st.text_input("Full Name")
    email = st.text_input("Email Address")
    phone = st.text_input("Phone Number")

with col2:
    location = st.text_input("City and Country")
    linkedin = st.text_input("LinkedIn Profile (Optional)")
    job_title = st.text_input("Target Job Title")

# Professional profile
st.header("3. Professional Profile")

profile = st.text_area(
    "Short Professional Summary",
    placeholder="Write a short introduction about your experience and career goals..."
)

# Work experience
st.header("4. Work Experience")

experience = st.text_area(
    "Work Experience",
    height=180,
    placeholder=(
        "Job Title:\n"
        "Company:\n"
        "Dates:\n"
        "Responsibilities and Achievements:\n\n"
        "Add another job below if needed."
    )
)

# Education
st.header("5. Education")

education = st.text_area(
    "Education and Qualifications",
    height=120,
    placeholder="Degree, Institution, Graduation Year..."
)

# Skills
st.header("6. Skills")

skills = st.text_area(
    "Professional Skills",
    placeholder="Excel, Microsoft Word, Data Entry, Administration..."
)

# Languages
st.header("7. Languages")

languages = st.text_area(
    "Languages and Proficiency",
    placeholder="English - Intermediate\nUrdu - Native..."
)

# Optional sections
st.header("8. Additional Information")

certificates = st.text_area(
    "Certifications (Optional)",
    placeholder="Add relevant certificates..."
)

other = st.text_area(
    "Other Relevant Information (Optional)",
    placeholder="Projects, achievements, volunteer work..."
)

st.divider()

# Country-specific guidance
st.header("9. Country-Specific Guidance")

if country == "Germany":
    st.info(
        "German applications may use a German-language CV. "
        "Include relevant education, experience, skills and language levels. "
        "Check the employer's requirements for photo and personal details."
    )
elif country == "France":
    st.info(
        "French CVs are generally concise and tailored to the position. "
        "Use relevant qualifications and professional experience."
    )
elif country == "Canada":
    st.info(
        "Canadian resumes usually focus on achievements and relevant skills. "
        "Avoid unnecessary personal details and photos."
    )
elif country == "United States":
    st.info(
        "US resumes are generally concise and ATS-friendly. "
        "Avoid photos and unnecessary personal information."
    )
elif country in ["UAE", "Saudi Arabia", "Qatar", "Other Gulf Country"]:
    st.info(
        "Gulf applications vary by employer. "
        "Nationality, location, visa status and availability can be included "
        "when relevant or requested."
    )
else:
    st.info(
        "European CV expectations vary by country and employer. "
        "Check the job advertisement before choosing optional personal details."
    )

# Generate CV text
def make_cv():
    sections = [
        full_name.upper(),
        job_title,
        location,
        email,
        phone,
        linkedin,
        "",
        "PROFESSIONAL PROFILE",
        profile,
        "",
        "WORK EXPERIENCE",
        experience,
        "",
        "EDUCATION",
        education,
        "",
        "SKILLS",
        skills,
        "",
        "LANGUAGES",
        languages
    ]

    if certificates.strip():
        sections.extend(["", "CERTIFICATIONS", certificates])

    if other.strip():
        sections.extend(["", "ADDITIONAL INFORMATION", other])

    return "\n".join(sections)

if st.button("✨ Create My CV", type="primary"):
    if not full_name.strip():
        st.error("Please enter your full name.")
    elif not job_title.strip():
        st.error("Please enter your target job title.")
    else:
        st.session_state["cv_text"] = make_cv()
        st.success("Your CV draft has been created!")

# Editable CV preview
if "cv_text" in st.session_state:
    st.divider()
    st.header("10. Edit Your CV")

    st.write(
        "You can change any wording below before downloading your CV."
    )

    edited_cv = st.text_area(
        "Editable CV Preview",
        value=st.session_state["cv_text"],
        height=450,
        key="edited_cv"
    )

    # Word document download
    def create_word(text):
        document = Document()

        document.add_heading(full_name or "Professional CV", 0)

        for line in text.split("\n"):
            if line.strip().isupper() and len(line.strip()) < 60:
                document.add_heading(line.strip(), level=2)
            else:
                document.add_paragraph(line)

        file_buffer = BytesIO()
        document.save(file_buffer)
        file_buffer.seek(0)
        return file_buffer

    word_file = create_word(edited_cv)

    st.download_button(
        label="📥 Download Editable Word CV",
        data=word_file,
        file_name="DataPilot_Global_CV.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )

    st.download_button(
        label="📄 Download CV as Text",
        data=edited_cv.encode("utf-8"),
        file_name="DataPilot_Global_CV.txt",
        mime="text/plain"
    )

# Cover letter maker
st.divider()
st.header("11. Professional Cover Letter Maker")

company = st.text_input("Company Name", key="company_name")
hiring_manager = st.text_input(
    "Hiring Manager Name (Optional)",
    key="manager_name"
)

job_description = st.text_area(
    "Job Description",
    placeholder="Paste the job advertisement or job requirements here...",
    height=150
)

if st.button("Create Cover Letter"):
    if not full_name.strip() or not job_title.strip():
        st.error("Please enter your name and target job title first.")
    elif not company.strip():
        st.error("Please enter the company name.")
    else:
        greeting = (
            f"Dear {hiring_manager},"
            if hiring_manager.strip()
            else "Dear Hiring Manager,"
        )

        letter = f""" {full_name}
{location}
{email}
{phone}

{company}

{greeting}

I am writing to express my interest in the {job_title} position at {company}.

{profile}

My relevant experience includes:
{experience}

My education and qualifications:
{education}

My key skills include:
{skills}

I would welcome the opportunity to discuss how my background and abilities could contribute to your team.

Thank you for your time and consideration.

Kind regards,
{full_name}
"""

        st.session_state["cover_letter"] = letter.strip()
        st.success("Your cover letter draft is ready!")

if "cover_letter" in st.session_state:
    edited_letter = st.text_area(
        "Edit Your Cover Letter",
        value=st.session_state["cover_letter"],
        height=300,
        key="edited_letter"
    )

    st.download_button(
        "📥 Download Cover Letter",
        data=edited_letter.encode("utf-8"),
        file_name="DataPilot_Cover_Letter.txt",
        mime="text/plain"
    )

st.divider()

st.caption(
    "DataPilot AI | Global CV & Resume Maker | "
    "Always review your CV before submitting a job application."
)
