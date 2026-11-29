
import streamlit as st
import PyPDF2
import html
from docx import Document
from reportlab.pdfgen import canvas
from io import BytesIO

from resume_parser import (
    extract_name,
    extract_email,
    extract_phone,
    extract_skills
)

from matcher import calculate_similarity


# ---------------- PAGE CONFIGURATION ----------------

st.set_page_config(
    page_title="HireSense AI",
    page_icon="🤖",
    layout="wide"
)


# ---------------- HELPER FUNCTION ----------------

def show_card(title, detail, accent="#6366f1"):

    safe_title = html.escape(str(title))
    safe_detail = html.escape(str(detail))

    st.markdown(
        f"""
        <div style="
            background: linear-gradient(120deg, #e0f2fe, #eef2ff);
            color: #0f172a;
            padding: 15px 18px;
            border-radius: 13px;
            border-left: 5px solid {accent};
            margin: 9px 0;
            box-shadow: 0 4px 12px rgba(0,0,0,0.12);
        ">
            <div style="
                color: #312e81;
                font-weight: 800;
                font-size: 16px;
                margin-bottom: 5px;
            ">
                {safe_title}
            </div>
            <div style="
                color: #0f172a;
                font-size: 15px;
                line-height: 1.6;
            ">
                {safe_detail}
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )


# ---------------- CUSTOM DESIGN ----------------

st.markdown("""
<style>

/* MAIN BACKGROUND */

.stApp {
    background:
        radial-gradient(ellipse at 10% 10%, rgba(79,70,229,0.25), transparent 40%),
        radial-gradient(ellipse at 90% 80%, rgba(6,182,212,0.18), transparent 40%),
        linear-gradient(135deg, #050816, #10112b, #090d20);
    background-size: 400% 400%;
    animation: aiBackground 15s ease infinite;
    color: #e2e8f0;
}

@keyframes aiBackground {
    0% { background-position: 0% 50%; }
    50% { background-position: 100% 50%; }
    100% { background-position: 0% 50%; }
}

/* MAIN CONTENT */

.main .block-container {
    position: relative;
    z-index: 1;
    padding-top: 2rem;
    max-width: 1200px;
}

/* HEADINGS */

h1 {
    color: #a5b4fc !important;
    font-weight: 900 !important;
    text-shadow: 0 0 18px rgba(99,102,241,0.5);
}

h2, h3 {
    color: #67e8f9 !important;
    font-weight: 750 !important;
}

/* NORMAL TEXT */

.stApp p,
.stApp label,
.stApp li {
    color: #e2e8f0;
}

/* METRIC CARDS */

div[data-testid="stMetric"] {
    background: linear-gradient(
        135deg,
        rgba(49,46,129,0.75),
        rgba(8,145,178,0.35)
    );
    border: 1px solid rgba(129,140,248,0.45);
    border-radius: 18px;
    padding: 22px;
    box-shadow: 0 8px 30px rgba(0,0,0,0.3);
    backdrop-filter: blur(15px);
}

div[data-testid="stMetric"] label,
div[data-testid="stMetric"] [data-testid="stMetricValue"],
div[data-testid="stMetric"] [data-testid="stMetricDelta"] {
    color: #ffffff !important;
}

/* BUTTONS */

.stButton button,
.stDownloadButton button {
    background: linear-gradient(100deg, #6366f1, #0891b2);
    color: white !important;
    border: 1px solid rgba(165,180,252,0.5);
    border-radius: 12px;
    padding: 10px 22px;
    font-weight: 800;
    transition: all 0.3s ease;
}

.stButton button:hover,
.stDownloadButton button:hover {
    transform: translateY(-3px);
    box-shadow: 0 0 22px rgba(34,211,238,0.5);
    border-color: #67e8f9;
}

/* INPUT BOXES */

.stTextInput input,
.stTextArea textarea,
.stSelectbox div[data-baseweb="select"] {
    background-color: #e0f2fe !important;
    color: #0f172a !important;
    border: 2px solid #38bdf8 !important;
    border-radius: 10px !important;
}

.stTextInput input::placeholder,
.stTextArea textarea::placeholder {
    color: #475569 !important;
    opacity: 1 !important;
}

/* INPUT LABELS */

.stTextInput label,
.stTextArea label,
.stFileUploader label {
    color: #ffffff !important;
    font-weight: bold !important;
}

/* FILE UPLOADER */

div[data-testid="stFileUploader"] {
    background: rgba(30,41,59,0.55);
    border: 1px dashed #818cf8;
    border-radius: 16px;
    padding: 15px;
}

[data-testid="stFileUploader"] section {
    background-color: #e0e7ff !important;
    border: 2px dashed #6366f1 !important;
    border-radius: 14px !important;
}

[data-testid="stFileUploader"] {
    color: #1e1b4b !important;
}

[data-testid="stFileUploader"] button {
    background-color: #4f46e5 !important;
    color: white !important;
    border-radius: 8px !important;
}

/* SIDEBAR */

section[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #11152f, #080d20);
    border-right: 1px solid rgba(99,102,241,0.3);
}

/* TABS */

button[data-baseweb="tab"] {
    color: #c4b5fd !important;
    font-weight: 700;
}

button[data-baseweb="tab"][aria-selected="true"] {
    color: #67e8f9 !important;
}

/* EXPANDERS */

div[data-testid="stExpander"] {
    background: rgba(30,41,59,0.5);
    border: 1px solid rgba(129,140,248,0.35);
    border-radius: 14px;
}

/* ALERT BOXES */

div[data-testid="stAlert"] {
    background: #e0f2fe !important;
    border: 1px solid #7dd3fc !important;
    border-radius: 13px !important;
}

div[data-testid="stAlert"] p,
div[data-testid="stAlert"] span,
div[data-testid="stAlert"] div {
    color: #0f172a !important;
}

/* DIVIDERS */

hr {
    border-color: rgba(129,140,248,0.35);
}

</style>
""", unsafe_allow_html=True)


# ---------------- WELCOME BANNER ----------------

st.markdown(
    """
    <div style="
        background: linear-gradient(120deg, #080d20, #312e81, #075985);
        padding: 50px 25px;
        border-radius: 22px;
        text-align: center;
        border: 1px solid #6366f1;
        box-shadow: 0 0 30px rgba(99,102,241,0.35);
    ">
        <h1 style="color:white; font-size:48px;">
            🤖 HireSense AI
        </h1>
        <h3 style="color:#67e8f9;">
            INTELLIGENCE BEHIND EVERY HIRE
        </h3>
        <p style="color:white; font-size:17px;">
            Transforming Recruitment with Artificial Intelligence.
        </p>
        <p style="color:#67e8f9;">
            ✦ AI POWERED RECRUITMENT SYSTEM ✦
        </p>
    </div>
    """,
    unsafe_allow_html=True
)

st.write("Analyze resumes and match candidate skills with job requirements.")


# ---------------- FILE UPLOAD ----------------

uploaded_file = st.file_uploader(
    "Choose your resume",
    type=["pdf", "docx"]
)

job_description = st.text_area(
    "Paste the job description here",
    height=200
)

multiple_resumes = st.file_uploader(
    "Upload Multiple Resumes for Ranking",
    type=["pdf", "docx"],
    accept_multiple_files=True,
    key="ranking_resumes"
)


# ---------------- RESUME TEXT EXTRACTION ----------------

def extract_resume_text(file):

    file.seek(0)
    text = ""

    if file.name.lower().endswith(".pdf"):

        reader = PyPDF2.PdfReader(file)

        for page in reader.pages:
            text += page.extract_text() or ""

    elif file.name.lower().endswith(".docx"):

        doc = Document(file)

        for paragraph in doc.paragraphs:
            text += paragraph.text + " "

    return text.lower()


# ---------------- SKILLS LIST ----------------

skills = [
    "python",
    "machine learning",
    "deep learning",
    "sql",
    "numpy",
    "pandas",
    "scikit-learn",
    "nlp",
    "generative ai",
    "tensorflow",
    "pytorch",
    "data analysis"
]


# ==================================================
#                 RESUME ANALYSIS
# ==================================================

if st.button("Analyze Resume"):

    if uploaded_file is None:

        st.warning("Please upload your resume.")

    elif not job_description.strip():

        st.warning("Please enter a job description.")

    else:

        # Extract information

        resume_text = extract_resume_text(uploaded_file)

        candidate_name = extract_name(resume_text)
        candidate_email = extract_email(resume_text)
        candidate_phone = extract_phone(resume_text)

        extracted_skills = extract_skills(resume_text)

        jd_text = job_description.lower()

        resume_skills = [
            skill for skill in skills
            if skill in resume_text
        ]

        required_skills = [
            skill for skill in skills
            if skill in jd_text
        ]

        matched_skills = [
            skill for skill in required_skills
            if skill in resume_skills
        ]

        missing_skills = [
            skill for skill in required_skills
            if skill not in resume_skills
        ]

        # Skill match score

        if required_skills:

            score = (
                len(matched_skills) /
                len(required_skills)
            ) * 100

        else:
            score = 0

        # NLP similarity

        nlp_score = calculate_similarity(
            resume_text,
            job_description
        )


        # ---------------- CANDIDATE INFORMATION ----------------

        st.header("📊 Resume Analysis Results")

        st.subheader("👤 Candidate Information")

        show_card("Candidate Name", candidate_name)
        show_card("Email Address", candidate_email)
        show_card("Phone Number", candidate_phone)
        show_card(
            "Extracted Skills",
            ", ".join(extracted_skills) if extracted_skills else "No skills detected."
        )


        # ---------------- RESUME QUALITY SCORE ----------------

        st.subheader("📋 Resume Quality Check")

        quality_score = 0

        if candidate_email != "Not Found":
            quality_score += 20

        if candidate_phone != "Not Found":
            quality_score += 20

        if extracted_skills:
            quality_score += 20

        if "education" in resume_text:
            quality_score += 20

        if "project" in resume_text:
            quality_score += 20

        st.metric(
            "Resume Quality Score",
            f"{quality_score}%"
        )


        # ---------------- ATS COMPATIBILITY ----------------

        st.subheader("📋 ATS Compatibility Checker")

        ats_score = 0
        ats_suggestions = []

        if candidate_email != "Not Found":
            ats_score += 20
        else:
            ats_suggestions.append("Add your email address.")

        if candidate_phone != "Not Found":
            ats_score += 10
        else:
            ats_suggestions.append("Add your phone number.")

        if extracted_skills:
            ats_score += 20
        else:
            ats_suggestions.append("Add technical skills.")

        if "education" in resume_text:
            ats_score += 15
        else:
            ats_suggestions.append("Add an Education section.")

        if "experience" in resume_text or "internship" in resume_text:
            ats_score += 15
        else:
            ats_suggestions.append("Add relevant experience.")

        if "project" in resume_text:
            ats_score += 10
        else:
            ats_suggestions.append("Add project details.")

        if "summary" in resume_text or "objective" in resume_text:
            ats_score += 10
        else:
            ats_suggestions.append("Add a professional summary.")

        st.metric(
            "ATS Compatibility Score",
            f"{ats_score}%"
        )


        # ---------------- PERFORMANCE DASHBOARD ----------------

        st.subheader("📊 Candidate Performance Dashboard")

        col1, col2 = st.columns(2)

        with col1:
            st.metric("ATS Compatibility", f"{ats_score}%")
            st.metric("Resume Quality", f"{quality_score}%")

        with col2:
            st.metric("Skill Match", f"{score:.1f}%")
            st.metric("NLP Similarity", f"{nlp_score:.2f}%")


        # ---------------- ATS IMPROVEMENT TIPS ----------------

        st.subheader("💡 ATS Improvement Tips")

        if ats_suggestions:

            for tip in ats_suggestions:
                show_card("⚠️ Improvement Tip", tip, "#f59e0b")

        else:
            st.success("All basic ATS checks passed!")


        # ---------------- MISSING KEYWORD DETECTOR ----------------

        st.subheader("🔍 Missing Keyword Detector")

        if missing_skills:

            st.write("The following job skills are missing:")

            for keyword in missing_skills:
                show_card("Missing Keyword", keyword.title(), "#ef4444")

        else:
            st.success("All required skills are present in your resume!")


        # ---------------- RESUME IMPROVEMENT ----------------

        st.subheader("💡 Resume Improvement Suggestions")

        suggestions = []

        if candidate_email == "Not Found":
            suggestions.append("Add your email address.")

        if candidate_phone == "Not Found":
            suggestions.append("Add your phone number.")

        if not extracted_skills:
            suggestions.append("Add relevant technical skills.")

        if "education" not in resume_text:
            suggestions.append("Include your education details.")

        if "project" not in resume_text:
            suggestions.append("Add your project experience.")

        if suggestions:

            for suggestion in suggestions:
                show_card("⚠️ Resume Improvement", suggestion, "#f59e0b")

        else:
            st.success("Your resume contains all basic details!")


        # ---------------- SKILL RESULTS ----------------

        st.metric("Skill Match Score", f"{score:.1f}%")
        st.metric("NLP Similarity Score", f"{nlp_score:.2f}%")

        st.subheader("✅ Matched Skills")

        show_card(
            "Matched Skills",
            ", ".join(matched_skills) if matched_skills else "No matched skills found.",
            "#16a34a"
        )

        st.subheader("❌ Missing Skills")

        show_card(
            "Missing Skills",
            ", ".join(missing_skills) if missing_skills else "No missing skills!",
            "#ef4444"
        )

        st.subheader("📄 Skills Found in Resume")

        show_card(
            "Resume Skills",
            ", ".join(resume_skills) if resume_skills else "No skills detected.",
            "#0891b2"
        )


        # ---------------- SKILL IMPROVEMENT ----------------

        st.subheader("🎯 Skill Improvement Recommendations")

        recommendations = {
            "python": "Practice Python programming and solve coding problems.",
            "machine learning": "Learn ML algorithms like Linear Regression and Decision Trees.",
            "deep learning": "Learn Neural Networks, CNN and RNN.",
            "sql": "Practice SQL queries, joins and subqueries.",
            "numpy": "Learn NumPy arrays and mathematical operations.",
            "pandas": "Practice data cleaning and data analysis.",
            "scikit-learn": "Build ML models using Scikit-learn.",
            "nlp": "Learn text processing and NLP techniques.",
            "generative ai": "Learn LLMs, prompt engineering and RAG.",
            "tensorflow": "Practice building neural networks using TensorFlow.",
            "pytorch": "Learn deep learning model development using PyTorch.",
            "data analysis": "Practice data visualization and exploratory analysis."
        }

        if missing_skills:

            for skill in missing_skills:

                show_card(
                    "📌 " + skill.title(),
                    recommendations.get(
                        skill,
                        "Practice this skill with projects."
                    )
                )

        else:
            st.success("Excellent! All required skills were found in your resume.")


        # ---------------- JOB ROLE RECOMMENDATIONS ----------------

        st.subheader("💼 Suitable Job Role Recommendations")

        job_roles = {
            "AI/ML Engineer": [
                "python", "machine learning",
                "scikit-learn", "numpy"
            ],
            "Data Scientist": [
                "python", "pandas", "numpy",
                "machine learning"
            ],
            "Python Developer": [
                "python", "sql"
            ],
            "Data Analyst": [
                "python", "sql", "pandas",
                "data analysis"
            ],
            "NLP Engineer": [
                "python", "nlp", "machine learning"
            ]
        }

        candidate_roles = []

        for role, required in job_roles.items():

            matched = [
                skill for skill in required
                if skill in resume_skills
            ]

            if len(matched) >= 2:
                candidate_roles.append(role)

        if candidate_roles:

            for role in candidate_roles:
                show_card("🎯 Suitable Job Role", role, "#0891b2")

        else:
            st.info("Improve your skills to unlock more job roles.")


        # ---------------- ANALYTICS DASHBOARD ----------------

        st.subheader("📊 Candidate Analytics Dashboard")

        col1, col2, col3 = st.columns(3)

        col1.metric("Match Score", f"{score:.1f}%")
        col2.metric("Matched Skills", len(matched_skills))
        col3.metric("Missing Skills", len(missing_skills))

        st.markdown("""
        <div style="
            background: linear-gradient(135deg, #18181b, #292524);
            padding: 25px;
            border-radius: 18px;
            border: 1px solid #fbbf24;
            box-shadow: 0 8px 25px rgba(251,191,36,0.15);
            margin-bottom: 18px;
        ">
            <h2 style="
                color: #fbbf24 !important;
                text-align: center;
                font-size: 27px;
            ">
                📊 SKILLS COMPARISON
            </h2>
            <p style="
                color: #f5f5f4 !important;
                text-align: center;
                font-size: 15px;
            ">
                Matched Skills vs Missing Skills
            </p>
        </div>
        """, unsafe_allow_html=True)

        chart_data = {
            "Category": ["Matched Skills", "Missing Skills"],
            "Count": [
                len(matched_skills),
                len(missing_skills)
            ]
        }

        st.bar_chart(
            chart_data,
            x="Category",
            y="Count",
            color="#fbbf24"
        )


        # ---------------- CANDIDATE SUMMARY ----------------

        st.subheader("📝 Candidate Analysis Summary")

        show_card(
            "Analysis Result",
            f"Your resume matches {score:.1f}% of the required job skills."
        )


        # ---------------- INTERVIEW QUESTION GENERATOR ----------------

        st.header("🤖 AI Interview Question Generator")

        interview_questions = {
            "python": [
                "What are the features of Python?",
                "What is the difference between a list and a tuple?",
                "What are Python functions?"
            ],
            "machine learning": [
                "What is Machine Learning?",
                "Explain supervised and unsupervised learning.",
                "What is overfitting?"
            ],
            "sql": [
                "What is SQL?",
                "What is the difference between WHERE and HAVING?",
                "What is a JOIN?"
            ],
            "deep learning": [
                "What is a neural network?",
                "What is CNN?",
                "What is the difference between AI and Deep Learning?"
            ]
        }

        if extracted_skills:

            for skill in extracted_skills:

                skill_name = skill.lower()

                if skill_name in interview_questions:

                    st.subheader(skill.title() + " Questions")

                    for question in interview_questions[skill_name]:
                        show_card("Interview Question", question, "#0891b2")

        else:
            st.info("No skills detected to generate interview questions.")


        # ---------------- SKILL GAP ANALYSIS ----------------

        st.header("📊 Candidate Skill Gap Analysis")

        candidate_skill_set = set(
            skill.lower() for skill in resume_skills
        )

        required_skill_set = set(
            skill.lower() for skill in required_skills
        )

        skill_gaps = required_skill_set - candidate_skill_set

        if required_skill_set:

            skill_coverage = (
                len(required_skill_set - skill_gaps)
                / len(required_skill_set)
            ) * 100

        else:
            skill_coverage = 0

        st.metric("Skill Coverage", f"{skill_coverage:.1f}%")

        st.subheader("✅ Existing Skills")

        show_card(
            "Existing Skills",
            ", ".join(sorted(candidate_skill_set)) if candidate_skill_set else "No existing skills detected."
        )

        st.subheader("📚 Skills to Learn")

        if skill_gaps:

            for skill in sorted(skill_gaps):
                show_card("📚 Skill to Learn", skill.title(), "#f59e0b")

        else:
            st.success("Candidate has all required skills!")


        # ---------------- LEARNING ROADMAP ----------------

        st.header("🎯 Personalized Learning Roadmap")

        learning_roadmap = {
            "python": "7 Days - Python basics, functions and OOP",
            "machine learning": "10 Days - ML algorithms and model building",
            "deep learning": "10 Days - Neural networks and CNN",
            "sql": "5 Days - Queries, joins and subqueries",
            "numpy": "3 Days - Arrays and numerical operations",
            "pandas": "5 Days - Data cleaning and analysis",
            "nlp": "7 Days - Text processing and NLP basics",
            "generative ai": "10 Days - LLMs, prompting and RAG",
            "tensorflow": "7 Days - Build neural network models",
            "pytorch": "7 Days - Deep learning practice"
        }

        roadmap_text = "PERSONALIZED LEARNING ROADMAP\n\n"

        if skill_gaps:

            st.write("Your recommended learning plan:")

            for skill in sorted(skill_gaps):

                roadmap_detail = learning_roadmap.get(
                    skill,
                    "Practice this skill with hands-on projects."
                )

                show_card(
                    "📘 " + skill.title(),
                    roadmap_detail,
                    "#0891b2"
                )

                roadmap_text += (
                    skill.title() + " : " +
                    roadmap_detail + "\n"
                )

        else:

            st.success("You have all the required skills!")

            roadmap_text += "You have all the required skills!"

        st.download_button(
            label="📥 Download Learning Roadmap",
            data=roadmap_text,
            file_name="Learning_Roadmap.txt",
            mime="text/plain"
        )


        # ---------------- DOWNLOAD TEXT REPORT ----------------

        st.subheader("📥 Download Analysis Report")

        report_text = f"""
AI-POWERED RECRUITMENT AND RESUME ANALYZER

RESUME: {uploaded_file.name}

SKILL MATCH SCORE: {score:.1f}%

NLP SIMILARITY SCORE: {nlp_score:.2f}%

ATS SCORE: {ats_score}%

RESUME QUALITY SCORE: {quality_score}%

MATCHED SKILLS:
{', '.join(matched_skills)}

MISSING SKILLS:
{', '.join(missing_skills)}

SKILLS FOUND IN RESUME:
{', '.join(resume_skills)}

RECOMMENDED JOB ROLES:
{', '.join(candidate_roles)}

Thank you for using HireSense AI.
"""

        st.download_button(
            label="📥 Download Analysis Report",
            data=report_text,
            file_name="Resume_Analysis_Report.txt",
            mime="text/plain"
        )


        # ---------------- DOWNLOAD PDF REPORT ----------------

        pdf_buffer = BytesIO()

        pdf = canvas.Canvas(pdf_buffer)

        pdf_lines = [
            "AI Resume Analysis Report",
            f"Resume: {uploaded_file.name}",
            f"Skill Match Score: {score:.1f}%",
            f"NLP Similarity Score: {nlp_score:.2f}%",
            f"ATS Score: {ats_score}%",
            f"Resume Quality Score: {quality_score}%",
            "Matched Skills: " + ", ".join(matched_skills),
            "Missing Skills: " + ", ".join(missing_skills),
            "Recommended Roles: " + ", ".join(candidate_roles)
        ]

        y_position = 800

        for line in pdf_lines:

            if y_position < 50:
                pdf.showPage()
                y_position = 800

            pdf.drawString(50, y_position, line[:110])
            y_position -= 30

        pdf.save()

        pdf_buffer.seek(0)

        st.download_button(
            label="📄 Download PDF Report",
            data=pdf_buffer,
            file_name="Resume_Analysis_Report.pdf",
            mime="application/pdf"
        )


# ==================================================
#               MULTIPLE RESUME RANKING
# ==================================================

st.divider()

st.header("🏆 AI Resume Ranking System")

if multiple_resumes:

    if not job_description.strip():

        st.warning("Enter a job description first.")

    else:

        ranking_results = []

        required = [
            skill for skill in skills
            if skill in job_description.lower()
        ]

        for resume in multiple_resumes:

            candidate_text = extract_resume_text(resume)

            candidate_skills = [
                skill for skill in skills
                if skill in candidate_text
            ]

            matched = [
                skill for skill in required
                if skill in candidate_skills
            ]

            if required:

                match_score = (
                    len(matched) / len(required)
                ) * 100

            else:
                match_score = 0

            ranking_results.append({
                "Candidate": resume.name,
                "Match Score": round(match_score, 2)
            })

        ranking_results.sort(
            key=lambda x: x["Match Score"],
            reverse=True
        )

        st.subheader("🏆 Final Candidate Rankings")

        for rank, candidate in enumerate(ranking_results, 1):

            show_card(
                f"Rank {rank}: {candidate['Candidate']}",
                f"Match Score: {candidate['Match Score']}%",
                "#0891b2"
            )

else:

    st.info("Please upload multiple resumes for ranking.")
