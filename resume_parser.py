import re


def extract_name(text):
    lines = text.strip().split("\n")

    for line in lines:
        line = line.strip()

        if line and len(line) < 50:
            if "@" not in line and not line.isdigit():
                return line

    return "Not Found"


def extract_email(text):
    email = re.findall(
        r'[\w\.-]+@[\w\.-]+\.\w+',
        text
    )

    return email[0] if email else "Not Found"


def extract_phone(text):
    phone = re.findall(
        r'(?:\+91[-\s]?)?[6-9]\d{9}',
        text
    )

    return phone[0] if phone else "Not Found"


def extract_skills(text):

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
        "data analysis",
        "html",
        "css",
        "javascript"
    ]

    text = text.lower()

    found_skills = [
        skill for skill in skills
        if skill in text
    ]

    return found_skills