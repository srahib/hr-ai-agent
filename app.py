from fastapi import FastAPI, UploadFile, File
from typing import List
import os
import re
import pdfplumber
import pandas as pd

from docx import Document

from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

from openpyxl import load_workbook
from openpyxl.styles import Font

app = FastAPI(title="HR AI Recruitment Agent")
app = FastAPI(title="This Agent is Developed By Rahib Siddiqui")

UPLOAD_FOLDER = "resumes"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

JOB_DESCRIPTION = """
Mechanical Engineer
Excel
AutoCAD
Manufacturing
Problem Solving
Machine Maintenance
"""

resumes_data = []


# -----------------------------
# PDF TEXT EXTRACTION
# -----------------------------
def extract_text_from_pdf(pdf_path):
    text = ""

    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
    except Exception as e:
        print(e)

    return text


# -----------------------------
# DOCX TEXT EXTRACTION
# -----------------------------
def extract_text_from_docx(docx_path):

    text = ""

    try:
        doc = Document(docx_path)

        for para in doc.paragraphs:
            text += para.text + "\n"

    except Exception as e:
        print(e)

    return text


# -----------------------------
# CANDIDATE INFO EXTRACTION
# -----------------------------
def extract_candidate_info(text):

    email_pattern = r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"
    phone_pattern = r"(?:\+92|0)3\d{9}"

    emails = re.findall(email_pattern, text)
    phones = re.findall(phone_pattern, text)

    skills_db = [
        "Python",
        "Excel",
        "AutoCAD",
        "SQL",
        "Java",
        "React",
        "FastAPI",
        "Machine Learning",
        "Data Analysis",
        "Mechanical Engineering",
        "MS Word",
        "MS Excel",
        "Manufacturing",
        "Problem Solving"
    ]

    found_skills = []

    for skill in skills_db:
        if skill.lower() in text.lower():
            found_skills.append(skill)

    # Experience Extraction
    experience = "0"

    exp_match = re.search(
        r"(\d+)\s*(years|year)",
        text.lower()
    )

    if exp_match:
        experience = exp_match.group(1)

    # Name Extraction (simple)
    lines = text.split("\n")

    name = "Unknown"

    for line in lines:
        line = line.strip()

        if len(line) > 3 and len(line.split()) <= 4:
            if "@" not in line:
                name = line
                break

    return {
        "name": name,
        "email": emails[0] if emails else "",
        "phone": phones[0] if phones else "",
        "skills": ", ".join(found_skills),
        "experience": experience
    }


# -----------------------------
# HOME
# -----------------------------
@app.get("/")
def home():

    return {
        "status": "HR AI Agent Running"
    }


# -----------------------------
# MULTIPLE RESUME UPLOAD
# -----------------------------
@app.post("/upload-resumes")
async def upload_resumes(files:
list [UploadFile]  = File(...)):
    
     global resumes_data
     resumes_data.clear()

     uploaded = []

     for file in files:

        filepath = os.path.join(
            UPLOAD_FOLDER,
            file.filename
        )

        with open(filepath, "wb") as buffer:
            buffer.write(await file.read())

        extension = os.path.splitext(
            file.filename
        )[1].lower()

        resume_text = ""

        if extension == ".pdf":
            resume_text = extract_text_from_pdf(
                filepath
            )

        elif extension == ".docx":
            resume_text = extract_text_from_docx(
                filepath
            )

        else:
            continue

        info = extract_candidate_info(
            resume_text
        )

        resumes_data.append({
            "file_name": file.filename,
            "name": info["name"],
            "email": info["email"],
            "phone": info["phone"],
            "skills": info["skills"],
            "experience": info["experience"],
            "text": resume_text
        })

        uploaded.append(file.filename)

     return {
        "uploaded_files": uploaded,
        "count": len(uploaded)
    }


# -----------------------------
# TOP 10 CANDIDATES
# -----------------------------
@app.get("/top-candidates")
def top_candidates():

    if len(resumes_data) == 0:

        return {
            "message": "No resumes uploaded"
        }

    docs = [JOB_DESCRIPTION]

    for item in resumes_data:
        docs.append(item["text"])

    vectorizer = TfidfVectorizer()

    vectors = vectorizer.fit_transform(docs)

    scores = cosine_similarity(
        vectors[0:1],
        vectors[1:]
    ).flatten()

    ranked = []

    for i, score in enumerate(scores):

        ranked.append({
            "name": resumes_data[i]["name"],
            "email": resumes_data[i]["email"],
            "phone": resumes_data[i]["phone"],
            "skills": resumes_data[i]["skills"],
            "experience": resumes_data[i]["experience"],
            "resume_file": resumes_data[i]["file_name"],
            "score": round(float(score * 100), 2)
        })

    ranked.sort(
        key=lambda x: x["score"],
        reverse=True
    )

    return {
        "total_resumes": len(resumes_data),
        "top_10_candidates": ranked[:10]
    }


# -----------------------------
# EXCEL EXPORT
# -----------------------------
@app.get("/export-excel")
def export_excel():

    if len(resumes_data) == 0:
        return {
            "message": "No resumes uploaded"
        }

    # Resume Ranking
    docs = [JOB_DESCRIPTION]

    for item in resumes_data:
        docs.append(item["text"])

    vectorizer = TfidfVectorizer()
    vectors = vectorizer.fit_transform(docs)

    scores = cosine_similarity(
        vectors[0:1],
        vectors[1:]
    ).flatten()

    ranked = []

    for i, score in enumerate(scores):

        ranked.append({
            "Rank": i + 1,
            "Name": resumes_data[i]["name"],
            "Email": resumes_data[i]["email"],
            "Phone": resumes_data[i]["phone"],
            "Skills": resumes_data[i]["skills"],
            "Experience": resumes_data[i]["experience"],
            "Resume File": resumes_data[i]["file_name"],
            "Score": round(float(score * 100), 2)
        })

    ranked.sort(
        key=lambda x: x["Score"],
        reverse=True
    )

    top10 = ranked[:10]

    # Excel Generate
    df = pd.DataFrame(top10)

    filename = "candidate_report.xlsx"

    df.to_excel(
        filename,
        index=False
    )

    # Formatting
    from openpyxl import load_workbook
    from openpyxl.styles import Font

    wb = load_workbook(filename)
    ws = wb.active

    # Header Bold
    for cell in ws[1]:
        cell.font = Font(bold=True)

    # Column Widths
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 25
    ws.column_dimensions["C"].width = 35
    ws.column_dimensions["D"].width = 20
    ws.column_dimensions["E"].width = 40
    ws.column_dimensions["F"].width = 15
    ws.column_dimensions["G"].width = 25
    ws.column_dimensions["H"].width = 12

    wb.save(filename)

    return {
        "message": "Top 10 Excel Generated Successfully",
        "records": len(top10),
        "file": filename
    }