from jinja2 import Environment, FileSystemLoader
import pdfkit
from docx import Document
from docx.shared import Pt

# Load the Jinja2 template
env = Environment(loader=FileSystemLoader('.'))
template = env.get_template("resume_template.html")

# Resume data (same as before)
resume_data = {
    "name": "Ayush Jha",
    "title": "BBA Graduate | Aspiring Business Analyst",
    "email": "jhaayush109@gmail.com",
    "phone": "+977 982-4870999",
    "location": "Kathmandu, Nepal",
    "summary": (
        "Recent BBA graduate with a strong foundation in business management, finance, and marketing. "
        "Seeking an entry-level position to apply academic knowledge and gain practical experience in a dynamic organization."
    ),
    "skills": {
        "Computer Skills": [
            "MS Office",
            "Google Workspace",
            "Data Analysis & Visualization",
            "Email & Calendar Management (Outlook, Gmail)",
            "Internet Research",
            "CRM Basics (Zoho, Salesforce - beginner)"
        ],
        "Behavioural Skills": [
            "Teamwork & Leadership",
            "Problem-Solving",
            "Public Speaking",
            "Report Writing"
        ],
        "Technical Skills": [
            "Basic Accounting & Financial Analysis",
            "Financial Modeling",
            "Market Research",
            "Digital Marketing Basics"
        ],
        "Academic Skills": [
            "Business Communication",
            "Commerce & Management Principles"
        ]
    },
    "experience": [
        {
            "role": "Intern",
            "company": "Dexter Suppliers",
            "duration": "Feb 2025 – Mar 2025",
            "description": [
                "Assisted with daily administrative and marketing tasks",
                "Helped in preparing financial reports and data entry",
                "Supported the team in organizing promotional events"
            ]
        }
    ],
    "projects": [
        {
            "title": "Search Engine Optimization (SEO) with Squarespace Coursera",
            "description": "Academic project focused on understanding and applying SEO strategies. Conducted keyword research, optimized website content, and analyzed traffic using Google Analytics."
        },
        {
            "title": "Market Research for Local Startup",
            "description": "Led a team to conduct market research for a local startup. Designed surveys, collected and analyzed data, and presented actionable insights to the management team."
        },
        {
            "title": "Financial Analysis Using Excel",
            "description": "Developed financial models and performed ratio analysis for a simulated business scenario as part of coursework. Automated calculations using Excel formulas and pivot tables."
        },
        {
            "title": "Digital Marketing Campaign (Academic)",
            "description": "Planned and executed a digital marketing campaign for a mock product. Utilized social media platforms, created content calendars, and measured engagement metrics."
        }
    ],
    "education": [
        {
            "degree": "Bachelor of Business Administration (BBA)",
            "school": "Acharya Institute of Graduate Studies, Bangalore, India",
            "year": "Graduated: 2025",
        },
        {
            "degree": "Higher Secondary Education (10+2)",
            "school": "Model Secondary School, Janakpur, Nepal",
            "year": "Completed: 2021"
        },
        {
            "degree": "Secondary Education (SEE/10th Grade)",
            "school": "Mother Teresa Public School, Janakpur, Nepal",
            "year": "Completed: 2019"
        }
    ],
    "languages": ["English – Fluent", "Nepali – Fluent"],
    "hobbies": [
        "Public Speaking",
        "Reading Business Journals",
        "Playing Cricket",
        "Traveling"
    ]
}

# Render HTML
html_out = template.render(resume=resume_data)

# Export to PDF using pdfkit
pdfkit.from_string(html_out, "Ayush_Jha_Resume.pdf")

# Export to DOCX using python-docx
doc = Document()
doc.add_heading(resume_data["name"], 0)
doc.add_paragraph(resume_data["title"])
doc.add_paragraph(f"{resume_data['location']} | {resume_data['phone']} | {resume_data['email']}")

doc.add_heading("Career Objective", level=1)
doc.add_paragraph(resume_data["summary"])

doc.add_heading("Skills", level=1)
for category, skills in resume_data["skills"].items():
    doc.add_paragraph(f"{category}:", style='List Bullet')
    doc.add_paragraph(", ".join(skills), style='List Bullet 2')

doc.add_heading("Experience", level=1)
for job in resume_data["experience"]:
    doc.add_paragraph(f"{job['role']} – {job['company']} ({job['duration']})", style='List Bullet')
    for desc in job["description"]:
        doc.add_paragraph(desc, style='List Bullet 2')

doc.add_heading("Projects", level=1)
for proj in resume_data["projects"]:
    doc.add_paragraph(f"{proj['title']}: {proj['description']}", style='List Bullet')

doc.add_heading("Education", level=1)
for edu in resume_data["education"]:
    # Format: Completed: 2021    Higher Secondary Education (10+2), Management Stream, Model Secondary School, Janakpur, Nepal
    year = edu.get("year", "")
    degree = edu.get("degree", "")
    school = edu.get("school", "")
    details = edu.get("details", "")
    # Extract year and keyword (e.g., "Completed" or "Graduated")
    if ":" in year:
        keyword, year_val = year.split(":", 1)
        year_str = f"{keyword.strip()}: {year_val.strip()}"
    else:
        year_str = year
    # Add year at left, then degree and school
    p = doc.add_paragraph()
    run_year = p.add_run(year_str)
    run_year.bold = True
    run_year.font.size = Pt(11)
    p.add_run("    ")  # Add space
    run_rest = p.add_run(f"{degree}, {school}")
    run_rest.font.size = Pt(11)
    if details:
        doc.add_paragraph(details, style='List Bullet 2')

doc.add_heading("Languages", level=1)
doc.add_paragraph(", ".join(resume_data["languages"]))

doc.add_heading("Hobbies & Interests", level=1)
doc.add_paragraph(", ".join(resume_data["hobbies"]))

doc.save("Ayush_Jha_Resume.docx")

print("Resume generated: Ayush_Jha_Resume.pdf and Ayush_Jha_Resume.docx")
