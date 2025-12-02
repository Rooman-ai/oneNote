import requests
from msal import ConfidentialClientApplication
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.units import inch
from bs4 import BeautifulSoup
import datetime
import os
from dotenv import load_dotenv

# Load environment variables from .env file
load_dotenv()

# -----------------------------
# 🔧 CONFIGURATION
# -----------------------------
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
NOTEBOOK_ID = os.getenv("NOTEBOOK_ID")

SHAREPOINT_SITE_ID = os.getenv("SHAREPOINT_SITE_ID")
SHAREPOINT_DRIVE_ID = os.getenv("SHAREPOINT_DRIVE_ID")  # Document Library ID

OUTPUT_PDF = os.getenv("OUTPUT_PDF", "Notebook_Version1.pdf")
# -----------------------------

# -----------------------------
# 🔑 AUTHENTICATION
# -----------------------------
def get_access_token():
    authority = f"https://login.microsoftonline.com/{TENANT_ID}"
    scopes = ["https://graph.microsoft.com/.default"]

    app = ConfidentialClientApplication(
        CLIENT_ID,
        authority=authority,
        client_credential=CLIENT_SECRET,
    )

    result = app.acquire_token_silent(scopes=scopes, account=None)
    if not result:
        result = app.acquire_token_for_client(scopes=scopes)

    return result["access_token"]


# -----------------------------
# 📚 GET NOTEBOOK (Sections)
# -----------------------------
def get_notebook_sections(token):
    url = f"https://graph.microsoft.com/v1.0/me/onenote/notebooks/{NOTEBOOK_ID}/sections"
    headers = {"Authorization": f"Bearer {token}"}
    response = requests.get(url, headers=headers).json()
    return response.get("value", [])


# -----------------------------
# 📄 GET PAGES IN A SECTION
# -----------------------------
def get_pages_in_section(token, section_id):
    url = f"https://graph.microsoft.com/v1.0/me/onenote/sections/{section_id}/pages"
    headers = {"Authorization": f"Bearer {token}"}
    response = requests.get(url, headers=headers).json()
    return response.get("value", [])


# -----------------------------
# 📝 GET PAGE CONTENT (HTML)
# -----------------------------
def get_page_html(token, page_id):
    url = f"https://graph.microsoft.com/v1.0/me/onenote/pages/{page_id}/content?includeIDs=true"
    headers = {"Authorization": f"Bearer {token}"}
    response = requests.get(url, headers=headers)
    return response.text  # HTML content


# -----------------------------
# 🧼 CLEAN HTML → TEXT
# -----------------------------
def clean_html_to_text(html):
    soup = BeautifulSoup(html, "html.parser")
    return soup.get_text(separator="\n")


# -----------------------------
# 📘 BUILD PDF
# -----------------------------
def create_pdf(notebook_name, sections_data):
    styles = getSampleStyleSheet()
    story = []

    title = f"{notebook_name} – Version 1 ({datetime.date.today()})"
    story.append(Paragraph(title, styles['Title']))
    story.append(Spacer(1, 0.3 * inch))
    print(sections_data)
    for section in sections_data:
        sec_title = f"SECTION: {section['name']}"
        story.append(Paragraph(sec_title, styles['Heading1']))
        story.append(Spacer(1, 0.2 * inch))

        for page in section["pages"]:
            page_title = f"Page: {page['title']}"
            story.append(Paragraph(page_title, styles['Heading2']))
            story.append(Spacer(1, 0.1 * inch))

            story.append(Paragraph(page["content"].replace("\n", "<br/>"), styles['BodyText']))
            story.append(Spacer(1, 0.3 * inch))

    pdf = SimpleDocTemplate(OUTPUT_PDF, pagesize=LETTER)
    pdf.build(story)


# -----------------------------
# ☁ UPLOAD PDF TO SHAREPOINT
# -----------------------------
def upload_pdf_to_sharepoint(token, filename):
    with open(filename, "rb") as f:
        file_bytes = f.read()

    upload_path = f"/drive/items/{SHAREPOINT_DRIVE_ID}:/{filename}:/content"
    url = f"https://graph.microsoft.com/v1.0/sites/{SHAREPOINT_SITE_ID}{upload_path}"

    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/pdf"
    }

    response = requests.put(url, headers=headers, data=file_bytes)

    if response.status_code in (200, 201):
        print("PDF uploaded successfully to SharePoint!")
    else:
        print("Upload failed:", response.text)


# -----------------------------
# 🚀 MAIN FLOW
# -----------------------------
def main():
    token = get_access_token()
    # 1. Fetch notebook sections
    sections = get_notebook_sections(token)
    notebook_name = "StrategicPlanNotebook"  # You can fetch this dynamically

    structured_data = []

    # 2. For each section → fetch pages
    for sec in sections:
        sec_entry = {
            "name": sec["displayName"],
            "pages": []
        }
        print(sec["id"])

        pages = get_pages_in_section(token, sec["id"])
        #print(pages)
        for page in pages:
            html = get_page_html(token, page["id"])
            text_content = clean_html_to_text(html)

            sec_entry["pages"].append({
                "title": page["title"],
                "content": text_content
            })

        structured_data.append(sec_entry)

    # 3. Create PDF
    create_pdf(notebook_name, structured_data)
    print("PDF created:", OUTPUT_PDF)

    # 4. Upload to SharePoint
    upload_pdf_to_sharepoint(token, OUTPUT_PDF)


if __name__ == "__main__":
    main()
