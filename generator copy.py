import os
import pandas as pd
from pathlib import Path
from jinja2 import Template
from datetime import datetime
from playwright.sync_api import sync_playwright

# ==========================================
# BioNOVA Certificate System (Final Version)
# ==========================================
HTML_FILE = "BioNOVA — Certificate of Completion.html"
DATA_FILE = "data.txt"
OUTPUT_DIR = "outputs"

COURSE_CODE = "AZR"
COURSE_NAME = "Absolute Zero of Research"

os.makedirs(OUTPUT_DIR, exist_ok=True)
year = datetime.now().strftime("%y")

# 1. HTML template load karo
with open(HTML_FILE, 'r', encoding='utf-8') as f:
    template = Template(f.read())

print("🔍 Parsing raw Telegram data...")
with open(DATA_FILE, 'r', encoding='utf-8') as f:
    lines = [line.strip() for line in f if line.strip()]

records = [lines[i:i+4] for i in range(0, len(lines), 4)]
db_records = []

print(f"✅ Found {len(records)} students. Starting PDF generation engine...\n")

# 2. Playwright engine start karo
with sync_playwright() as p:
    browser = p.chromium.launch(headless=True)
    # ویوپورت دقیقاً هم‌اندازه‌ی گواهی (۱۱۸۰×۷۸۶)
    page = browser.new_page(viewport={"width": 1180, "height": 786})

    for idx, record in enumerate(records):
        if len(record) < 4:
            continue

        name_fa = record[0]
        name_en = record[1].title()
        phone = record[2]
        email = record[3]

        cert_id = f"BN-{year}-{COURSE_CODE}-{1000 + idx + 1}"

        html_rendered = template.render(
            student_name_en=name_en,
            cert_id=cert_id,
            course_name=COURSE_NAME,
            issue_date=datetime.now().strftime("%B %d, %Y"),
        )

        # temp.html در پوشه‌ی اصلی ذخیره می‌شود تا signature.png درست لود شود
        temp_html_path = "temp.html"
        with open(temp_html_path, "w", encoding="utf-8") as f:
            f.write(html_rendered)

        page.goto(Path(temp_html_path).resolve().as_uri())
        page.wait_for_load_state("networkidle")
        # صبر کن تا فونت‌ها و تصاویر کامل لود شوند (مهم برای PDF)
        page.evaluate("document.fonts.ready")
        page.wait_for_timeout(300)

        pdf_filename = f"{OUTPUT_DIR}/{cert_id}_{name_en.replace(' ', '_')}.pdf"

        page.pdf(
            path=pdf_filename,
            width="1180px",
            height="786px",
            print_background=True,
            prefer_css_page_size=True,
            page_ranges="1",
            margin={"top": "0", "right": "0", "bottom": "0", "left": "0"}
        )

        db_records.append({
            "Certificate_ID": cert_id,
            "Persian_Name": name_fa,
            "English_Name": name_en,
            "Phone": phone,
            "Email": email,
            "Course_Name": COURSE_NAME,
            "Issue_Date": datetime.now().strftime("%Y-%m-%d")
        })

        print(f"📄 Generated: {pdf_filename}")

    browser.close()

# temp.html را حذف کن
if os.path.exists("temp.html"):
    os.remove("temp.html")

# 3. Database save karo
df = pd.DataFrame(db_records)
db_excel_path = f"{OUTPUT_DIR}/BioNOVA_Database.xlsx"
df.to_excel(db_excel_path, index=False)

print(f"\n🎉 All done! Single-page Certificates and Database saved to {OUTPUT_DIR}")