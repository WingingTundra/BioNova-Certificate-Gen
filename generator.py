import os
import pandas as pd
from pathlib import Path
from jinja2 import Template
from datetime import datetime
from playwright.sync_api import sync_playwright

# ==========================================
# BioNOVA Certificate System (Smart Database Version)
# ==========================================
HTML_FILE = "BioNOVA — Certificate of Completion.html"
EXCEL_FILE = "فرم حضور غیاب کارگاه صفر مطلق (Responses).xlsx"
OUTPUT_DIR = "outputs"
DB_EXCEL_FILE = f"{OUTPUT_DIR}/BioNOVA_Database.xlsx"

COURSE_CODE = "AZR"
COURSE_NAME = "Absolute Zero of Research"

os.makedirs(OUTPUT_DIR, exist_ok=True)
year = datetime.now().strftime("%y")

# 1. بررسی دیتابیس موجود برای جلوگیری از صدور تکراری
existing_emails = []
last_id_num = 1000
db_records = []

if os.path.exists(DB_EXCEL_FILE):
    df_db = pd.read_excel(DB_EXCEL_FILE)
    existing_emails = df_db['Email'].astype(str).str.strip().tolist()
    db_records = df_db.to_dict('records')
    
    # پیدا کردن آخرین شماره گواهی صادر شده
    if not df_db.empty:
        last_id_str = df_db.iloc[-1]['Certificate_ID']
        last_id_num = int(last_id_str.split('-')[-1])

# 2. بارگذاری قالب HTML
with open(HTML_FILE, 'r', encoding='utf-8') as f:
    template = Template(f.read())

print("🔍 Scanning Excel for NEW students...")
df_input = pd.read_excel(EXCEL_FILE)

new_records = []
for index, row in df_input.iterrows():
    name_fa = str(row.iloc[2]).strip()
    name_en = str(row.iloc[3]).strip()
    
    phone = str(row.iloc[4]).replace('.0', '').strip()
    if phone != "nan" and not phone.startswith("0") and len(phone) >= 9:
        phone = "0" + phone
        
    email = str(row.iloc[5]).strip()
    
    if name_fa == "nan" or name_fa == "":
        continue
        
    # فیلتر هوشمند: اگر ایمیل قبلاً در دیتابیس ثبت شده، آن را رد کن
    if email in existing_emails:
        continue
        
    new_records.append([name_fa, name_en, phone, email])

if not new_records:
    print("✅ No new students found. Database is up to date!")
    exit()

print(f"✨ Found {len(new_records)} NEW students. Starting generation...\n")

# 3. راه‌اندازی موتور کرومیوم فقط برای افراد جدید
with sync_playwright() as p:
    browser = p.chromium.launch(headless=True)
    page = browser.new_page(viewport={"width": 1180, "height": 786})

    for idx, record in enumerate(new_records):
        name_fa = record[0]
        name_en = record[1].title()
        phone = record[2]
        email = record[3]

        # ادامه دادن شماره گواهی از آخرین شماره دیتابیس
        cert_id = f"BN-{year}-{COURSE_CODE}-{last_id_num + idx + 1}"

        html_rendered = template.render(
            student_name_en=name_en,
            cert_id=cert_id,
            course_name=COURSE_NAME,
            issue_date=datetime.now().strftime("%B %d, %Y"),
        )

        temp_html_path = "temp.html"
        with open(temp_html_path, "w", encoding="utf-8") as f:
            f.write(html_rendered)

        page.goto(Path(temp_html_path).resolve().as_uri())
        page.wait_for_load_state("networkidle")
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

        # اضافه کردن فرد جدید به دیتابیس کل
        db_records.append({
            "Certificate_ID": cert_id,
            "Persian_Name": name_fa,
            "English_Name": name_en,
            "Phone": phone,
            "Email": email,
            "Course_Name": COURSE_NAME,
            "Issue_Date": datetime.now().strftime("%Y-%m-%d"),
            "Email_Sent": "No" # وضعیت ارسال ایمیل برای این فرد جدید
        })

        print(f"📄 Generated: {pdf_filename}")

    browser.close()

if os.path.exists("temp.html"):
    os.remove("temp.html")

# 4. آپدیت کردن دیتابیس نهایی
df_out = pd.DataFrame(db_records)
df_out.to_excel(DB_EXCEL_FILE, index=False)

print(f"\n🎉 Successfully added {len(new_records)} new certificates to the database!")
