import os
import smtplib
import pandas as pd
from email.message import EmailMessage
from pathlib import Path

# ==========================================
# تنظیمات سیستم ارسال ایمیل بایونوا
# ==========================================
OUTPUT_DIR = "outputs"
DB_EXCEL_FILE = f"{OUTPUT_DIR}/BioNOVA_Database.xlsx"

# اطلاعات اکانت فرستنده (ایمیل و App Password)
SENDER_EMAIL = "amadehtaheria@gmail.com" # ایمیل واقعی خود را اینجا بگذارید
SENDER_PASSWORD = "meoz aldp gnpw ipcl" # آن رمز 16 حرفی گوگل را اینجا بگذارید بدون فاصله

print("📧 BioNOVA Email Delivery System Initializing...")

try:
    df = pd.read_excel(DB_EXCEL_FILE)
except FileNotFoundError:
    print("❌ Database not found! Please run generator.py first.")
    exit()

# اضافه کردن ستون وضعیت ارسال اگر وجود نداشت (برای دیتابیس‌های قدیمی)
if 'Email_Sent' not in df.columns:
    df['Email_Sent'] = "No"

# چک کردن اینکه آیا ایمیل جدیدی برای ارسال وجود دارد یا خیر
pending_emails = df[df['Email_Sent'] != "Yes"]
if pending_emails.empty:
    print("✅ All certificates have already been sent. Nothing new to do!")
    exit()

print("🔌 Connecting to Google SMTP Server...")
try:
    server = smtplib.SMTP_SSL('smtp.gmail.com', 465)
    server.login(SENDER_EMAIL, SENDER_PASSWORD)
    print("✅ Connected Successfully!\n")
except Exception as e:
    print(f"❌ Connection Failed: {e}")
    exit()

successful_emails = 0

for index, row in df.iterrows():
    # اگر ایمیل قبلاً ارسال شده، اسکیپ کن
    if row['Email_Sent'] == "Yes":
        continue

    name_fa = row['Persian_Name']
    name_en = row['English_Name']
    recipient_email = row['Email']
    cert_id = row['Certificate_ID']
    
    pdf_filename = f"{cert_id}_{name_en.replace(' ', '_')}.pdf"
    pdf_path = os.path.join(OUTPUT_DIR, pdf_filename)
    
    if not os.path.exists(pdf_path):
        print(f"⚠️ PDF not found for {name_fa}. Skipping...")
        continue
        
    msg = EmailMessage()
    msg['Subject'] = "گواهی حضور در کارگاه صفر مطلق پژوهش | BioNOVA"
    msg['From'] = f"BioNOVA Academy <{SENDER_EMAIL}>"
    msg['To'] = recipient_email
    
    email_body = f"""پژوهشگر گرامی، جناب/سرکار {name_fa}

با سلام و احترام،
از حضور فعال شما در کارگاه آموزشی «صفر مطلق پژوهش» سپاسگزاریم. 
فایل گواهی حضور معتبر شما با شناسه {cert_id} به پیوست این ایمیل تقدیم می‌گردد.


همچنین برای دسترسی به فایل آفلاین جلسه به لینک زیر مراجعه کنید.
https://drive.google.com/file/d/1bgOFaIoaU_FROdzqJvuJtagTRRApd_Cr/view?usp=sharing

با آرزوی موفقیت‌های روزافزون
آرش آماده طاهری
مدیرعامل استارتاپ بایونوا 
"""
    msg.set_content(email_body)
    
    with open(pdf_path, 'rb') as f:
        pdf_data = f.read()
        pdf_name = Path(pdf_path).name
        
    msg.add_attachment(pdf_data, maintype='application', subtype='pdf', filename=pdf_name)
    
    try:
        server.send_message(msg)
        print(f"📨 Sent: {name_fa} -> {recipient_email}")
        # علامت‌گذاری به عنوان ارسال شده در دیتابیس
        df.at[index, 'Email_Sent'] = "Yes"
        successful_emails += 1
    except Exception as e:
        print(f"❌ Failed to send to {recipient_email}: {e}")

server.quit()

# ذخیره تغییرات دیتابیس (تیک خوردن ایمیل‌های ارسال شده)
df.to_excel(DB_EXCEL_FILE, index=False)

print(f"\n🎉 Delivery Complete! Sent {successful_emails} NEW certificates.")
