import os
import re
import time
import smtplib
import pandas as pd
from datetime import datetime
from email.message import EmailMessage
from duckduckgo_search import DDGS
import google.generativeai as genai
import requests
from bs4 import BeautifulSoup

# Configuration from GitHub Secrets
GMAIL_USER = os.environ.get("GMAIL_USER")
GMAIL_APP_PASSWORD = os.environ.get("GMAIL_APP_PASSWORD")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")
JOB_ROLE = os.environ.get("JOB_ROLE", "Logistics & Supply Chain")

genai.configure(api_key=GEMINI_API_KEY)
model = genai.GenerativeModel("gemini-1.5-flash")

EXCEL_FILE = "sent_companies.xlsx"

# Load existing Excel or create new
if os.path.exists(EXCEL_FILE):
    df = pd.read_excel(EXCEL_FILE)
else:
    df = pd.DataFrame(columns=["Company Name", "Location", "Email ID", "Date Sent", "Status"])

sent_emails = set(df["Email ID"].dropna().str.lower().tolist())
sent_companies = set(df["Company Name"].dropna().str.lower().tolist())

def extract_emails_from_url(url):
    try:
        headers = {"User-Agent": "Mozilla/5.0"}
        res = requests.get(url, headers=headers, timeout=8)
        emails = re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", res.text)
        valid = [e.lower() for e in emails if not e.endswith(('.png', '.jpg', '.jpeg', '.gif', '.svg', 'sentry.io', 'wixpress.com'))]
        return list(set(valid))
    except:
        return []

def generate_ai_email(company_name, location):
    prompt = f"""
    Write a short, polite, professional job application email in English for a {JOB_ROLE} position at {company_name} in {location}, Poland.
    Keep it under 120 words. Mention that my CV is attached. Do not include placeholders like [Your Name] at the end, just sign off as 'Best regards, Applicant'.
    Return ONLY the email body.
    """
    try:
        response = model.generate_content(prompt)
        return response.text.strip()
    except:
        return f"Dear Hiring Team at {company_name},\n\nI am writing to express my interest in {JOB_ROLE} opportunities at your company in {location}, Poland. Please find my attached CV for your review.\n\nBest regards,\nApplicant"

def send_email(to_email, company_name, body):
    msg = EmailMessage()
    msg["Subject"] = f"Job Application: {JOB_ROLE} - {company_name}"
    msg["From"] = GMAIL_USER
    msg["To"] = to_email
    msg.set_content(body)

    if os.path.exists("resume.pdf"):
        with open("resume.pdf", "rb") as f:
            msg.add_attachment(f.read(), maintype="application", subtype="pdf", filename="Resume.pdf")

    with smtplib.SMTP_SSL("://gmail.com", 465) as smtp:
        smtp.login(GMAIL_USER, GMAIL_APP_PASSWORD)
        smtp.send_message(msg)

# Search new Polish logistics companies
cities = ["Warsaw", "Gdansk", "Gdynia", "Wroclaw", "Poznan", "Krakow", "Lodz", "Szczecin", "Katowice", "Gliwice"]
new_records = []
count = 0

with DDGS() as ddgs:
    for city in cities:
        if count >= 20:
            break
        query = f"logistics transport spedycja company {city} Poland contact email"
        results = ddgs.text(query, max_results=15)
        
        for r in results:
            if count >= 20:
                break
            url = r.get("href", "")
            title = r.get("title", "").split("-")[0].split("|")[0].strip()
            
            if not title or title.lower() in sent_companies:
                continue
                
            emails = extract_emails_from_url(url)
            for email in emails:
                if email not in sent_emails:
                    try:
                        body = generate_ai_email(title, city)
                        send_email(email, title, body)
                        
                        new_records.append({
                            "Company Name": title,
                            "Location": f"{city}, Poland",
                            "Email ID": email,
                            "Date Sent": datetime.now().strftime("%Y-%m-%d"),
                            "Status": "Sent"
                        })
                        sent_emails.add(email)
                        sent_companies.add(title.lower())
                        count += 1
                        print(f"[{count}/20] Sent to {title} ({email})")
                        time.sleep(15) # Safe delay to avoid Gmail spam block
                        break
                    except Exception as e:
                        print(f"Failed for {email}: {e}")

if new_records:
    df = pd.concat([df, pd.DataFrame(new_records)], ignore_index=True)
    df.to_excel(EXCEL_FILE, index=False)
