import os
import re
import time
import random
import smtplib
import urllib.parse
import pandas as pd
from datetime import datetime
from email.message import EmailMessage
import google.generativeai as genai
import requests
from bs4 import BeautifulSoup

# Configuration from GitHub Secrets
GMAIL_USER = os.environ.get("GMAIL_USER")
GMAIL_APP_PASSWORD = os.environ.get("GMAIL_APP_PASSWORD")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")
JOB_ROLE = os.environ.get("JOB_ROLE", "Logistics Coordinator")

if GEMINI_API_KEY:
    genai.configure(api_key=GEMINI_API_KEY)
    model = genai.GenerativeModel("gemini-1.5-flash")
else:
    model = None

EXCEL_FILE = "sent_companies.xlsx"

# Load existing Excel or create new
if os.path.exists(EXCEL_FILE):
    df = pd.read_excel(EXCEL_FILE)
else:
    df = pd.DataFrame(columns=["Company Name", "Location", "Email ID", "Date Sent", "Status"])

sent_emails = set(df["Email ID"].dropna().str.lower().tolist())
sent_companies = set(df["Company Name"].dropna().str.lower().tolist())

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9,pl;q=0.8"
}

def search_bing_links(query):
    links = []
    try:
        url = f"https://bing.com{urllib.parse.quote(query)}&count=30"
        res = requests.get(url, headers=HEADERS, timeout=10)
        soup = BeautifulSoup(res.text, "html.parser")
        for item in soup.select("li.b_algo h2 a"):
            href = item.get("href", "")
            title = item.get_text(strip=True)
            if href.startswith("http") and "bing.com" not in href and "microsoft.com" not in href:
                links.append((title, href))
    except Exception as e:
        print(f"Search error: {e}")
    return links

def extract_emails_from_site(base_url):
    found_emails = set()
    urls_to_check = [base_url]
    try:
        res = requests.get(base_url, headers=HEADERS, timeout=8)
        emails = re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", res.text)
        found_emails.update(emails)

        # Also check contact/kontakt page if no email on homepage
        if not found_emails:
            soup = BeautifulSoup(res.text, "html.parser")
            for a in soup.find_all("a", href=True):
                href = a["href"].lower()
                if any(k in href for k in ["kontakt", "contact", "career", "kariera", "praca", "o-nas", "about"]):
                    full_url = urllib.parse.urljoin(base_url, a["href"])
                    if full_url not in urls_to_check and len(urls_to_check) < 3:
                        urls_to_check.append(full_url)

        for u in urls_to_check[1:]:
            try:
                r2 = requests.get(u, headers=HEADERS, timeout=6)
                emails2 = re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", r2.text)
                found_emails.update(emails2)
            except:
                pass
    except:
        pass

    bad_ext = ('.png', '.jpg', '.jpeg', '.gif', '.svg', '.webp', '.css', '.js', 'sentry.io', 'wixpress.com', 'example.com', 'domain.com')
    valid = [e.lower() for e in found_emails if not e.lower().endswith(bad_ext) and len(e) < 60]
    return list(set(valid))

def generate_ai_email(company_name, location):
    if model:
        prompt = f"""
        Write a short, polite, professional job application email in English for a {JOB_ROLE} position at {company_name} in {location}, Poland.
        Keep it under 110 words. Mention that my CV is attached. Do not include placeholders like [Your Name], just sign off as 'Best regards, Applicant'.
        Return ONLY the email body.
        """
        try:
            response = model.generate_content(prompt)
            if response and response.text:
                return response.text.strip()
        except:
            pass
    return f"Dear Hiring Team at {company_name},\n\nI am writing to express my strong interest in {JOB_ROLE} opportunities at your organization in {location}, Poland. Please find my attached CV for your consideration.\n\nBest regards,\nApplicant"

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

cities = ["Warsaw", "Gdansk", "Gdynia", "Wroclaw", "Poznan", "Krakow", "Lodz", "Szczecin", "Katowice", "Gliwice", "Bydgoszcz", "Lublin", "Rzeszow", "Bialystok"]
random.shuffle(cities)

new_records = []
count = 0

for city in cities:
    if count >= 20:
        break
    queries = [
        f"spedycja transport logistyka {city} kontakt email",
        f"logistics freight forwarding company {city} Poland contact"
    ]
    for q in queries:
        if count >= 20:
            break
        results = search_bing_links(q)
        for raw_title, url in results:
            if count >= 20:
                break
            title = raw_title.split("-")[0].split("|")[0].split("–")[0].strip()[:60]
            if not title or title.lower() in sent_companies:
                continue

            emails = extract_emails_from_site(url)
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
                        time.sleep(10)
                        break
                    except Exception as e:
                        print(f"Failed for {email}: {e}")

# Always save Excel file even if 0 new records so workflow never fails
if new_records:
    df = pd.concat([df, pd.DataFrame(new_records)], ignore_index=True)
df.to_excel(EXCEL_FILE, index=False)
print(f"Total new emails sent in this run: {count}")
