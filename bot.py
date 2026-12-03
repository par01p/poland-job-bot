import os
import re
import json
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

GMAIL_USER = os.environ.get("GMAIL_USER")
GMAIL_APP_PASSWORD = os.environ.get("GMAIL_APP_PASSWORD")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")
JOB_ROLE = os.environ.get("JOB_ROLE", "Logistics & Warehouse Operations Specialist")

if GEMINI_API_KEY:
    genai.configure(api_key=GEMINI_API_KEY)
    model = genai.GenerativeModel("gemini-1.5-flash")
else:
    model = None

EXCEL_FILE = "sent_companies.xlsx"
JSON_FILE = "sent_data.json"

if os.path.exists(EXCEL_FILE):
    df = pd.read_excel(EXCEL_FILE)
else:
    df = pd.DataFrame(columns=["Company Name", "Location", "Email ID", "Date Sent", "Status"])

sent_emails = set(df["Email ID"].dropna().str.lower().tolist())
sent_companies = set(df["Company Name"].dropna().str.lower().tolist())

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept-Language": "pl-PL,pl;q=0.9,en;q=0.8"
}

def scrape_panorama_firm(city, page):
    companies = []
    city_slug = urllib.parse.quote(city.lower())
    url = f"https://panoramafirm.pl{city_slug},firmy,{page}.html"
    try:
        res = requests.get(url, headers=HEADERS, timeout=12)
        soup = BeautifulSoup(res.text, "html.parser")
        for card in soup.select("li.card, div.company-item, article"):
            name_el = card.select_one("h2 a, a.company-name")
            if not name_el:
                continue
            name = name_el.get_text(strip=True)
            card_text = str(card)
            emails = re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", card_text)
            if not emails:
                comp_url = urllib.parse.urljoin("https://panoramafirm.pl", name_el.get("href", ""))
                try:
                    r2 = requests.get(comp_url, headers=HEADERS, timeout=8)
                    emails = re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", r2.text)
                except:
                    pass
            valid_emails = [e.lower() for e in emails if not e.lower().endswith(('.png', '.jpg', '.gif', '.svg', 'panoramafirm.pl'))]
            if name and valid_emails:
                companies.append((name, valid_emails[0]))
    except Exception as e:
        print(f"Directory error for {city}: {e}")
    return companies

def generate_ai_email(company_name, location):
    if model:
        prompt = f"""
        Write a concise, persuasive, professional job application email in English for a {JOB_ROLE} role at {company_name} in {location}, Poland.
        Background:
        - Name: Parmeshwar Goswami
        - Current Role: Logistics & Operations Associate at Amazon UAE (Dubai) — high-volume e-commerce warehouse workflows, WMS scanning, sorting, and inventory movements.
        - Previous Experience: Team Leader in Last-Mile Operations at Flipkart Logistics (Ekart) — supervised a 50+ delivery fleet & 10 staff with 95% accuracy; Dispatch Executive (MS Excel & ERP reporting).
        - Portfolio: https://duckdns.org
        Under 130 words, mention CV is attached, sign off as Parmeshwar Goswami. Return ONLY email body.
        """
        try:
            response = model.generate_content(prompt)
            if response and response.text:
                return response.text.strip()
        except:
            pass

    return f"""Dear Hiring Team at {company_name},

I am writing to express my strong interest in {JOB_ROLE} opportunities at your organization in {location}, Poland.

Currently working as a Logistics & Operations Associate at Amazon UAE in Dubai, I bring hands-on international experience in high-volume warehouse workflows, WMS scanning, and inventory control. Previously, I served as a Team Leader at Flipkart Logistics (managing a 50+ fleet with 95% accuracy) and as a Dispatch Executive skilled in ERP & Advanced Excel.

Please find my attached CV and explore my portfolio at https://duckdns.org for more details.

Best regards,
Parmeshwar Goswami"""

def send_email(to_email, company_name, body):
    msg = EmailMessage()
    msg["Subject"] = f"Application for {JOB_ROLE} | Parmeshwar Goswami (Ex-Amazon UAE & Flipkart)"
    msg["From"] = GMAIL_USER
    msg["To"] = to_email
    msg.set_content(body)

    if os.path.exists("resume.pdf"):
        with open("resume.pdf", "rb") as f:
            msg.add_attachment(f.read(), maintype="application", subtype="pdf", filename="Parmeshwar_Goswami_CV.pdf")

    with smtplib.SMTP_SSL("://gmail.com", 465) as smtp:
        smtp.login(GMAIL_USER, GMAIL_APP_PASSWORD)
        smtp.send_message(msg)

cities = ["warszawa", "gdansk", "gdynia", "wroclaw", "poznan", "krakow", "lodz", "szczecin", "katowice", "gliwice", "bydgoszcz", "lublin"]
random.shuffle(cities)

new_records = []
count = 0

for city in cities:
    if count >= 20:
        break
    for page in range(1, 5):
        if count >= 20:
            break
        found = scrape_panorama_firm(city, page)
        for name, email in found:
            if count >= 20:
                break
            if email in sent_emails or name.lower() in sent_companies:
                continue
            try:
                city_clean = city.capitalize()
                body = generate_ai_email(name, city_clean)
                send_email(email, name, body)
                new_records.append({
                    "Company Name": name,
                    "Location": f"{city_clean}, Poland",
                    "Email ID": email,
                    "Date Sent": datetime.now().strftime("%Y-%m-%d"),
                    "Status": "Sent"
                })
                sent_emails.add(email)
                sent_companies.add(name.lower())
                count += 1
                print(f"[{count}/20] Sent to {name} ({email})")
                time.sleep(8)
            except Exception as e:
                print(f"Failed for {email}: {e}")

if new_records:
    df = pd.concat([df, pd.DataFrame(new_records)], ignore_index=True)

df.to_excel(EXCEL_FILE, index=False)
df.to_json(JSON_FILE, orient="records", indent=2)
print(f"Total sent in this run: {count}")
