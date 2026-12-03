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
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
}

def fetch_polish_companies_from_osm():
    overpass_url = "https://overpass-api.de"
    query = """
    [out:json][timeout:25];
    area["ISO3166-1"="PL"][admin_level=2]->.poland;
    (
      node["office"="logistics"](area.poland);
      way["office"="logistics"](area.poland);
      node["industrial"="logistics"](area.poland);
      way["industrial"="logistics"](area.poland);
      node["shop"="transport"](area.poland);
      way["building"="warehouse"]["name"](area.poland);
    );
    out tags center 300;
    """
    companies = []
    try:
        res = requests.post(overpass_url, data={"data": query}, timeout=30)
        data = res.json()
        for el in data.get("elements", []):
            tags = el.get("tags", {})
            name = tags.get("name")
            website = tags.get("website") or tags.get("contact:website")
            email = tags.get("email") or tags.get("contact:email")
            city = tags.get("addr:city", "Poland")
            if name and (email or website):
                companies.append({
                    "name": name,
                    "city": city,
                    "email": email.lower() if email else None,
                    "website": website
                })
    except Exception as e:
        print(f"OSM API error: {e}")
    random.shuffle(companies)
    return companies

def extract_email_from_website(base_url):
    if not base_url:
        return None
    if not base_url.startswith("http"):
        base_url = "https://" + base_url
    found_emails = set()
    urls_to_check = [base_url]
    try:
        res = requests.get(base_url, headers=HEADERS, timeout=8, verify=False)
        found_emails.update(re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", res.text))
        if not found_emails:
            soup = BeautifulSoup(res.text, "html.parser")
            for a in soup.find_all("a", href=True):
                href = a["href"].lower()
                if any(k in href for k in ["kontakt", "contact", "career", "kariera", "praca", "o-nas"]):
                    full = urllib.parse.urljoin(base_url, a["href"])
                    if full not in urls_to_check and len(urls_to_check) < 3:
                        urls_to_check.append(full)
        for u in urls_to_check[1:]:
            try:
                r2 = requests.get(u, headers=HEADERS, timeout=6, verify=False)
                found_emails.update(re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", r2.text))
            except:
                pass
    except:
        pass
    bad = ('.png', '.jpg', '.jpeg', '.gif', '.svg', '.webp', '.css', '.js', 'sentry.io', 'wixpress.com', 'example.com')
    valid = [e.lower() for e in found_emails if not e.lower().endswith(bad) and len(e) < 60]
    return valid[0] if valid else None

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

companies_list = fetch_polish_companies_from_osm()
print(f"Found {len(companies_list)} companies from OpenStreetMap Poland")

new_records = []
count = 0

for comp in companies_list:
    if count >= 20:
        break
    name = comp["name"]
    city = comp["city"]
    if name.lower() in sent_companies:
        continue

    email = comp["email"] or extract_email_from_website(comp["website"])
    if not email or email in sent_emails:
        continue

    try:
        loc_str = f"{city}, Poland" if "poland" not in city.lower() else city
        body = generate_ai_email(name, loc_str)
        send_email(email, name, body)
        new_records.append({
            "Company Name": name,
            "Location": loc_str,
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
