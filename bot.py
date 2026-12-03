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
JOB_ROLE = os.environ.get("JOB_ROLE", "Logistics & Warehouse Operations Specialist")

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
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9,pl;q=0.8"
}

def search_companies(query):
    links = []
    # Source 1: Bing Search
    try:
        url = f"https://bing.com{urllib.parse.quote(query)}&count=30"
        res = requests.get(url, headers=HEADERS, timeout=10)
        soup = BeautifulSoup(res.text, "html.parser")
        for item in soup.select("li.b_algo h2 a"):
            href = item.get("href", "")
            title = item.get_text(strip=True)
            if href.startswith("http") and not any(x in href for x in ["bing.com", "microsoft.com", "facebook.com", "linkedin.com", "youtube.com"]):
                links.append((title, href))
    except Exception as e:
        print(f"Bing search error: {e}")

    # Source 2: DuckDuckGo HTML Lite (Fallback)
    if len(links) < 5:
        try:
            ddg_url = f"https://duckduckgo.com{urllib.parse.quote(query)}"
            res = requests.post(ddg_url, data={"q": query}, headers=HEADERS, timeout=10)
            soup = BeautifulSoup(res.text, "html.parser")
            for a in soup.select("a.result__a"):
                href = a.get("href", "")
                title = a.get_text(strip=True)
                if href.startswith("http") and not any(x in href for x in ["duckduckgo.com", "facebook.com", "linkedin.com"]):
                    links.append((title, href))
        except Exception as e:
            print(f"DDG fallback error: {e}")

    return links

def extract_emails_from_site(base_url):
    found_emails = set()
    urls_to_check = [base_url]
    try:
        res = requests.get(base_url, headers=HEADERS, timeout=8)
        emails = re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", res.text)
        found_emails.update(emails)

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

    bad_ext = ('.png', '.jpg', '.jpeg', '.gif', '.svg', '.webp', '.css', '.js', 'sentry.io', 'wixpress.com', 'example.com', 'domain.com', 'godaddy.com')
    valid = [e.lower() for e in found_emails if not e.lower().endswith(bad_ext) and len(e) < 60]
    return list(set(valid))

def generate_ai_email(company_name, location):
    if model:
        prompt = f"""
        Write a concise, persuasive, professional job application email in English for a {JOB_ROLE} role at {company_name} in {location}, Poland.
        Use my exact professional background:
        - Name: Parmeshwar Goswami
        - Current Role: Logistics & Operations Associate at Amazon UAE (Dubai) — managing high-volume e-commerce warehouse workflows, WMS scanning, sorting, and inventory movements.
        - Previous Experience: Team Leader in Last-Mile Operations at Flipkart Logistics (Ekart) — supervised a 50+ delivery fleet & 10 staff with 95% on-time accuracy; and Dispatch Executive & Warehouse Assistant (MS Excel & ERP inventory reporting).
        - Portfolio: https://parmeshwar.duckdns.org
        Keep it under 130 words, mention that my CV is attached, and sign off professionally as Parmeshwar Goswami.
        Return ONLY the email body (no subject line).
        """
        try:
            response = model.generate_content(prompt)
            if response and response.text:
                return response.text.strip()
        except:
            pass

    return f"""Dear Hiring Team at {company_name},

I am writing to express my strong interest in {JOB_ROLE} opportunities at your organization in {location}, Poland.

Currently working as a Logistics & Operations Associate at Amazon UAE in Dubai, I bring hands-on international experience in high-volume e-commerce warehouse workflows, WMS scanning, and inventory control. Previously, I served as a Team Leader at Flipkart Logistics (managing a 50+ fleet with 95% accuracy) and as a Dispatch Executive skilled in ERP & Advanced Excel.

Please find my attached CV and explore my portfolio at https://parmeshwar.duckdns.org for more details.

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

cities = ["Warsaw", "Gdansk", "Gdynia", "Wroclaw", "Poznan", "Krakow", "Lodz", "Szczecin", "Katowice", "Gliwice", "Bydgoszcz", "Lublin", "Rzeszow", "Bialystok", "Torun", "Kielce"]
random.shuffle(cities)

new_records = []
count = 0

for city in cities:
    if count >= 20:
        break
    queries = [
        f"spedycja transport logistyka {city} kontakt email",
        f"magazyn logistyka firma {city} praca kontakt",
        f"logistics freight warehouse company {city} Poland contact"
    ]
    for q in queries:
        if count >= 20:
            break
        results = search_companies(q)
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
                        time.sleep(8)
                        break
                    except Exception as e:
                        print(f"Failed for {email}: {e}")

if new_records:
    df = pd.concat([df, pd.DataFrame(new_records)], ignore_index=True)
df.to_excel(EXCEL_FILE, index=False)
print(f"Total new emails sent in this run: {count}")
