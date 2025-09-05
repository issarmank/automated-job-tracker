from __future__ import print_function
import os.path
import base64
import re
import openpyxl
import datetime

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

# If modifying scopes, delete the file token.json
SCOPES = ['https://www.googleapis.com/auth/gmail.readonly']

# Create Excel file
wb = openpyxl.Workbook()
ws = wb.active
ws.append(["Company", "Job Title", "Date", "Email Subject"])

def authenticate_gmail():
    """Authenticate Gmail API and return service object."""
    creds = None
    if os.path.exists('token.json'):
        creds = Credentials.from_authorized_user_file('token.json', SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file('credentials.json', SCOPES)
            creds = flow.run_local_server(port=0)
        with open('token.json', 'w') as token:
            token.write(creds.to_json())
    return build('gmail', 'v1', credentials=creds)

def extract_job_info(subject):
    """Try to extract company + job title from subject line."""
    # Example patterns: "Application received - Software Engineer at Google"
    company, job_title = "Unknown", "Unknown"
    
    if not subject:
        return company, job_title
    
    # Try multiple patterns to extract job info
    patterns = [
        r'Application received.*?-\s*(.+?)\s+at\s+(.+?)(?:\s|$)',  # "Application received - Job Title at Company"
        r'(.+?)\s+at\s+(.+?)(?:\s|$)',  # "Job Title at Company"
        r'.*?-\s*(.+?)\s+at\s+(.+?)(?:\s|$)',  # "Anything - Job Title at Company"
        r'(.+?)\s*-\s*(.+?)(?:\s|$)',  # "Job Title - Company"
    ]
    
    for pattern in patterns:
        match = re.search(pattern, subject, re.IGNORECASE)
        if match:
            job_title, company = match.groups()
            return company.strip(), job_title.strip()
    
    return company, job_title

def is_job_related_email(subject, sender):
    """Check if the email is job-related based on subject and sender."""
    job_keywords = [
        "Application received", "Application submitted", "Thank you for applying",
        "application confirmation", "We have received your application", "Your application"
    ]
    job_senders = ["noreply@greenhouse", "noreply@lever", "careers@", "jobs@", "talent@", "recruiting@"]
    
    if any(keyword in subject for keyword in job_keywords):
        return True
    if any(sender_keyword in sender for sender_keyword in job_senders):
        return True
    return False

def fetch_emails(service):
    # Calculate date range: last 30 days only
    one_month_ago = datetime.datetime.now() - datetime.timedelta(days=30)
    date_filter = one_month_ago.strftime('%Y/%m/%d')
    
    # Broader Gmail query to catch more job application emails
    query = f'("Application received" OR "Application submitted" OR "Thank you for applying" OR "application confirmation" OR "We have received your application" OR "Your application" OR noreply@greenhouse OR noreply@lever OR careers@ OR jobs@ OR talent@ OR recruiting@) after:{date_filter}'
    
    results = service.users().messages().list(userId='me', q=query).execute()
    messages = results.get('messages', [])
    
    print(f"📅 Searching emails from {date_filter} to today...")
    print(f"📧 Found {len(messages)} emails")
    
    for msg in messages:
        msg_data = service.users().messages().get(userId='me', id=msg['id']).execute()
        headers = msg_data['payload']['headers']
        subject = next((h['value'] for h in headers if h['name'] == 'Subject'), None)
        sender = next((h['value'] for h in headers if h['name'] == 'From'), None)
        date = next((h['value'] for h in headers if h['name'] == 'Date'), None)
        
        # Filter to only include job-related emails
        if is_job_related_email(subject, sender):
            company, job_title = extract_job_info(subject)
            print(f"📧 Subject: {subject}")
            print(f"👤 From: {sender}")
            print(f"🏢 Company: {company}, 💼 Job: {job_title}")
            ws.append([company, job_title, date, subject])

    wb.save("Job_Applications.xlsx")
    print("✅ Saved job applications to Job_Applications.xlsx")

if __name__ == '__main__':
    service = authenticate_gmail()
    fetch_emails(service)
