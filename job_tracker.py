from __future__ import print_function
import os.path
import base64
import re
import openpyxl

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
    match = re.search(r'(.+?) at (.+)', subject)
    if match:
        job_title, company = match.groups()
    return company.strip(), job_title.strip()

def fetch_emails(service):
    results = service.users().messages().list(userId='me', q='"Application received"').execute()
    messages = results.get('messages', [])
    for msg in messages:
        msg_data = service.users().messages().get(userId='me', id=msg['id']).execute()
        headers = msg_data['payload']['headers']
        subject = next((h['value'] for h in headers if h['name'] == 'Subject'), None)
        date = next((h['value'] for h in headers if h['name'] == 'Date'), None)

        company, job_title = extract_job_info(subject)
        ws.append([company, job_title, date, subject])

    wb.save("Job_Applications.xlsx")
    print("✅ Saved job applications to Job_Applications.xlsx")

if __name__ == '__main__':
    service = authenticate_gmail()
    fetch_emails(service)
