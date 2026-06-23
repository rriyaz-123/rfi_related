import os
import sys
import re
import requests
from bs4 import BeautifulSoup
import xml.etree.ElementTree as ET
import glob
from datetime import datetime
from collections import defaultdict
from pathlib import Path
from selenium.webdriver.edge.service import Service
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.edge.options import Options
import time
import base64
import zipfile
import shutil
import io
import win32com.client  # Ensure you have pywin32 installed for Outlook automation
# Use PyMuPDF (fitz) for robust PDF merging
from io import BytesIO
from xml.sax import saxutils

from auth_config import auth_header

def html_to_xml_text(html_content):
    """
    Converts HTML content to a format suitable for embedding into XML text.
    
    :param html_content: A string containing HTML content. Can also be None.
    :return: A string with HTML content escaped for XML embedding. Returns an empty string if input is None.
    """
    if html_content is None:
        return ""
    
    # Decode HTML entities to get the original HTML content
    decoded_html = html.unescape(html_content)
        
    # Escape special characters for XML
    escaped_html = saxutils.escape(decoded_html)
    
    return escaped_html
import json
import pandas as pd
import html
count=0
# Save the original stdout (console)
original_stdout = sys.stdout

# Create a buffer to capture prints
log_buffer = io.StringIO()

# Create a dual-writer that writes to both console and buffer
class TeeOutput:
    def __init__(self, *streams):
        self.streams = streams

    def write(self, message):
        for s in self.streams:
            s.write(message)

    def flush(self):
        for s in self.streams:
            s.flush()

# Redirect print output
sys.stdout = TeeOutput(original_stdout, log_buffer)

def forward_response_mail_with_attachments(
    mail_id,
    attachments_by_mail_id,
    base_url,
    headers1,
    project_id,
    parent_mail_id=None,
    df_parent_meta=None,
    forward_subject=None,
    mail_data_encoded=None,
    mail_data_previous_encoded=None,
    mailform_fields_dict=None,
):
    """
    Forward the response mail with optional file attachments.
    Expects pre-parsed mail body (encoded) and form fields from caller (main).
    """
    print("--------------------------------------------------")
    # Parent mail details (optional)
    parent_subject = ""
    parent_from_name = ""
    parent_from_org = ""
    parent_mailno = ""
    parent_sentdate = ""
    if df_parent_meta is not None:
        print(df_parent_meta)
        for index, row in df_parent_meta.iterrows():
            parent_mail_id = row.get('MailId', parent_mail_id)
            parent_subject = row.get('Subject', parent_subject)
            parent_from_name = row.get('FromUserDetails_Name', parent_from_name)
            parent_from_org = row.get('FromUserDetails_OrganizationName', parent_from_org)
            parent_mailno= row.get('MailNo', parent_mailno)
            parent_sentdate= row.get('SentDate', parent_sentdate)



    print(f"Starting to forward mail {mail_id}")

    # Use provided mail components; if missing, set safe defaults
    if not forward_subject:
        forward_subject = "FW: Response Mail"
    if mailform_fields_dict is None:
        mailform_fields_dict = {
            "Comments_multiLineText": "Forwarding response mail"
        }
    if mail_data_encoded is None:
        mail_data_encoded = ""
    if mail_data_previous_encoded is None:
        mail_data_previous_encoded = ""
    
    # Check if the CURRENT mail being forwarded has any files
    # If it does, include those files. If not, just attach the parent mail.
    attachment_list = []
    
    # Build attachments list from prepared attachments_by_mail_id, if any
    prepared = attachments_by_mail_id.get(mail_id) if attachments_by_mail_id else None
    if prepared:
        for rec in prepared:
            file_name = rec.get('fileName') or 'Unknown'
            # content_base64 kept for future if needed to embed contents
            attachment_list.append((file_name, rec.get('content_base64')))
        print(f"Using {len(attachment_list)} prepared attachment(s) for mail {mail_id}")
    else:
        print(f"No prepared attachments for mail {mail_id}; will only attach parent mail")
    
    print(f"Total file attachments from current mail: {len(attachment_list)}")
    
    # Prepare the forward mail request - use same boundary as working version
    boundary = "myboundary"
    mail_type_forward = "536873150"  # Forward mail type
    CRLF = "\r\n"
    
    # mail_data_encoded and mail_data_previous_encoded are provided from caller
    
    # Ensure required fields exist (add forwarding comment if not present)
    ''''if "Comments_multiLineText" not in mailform_fields_dict:
        mailform_fields_dict["Comments_multiLineText"] = "Forwarding response mail with attachments"
    '''
    # Generate mail_form_fields string using exact same method as working version
    mail_form_fields = "\n".join(
        "\n".join(
            f'<MailFormField identifier="{key}">{saxutils.escape(option.strip()).replace("\n", "&#10;")}</MailFormField>'
            for option in value.split(",")
        ) if key.endswith("_multiSelect") else
        f'<MailFormField identifier="{key}">{saxutils.escape(value).replace("\n", "&#10;")}</MailFormField>'
        for key, value in mailform_fields_dict.items()
    )
    
    # Forward URL - same as working version
    url_forward = f'{base_url}/projects/{project_id}/mail/{mail_id}/forward'
    headers_forward = {
        'Authorization': auth_header,
        'X-Application-Key': '9fb16d23-0182-48a5-bd14-5160c97691b0',
        'Content-Type': f'multipart/mixed; boundary={boundary}'
    }
    
    # Prepare the body using EXACT same structure as working version  
    # For mail forwarding, TotalAttachmentCount should only include file attachments
    # The parent mail attachment is handled separately in the <Attachments> section
    total_attachment_count = len(attachment_list)  # Only count file attachments
    
    if len(attachment_list) > 0:  # Check if there are any file attachments
        body = (
            f"--{boundary}{CRLF}"
            "Content-Type: application/vnd.aconex.mail.v3+xml" + CRLF + CRLF +
            "<Mail>" + CRLF +
            f"<MailBody>{mail_data_encoded}{mail_data_previous_encoded}</MailBody>" + CRLF +
            f"<MailSubject>{saxutils.escape(forward_subject)}</MailSubject>" + CRLF +
            f"<MailTypeId>{mail_type_forward}</MailTypeId>" + CRLF +
            "<RichMailText>true</RichMailText>" + CRLF +
            f"<TotalAttachmentCount>{total_attachment_count}</TotalAttachmentCount>" + CRLF +
            "<Attachments>" + CRLF +
            "    <MailAttachment>" + CRLF +
            f"        <MailId>{parent_mail_id}</MailId>" + CRLF +
            f"        <FromName>{parent_from_name}</FromName>" + CRLF +
            f"        <FromOrg>{parent_from_org}</FromOrg>" + CRLF +
            f"        <MailNo>{parent_mailno}</MailNo>" + CRLF +
            f"        <SentDate>{parent_sentdate}</SentDate>" + CRLF +
            f"        <Subject>{parent_subject}</Subject>" + CRLF +
            "    </MailAttachment>" + CRLF +
            "</Attachments>" + CRLF +
            "<ToUserId>1744994995</ToUserId>" + CRLF +
            "<MailFormFields>" + CRLF +
            f"{mail_form_fields}" + CRLF +
            "</MailFormFields>" + CRLF +
            "</Mail>" + CRLF + CRLF +
            f"--{boundary}{CRLF}"
            f"X-MailId: {mail_id}{CRLF}{CRLF}"
        )

        # Add file attachments inline with Base64 content
        for file_name, pdf_base64 in attachment_list:
            body += (
                f"--{boundary}{CRLF}"
                f"Content-Disposition: form-data; name=\"file\"; filename=\"{file_name}\"{CRLF}"
                f"Content-Type: application/pdf{CRLF}"
                f"X-Filename: {file_name}{CRLF}{CRLF}"
                f"{pdf_base64}{CRLF}"
            )

        body += f"--{boundary}--{CRLF}"
    else:
        # No attachments - same structure as working version
        body = (
            f"--{boundary}{CRLF}"
            "Content-Type: application/vnd.aconex.mail.v3+xml" + CRLF + CRLF +
            "<Mail>" + CRLF +
            f"<MailBody>{mail_data_encoded}{mail_data_previous_encoded}</MailBody>" + CRLF +
            f"<MailSubject>{saxutils.escape(forward_subject)}</MailSubject>" + CRLF +
            f"<MailTypeId>{mail_type_forward}</MailTypeId>" + CRLF +
            "<RichMailText>true</RichMailText>" + CRLF +
            f"<TotalAttachmentCount>1</TotalAttachmentCount>" + CRLF +
            "<Attachments>" + CRLF +
            "    <MailAttachment>" + CRLF +
            f"        <MailId>{parent_mail_id}</MailId>" + CRLF +
            f"        <FromName>{parent_from_name}</FromName>" + CRLF +
            f"        <FromOrg>{parent_from_org}</FromOrg>" + CRLF +
            f"        <MailNo>{parent_mailno}</MailNo>" + CRLF +
            f"        <SentDate>{parent_sentdate}</SentDate>" + CRLF +
            f"        <Subject>{parent_subject}</Subject>" + CRLF +
            "    </MailAttachment>" + CRLF +
            "</Attachments>" + CRLF +
            "<ToUserId>1744994995</ToUserId>" + CRLF +
            "<MailFormFields>" + CRLF +
            f"{mail_form_fields}" + CRLF +
            "</MailFormFields>" + CRLF +
            "</Mail>" + CRLF + CRLF +
            f"--{boundary}{CRLF}"
            f"X-MailId: {parent_mail_id}{CRLF}{CRLF}"
            f"--{boundary}--{CRLF}"
        )
    
    # Send the forward request
    try:
        print(f"Sending forward request for mail {mail_id}")
        
        # Debug: Print mail body lengths before constructing the request
        print(f"DEBUG: mail_data_previous_encoded length: {len(mail_data_previous_encoded)}")
        print(f"DEBUG: mail_data_encoded length: {len(mail_data_encoded)}")
        print(f"DEBUG: Combined mail body length: {len(mail_data_previous_encoded + mail_data_encoded)}")
        
        # Debug: Save the request body to a file for inspection
        try:
            with open('forward_request_body.txt', 'w', encoding='utf-8') as f:
                f.write(body)
            print(f"Request body saved to forward_request_body.txt for debugging")
        except Exception as e:
            print(f"Error saving request body to file: {e}")
            # Try saving a truncated version
            try:
                with open('forward_request_body_truncated.txt', 'w', encoding='utf-8') as f:
                    f.write(body[:5000] + "\n... [TRUNCATED] ...")
                print(f"Truncated request body saved to forward_request_body_truncated.txt")
            except Exception as e2:
                print(f"Error saving truncated request body: {e2}")
        
        # Debug: Save mail data parts separately
        with open('debug_mail_body_parts.txt', 'w', encoding='utf-8') as f:
            f.write(f"Mail Body Components:\n")
            f.write(f"Previous Data ({len(mail_data_previous_encoded)} chars):\n")
            f.write(mail_data_previous_encoded + "\n")
            f.write(f"\nCurrent Data ({len(mail_data_encoded)} chars):\n")
            f.write(mail_data_encoded + "\n")
            f.write(f"\nCombined Body ({len(mail_data_previous_encoded + mail_data_encoded)} chars):\n")
            f.write(mail_data_previous_encoded + mail_data_encoded)
        
        response = requests.post(url_forward, headers=headers_forward, data=body.encode('utf-8'))
        response.raise_for_status()
        print(f"Successfully forwarded mail {mail_id}. Status Code: {response.status_code}")
        return True

    except requests.exceptions.HTTPError as http_err:
        print(f"HTTP error occurred while forwarding mail {mail_id}: {http_err}")
        print(f"Response Status Code: {response.status_code}")
        print(f"Response Content: {response.text}")
        
        # Debug: Save error details
        with open('forward_error_details.txt', 'w', encoding='utf-8') as f:
            f.write(f"Error for mail {mail_id}:\n")
            f.write(f"Status Code: {response.status_code}\n")
            f.write(f"Response: {response.text}\n")
            f.write(f"Request Headers: {headers_forward}\n")
            f.write(f"Request Body:\n{body}\n")
        print(f"Error details saved to forward_error_details.txt")
        return False
        
    except requests.exceptions.RequestException as err:
        print(f"Request error occurred while forwarding mail {mail_id}: {err}")
        return False
        
    except Exception as e:
        print(f"Unexpected error occurred while forwarding mail {mail_id}: {e}")
        return False

def main(date=None, output_callback=None):



    def get_resource_path(relative_path):
        """Get the absolute path to a resource, whether running .py or .exe."""
        if hasattr(sys, '_MEIPASS'):
            return os.path.join(sys._MEIPASS, relative_path)
        return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)


    def load_config(path="config_rfi.json"):
        full_path = get_resource_path(path)
        with open(full_path, 'r') as f:
            return json.load(f)

    
    config = load_config()
    #print(f"Loaded config from {get_user_config_path()}", flush=True)
    print("Config keys:", list(config.keys()))
    project_id = config['project_id']
    print(f"Project ID: {project_id}", flush=True)
    rfi_response_corrtype_id = config['rfiresponsecorrtype']
    rfi_forward_corrtype_id = config.get('rfi_forward_corrtype', '536873150')  # Default forward mail type
    username = config['username_selenium']
    password = config['password_selenium']
    login_name= config['username']

    rfiresponsefolderpath=config['rfiresponsefolderpath']

    






    # logic goes here
    
    def print_out(msg):
        if output_callback:
            output_callback(str(msg) + '\n')
        else:
            print(msg)

    print_out("Running response or submission...")
    # Place your main script logic here, using 'date' as needed
    # For example, replace 'user_date' with 'date' if provided
        # Normalize date: accept dd-mm-yyyy or yyyymmdd
    if date:
        date_text = str(date).strip()
        try:
            if "-" in date_text:
                user_date = datetime.strptime(date_text, "%d-%m-%Y").strftime("%Y%m%d")
            elif len(date_text) == 8 and date_text.isdigit():
                user_date = date_text  # already yyyymmdd
            else:
                raise ValueError
        except ValueError:
            print("Invalid date format. Use dd-mm-yyyy or yyyymmdd.", flush=True)
            return
    # ...existing code...
    # (You can move the rest of your script logic inside this function)

    latest_mail_by_thread = {}

    # Parse ISO format date
    def parse_sent_date(date_str):
        try:
            return datetime.strptime(date_str, "%Y-%m-%dT%H:%M:%S.%fZ")
        except ValueError:
            return datetime.min
    # Base directory to save downloaded files

   
    downloads_dir = str(Path.home() / "Downloads")
    save_directory = os.path.join(downloads_dir, "attachments")
    if not os.path.exists(save_directory):
        os.makedirs(save_directory, exist_ok=True)
    #save_directory = r"D:\API_files_download_govind\attachments"  #r"   "D:\API_files_download_govind\attachments"
    # Clean the directory after processing
    def clean_directory(directory_path):
        files = glob.glob(os.path.join(directory_path, '*'))
        for file_path in files:
            try:
                os.remove(file_path)
                print(f"Deleted: {file_path}")
            except Exception as e:
                print(f"Error deleting {file_path}: {e}")


    # Ensure the directory exists
    os.makedirs(save_directory, exist_ok=True)
    # Define the base URL and the specific endpoint
    base_url = 'https://mea.aconex.com/api'  # Replace with your actual base URL
    #project_id = '1744832957'  # Replace with your actual project ID   wynn -1744832957  demo-1744832155

    headers1 = {
        'Authorization': auth_header,  # Replace with your actual credentials
        'X-Application-Key': '9fb16d23-0182-48a5-bd14-5160c97691b0',  # Replace with your actual application key
        'Accept':'application/vnd.aconex.mail.v2+xml'
    }
    # Define URL and search parameters
    url = f'{base_url}/projects/{project_id}/mail'

    ''''# Get date from command line argument if provided
    if len(sys.argv) > 1:
        user_date = sys.argv[1]
    else:
        user_date = "20250711"  # Default date if not provided'''

    search_params = {
        "mail_box": "inbox",
        "return_fields": "closedoutdetails,tostatusid,mailRecipients,fromUserDetails,subject,attribute,docno,reasonforissueid,corrtypeid,sentdate,secondaryattribute,attachedDocumentCount",
        "search_query": f"sentdate:{user_date} AND corrtypeid:{rfi_response_corrtype_id}",
        "search_type": "PAGED",
        "page_size": 250,   # max 500 allowed, divisible by 25
        "page_number": 1,
        "sort_field": "sentdate",
    }
    #startin date in wynn "sentdate:[20230613 TO 20230813]"sentdate:[20231213 TO 20240613][20240613 TO 20241213]
    #"search_query": "sentdate:[20240917 TO 20240918] AND corrtypeid:23 and corrtypeid:536873200",
    # Send the GET request


    all_metadata = []
    # Function to clean invalid XML characters
    def clean_xml(xml_string):
        # Remove invalid XML characters using regex
        return re.sub(r'[^\x09\x0A\x0D\x20-\x7E\x85\xA0-\uD7FF\uE000-\uFFFD\u10000-\u10FFFF]', '', xml_string)

    try:
        while True:
            print_out(f"Requesting page {search_params['page_number']}...")
            response = requests.get(url, headers=headers1, params=search_params)
            response.raise_for_status()  # Raise an error for HTTP codes 4xx/5xx

            # Get XML response as a string and clean it
            xml_response = clean_xml(response.text)

            try:
                # Parse the cleaned XML response
                root = ET.fromstring(xml_response)
            except ET.ParseError as e:
                print(f"XML parsing error on page {search_params['page_number']}: {e}")
                print("Skipping this page due to parsing error.")
                search_params['page_number'] += 1  # Skip to the next page
                continue

            # Get total pages and current page
            total_pages = int(root.attrib.get("TotalPages", 1))
            current_page = int(root.attrib.get("CurrentPage", 1))

            # Find SearchResults and extract MailId, MailNo, and SentDate
            search_results = root.find('SearchResults')
            if search_results is not None and len(search_results) == 0:
                print("No SearchResults found in response.")
                break
            attachments_by_mail_id = {}
            # List to store (MailId, Status) pairs
            mail_status_list = []
            mail_list = search_results.findall('Mail')
            total_mail_count = len(mail_list)
            for idx, mail in enumerate(mail_list, 1):
                mail_id = mail.get('MailId')
                mail_no = mail.findtext('MailNo')
                sent_date = mail.findtext('SentDate')
                all_metadata.append({
                    "MailId": mail_id,
                    "MailNo": mail_no,
                    "SentDate": sent_date,
                })
                print(f"Processing mail {idx} of {total_mail_count}: MailId {mail_id}", flush=True)
                # Define the URL for the GET request
                url = f'{base_url}/projects/{project_id}/mail/{mail_id}'  ####******meta data********************************************
                #print(mail_id)
                try:
                    # Send the GET request to retrieve the metadata
                    response = requests.get(url, headers=headers1)
                    response.raise_for_status()  # Raise an exception for HTTP errors (4xx or 5xx)

                    # Parse the XML response
                    xml_response = response.text
                    
                    root = ET.fromstring(xml_response)
                    # Parse the XML content with BeautifulSoup
                    soup = BeautifulSoup(xml_response, 'xml')
                    #print("xml_response:", xml_response)


                    
                    
                    
                    

                    # Example: get response
                    # response = requests.get(url, headers=headers1)
                    # response.raise_for_status()
                    # xml_response = response.text

                    

                    

                    def parse_element(el):
                        """Recursively parse element and return dict of all tags with text."""
                        data = {}
                        
                        # Include attributes
                        for attr_name, attr_value in el.attrib.items():
                            data[attr_name] = attr_value

                        # If element has children
                        if list(el):
                            for child in el:
                                child_data = parse_element(child)
                                # Flatten child dict with tag name
                                for k, v in child_data.items():
                                    # For repeated tags, you could append a number, here we just use tag name
                                    data[f"{child.tag}_{k}" if k != child.tag else k] = v
                        else:
                            text = el.text
                            if text:
                                # Decode HTML entities and clean HTML if present
                                decoded_text = html.unescape(text)
                                # Only use BeautifulSoup if text looks like HTML, else just use decoded text
                                if '<' in decoded_text and '>' in decoded_text:
                                    clean_text = BeautifulSoup(decoded_text, "html.parser").get_text(separator=" ", strip=True)
                                else:
                                    clean_text = decoded_text
                                data[el.tag] = clean_text
                            else:
                                data[el.tag] = None
                        return data

                    # Handle single or multiple Mail entries
                    mails = []
                    if root.tag == "Mail":
                        mails.append(parse_element(root))
                    else:
                        for mail in root.findall(".//Mail"):
                            mails.append(parse_element(mail))

                    # Convert to DataFrame
                    #df = pd.DataFrame(mails)
                    #df.to_excel("all_mail_metadata.xlsx", index=False)
                    #print("Saved to all_mail_metadata.xlsx")





                    

                    fields = soup.find_all('MailFormField')

                    # Loop through each field to find the one with "RFI Reference Number"
                    for field in fields:
                        label_tag = field.find('Label')
                        #print("Found label:", label_tag.text if label_tag else None)
                        value_tag = field.find('Value')
                        #print("Found value:", value_tag.text if value_tag else None)

                        if label_tag and label_tag.text == "Reference No":
                            reference_value = value_tag.text if value_tag else None
                            #print(f"Extracted RFI Reference Number: {reference_value}")
                            #break
                        elif label_tag and label_tag.text == "Revision":
                            mail_rev_value = value_tag.text if value_tag else None
                            #print(f"Extracted Revision: {mail_rev_value}")

                    #***********************************************mail number**********************************************
                    # Find the <MailNo> tag and get its text
                    mail_no_tag = soup.find('MailNo')
                    if mail_no_tag:
                        mail_no_value = mail_no_tag.text
                        #print("Mail Number:", mail_no_value)                   #####***************************************Mailno
                    from_user = root.find('FromUserDetails')
                    org_id = None

                    if from_user is not None:
                        org_id_elem = from_user.find('OrganizationId')
                        if org_id_elem is not None:
                            org_id = org_id_elem.text

                    #print("Organization ID:", org_id)  # Print the organization ID for debugging
                    # Initialize Closed-Out flag
                    thread_id_tag = soup.find('ThreadId')
                    if thread_id_tag:
                        thread_id = thread_id_tag.text
                    
                    print("Thread ID:", thread_id,flush=True)
                    # Extract SentDate
                    sent_date_tag = soup.find('SentDate')
                    if sent_date_tag:
                        sent_date = sent_date_tag.text
                    


                    #print("Sent Date:", sent_date,flush=True)
                    closed_out = False
                    # Extract TO user statuses
                    to_users = root.find('ToUsers')
                    if to_users is not None:
                        for recipient in to_users:
                            distribution_type = recipient.find('DistributionType').text if recipient.find('DistributionType') is not None else 'N/A'
                            if distribution_type == 'TO':
                                closedout_status = recipient.find('Status').text if recipient.find('Status') is not None else 'N/A'
                                #print("Coseout status*****************************************************", closedout_status)
                                mail_status_list.append((mail_id, closedout_status))
                                if closedout_status == "Closed-Out":
                                    closed_out = True
                                    break  # No need to check further TOs
                                    # --- Proceed only if not closed out

                                    # Convert sent date string to datetime
                    print("Coseout status*****************************************************", closedout_status,flush=True)
                    # Extracting attachments













                    
                    attachments = root.find('Attachments')
                    parsed_date = parse_sent_date(sent_date)

                    # Build forward mail body pieces here (avoid re-fetching later)
                    # Subject
                    subject_tag = soup.find('Subject')
                    original_subject_local = subject_tag.text if subject_tag else "Response Mail"
                    forward_subject_local = f"FW: {original_subject_local}"

                    # Mail body raw
                    mail_data_tag = soup.find('MailData')
                    mail_body_raw_local = mail_data_tag.text if mail_data_tag and mail_data_tag.text else ""

                    # Split into current and previous parts and encode for XML
                    mail_data_previous_encoded_local = ""
                    mail_data_encoded_local = ""
                    if mail_body_raw_local:
                        try:
                            mail_soup_local = BeautifulSoup(mail_body_raw_local, 'html.parser')
                            html_content_local = str(mail_soup_local)
                            from_position_local = html_content_local.find('<strong>From:</strong>')
                            if from_position_local > 0:
                                current_content_local = html_content_local[:from_position_local].strip()
                                previous_content_local = html_content_local[from_position_local:].strip()
                                mail_data_encoded_local = html_to_xml_text(current_content_local) if current_content_local else ""
                                mail_data_previous_encoded_local = html_to_xml_text(previous_content_local) if previous_content_local else ""
                            else:
                                mail_data_previous_encoded_local = ""
                                mail_data_encoded_local = html_to_xml_text(mail_body_raw_local)
                        except Exception:
                            mail_data_previous_encoded_local = ""
                            # sanitize
                            mail_body_raw_local = mail_body_raw_local.replace('\x00', '').replace('\x08', '').replace('\x0c', '')
                            if len(mail_body_raw_local) > 2000:
                                mail_body_raw_local = mail_body_raw_local[:2000] + "... [truncated for forwarding]"
                            mail_data_encoded_local = html_to_xml_text(mail_body_raw_local)

                    # Build MailFormFields dict
                    mailform_fields_dict_local = {}
                    mail_fields_parent = root.find('.//MailFormFields')
                    if mail_fields_parent is not None:
                        for mailform_field in mail_fields_parent.findall('MailFormField'):
                            identifier_elem = mailform_field.find('Identifier')
                            value_elem = mailform_field.find('Value')
                            if identifier_elem is not None and value_elem is not None:
                                identifier = identifier_elem.text
                                value = value_elem.text if value_elem.text else ""
                                if identifier and value is not None:
                                    mailform_fields_dict_local[identifier] = value

                    # Only update if thread is new or this mail is newer
                    if thread_id not in latest_mail_by_thread or parsed_date > latest_mail_by_thread[thread_id]["date"]:
                        print("updating latest mail for thread:", thread_id)
                        latest_mail_by_thread[thread_id] = {
                            "mail_id": mail_id,
                            "date": parsed_date,
                            "closed_out": closed_out,
                            "reference_value":reference_value,
                            "orhanization_id":org_id,
                            "attachment":attachments,
                            "revision":mail_rev_value,
                            # pre-parsed fields for forward
                            "forward_subject": forward_subject_local,
                            "mail_data_encoded": mail_data_encoded_local,
                            "mail_data_previous_encoded": mail_data_previous_encoded_local,
                            "mailform_fields_dict": mailform_fields_dict_local,
                            #"root": root,  # optional if needed later
                            }
                except Exception as e:
                    print("Request Error", str(e))
                    
        

            #print("attachment by mail id:",attachments_by_mail_id) 

            # Iterate over the dictionary and print details
            '''for mail_id, attachments in attachments_by_mail_id.items():
                print(f"MailId: {mail_id}")
                for attachment in attachments:
                    print(f"  Attachment ID: {attachment['attachmentId']},File Name: {attachment['fileName']},Mail No: {attachment['mailNo']},Reference No: {attachment['reference no']}")'''
            
    
            #print(f"Fetched {len(search_results.findall('Mail'))} mails from page {current_page} of {total_pages}")
            
            # Break if the current page is the last page
            if current_page >= total_pages:
                print("Reached the last page.")
                break

            # Increment the page number for the next request
            search_params['page_number'] += 1

        #end of while loop
        #print("latestmailbythread:",latest_mail_by_thread)
        #end of while loop
        #end of while loop
        if search_results is not None and len(search_results) != 0:
            total_mails = len(latest_mail_by_thread)
            
            for idx, (thread_id, data) in enumerate(latest_mail_by_thread.items(), start=1):
                thread_id_var = thread_id  # Store thread_id in a variable
                mail_id = data["mail_id"]
                closed_out = data["closed_out"]
                date_cur = data["date"]
                reference_value = data["reference_value"]
                org_id = data["orhanization_id"]
                attachments = data["attachment"]
                mail_rev_value = data["revision"]
                # Pre-parsed forward components
                forward_subject_local = data.get("forward_subject")
                mail_data_encoded_local = data.get("mail_data_encoded")
                mail_data_previous_encoded_local = data.get("mail_data_previous_encoded")
                mailform_fields_dict_local = data.get("mailform_fields_dict", {})
                print(f"**Processing mail {idx} out of {total_mails} — Mail ID: {mail_id}, Thread ID: {thread_id_var}")


                ###########################
                # Initialize Closed-Out flag
                if not closed_out and org_id == '1744834390': #sudlows
                    
                    
                    attchmntid_list=[]
                    # Extracting attachments
                    #attachments = root.find('Attachments')
                    #print("aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa",attachments)
                    if attachments is not None:
                        if len(attachments) == 0:  # Check if 'attachments' is empty
                            
                            # in case of attachments not present in the same mail(response to RFI(clientresponse-sudlows)) so need to call parent mail,for that need to call thread api to find parent mail id
                            
                            url = f'{base_url}/projects/{project_id}/mail/{thread_id_var}/thread'


                            responserfi_mailid = mail_id

                            def find_parent_mail_id(xml_string, target_mail_id):
                                root = ET.fromstring(xml_string)
                                # Recursively search for the Mail node with the target_mail_id and return its parent MailId
                                def search_mail(node, parent=None):
                                    for child in node:
                                        if child.tag == "Mail":
                                            if child.attrib.get("MailId") == target_mail_id:
                                                # If parent is <Mail>, return its MailId
                                                if parent is not None and parent.tag == "Mail":
                                                    return parent.attrib.get("MailId")
                                                # If parent is <Thread>, return its ThreadId
                                                elif parent is not None and parent.tag == "Thread":
                                                    return parent.attrib.get("ThreadId")
                                            # Search recursively in this Mail's children
                                            result = search_mail(child, child)
                                            if result:
                                                return result
                                        else:
                                            # Search recursively in non-Mail children
                                            result = search_mail(child, parent)
                                            if result:
                                                return result
                                    return None
                                # Start from the root <Thread>
                                return search_mail(root, root)

                            try:
                                response = requests.get(url, headers=headers1)
                                response.raise_for_status()  # Raise an exception for HTTP errors (4xx or 5xx)
                                xml_response = response.text
                                #print("Raw response text:", xml_response)
                                parent_mail_id = find_parent_mail_id(xml_response, responserfi_mailid)
                                if parent_mail_id:
                                    print(f"Parent MailId for {responserfi_mailid}: {parent_mail_id}")
                                    
                                    
                                    
                                    
                                    # Define the URL for the GET request
                                    urlparent = f'{base_url}/projects/{project_id}/mail/{parent_mail_id}'  ####******meta data********************************************
                                    #print(mail_id)
                                    try:
                                        # Send the GET request to retrieve the metadata
                                        response = requests.get(urlparent, headers=headers1)
                                        response.raise_for_status()  # Raise an exception for HTTP errors (4xx or 5xx)

                                        # Parse the XML response
                                        xml_response = response.text
                                        
                                        root = ET.fromstring(xml_response)
                                        # Parse the XML content with BeautifulSoup
                                        soup = BeautifulSoup(xml_response, 'xml')
                                        #print("xml_response:", xml_response)


                                        
                                        
                                        
                                        

                                        # Example: get response
                                        # response = requests.get(url, headers=headers1)
                                        # response.raise_for_status()
                                        # xml_response = response.text

                                        

                                        

                                        def parse_element(el):
                                            """Recursively parse element and return dict of all tags with text."""
                                            data = {}
                                            
                                            # Include attributes
                                            for attr_name, attr_value in el.attrib.items():
                                                data[attr_name] = attr_value

                                            # If element has children
                                            if list(el):
                                                for child in el:
                                                    child_data = parse_element(child)
                                                    # Flatten child dict with tag name
                                                    for k, v in child_data.items():
                                                        # For repeated tags, you could append a number, here we just use tag name
                                                        data[f"{child.tag}_{k}" if k != child.tag else k] = v
                                            else:
                                                text = el.text
                                                if text:
                                                    # Decode HTML entities and clean HTML if present
                                                    decoded_text = html.unescape(text)
                                                    # Only use BeautifulSoup if text looks like HTML, else just use decoded text
                                                    if '<' in decoded_text and '>' in decoded_text:
                                                        clean_text = BeautifulSoup(decoded_text, "html.parser").get_text(separator=" ", strip=True)
                                                    else:
                                                        clean_text = decoded_text
                                                    data[el.tag] = clean_text
                                                else:
                                                    data[el.tag] = None
                                            return data

                                        # Handle single or multiple Mail entries
                                        mails = []
                                        if root.tag == "Mail":
                                            mails.append(parse_element(root))
                                        else:
                                            for mail in root.findall(".//Mail"):
                                                mails.append(parse_element(mail))

                                        # Convert to DataFrame
                                        df_parent = pd.DataFrame(mails)
                                        df_parent.to_excel("parentmail_metadata.xlsx", index=False)
                                        print("Saved to parentmail_metadata.xlsx")


                                                                                                
                                        # Extracting attachments
                                        attachments = root.find('Attachments')
                                        parsed_date = parse_sent_date(sent_date)

                                        ''''# Only update if thread is new or this mail is newer
                                        if thread_id not in latest_mail_by_thread or parsed_date > latest_mail_by_thread[thread_id]["date"]:
                                            #print("updating latest mail for thread:", thread_id)
                                            latest_mail_by_thread[thread_id] = {
                                                "mail_id": mail_id,
                                                "date": parsed_date,
                                                "closed_out": closed_out,
                                                "reference_value":reference_value,
                                                "orhanization_id":org_id,
                                                "attachment":attachments,
                                                "revision":mail_rev_value
                                                #"root": root,  # optional if needed later
                                                }'''
                                    except Exception as e:
                                        print("Request Error", str(e))
                    
        




                                    
                                else:
                                    print(f"Parent MailId for {responserfi_mailid} not found.")
                            except requests.exceptions.RequestException as req_err:
                                print("Request Error:", req_err)
                            #call metadata then attacments







                            # No need to download parent mail's attachments — parent mail will be attached in forward directly
                            print("Skipping parent mail attachment downloads as per requirement. Attaching parent mail only.")
                        
                            # Now forward the response mail with the downloaded attachments
                            print(f"Forwarding response mail {mail_id} with attachments from parent mail {parent_mail_id}")
                            forward_success = forward_response_mail_with_attachments(
                                mail_id,
                                attachments_by_mail_id,
                                base_url,
                                headers1,
                                project_id,
                                parent_mail_id,
                                df_parent,
                                forward_subject=forward_subject_local,
                                mail_data_encoded=mail_data_encoded_local,
                                mail_data_previous_encoded=mail_data_previous_encoded_local,
                                mailform_fields_dict=mailform_fields_dict_local,
                            )
                            if forward_success:
                                print(f"Successfully forwarded mail {mail_id}")
                            else:
                                print(f"Failed to forward mail {mail_id}")
                            















































                        else:
                            # in case of attachments present in the same mail(response to RFI(clientresponse-sudlows))    
                            for attachment in attachments:
                                attchmntid = attachment.attrib.get('attachmentId', 'N/A')
                                file_name = attachment.find('FileName').text or 'N/A'
                                attchmntid_list.append(attchmntid)
                                if mail_id not in attachments_by_mail_id:
                                    attachments_by_mail_id[mail_id] = []  # Create a new list if it's the first attachment for this mail_id

                                # Use the already extracted reference value for naming
                                forsave_refno = reference_value
                                print(f"Processing Attachment for Mail ID {mail_id}: {file_name} with ID {attchmntid}")
                                url3 = f'{base_url}/projects/{project_id}/mail/{mail_id}/attachments/{attchmntid}/markedup'       ##########**********************DownloadFile******************************
                                headers3 = {
                                    'Authorization': auth_header,
                                    'X-Application-Key': '9fb16d23-0182-48a5-bd14-5160c97691b0',
                                    'Accept-Encoding': 'gzip, deflate, sdch'
                                }

                                try:
                                    response = requests.get(url3, headers=headers3, stream=True)
                                    response.raise_for_status()  # Raise exception for HTTP errors

                                    # Save file using reference number and build base64 content
                                    saved_mail_id = mail_id
                                    save_path = os.path.join(save_directory, f"{saved_mail_id}_{forsave_refno}_{file_name}")

                                    pdf_buffer = BytesIO()
                                    with open(save_path, 'wb') as f:
                                        for chunk in response.iter_content(chunk_size=8192):
                                            if chunk:
                                                f.write(chunk)
                                                pdf_buffer.write(chunk)

                                    pdf_buffer.seek(0)
                                    pdf_base64 = base64.b64encode(pdf_buffer.getvalue()).decode('utf-8')

                                    # Append the attachment details including base64 to the list for this mail_id
                                    attachments_by_mail_id[mail_id].append({
                                        'attachmentId': attchmntid,
                                        'fileName': file_name,
                                        'mailNo': mail_no_value,
                                        'reference no': reference_value,
                                        'revision': mail_rev_value,
                                        'content_base64': pdf_base64
                                    })

                                    print(f"File saved as: {save_path} and converted to Base64")
                                except requests.exceptions.RequestException as e:
                                    print(f"Request failed: {e}")
                            
                            # Forward the response mail with its own attachments
                            print(f"Forwarding response mail {mail_id} with its own attachments")
                            forward_success = forward_response_mail_with_attachments(
                                mail_id,
                                attachments_by_mail_id,
                                base_url,
                                headers1,
                                project_id,
                                None,
                                None,
                                forward_subject=forward_subject_local,
                                mail_data_encoded=mail_data_encoded_local,
                                mail_data_previous_encoded=mail_data_previous_encoded_local,
                                mailform_fields_dict=mailform_fields_dict_local,
                            )
                            if forward_success:
                                print(f"Successfully forwarded mail {mail_id}")
                            else:
                                print(f"Failed to forward mail {mail_id}")
                    else:
                        print(f"No attachments found for mail_id {mail_id}")
                else:
                    print(f"Skipping Mail ID {mail_id}: Closed-Out status found in TO recipients.")   
            # Print all extracted Mail metadata
            #print("\nAll Mail Metadata:")
            #for metadata in all_metadata:
                #print(f"MailId: {metadata['MailId']}, MailNo: {metadata['MailNo']}, SentDate: {metadata['SentDate']}")

    except requests.exceptions.RequestException as req_err:
        print("Request Error:", req_err)
    except Exception as e:
        print("Unexpected Error:", e)


    #########################Selenium WebDriver Code to Login and Download PDFs#######################################################################################

    


if __name__ == "__main__":
   
    if len(sys.argv) > 1:
        date = sys.argv[1]
        

        main(date)
    
    else:
        print("No date provided.")
    
    ''''folder_path_output_final = r"D:\Datacenter_stargate\rfi_related\attachments"

    # Prompt user for date input
    date = input("Enter the date (e.g. YYYY-MM-DD): ").strip()

    if not date:
        print("No date provided.")
    else:
        if not os.path.exists(folder_path_output_final):
            print(f"Error: Cannot access the output folder at:\n{folder_path_output_final}\nPlease check if the network drive is connected.")
        else:
            main(date)'''

    # --- End of script: save log to file ---
    sys.stdout = original_stdout  # Restore console output

    log_filename = "print_output_log.txt"
    log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), log_filename)

    with open(log_path, 'w', encoding='utf-8') as f:
        f.write(log_buffer.getvalue())

    print(f"Log saved to: {log_path}")

    # ...existing code...




    def send_email_outlook(sender_email, receiver_emails, subject, body, attachment_path=None):
        # Connect to Outlook
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)  # 0 = Mail item

        # Set email details
        mail.To = "; ".join(receiver_emails)
        mail.Subject = subject
        mail.HTMLBody = body  # Use HTML content for the email body
        mail.Sender = sender_email

        # Attach the file
        if log_path:
            mail.Attachments.Add(log_path)

        # Send the email
        mail.Send()
        print("Email sent successfully.")

    # Email details
    sender_email = "rriyaz@alec.ae"
    receiver_emails = ["jmundamkottil@alec.ae","GRamalingam@alec.ae","rriyaz@alec.ae","mmanju@alec.ae"]
    subject = f"{date} - 1.Status Response: RFI Downloading to Folder - Summary Report"

    # HTML content for the email body
    body = """<html>
    <body>
    <p>Dear Team,<br><br>
    Please find attached the log report for Status Response RFI.<br><br>
    Best regards,<br>
    Rehana Riyaz
    </p>
    </body>
    </html>"""

    # Path to the CSV attachment
    attachment_path = f"{date}_print_output_log.txt"

    # Send the email
    #send_email_outlook(sender_email, receiver_emails, subject, body, attachment_path)