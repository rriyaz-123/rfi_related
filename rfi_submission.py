import os
#from PyPDF2 import PdfReader, PdfWriter

import shutil
import zipfile

import win32com.client
import re
import requests
from bs4 import BeautifulSoup
import xml.etree.ElementTree as ET
import sys

from selenium.webdriver.edge.service import Service

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.edge.options import Options
import time
import base64
import io
import os
import glob
#from pypdf import PdfMerger
import json
import fitz
from auth_config import auth_header
from datetime import datetime
from collections import defaultdict
import pandas as pd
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
def main(date=None):
    
    ''''   def get_default_config_path():
        """Returns path to the bundled default config file"""
        if hasattr(sys, '_MEIPASS'):
            return os.path.join(sys._MEIPASS, "config_rfi.json")
        return os.path.abspath(os.path.join(os.path.dirname(__file__), 'config_rfi.json'))

    def get_user_config_path():
        """Returns path to user-editable config in home directory"""
        config_dir = os.path.join(os.path.expanduser("~"), ".myapp")  # Replace .myapp with your app name
        os.makedirs(config_dir, exist_ok=True)
        return os.path.join(config_dir, "config_rfi.json")

    def load_config():
        """Load the user config, copy from default if missing"""
        user_config_path = get_user_config_path()

        # Copy default config to user folder if it doesn't exist
        if not os.path.exists(user_config_path):
            default_path = get_default_config_path()
            if os.path.exists(default_path):
                with open(default_path, "r") as f:
                    default_data = f.read()
                with open(user_config_path, "w") as f:
                    f.write(default_data)
            else:
                raise FileNotFoundError(f"Default config not found at {default_path}")

        # Load and return the user config
        with open(user_config_path, "r") as f:
            return json.load(f)

    config = load_config()'''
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
    rfi_submission_corrtype_id = config['rfi_submission_corrtype']
    username = config['username_selenium']
    password = config['password_selenium']
    login_name= config['username']
    #input_org_id= config['inputorganizationid']
    for_selnium_org_name=config['for_selenium_organizationname']
    for_selnium_mail_url=config['mail_url']
    
    rfisubmissionfolderpath=config['rfisubmissionfolderpath']
        # Validate output folder path early
    if not os.path.exists(rfisubmissionfolderpath):
        print(f"Error: Cannot access the output folder at:\n{rfisubmissionfolderpath}\nPlease check if the network drive is connected.", flush=True)
        return

    # logic goes here
    print("Running response or submission...")
    # Place your main script logic here, using 'date' as needed
    # For example, replace 'user_date' with 'date' if provided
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

    from pathlib import Path
    downloads_dir = str(Path.home() / "Downloads")
    save_directory = os.path.join(downloads_dir, "attachments")
    if not os.path.exists(save_directory):
        os.makedirs(save_directory, exist_ok=True)
    # Base directory to save downloaded files
    #save_directory = r"D:\API_files_download_govind\attachments"  #r"W:\5-QA-QC\Rehana Riyaz\attachments"    #r"D:\API_files_download_govind\attachments"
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

    ''''    # Get date from command line argument if provided
    import sys
    if len(sys.argv) > 1:
        user_date = sys.argv[1]
    else:
        user_date = "none"  # Default date if not provided  20250710'''

    search_params = {
        "mail_box": "sentbox",
        "return_fields": "closedoutdetails,tostatusid,mailRecipients,fromUserDetails,subject,attribute,docno,reasonforissueid,corrtypeid,sentdate,secondaryattribute,attachedDocumentCount",
        "search_query": f"sentdate:{user_date} AND corrtypeid:{rfi_submission_corrtype_id}",   #536871022  response to rfi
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
            print(f"Requesting page {search_params['page_number']}...")
            response = requests.get(url, headers=headers1, params=search_params)
            response.raise_for_status()  # Raise an error for HTTP codes 4xx/5xx

            # Get XML response as a string and clean it
            xml_response = clean_xml(response.text)
            with open("xml_response_output.txt", "w", encoding="utf-8") as file:
                file.write(xml_response)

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
                print(f"Processing mail {idx} of {total_mail_count}: MailId {mail_id}",flush=True)
                # Define the URL for the GET request
                url = f'{base_url}/projects/{project_id}/mail/{mail_id}'  ###############*****************************meta data********************************************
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



                    fields = soup.find_all('MailFormField')

                    # Loop through each field to find the one with "RFI Reference Number"
                    for field in fields:
                        label_tag = field.find('Label')
                        value_tag = field.find('Value')

                        if label_tag and label_tag.text == "RFI Reference Number":
                            reference_value = value_tag.text if value_tag else None
                            print(f"Extracted Reference No: {reference_value}")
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

                    # ##################################################################################################Extract ThreadId
                    thread_id_tag = soup.find('ThreadId')
                    if thread_id_tag:
                        thread_id = thread_id_tag.text
                    




                    # Extract SentDate
                    sent_date_tag = soup.find('SentDate')
                    if sent_date_tag:
                        sent_date = sent_date_tag.text
                    

                    #print("Thread ID:", thread_id)
                    print("Sent Date:", sent_date)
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
                    parsed_date = parse_sent_date(sent_date)
                    # Extracting attachments
                    attachments = root.find('Attachments')

                    # Only update if thread is new or this mail is newer
                    if thread_id not in latest_mail_by_thread or parsed_date > latest_mail_by_thread[thread_id]["date"]:
                        latest_mail_by_thread[thread_id] = {
                            "mail_id": mail_id,
                            "date": parsed_date,
                            "closed_out": closed_out,
                            "reference_value":reference_value,
                            "attachment":attachments,
                            "revision":mail_rev_value
                            #"root": root,  # optional if needed later
                            }
                except Exception as e:
                    print("Request Error", str(e))
        
                    # Break if the current page is the last page
            if current_page >= total_pages:
                print("Reached the last page.")
                break

            # Increment the page number for the next request
            search_params['page_number'] += 1
            
        #end of while loop
        #end of while loop
        #end of while loop
        #end of while loop

        total_mails = len(latest_mail_by_thread)

        if search_results is not None and len(search_results) != 0:

            for idx, (thread_id, data) in enumerate(latest_mail_by_thread.items(), start=1):
                mail_id = data["mail_id"]
                closed_out = data["closed_out"]
                date_cur = data["date"]
                reference_value = data["reference_value"]
                #org_id = data["orhanization_id"]
                attachments = data["attachment"]
                mail_rev_value = data["revision"]

                print(f"**Processing mail {idx} out of {total_mails} — Mail ID: {mail_id}")

                ###########################
                # Initialize Closed-Out flag
                
            
                if not closed_out:
                    attchmntid_list = []
                    # Extract the attachments by mail_id    
                    
                    attchmntid_list=[]
                    
                    #print("aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa",attachments)
                    if attachments is not None:
                        if len(attachments) == 0:  # Check if 'attachments' is empty
                            if mail_id not in attachments_by_mail_id:
                                attachments_by_mail_id[mail_id] = []  # Create a new list if it's the first entry for this mail_id

                            # Append a default entry with 'N/A' values
                            attachments_by_mail_id[mail_id].append({
                                'attachmentId': 'N/A',
                                'fileName': 'N/A',
                                'mailNo': mail_no_value,
                                "reference no": reference_value,
                                "revision":mail_rev_value
                            })
                            print(f"No valid attachments found for mail_id {mail_id}. Added default entry.")
                        else:
                            for attachment in attachments:
                                attchmntid = attachment.attrib.get('attachmentId', 'N/A')
                                file_name = attachment.find('FileName').text or 'N/A'
                                #print(f'Attachment: {file_name}, Size: {file_size}')
                                #print(f'AttachmentID: {attchmntid}')
                                attchmntid_list.append(attchmntid)
                                if mail_id not in attachments_by_mail_id:
                                    attachments_by_mail_id[mail_id] = []  # Create a new list if it's the first attachment for this mail_id

                                # Append the attachment details (attachmentId and fileName) to the list for this mail_id
                                attachments_by_mail_id[mail_id].append({'attachmentId': attchmntid, 'fileName': file_name, 'mailNo': mail_no_value,"reference no": reference_value,"revision":mail_rev_value})
                                forsavesubmsn_refno=attachments_by_mail_id[mail_id][0]["reference no"]
                                #print(f"Processing Attachment for Mail ID {mail_id}:{attachments_by_mail_id[mail_id]}: {file_name} with ID {attchmntid}",flush=True)
                                #print("filename============================",file_name)
                                url3 = f'{base_url}/projects/{project_id}/mail/{mail_id}/attachments/{attchmntid}/markedup'       ##########**********************DownloadFile******************************
                                headers3 = {
                                    'Authorization': auth_header,
                                    'X-Application-Key': '9fb16d23-0182-48a5-bd14-5160c97691b0',
                                    'Accept-Encoding': 'gzip, deflate, sdch'
                                }


                                try:
                                    response = requests.get(url3, headers=headers3, stream=True)
                                    response.raise_for_status()  # Raise exception for HTTP errors

                                    # Save file using reference number
                                    saved_mail_id = mail_id
                                    save_path = os.path.join(save_directory, f"{saved_mail_id}_{forsavesubmsn_refno}_{file_name}")

                                    with open(save_path, 'wb') as f:
                                        for chunk in response.iter_content(chunk_size=8192):
                                            f.write(chunk)

                                    print(f"File saved as: {save_path}",flush=True)
                                except requests.exceptions.RequestException as e:
                                    print(f"Request failed: {e}")
                    else:
                        print(f"No attachments found for mail_id {mail_id}")
                else:
                    print(f"Skipping Mail ID {mail_id}: Closed-Out status found in TO recipients.")   

            
            ''''  # Iterate over the dictionary and print details
            for mail_id, attachments in attachments_by_mail_id.items():
                print(f"MailId: {mail_id}")
                for attachment in attachments:
                    print(f"  Attachment ID: {attachment['attachmentId']},File Name: {attachment['fileName']},Mail No: {attachment['mailNo']},Reference No: {attachment['reference no']}")
            '''
    
            #print(f"Fetched {len(search_results.findall('Mail'))} mails from page {current_page} of {total_pages}")
            


        # Print all extracted Mail metadata
        #print("\nAll Mail Metadata:")
        #for metadata in all_metadata:
            #print(f"MailId: {metadata['MailId']}, MailNo: {metadata['MailNo']}, SentDate: {metadata['SentDate']}")

    except requests.exceptions.RequestException as req_err:
        print("Request Error:", req_err)
    except Exception as e:
        print("Unexpected Error:", e)






    #########################Selenium WebDriver Code to Login and Download PDFs#######################################################################################

    # Initialize list to track PDF save status (regardless of search results)
    pdf_status_list = []

    if search_results is not None and len(search_results) != 0:

        options = Options()
        options.add_argument("--disable-tracking-prevention")
        options.add_argument("--headless")  # Run in headless mode
        options.add_argument("--log-level=3")  # Suppress most browser logs
        options.add_argument("--ignore-certificate-errors")  # Ignore SSL warnings
        #driver = webdriver.Edge(options=options)
        # Path to the driver in D:\WebDrivers
    
        if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
            driver_path = os.path.join(sys._MEIPASS, "WebDrivers", "msedgedriver.exe")
        else:
            driver_path = os.path.join(os.getcwd(), "WebDrivers", "msedgedriver.exe")
        service = Service(driver_path)

        # Initialize the WebDriver with your local driver
        driver = webdriver.Edge(service=service, options=options)
        counter= 0  # Initialize a counter for the number of mails processed
        #mailid=[1815997636,1816003367,1816004248,1816019498,1816020714,1816022131, 1816004777, 1816004268,1816006546,1816010515,1816010134,1816011035]
        wait = WebDriverWait(driver, 30)

        try:
            # Step 1: Login
            driver.get("https://constructionandengineering.oraclecloud.com/idcsLogin")
            username_field = wait.until(EC.presence_of_element_located((By.XPATH, '//input[@autocomplete="username"]')))
            username_field.send_keys(username)  # Replace with your username
            next_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//oj-button[@title="Next"]/button')))
            next_button.click()
            password_field = wait.until(EC.presence_of_element_located((By.XPATH, '//input[@autocomplete="current-password"]')))
            password_field.send_keys(password)  # Replace with your password
            password_field.send_keys(Keys.RETURN)
            wait.until(EC.url_changes("https://constructionandengineering.oraclecloud.com/idcsLogin"))
            time.sleep(20)  # Wait for login to complete
            print("Login successful!",flush=True)

            # Step 2: Click Navigation Menu
            navigation_menu_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//button[@aria-label="Navigation Menu"]')))
            navigation_menu_button.click()
            print("Navigation menu opened!",flush=True)

            # Step 3: Click "Applications"
            applications_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//span[contains(@class, "oj-gbu-comp-nav-list-label") and contains(text(), "Applications")]')))
            applications_button.click()
            print("Applications section clicked!",flush=True)

            # Step 4: Click on the avatar div with letter "A"
            try:
                avatar_xpath = '//div[contains(@class, "AvatarStyles_baseStyle") and contains(text(), "A")]'
                avatar_div = wait.until(EC.element_to_be_clickable((By.XPATH, avatar_xpath)))
                avatar_div.click()
                print("Clicked on the avatar icon with 'A'", flush=True)
            except Exception as e:
                print("Failed to click on avatar:", e, flush=True)
 

            # Save cookies
            cookies = driver.get_cookies()
            time.sleep(10)  # Wait for the page to load completely

            # Navigate to the second URL
            for cookie in cookies:
                driver.add_cookie(cookie)
            #for mail_id in mailid:
            print("Total mail IDs:", len(attachments_by_mail_id))
            for mail_id, attachments in attachments_by_mail_id.items():
                counter += 1  # Increment the counter for each mail being processed
                print(f"{counter} mail{' is' if counter == 1 else 's are'} processing.",flush=True)
                #print(f"MailId: {metadata['MailId']}, MailNo: {metadata['MailNo']}, SentDate: {metadata['SentDate']}")
                
                # Construct the URL for the current mail ID
                url = f"{for_selnium_mail_url}{mail_id}"
                
                screenshotsave_submsn_referenceno=attachments[0].get("reference no", "N/A")
                ''''# Open the URL in a new tab
                driver.execute_script(f"window.open('{url}', '_blank');")
                print(f"Opened URL: {url} in a new tab!")
                
                # Switch to the new tab
                driver.switch_to.window(driver.window_handles[-1])
                print("Switched to the new tab!")'''
                
                print(f"Navigating to: {url}",flush=True)
                driver.get(url)
                # Wait for the page to load completely
                time.sleep(10)
                
                # Define the output PDF file path using the mail ID
                # Construct the PDF path
                pdf_path = os.path.join(save_directory, f"{mail_id}_{screenshotsave_submsn_referenceno}.pdf")

                # Save the page as PDF
                pdf_status = "Failure"  # Initialize as failure
                error_message = ""
                try:
                    # Use Chrome DevTools Protocol to print to PDF
                    pdf_data = driver.execute_cdp_cmd("Page.printToPDF", {
                        "format": "A4",  # Paper size
                        "landscape": False,  # Portrait orientation
                        "printBackground": True,  # Include background graphics
                    })

                    # Decode the Base64-encoded PDF and save it as a file
                    with open(pdf_path, "wb") as f:
                        f.write(base64.b64decode(pdf_data["data"]))

                    pdf_status = "Success"  # Mark as success if no exception occurs
                    print(f"Page successfully saved as PDF: {pdf_path}",flush=True)
                except Exception as e:
                    error_message = str(e)
                    print(f"An error occurred while saving the page as PDF for mail ID {mail_id}: {e}")
                
                # Record the PDF save status
                pdf_status_list.append({
                    'Mail_ID': mail_id,
                    'Reference_No': screenshotsave_submsn_referenceno,
                    'PDF_Path': pdf_path,
                    'Status': pdf_status,
                    'Error_Message': error_message
                })

                # Close the current tab and switch back to the original tab
                #driver.close()
                #driver.switch_to.window(driver.window_handles[0])

        except Exception as e:
            print(f"An error occurred: {e}")

        finally:
            # Close the browser
            driver.quit()
            
            # Save PDF status to Excel file
            if pdf_status_list:
                try:
                    pdf_status_df = pd.DataFrame(pdf_status_list)
                    # Use user_date if available, otherwise use current date
                    date_for_filename = user_date if 'user_date' in locals() else datetime.now().strftime("%Y%m%d")
                    excel_filename = f"PDF_Save_Status_Submission_{date_for_filename}.xlsx"
                    excel_path = os.path.join(save_directory, excel_filename)
                    pdf_status_df.to_excel(excel_path, index=False)
                    print(f"PDF save status saved to Excel: {excel_path}", flush=True)
                    
                    # Print summary
                    success_count = len([s for s in pdf_status_list if s['Status'] == 'Success'])
                    failure_count = len([s for s in pdf_status_list if s['Status'] == 'Failure'])
                    print(f"PDF Save Summary - Success: {success_count}, Failure: {failure_count}", flush=True)
                    
                except Exception as e:
                    print(f"Error saving PDF status to Excel: {e}", flush=True)
            else:
                print("No PDF status data to save to Excel.", flush=True)




    ################################Combine PDFs by Mail ID and Save to Folder#############################################################################################


    
    def merge_pdfs_by_mail_id(folder_path, attachments_by_mail_id,folder_path_output_final):
        for mail_id, attachments in attachments_by_mail_id.items():
            global count
            count += 1
            print(f"Processing mail_id {mail_id} ({count}/{len(attachments_by_mail_id)})...",flush=True)
            reference_no = attachments[0]["reference no"]
            rev= attachments[0]["revision"]
            output_file_name = f"{reference_no}_{rev}.pdf"
            output_file_path = os.path.join(folder_path_output_final, output_file_name)

            primary_file_path = None
            additional_files = []

            # Define the extensions you want to process
            valid_extensions = [".pdf", ".zip", ".msg", ".rar", ".dwg", ".docx", ".xlsx", ".doc", ".txt", ".jpg", ".jpeg", ".png", ".gif", ".rvt", ".dwg", ".dxf", ".xls", ".pptx", ".ppt"]
             

            # Process files in the folder
            for file_name in os.listdir(folder_path):
                # Check if the file has a valid extension
                if any(file_name.endswith(ext) for ext in valid_extensions):
                    file_path = os.path.join(folder_path, file_name)
                    # Identify the primary file and additional files
                    if file_name == f"{mail_id}_{reference_no}.pdf":  # Primary file logic
                        primary_file_path = file_path
                        print(f"Primary file found: {primary_file_path}")
                    elif file_name.startswith(f"{mail_id}_"):
                        additional_files.append(file_path)
                       # print(f"***********************",mail_id,":",additional_files,"***********************")

            def add_pdf_to_merger(pdf_path, merged_pdf):
                try:
                    pdf = fitz.open(pdf_path)
                    merged_pdf.insert_pdf(pdf)
                    pdf.close()
                    return True
                except Exception as e:
                    print(f"Error merging PDF {pdf_path}: {e}", flush=True)
                    return False

            try:
                # Determine the action to take
                if primary_file_path and additional_files:
                    # Check if all additional files are PDFs
                    all_pdfs = all(file.endswith(".pdf") for file in additional_files)

                    ''''if all_pdfs:
                        print(f"Merging primary file: {primary_file_path}")
                        successful_appends = 0
                        merged_pdf = fitz.open()
                        if add_pdf_to_merger(primary_file_path, merged_pdf):
                            successful_appends += 1
                        for file_path in additional_files:
                            print(f"Merging additional file: {file_path}")
                            if add_pdf_to_merger(file_path, merged_pdf):
                                successful_appends += 1
                        if successful_appends > 0:
                            merged_pdf.save(output_file_path.replace(".zip", ".pdf"))
                            merged_pdf.close()
                            print(f"Saved merged PDF for mail_id {mail_id} as {output_file_name.replace('.zip', '.pdf')}")
                        else:
                            print(f"No valid PDFs to merge for mail_id {mail_id}. Skipping output.", flush=True)
                    else:
                        # Determine the ZIP file name based on the first additional file
                        first_additional_file_name = os.path.basename(additional_files[0])
                        zip_file_suffix = os.path.splitext(first_additional_file_name)[0]
                        zip_file_name = f"{reference_no}_{rev}.zip"
                        output_file_path = os.path.join(folder_path_output_final, zip_file_name)

                        try:
                            print("Additional files contain non-PDF types. Creating a ZIP file.")
                            with zipfile.ZipFile(output_file_path, 'w') as zipf:
                                print(f"Adding primary file: {primary_file_path}")
                                zipf.write(primary_file_path, os.path.basename(primary_file_path))
                                for file_path in additional_files:
                                    print(f"Adding additional file: {file_path}")
                                    zipf.write(file_path, os.path.basename(file_path))
                            print(f"ZIP file saved for mail_id {mail_id} as {output_file_path}")
                        except OSError as e:
                            if e.errno == 28:  # No space left on device
                                print(f"Error: Not enough space to create ZIP for mail_id {mail_id}.")
                            else:
                                raise'''
                    if all_pdfs:
                        #print(f"Merging primary file: {primary_file_path}")
                        merge_failed = False
                        files_to_merge = [primary_file_path] + additional_files
                        try:
                            merged_pdf = fitz.open()
                            for file_path in files_to_merge:
                                try:
                                    pdf = fitz.open(file_path)
                                    merged_pdf.insert_pdf(pdf)
                                except Exception as e:
                                    print(f"Error merging file {file_path}: {e}", flush=True)
                                    merge_failed = True
                                    break
                            if merge_failed:
                                # If any file failed, zip all files for this mail_id
                                zip_file_name = f"{reference_no}_{rev}.zip"
                                output_file_path = os.path.join(folder_path_output_final, zip_file_name)
                                try:
                                    with zipfile.ZipFile(output_file_path, 'w') as zipf:
                                        for file_path in files_to_merge:
                                            zipf.write(file_path, os.path.basename(file_path))
                                    print(f"Created ZIP for all files (due to merge failure) for mail_id {mail_id}: {output_file_path}", flush=True)
                                except Exception as zip_err:
                                    print(f"Error creating ZIP for mail_id {mail_id}: {zip_err}", flush=True)
                            else:
                                # All files merged successfully
                                merged_pdf.save(output_file_path.replace(".zip", ".pdf"))
                                merged_pdf.close()
                                print(f"Saved merged PDF for mail_id {mail_id} as {output_file_path.replace('.zip', '.pdf')}")
                        except Exception as e:
                            print(f"Error during PDF merging: {e}", flush=True)
                    else:
                        # If any file is not a PDF, zip all files
                        zip_file_name = f"{reference_no}_{rev}.zip"
                        output_file_path = os.path.join(folder_path_output_final, zip_file_name)
                        try:
                            with zipfile.ZipFile(output_file_path, 'w') as zipf:
                                zipf.write(primary_file_path, os.path.basename(primary_file_path))
                                for file_path in additional_files:
                                    zipf.write(file_path, os.path.basename(file_path))
                            print(f"ZIP file saved for mail_id {mail_id} as {output_file_path}", flush=True)
                        except OSError as e:
                            if e.errno == 28:
                                print(f"Error: Not enough space to create ZIP for mail_id {mail_id}.", flush=True)
                            else:
                                raise

                elif primary_file_path and not additional_files:
                    #print(f"Saving primary file directly: {primary_file_path}")
                    shutil.copyfile(primary_file_path, output_file_path.replace(".zip", ".pdf"))
                    print(f"Primary file saved as {output_file_path.replace('.zip', '.pdf')} without merging additional files.")

                else:
                    print(f"No primary file found for mail_id {mail_id}")

            except Exception as e:
                print(f"Error processing mail_id {mail_id}: {e}")

    # Example usage
    #folder_path = r"D:\API_files_download_govind\attachments"   

        # Example usage
    #folder_path = r"Downloads\attachments"    #r"W:\5-QA-QC\Rehana Riyaz\attachments"    "D:\API_files_download_govind\attachments" 

    # Example usage
    if search_results is not None and len(search_results) != 0:

        folder_path = save_directory
    

        folder_path_output_final = rfisubmissionfolderpath  #r"Z:\Shared\Wynn-DATA\3-DOCUMENT CONTROL\02. Submittals\Request for Information\Submitted"    #r"W:\3-DOCUMENT CONTROL\02. Submittals\Request for Information\Submitted"   #r"D:\API_files_download_govind\attachments"
        
        
        merge_pdfs_by_mail_id(folder_path, attachments_by_mail_id,folder_path_output_final)



        # Call this function after your processing is done
        clean_directory(save_directory)
    
    # Save PDF status to Excel file (if any PDFs were processed)
    if pdf_status_list:
        try:
            pdf_status_df = pd.DataFrame(pdf_status_list)
            # Use user_date if available, otherwise use current date
            #date_for_filename = user_date if 'user_date' in locals() else datetime.now().strftime("%Y%m%d")
            excel_filename = f"PDF_Save_Status_Submission.xlsx"
            # Save to output directory instead of save_directory since it gets cleaned
            output_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")
            os.makedirs(output_dir, exist_ok=True)
            excel_path = os.path.join(output_dir, excel_filename)
            
            # Create Excel writer with formatting
            with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
                # Write main data
                pdf_status_df.to_excel(writer, sheet_name='PDF_Save_Status', index=False)
                
                # Create summary sheet
                success_count = len([s for s in pdf_status_list if s['Status'] == 'Success'])
                failure_count = len([s for s in pdf_status_list if s['Status'] == 'Failure'])
                #total_size_mb = sum([s['File_Size_KB'] for s in pdf_status_list]) / 1024
                
                summary_data = {
                    'Metric': ['Total PDFs Processed', 'Successful Saves', 'Failed Saves'],
                    'Value': [len(pdf_status_list), success_count, failure_count]
                }
                summary_df = pd.DataFrame(summary_data)
                summary_df.to_excel(writer, sheet_name='Summary', index=False)
            
            print(f"PDF save status saved to Excel: {excel_path}", flush=True)
            print(f"PDF Save Summary - Success: {success_count}, Failure: {failure_count}, Success Rate: {round((success_count/len(pdf_status_list))*100, 2) if len(pdf_status_list) > 0 else 0}%", flush=True)
            
        except Exception as e:
            print(f"Error saving PDF status to Excel: {e}", flush=True)
    else:
        print("No PDF status data to save to Excel.", flush=True)
        # ...existing code...






if __name__ == "__main__":
    
    if len(sys.argv) > 1:
        date = sys.argv[1]
        
        main(date)
        

    else:
        print("No date provided.")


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
    receiver_emails = ["manair@alec.ae","aanuraj@alec.ae"]
    subject = f"{date} -2.Status Submission RFI - Summary Report"

    # HTML content for the email body
    body = """<html>
    <body>
    <p>Dear Team,<br><br>
    Please find attached the log report for Status Submission RFI.<br><br>
    Best regards,<br>
    Rehana Riyaz
    </p>
    </body>
    </html>"""

    # Path to the CSV attachment
    attachment_path = f"{date}_print_output_log.txt"

    # Send the email
    send_email_outlook(sender_email, receiver_emails, subject, body, attachment_path)