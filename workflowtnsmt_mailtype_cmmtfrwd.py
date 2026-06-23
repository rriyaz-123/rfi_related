from urllib.parse import unquote



import os

import requests
import xml.etree.ElementTree as ET
import pandas as pd
from datetime import datetime

import time
import re

from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.edge.service import Service
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select
import win32com.client
from selenium import webdriver
from selenium.webdriver.edge.options import Options
import time
from selenium.common.exceptions import TimeoutException, ElementClickInterceptedException, StaleElementReferenceException
import sys


from auth_config import auth_header

import json



def clean_xml(xml_string):
    return re.sub(
        r'[^\x09\x0A\x0D\x20-\x7E\x85\xA0-\uD7FF\uE000-\uFFFD\u10000-\u10FFFF]',
        '',
        xml_string
    )

def safe_parse_xml(xml_string, context="general"):
    try:
        cleaned = clean_xml(xml_string)
        return ET.fromstring(cleaned)
    except ET.ParseError as e:
        # Save bad XML to a file for inspection
        bad_file = f"bad_response_{context}.xml"
        with open(bad_file, "w", encoding="utf-8") as f:
            f.write(xml_string)
        print(f"XML Parse Error in {context}: {e}. Saved raw response to {bad_file}", flush=True)
        return None

def main(date=None):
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
    username = config['username_selenium']
    password = config['password_selenium']
    login_name= config['username']

       # Normalize date: accept dd-mm-yyyy or yyyymmdd
    if date:
        date_text = str(date).strip()
        try:
            if "-" in date_text:
                date = datetime.strptime(date_text, "%d-%m-%Y").strftime("%Y%m%d")
            elif len(date_text) == 8 and date_text.isdigit():
                date = date_text  # already yyyymmdd
            else:
                raise ValueError
        except ValueError:
            print("Invalid date format. Use dd-mm-yyyy or yyyymmdd.", flush=True)
            return
        print(f"Formatted date for search: {date}",flush=True)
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
    commenteddoc_corrtype_id = config['commenteddoc_corrtype']
    username = config['username_selenium']
    password = config['password_selenium']
    login_name= config['username']
# Define the folder to save the downloaded file
# Define the download folder
    log_file = open("downlaod_commnted.txt", "w", encoding="utf-8")
    def log_and_print(msg):
        print(msg, flush=True)
        log_file.write(msg + "\n")
        log_file.flush()
    download_folder = 'downloaded_files'  # Replace with your desired folder path
    os.makedirs(download_folder, exist_ok=True)
    # Function to fetch metadata for a specific document and append it to the list
    def fetch_metadata(base_url, project_id, document_id_list, headers):
        all_metadata = []
        for document_id in document_id_list:
            url1 = f"{base_url}/projects/{project_id}/register/{document_id}/metadata"
            try:
                response = requests.get(url1, headers=headers)
                response.raise_for_status()
                xml_response = response.text

                # Only use safe_parse_xml (no direct ET.fromstring)
                root = safe_parse_xml(xml_response, context=f"metadata_{document_id}")
                if root is None:
                    continue  # skip this document, don't crash

                metadata_dict = parse_xml_to_dict(root)
                all_metadata.append(metadata_dict)

            except requests.exceptions.RequestException as e:
                print(f" Request failed for document ID {document_id}: {e}", flush=True)

        return all_metadata  #  always return list, even if empty



    # Function to parse XML into a dictionary
    def parse_xml_to_dict(element):
        parsed_dict = {}
        for child in element:
            if child.tag.startswith('Attribute') and child.find('AttributeTypeNames') is not None:
                attribute_values = [grandchild.text for grandchild in child.find('AttributeTypeNames') if grandchild.text]
                parsed_dict[child.tag] = ', '.join(attribute_values)
            else:
                if len(child):
                    parsed_dict[child.tag] = parse_xml_to_dict(child)
                else:
                    parsed_dict[child.tag] = child.text or ''
        return parsed_dict


    # Define the base URL and the specific endpoint
    base_url = 'https://mea.aconex.com/api'  # Replace with your actual base URL
    #project_id = '1744832155'  # Replace with your actual project ID
    #project_id = '1744832957'  #wynn  1744832155 demo
    project_id='1744832957'  #wynn  1744832155 demo
    #runtime_log_path = "runtime_log.txt"
    all_metadata = []
    # List to hold metadata for all documents
    all_diffdata = []



    headers = {
        'Authorization': auth_header,  # Replace with your actual credentials
        'X-Application-Key': '9fb16d23-0182-48a5-bd14-5160c97691b0',  # Replace with your actual application key
        'Accept-Encoding': 'chunked',

        'Content-Type': 'application/json'
    }

    #print(search_query)
    # Define URL and search parameters
    url = f'{base_url}/projects/{project_id}/mail' 


    search_query = f"sentdate:{date} AND corrtypeid:{commenteddoc_corrtype_id} AND fromtradingname:'Dewan Architects and Engineers'"

    search_params = {
        "mail_box": "inbox",
        "return_fields": "closedoutdetails,tostatusid,mailRecipients,fromUserDetails,subject,attribute,docno,reasonforissueid,corrtypeid,sentdate,secondaryattribute,attachedDocumentCount",
        "search_type": "NUMBER_LIMITED",
        "search_query": search_query,
        "sort_field": "sentdate",
    }

        








    # Send the GET request
    try:
        response = requests.get(url, headers=headers, params=search_params)
        response.raise_for_status()  # Raise an exception for HTTP errors (4xx or 5xx)
    # ...existing code...
        # ...existing code...
        # ...existing code...
        if response.status_code == 200:
            # Parse the XML response
            xml_response = clean_xml(response.text)
            root = ET.fromstring(xml_response)
            root = safe_parse_xml(xml_response, context="fetch_metadata")
            if root is None:
                return []  # or skip gracefully

            mail_items = []
            metadata_items = []  # List to hold metadata for each mail

            mails = root.find('SearchResults').findall('Mail')
            total_mails = len(mails)

            # ...existing code...
            metadata_items = []  # List to hold metadata for each mail
            # ...existing code...
            all_mail_metadata = []  # Collect all metadata for all mails

            for idx, mail in enumerate(mails, start=1):
                mail_id = mail.get('MailId')
                print(f"Mail {idx} processing out of {total_mails} | MailId: {mail_id}",flush=True)

                meta_url = f'{base_url}/projects/{project_id}/mail/{mail_id}'
                try:
                    meta_response = requests.get(meta_url, headers=headers)
                    meta_response.raise_for_status()
                    root = safe_parse_xml(meta_response.text, mail_id)
                    if root is None:
                        continue  # skip this mail, don’t crash the whole script
                    meta_xml_response = meta_response.text
                    meta_root = ET.fromstring(meta_xml_response)

                    # Extract main mail info
                    mail_info = {k: v for k, v in meta_root.attrib.items()}
                    for child in meta_root:
                        if child.tag not in ['Attachments', 'ToUsers', 'FromUserDetails']:
                            mail_info[child.tag] = child.text

                    # Extract RegisteredAs IDs from attachments
                    registered_as_list = []
                    attachments_root = meta_root.find('Attachments')
                    if attachments_root is not None:
                        first_registered_as = None
                        for att in attachments_root.findall('RegisteredDocumentAttachment'):
                            att_dict = {k: v for k, v in att.attrib.items()}
                            for att_child in att:
                                att_dict[att_child.tag] = att_child.text
                            if 'RegisteredAs' in att_dict:
                                first_registered_as = att_dict['RegisteredAs']
                                break  # Stop after the first found
                        if first_registered_as:
                            registered_as_list.append(first_registered_as)
                            #print(f"Found RegisteredAs IDs for MailId {mail_id}: {registered_as_list}")
                    # Fetch metadata for these document IDs
                    if registered_as_list:
                        metadata_list = fetch_metadata(base_url, project_id, registered_as_list, headers)
                        for meta in metadata_list:
                            meta['MailId'] = mail_id  # Add MailId to each metadata dict
                            all_mail_metadata.append(meta)
                        #all_mail_metadata.extend(metadata_list)
                        metadata_list.clear()  # Clear for next mail

                    # Save mail info for summary
                    metadata_items.append(mail_info)

                except requests.exceptions.RequestException as e:
                    print(f"Metadata error for MailId {mail_id}: {e}",flush=True)
            


            # After the mail loop, save all metadata to one Excel file
            df_mail = pd.DataFrame(all_mail_metadata)
            #print(df_mail["Discipline"].unique())
            if "Discipline" in df_mail.columns:
                df_mail = df_mail[~df_mail["Discipline"].str.strip().str.lower().eq("alec engineering and contracting llc")]
            else:
                print("'Discipline' column missing in df_mail, skipping filter")
            if "DocumentStatus" in df_mail.columns:
                df_mail = df_mail[~df_mail["DocumentStatus"].str.strip().str.lower().eq("qa rejected")]
            else:
                print("'DocumentStatus' column missing in df_mail, skipping filter")

            df_mail.to_excel("all_mail_document_metadata.xlsx", index=False)
            print("All mail document metadata saved to all_mail_document_metadata.xlsx")
            # Call download_file once for all documents
            
    
    except requests.exceptions.RequestException as e:
        print(f"An error occurred: {e}")


#end of fetching metadata function





    if not df_mail.empty:
        df_mail['MailId'] = df_mail['MailId'].astype(str)
        #df_mail = df_mail.drop_duplicates(subset='mail_id')

        # Step 2: Load directory mapping from Book1.xlsx
        
        #df_dirs = pd.read_excel('orginator_directorylist.xlsx')[['originator', 'directoryname']].dropna()
        

        #base_dir = os.path.dirname(os.path.abspath(__file__))
        excel_path = r"Z:\Shared\Wynn-DATA\5-QA-QC\Rehana Riyaz\orginator_directorylist.xlsx"

        df_dirs = pd.read_excel(excel_path)[['originator', 'directoryname']].dropna()


        # Optional: normalize originator format for consistency
        df_mail['Discipline'] = df_mail['Discipline'].str.strip().str.upper()
        df_dirs['originator'] = df_dirs['originator'].str.strip().str.upper()

        # Step 3: Merge the two on originator
        df_merged = pd.merge(
            df_mail,
            df_dirs,
            left_on='Discipline',
            right_on='originator',
            how='left'   # keep all rows from df_mail
        )







        # Ensure the directory exists
        #os.makedirs(save_directory, exist_ok=True)

        # Define URL and search parameters
        url = f'{base_url}/projects/{project_id}/mail'






        #########################Selenium WebDriver Code to Login and Download PDFs#######################################################################################

        success_count = 0
        failed_count = 0

        

        options = Options()
        options.add_argument("--disable-tracking-prevention")
        options.add_argument("--headless")  # Run in headless mode
        options.add_argument("--log-level=3")  # Suppress most browser logs
        options.add_argument("--ignore-certificate-errors")  # Ignore SSL warnings
        #driver = webdriver.Edge(options=options)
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
        mail_status_log = []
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
            time.sleep(10)  # Wait for login to complete
            print("Login successful!",flush=True)

            # Step 2: Wait for and click the Navigation Menu safely
            try:
                for attempt in range(2):  # Try twice in case of stale reference
                    try:
                        navigation_menu_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//button[@aria-label="Navigation Menu"]')))
                        navigation_menu_button.click()
                        print("Navigation menu opened!", flush=True)
                        break
                    except StaleElementReferenceException:
                        print("Stale element encountered. Retrying...", flush=True)
                        time.sleep(5)
            except Exception as e:
                print(f"An error occurred while clicking the Navigation Menu: {e}", flush=True)
                raise
            

            # Step 3: Click "Applications"
            applications_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//span[contains(@class, "oj-gbu-comp-nav-list-label") and contains(text(), "Applications")]')))
            applications_button.click()
            print("Applications section clicked!",flush=True)

            # Step 4: Select "rriyaz - ALEC Engineering & Contracting L.L.C"
            xpath_expression = f'//span[@slot="secondary" and contains(text(), "{login_name} - ALEC Engineering & Contracting L.L.C")]'
            user_option = wait.until(EC.element_to_be_clickable((By.XPATH, xpath_expression)))
            user_option.click()
            print("Selected ",login_name,"- ALEC Engineering & Contracting L.L.C!",flush=True)

            # Save cookies
            cookies = driver.get_cookies()
            time.sleep(5)  # Wait for the page to load completely

            # Navigate to the second URL
            for cookie in cookies:
                driver.add_cookie(cookie)
            #for mail_id in mailid:
            processed_ids = set()
            # Log status for each mail
            
            total = len(df_merged)
            # Example usage
            # Step 4: Iterate and process
            for i, (_, row) in enumerate(df_merged.iterrows(), start=1):
                mail_id = row['MailId']
                originator = row['Discipline']
                directoryname = row['directoryname'] if pd.notna(row['directoryname']) else "NOT FOUND"

                print(f"Processing {i} of {total} mail_id: {mail_id}, originator: {originator}, directory: {directoryname}", flush=True)

                if mail_id in processed_ids:
                    print(f"Skipping duplicate mail_id: {mail_id}", flush=True)
                    continue  # Skip if already processed

                processed_ids.add(mail_id)


                counter += 1  # Increment the counter for each mail being processed
                #print(f"{counter} mail{' is' if counter == 1 else 's are'} processing.",flush=True)
                #print(f"MailId: {metadata['MailId']}, MailNo: {metadata['MailNo']}, SentDate: {metadata['SentDate']}")
                
                # Construct the URL for the current mail ID
                url = f"https://mea.aconex.com/rsrc/20250521.1518/en_AU_DOC/mail/view/index.html#/1744832957/{mail_id}"
                
                
            

                
                print(f"Navigating to: {url}",flush=True)
                driver.get(url)
                # Wait for the page to load completely
                time.sleep(3)

                status = "Success"
                try:
                    # Step: Click the "Forward" button
                    forward_button = WebDriverWait(driver, 20).until(
                        EC.element_to_be_clickable((By.XPATH, '//button[@data-automation-id="mailNavBar-btnForward" and contains(text(), "Forward")]'))
                    )
                    forward_button.click()
                    print("Forward button clicked!", flush=True)

                    # Locate the <select> element
                    select_element = driver.find_element(By.ID, "Correspondence_correspondenceReasonID")
                    dropdown = Select(select_element)
                    dropdown.select_by_value("4")
                    print("Selected 'Issued for Information' from dropdown!", flush=True)
                    time.sleep(3)

                    # Wait for the dropdown to appear
                    project_select = WebDriverWait(driver, 15).until(
                        EC.presence_of_element_located((By.ID, "_mailForm_Project_singleSelect"))
                    )

                    # Wait until the required option actually appears inside the dropdown
                    WebDriverWait(driver, 15).until(
                        lambda d: "Wynn Al Marjan Plot" in [o.text.strip() for o in Select(project_select).options]
                    )

                    # Now safely select the option
                    dropdown = Select(project_select)
                    dropdown.select_by_visible_text("Wynn Al Marjan Plot")
                    print("Selected 'Wynn Al Marjan Plot' from the project dropdown!", flush=True)


                    # Locate the textarea inside the div
                    textarea = driver.find_element(By.NAME, "_mailForm_Description_multiLineText")
                    textarea.clear()
                    textarea.send_keys("FYA")
                    print("Entered 'FYI' into the description field!", flush=True)
                    time.sleep(3)

                    recipient_id = directoryname
                    try:
                        to_field = wait.until(EC.presence_of_element_located((By.ID, "SPEED_ADDRESS_TO")))
                        to_field.clear()
                        to_field.send_keys(recipient_id)
                        to_field.send_keys(Keys.ENTER)
                        group_xpath = f'//a[contains(@onclick, "addGroupById") and normalize-space(text())="{recipient_id}"]'
                        group_link = wait.until(EC.element_to_be_clickable((By.XPATH, group_xpath)))
                        group_link.click()
                        print(f"Selected group recipient: {recipient_id}", flush=True)
                    except Exception as e:
                        print(f"Error selecting group recipient '{recipient_id}': {e}", flush=True)
                        status = f"Failed: Recipient selection error: {e}"
                        raise
                    time.sleep(5)

                    try:
                        current_url = driver.current_url
                        send_button = WebDriverWait(driver, 15).until(
                            EC.element_to_be_clickable((By.ID, "btnSend"))
                        )
                        driver.execute_script("arguments[0].scrollIntoView(true);", send_button)
                        time.sleep(1)
                        try:
                            send_button.click()
                            print("Send button clicked!", flush=True)
                        except ElementClickInterceptedException:
                            print("Send button was not clickable due to an overlay or modal.", flush=True)
                            status = "Failed: Send button not clickable"
                            raise
                        WebDriverWait(driver, 20).until(EC.url_changes(current_url))
                        print("Redirected successfully after sending mail.", flush=True)
                    except TimeoutException:
                        print("Send button was not clickable or the page did not redirect in time.", flush=True)
                        status = "Failed: Send button timeout or no redirect"
                    except Exception as e:
                        print(f"An unexpected error occurred: {e}", flush=True)
                        status = f"Failed: Unexpected error: {e}"
                except Exception as e:
                    print(f"Mail processing failed for mail_id {mail_id}: {e}", flush=True)
                    status = f"Failed: {e}"

                mail_status_log.append({
                    "mail_id": mail_id,
                    "originator": originator,
                    "directory": directoryname,
                    "status": status
                })
        except Exception as e:
            print(f"An error occurred: {e}")

        finally:
            # Close the browser
            driver.quit()

            # Print summary log
            print("\nMail Status Summary:")
            for entry in mail_status_log:
                print(f"Mail ID: {entry['mail_id']}, Originator: {entry['originator']}, Directory: {entry['directory']}, Status: {entry['status']}")
                if entry['status'].lower() == 'success':
                    success_count += 1
                else:
                    failed_count += 1
        

        # Convert the list of dicts to a DataFrame
        df_log = pd.DataFrame(mail_status_log)

        # Count success and failed entries
        success_count = df_log[df_log['status'].str.lower() == 'success'].shape[0]
        failed_count = df_log.shape[0] - success_count

        # Append summary rows to the DataFrame
        summary_df = pd.DataFrame([
            {'mail_id': '', 'originator': '', 'directory': '', 'status': f'Total Success: {success_count}'},
            {'mail_id': '', 'originator': '', 'directory': '', 'status': f'Total Failed: {failed_count}'}
        ])

        df_log = pd.concat([df_log, summary_df], ignore_index=True)

    else:
        print("No data found in df_mail. Skipping further processing.")



# ...existing code...
    if not df_mail.empty:
    # Proceed with processing
        # Save to the user's Documents folder
        csv_filename = f"{date}_CommentedDOC_mail_status_log.csv"
        documents_path = os.path.join(os.path.expanduser("~"), "Documents")
        csv_path = os.path.join(documents_path, csv_filename)

        df_log.to_csv(csv_path, index=False)
        print(f"Log saved to {csv_path}")
    else:
        print("No data found in df_mail. Skipping further processing.")
        # Save to the user's Documents folder
            # Create a minimal DataFrame with a message
            # Include the date in the log
        no_data_df = pd.DataFrame([
            {
                "Date": date,
                "Status": "No data found in df_mail"
            }
        ])
        
        # Save this to the same log path
        csv_filename = f"{date}_CommentedDOC_mail_status_log.csv"
        documents_path = os.path.join(os.path.expanduser("~"), "Documents")
        csv_path = os.path.join(documents_path, csv_filename)

        no_data_df.to_csv(csv_path, index=False)
        print(f"Log saved to {csv_path}")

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
        if csv_path:
            mail.Attachments.Add(csv_path)

        # Send the email
        mail.Send()
        print("Email sent successfully.")

    # Email details
    sender_email = "rriyaz@alec.ae"
    receiver_emails = ["jmundamkottil@alec.ae","GRamalingam@alec.ae","rriyaz@alec.ae","mmanju@alec.ae"]
    subject = "3.Log Status-- COMMENTED DOCUMENT TRANSMITTAL forward to subcons - Summary Report"

    # HTML content for the email body
    body = """<html>
    <body>
    <p>Dear Team,<br><br>
    Please find attached the log report for the commented mail forwarding status.<br><br>
    Best regards,<br>
    Rehana Riyaz
    </p>
    </body>
    </html>"""

    # Path to the CSV attachment
    attachment_path = f"{date}_CommentedDOC_mail_status_log.csv"

    # Send the email
    send_email_outlook(sender_email, receiver_emails, subject, body, attachment_path)



if __name__ == "__main__":

    if len(sys.argv) > 1:
        date = sys.argv[1]
        main(date)
    else:
        print("No date provided.")


''''if __name__ == "__main__":
    date = input("Enter date (yyyymmdd): ").strip()
    if date:
        main(date)
    else:
        print("No date entered.")'''