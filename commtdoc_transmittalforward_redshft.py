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
import os
import glob
from auth_config import auth_header

import json
import redshift_connector
from datetime import datetime
def main(date=None):
    import pandas as pd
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
    
    
    if date:
         # Convert from 'YYYYMMDD' to 'DD-MM-YYYY'
        date = datetime.strptime(date,  "%d-%m-%Y").strftime("%Y-%m-%d")
        print(f"Formatted date: {date}")  #

    latest_mail_by_thread = {}

    # Parse ISO format date
    def parse_sent_date(date_str):
        try:
            return datetime.strptime(date_str, "%Y-%m-%dT%H:%M:%S.%fZ")
        except ValueError:
            return datetime.min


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

    
    def redshift_workflow_pull():
        

        # Redshift credentials
        host = 'alec-analytics-dev-redshift-cluster.cpjlq3oucrts.me-central-1.redshift.amazonaws.com'
        port = 5439  # Default Redshift port
        dbname = 'alec-analytics-dev-edw'
        user = 'aconex_admin_user'
        password = 'Zx2$Sq1M'

        # Your SQL query
        '''query = f"""select 
        project_id , document_type , tracking_id , resp_document_id as document_id , revision , document_number , resp_document_status as document_status , 
        workflow_number , resp_mail_id as mail_id , resp_mail_no  as mail_no ,
        date_in , originator , discipline , package , work_package 
        from aconex_transformation_mea.vw_cmn_workflow_submitted
        where project_id ='1744832957' 
        and resp_document_status IN ('Approved', 'Approved with Comments', 'Revise & Re-Submit')
        and originator!= 'ALEC Engineering and Contracting LLC'
        and CAST(date_completed AS DATE) = '{date}';"""'''

        query = f"""select

        ws.project_id , ws.document_type , ws.tracking_id , ws.resp_document_id as document_id , ws.revision , ws.document_number , ws.resp_document_status as document_status ,

        ws.workflow_number , ws.resp_mail_id as mail_id , ws.resp_mail_no  as mail_no ,

		ws.date_in , ws.originator , ws.discipline , ws.package , ws.work_package, wi.user_name as initiator, wi.organization_name as initiator_organization

        from aconex_transformation_mea.vw_cmn_workflow_submitted ws

        	left outer join aconex_transformation_mea.vw_workflow_initiators wi

        		on wi.project_id = ws.project_id and wi.workflow_number = ws.workflow_number 

        where ws.project_id ='1744832957'

        and ws.resp_document_status IN ('Approved', 'Approved with Comments', 'Revise & Re-Submit','No Comments')

        AND originator NOT IN ('ALEC Engineering & Contracting L.L.C','ALEC Engineering and Contracting LLC')
        and CAST(date_completed AS DATE) = '{date}';"""       
        
        #and originator!= 'ALEMCO'
        #AND CAST(date_completed AS DATE) = '2025-07-18';'''
        #and date_completed >= '2025-07-22T00:00:00.000Z' and date_completed < '2025-07-23T00:00:00.000Z';'''
        conn= None
        # Connect to Redshift                             and date_completed >= '2025-07-15T00:00:00.000Z' and date_completed < '2025-07-16T00:00:00.000Z';'''
        try:
            conn = redshift_connector.connect(
                host=host,
                port=port,
                database=dbname,
                user=user,
                password=password
            )
            
            # Load query result into a pandas DataFrame
            df = pd.read_sql_query(query, conn)
            print(df)
            # Convert all timezone-aware datetimes to timezone-unaware (naive)
            for col in df.select_dtypes(include=['datetimetz']).columns:
                df[col] = df[col].dt.tz_localize(None)

            #excel_path = "redshift_output.xlsx"
            #df.to_excel(excel_path, index=False)
            #print(f"data saved to: {excel_path}")
        except Exception as e:
            print("Error:", e)

        finally:
            if conn:
                conn.close()
        return df


    # Step 1: Load mail data (mail_id + originator)
    #df_mail = pd.read_excel('redshift_output.xlsx')[['mail_id', 'originator']].dropna()






    df_mail = redshift_workflow_pull()
    if not df_mail.empty:
        df_mail['mail_id'] = df_mail['mail_id'].astype(str)
        df_mail = df_mail.drop_duplicates(subset='mail_id')

        # Step 2: Load directory mapping from Book1.xlsx
        
        #df_dirs = pd.read_excel('orginator_directorylist.xlsx')[['originator', 'directoryname']].dropna()
        

        base_dir = os.path.dirname(os.path.abspath(__file__))
        excel_path = os.path.join(base_dir, "orginator_directorylist.xlsx")

        df_dirs = pd.read_excel(excel_path)[['originator', 'directoryname']].dropna()


        # Optional: normalize originator format for consistency
        df_mail['originator'] = df_mail['originator'].str.strip().str.upper()
        df_dirs['originator'] = df_dirs['originator'].str.strip().str.upper()

        # Step 3: Merge the two on originator
        df_merged = pd.merge(df_mail, df_dirs, on='originator', how='left')  # left join to keep all mail_ids








        # Ensure the directory exists
        #os.makedirs(save_directory, exist_ok=True)
        # Define the base URL and the specific endpoint
        base_url = 'https://mea.aconex.com/api'  # Replace with your actual base URL
        project_id = '1744832957'  # Replace with your actual project ID   wynn -1744832957  demo-1744832155

        headers1 = {
            'Authorization': auth_header,  # Replace with your actual credentials
            'X-Application-Key': '9fb16d23-0182-48a5-bd14-5160c97691b0',  # Replace with your actual application key
            'Accept':'application/vnd.aconex.mail.v2+xml'
        }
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
                mail_id = row['mail_id']
                originator = row['originator']
                directoryname = row['directoryname'] if pd.notna(row['directoryname']) else "NOT FOUND"

                print(f"Processing {i} of {total} mail_id: {mail_id}, originator: {originator}, directory: {directoryname}", flush=True)

                if mail_id in processed_ids:
                    print(f"Skipping duplicate mail_id: {mail_id}", flush=True)
                    continue  # Skip if already processed

                processed_ids.add(mail_id)


                counter += 1  # Increment the counter for each mail being processed
                print(f"{counter} mail{' is' if counter == 1 else 's are'} processing.",flush=True)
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
        import pandas as pd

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
    subject = "Log Status-- COMMENTED DOCUMENT TRANSMITTAL forward to subcons - Summary Report"

    # HTML content for the email body
    body = """<html>
    <body>
    <p>Dear Team,<br><br>
    Please find attached the log report for the mail forwarding status.<br><br>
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