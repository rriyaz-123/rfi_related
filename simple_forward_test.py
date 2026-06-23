import requests
import base64
from auth_config import auth_header
from xml.sax import saxutils

def forward_mail(mail_id, project_id, parent_mail_id, to_user_id, attachment_list, mail_subject="FW: Forwarded Mail", mail_body="", mail_form_fields_dict=None):
    """
    Forward a mail with attachments using the correct Aconex API structure
    
    Args:
        mail_id: The mail ID being forwarded
        project_id: The project ID
        parent_mail_id: The parent mail ID for attachment reference
        to_user_id: The recipient user ID
        attachment_list: List of tuples (file_name, base64_data)
        mail_subject: Subject of the forwarded mail
        mail_body: Body content of the mail
        mail_form_fields_dict: Dictionary of form fields
    """
    base_url = 'https://mea.aconex.com/api'
    boundary = "myboundary"
    mail_type_forward = "536873150"  # Forward mail type
    
    # Default form fields if none provided
    if mail_form_fields_dict is None:
        mail_form_fields_dict = {
            "Comments_multiLineText": "Forwarding mail with attachments"
        }
    
    # Generate mail_form_fields string
    mail_form_fields = "\n".join(
        f'<MailFormField identifier="{key}">{saxutils.escape(str(value)).replace(chr(10), "&#10;")}</MailFormField>'
        for key, value in mail_form_fields_dict.items()
    )
    
    # Escape mail body and subject for XML
    mail_body_escaped = saxutils.escape(mail_body) if mail_body else ""
    mail_subject_escaped = saxutils.escape(mail_subject)
    
    # Build the request body with correct structure
    if attachment_list:  # With attachments
        body = f"""--{boundary}
Content-Type: application/vnd.aconex.mail.v3+xml

<Mail>
<MailBody>{mail_body_escaped}</MailBody>
<MailSubject>{mail_subject_escaped}</MailSubject>
<MailTypeId>{mail_type_forward}</MailTypeId>
<RichMailText>true</RichMailText>
<TotalAttachmentCount>{len(attachment_list)}</TotalAttachmentCount>
<Attachments>
<MailAttachment>
<MailId>{parent_mail_id}</MailId>
<FromName>Mrs Rehana Riyaz</FromName>
<FromOrg>ALEC Engineering &amp; Contracting L.L.C</FromOrg>
<MailNo>ALE-INSPREC-000291</MailNo>
<SentDate>2025-10-19T09:16:25.998Z</SentDate>
<Subject>{mail_subject_escaped}</Subject>
</MailAttachment>
</Attachments>
<ToUserId>{to_user_id}</ToUserId>
<MailFormFields>
{mail_form_fields}
</MailFormFields>
</Mail>
"""

        # Add X-MailId boundary before file attachments
        body += f"""--{boundary}
X-MailId: {parent_mail_id}

"""

        # Add file attachments with proper structure
        for file_name, base64_data in attachment_list:
            body += f"""--{boundary}
Content-Disposition: form-data; name="file"; filename="{file_name}"
Content-Type: application/pdf
X-Filename: {file_name}

{base64_data}
"""

        body += f"""--{boundary}--
"""
    else:
        # No attachments structure
        body = f"""--{boundary}
Content-Type: application/vnd.aconex.mail.v3+xml

<Mail>
<MailBody>{mail_body_escaped}</MailBody>
<MailSubject>{mail_subject_escaped}</MailSubject>
<MailTypeId>{mail_type_forward}</MailTypeId>
<RichMailText>true</RichMailText>
<TotalAttachmentCount>0</TotalAttachmentCount>
<Attachments>
<MailAttachment>
<MailId>{parent_mail_id}</MailId>
<FromName>Mrs Rehana Riyaz</FromName>
<FromOrg>ALEC Engineering &amp; Contracting L.L.C</FromOrg>
<MailNo>ALE-INSPREC-000291</MailNo>
<SentDate>2025-10-19T09:16:25.998Z</SentDate>
<Subject>{mail_subject_escaped}</Subject>
</MailAttachment>
</Attachments>
<ToUserId>{to_user_id}</ToUserId>
<MailFormFields>
{mail_form_fields}
</MailFormFields>
</Mail>
"""
        
        # Add X-MailId boundary even when no file attachments
        body += f"""--{boundary}
X-MailId: {parent_mail_id}

"""
        
        body += f"""--{boundary}--
"""

    # Correct headers using auth_header from config
    headers = {
        'Authorization': auth_header,
        'X-Application-Key': '9fb16d23-0182-48a5-bd14-5160c97691b0',
        'Content-Type': f'multipart/mixed; boundary={boundary}'
    }
    
    # Correct API URL for forwarding
    url_forward = f'{base_url}/projects/{project_id}/mail/{mail_id}/forward'

    print("======= Sending Mail Forward Request =======")
    print(f"URL: {url_forward}")
    print(f"Headers: {headers}")
    print("Body (first 500 chars):", body[:500])

    try:
        # Send the POST request
        response = requests.post(url_forward, headers=headers, data=body.encode('utf-8'))
        
        print("\n======= Response =======")
        print(f"Status Code: {response.status_code}")
        print(f"Response: {response.text}")
        
        response.raise_for_status()
        print("Successfully forwarded mail!")
        return True
        
    except requests.exceptions.HTTPError as http_err:
        print(f"HTTP error occurred: {http_err}")
        print(f"Response Status Code: {response.status_code}")
        print(f"Response Content: {response.text}")
        return False
        
    except requests.exceptions.RequestException as err:
        print(f"Request error occurred: {err}")
        return False
        
    except Exception as e:
        print(f"Unexpected error occurred: {e}")
        return False


# Example usage
if __name__ == "__main__":
    # Load configuration
    import json
    import os
    
    def load_config(path="config_rfi.json"):
        with open(path, 'r') as f:
            return json.load(f)
    
    config = load_config()
    project_id = config['project_id']
    
    # Example parameters
    mail_id = "1833654397"  # The mail being forwarded
    parent_mail_id = "1833654397"  # Parent mail for attachment reference
    to_user_id = "1745023620"  # Recipient user ID
    
    # Example mail form fields
    mail_form_fields = {
        "Reference_No_textBox": "REF-001",
        "Revision_textBox": "Rev A",
        "Comments_multiLineText": "Forwarding mail with attachments"
    }
    
    # List of attachments (name, base64 data)
    # For real use, you would load actual base64 content from files
    attachments = [
        ("WYNN-ALE-ST-MAS-00013.pdf", "JVBERi0xLjQNCiXi48...")  # truncated base64
    ]
    
    # Forward the mail
    success = forward_mail(
        mail_id=mail_id,
        project_id=project_id,
        parent_mail_id=parent_mail_id,
        to_user_id=to_user_id,
        attachment_list=attachments,
        mail_subject="FW: Test Forward Mail",
        mail_body="This is a test forward mail with attachments.",
        mail_form_fields_dict=mail_form_fields
    )
    
    if success:
        print("Mail forwarded successfully!")
    else:
        print("Failed to forward mail.")
