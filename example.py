import os
from pathlib import Path
from dotenv import load_dotenv
from SharepointUtils.sharepoint_operations import Sharepoint
from urllib3.exceptions import InsecureRequestWarning

import requests


# Suppress only the InsecureRequestWarning
requests.packages.urllib3.disable_warnings(InsecureRequestWarning)


if __name__ == '__main__':
    # Load environment variables from .env file
    load_dotenv('.env', override=True)

    # Retrieve SharePoint credentials from environment variables
    SHAREPOINT_URL = os.getenv('SHAREPOINT_URL')
    CLIENT_ID = os.getenv('CLIENT_ID')
    CLIENT_SECRET = os.getenv('CLIENT_SECRET')
    TENANT_ID = os.getenv('TENANT_ID')
    DOMAIN = os.getenv('DOMAIN')

    # Initialize the SharePoint client
    sharepoint = Sharepoint(
        domain=DOMAIN,
        tenant_id=TENANT_ID,
        client_id=CLIENT_ID,
        client_secret=CLIENT_SECRET,
        team_name='ArquiteturadeBancodedados-MIS'
    )

    # List files in the "General" folder
    file_names = sharepoint.list_file_names()
    print("Files in SharePoint folder:", file_names)

    # Download a file from SharePoint
    sharepoint.download_file(Path('./logo_rina.png'), 'General/logo_rina.png')

    # Upload a file to SharePoint
    sharepoint.upload_file(Path('teste.txt'), 'General')

    # Delete a file from SharePoint
    # Note: Do not use this operation if you plan to upload the same file in the same execution.
    # sharepoint.delete_file('General/teste.txt')

    # Upload large files to sharepoint
    sharepoint.upload_large_file(Path('./bkp_2024_11_28_120332.zip'), 'General')


    # Create folders on sharepoint
    sharepoint.create_folder('General/teste')

