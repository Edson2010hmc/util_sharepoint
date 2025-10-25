# SharePoint Integration Module

This Python module provides utilities for interacting with Microsoft SharePoint. It allows users to perform key file operations, such as **listing**, **downloading**, **uploading**, **deleting files**, and **creating folders**. The module is easy to configure and integrates seamlessly with SharePoint using OAuth2 authentication.

OBS: **Read the file 'Guia de envio de arquivo automatizado para Sharepoint' to learn how to acquire the tokens**

---

## Features

- **File Operations**:
  - List files in a SharePoint folder.
  - Download files from SharePoint to a local directory.
  - Upload files (including support for large files) from a local directory to SharePoint.
  - Delete files from a SharePoint folder.
  - Create folders in SharePoint document libraries.
- **Authentication**: Uses OAuth2 for secure authentication with SharePoint.
- **Environment Configuration**: Supports `.env` files for managing sensitive credentials.
- **SSL Management**: Temporarily disables SSL verification and suppresses related warnings for SharePoint requests.

---

## Requirements

The module requires the following dependencies:

- `requests`
- `urllib3`
- `python-dotenv`
- `office365-rest-python-client`
- Python 3.8 or higher

To install the dependencies, run:

```bash
pip install -r requirements.txt
```

---

## Installation

1. **Clone the repository**:

   ```bash
   git clone https://codigo-externo.petrobras.com.br/mis-arquitetura-banco-de-dados/sharepoint-utils.git
   ```

2. **Navigate to the project directory**:

   ```bash
   cd sharepoint-utils
   ```

3. **Install the required dependencies**:

   ```bash
   pip install -r requirements.txt
   ```

4. **Configure environment variables**:

   Create a `.env` file in the root directory of your project and configure your SharePoint credentials. See the **Environment Variables** section for details.

---

## Environment Variables

The `.env` file is used to store sensitive information like SharePoint credentials. Below is an example of a `.env` file:

```
SHAREPOINT_URL=https://mycompany.sharepoint.com
CLIENT_ID=your-client-id
CLIENT_SECRET=your-client-secret
TENANT_ID=your-tenant-id
DOMAIN=mycompany.sharepoint.com
```

---

## Usage

Here’s how to use the module in your project:

### Example Script

Below is an example script demonstrating basic file operations using the module:

```python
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
    DOMAIN = os.getenv('DOMAIN')
    TENANT_ID = os.getenv('TENANT_ID')
    CLIENT_ID = os.getenv('CLIENT_ID')
    CLIENT_SECRET = os.getenv('CLIENT_SECRET')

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
    sharepoint.upload_file(Path('banco.sql'), 'General')

    # Delete a file from SharePoint
    sharepoint.delete_file('General/banco.sql')

    # Upload a large file to SharePoint
    sharepoint.upload_large_file(Path('./large_file.zip'), 'General')

    # Create a folder in SharePoint
    sharepoint.create_folder('General/new_folder')
```

---

## Methods Overview

### Initialization

To initialize the SharePoint client, provide the domain, tenant ID, client ID, client secret, and team name:

```python
sharepoint = Sharepoint(domain, tenant_id, client_id, client_secret, team_name)
```

### File Operations

- **List files in a folder**:
  ```python
  file_names = sharepoint.list_file_names(folder_name="General")
  print(file_names)
  ```

- **Download a file**:
  ```python
  sharepoint.download_file(Path('./local_file.png'), 'General/remote_file.png')
  ```

- **Upload a file**:
  ```python
  sharepoint.upload_file(Path('local_file.txt'), 'General/remote_file.txt')
  ```

- **Upload a large file**:
  ```python
  sharepoint.upload_large_file(Path('./large_file.zip'), 'General/large_file.zip')
  ```

- **Delete a file**:
  ```python
  sharepoint.delete_file('General/file_to_delete.txt')
  ```

- **Create a folder**:
  ```python
  sharepoint.create_folder('General/new_folder')
  ```

---

## Example Workflow

1. **List Files**: Retrieve and print the names of all files in the "General" folder.
2. **Download File**: Download a file named `logo_rina.png` from the "General" folder to the local directory.
3. **Upload File**: Upload a file named `banco.sql` from the local directory to the "General" folder.
4. **Delete File**: Delete the file `banco.sql` from the "General" folder.
5. **Upload Large File**: Upload a large file (`large_file.zip`) to the "General" folder.
6. **Create Folder**: Create a new folder named `new_folder` in the "General" folder.

---

## Testing

You can test the module by running the example script or integrating it into your application. Ensure you:

- Verify the connection to SharePoint using `test_sharepoint_connection`.
- Test all file operations and folder creation.

---

## Known Limitations

- The module disables SSL verification by default for SharePoint connections. Use caution when operating in production environments.

---

## Contributing

Contributions are welcome! If you have suggestions or improvements, please follow these steps:

1. Fork the repository.
2. Create a new branch for your feature or bug fix.
3. Make your changes and commit them.
4. Open a pull request.

---

## Acknowledgments

This module leverages the [`office365-rest-python-client`](https://github.com/vgrem/Office365-REST-Python-Client) library for interacting with SharePoint.