"""
Azure Blob Storage - List Files and Folders
This script lists all blobs (files) in an Azure Blob Storage container
using Service Principal authentication (Client ID, Client Secret, Tenant ID)
"""

from azure.storage.blob import BlobServiceClient
from azure.identity import ClientSecretCredential
import os
from typing import List, Dict
from dotenv import load_dotenv
import win32com.client as win32
# Load environment variables from .env file
load_dotenv()

import google.generativeai as genai
import json
import os

genai.configure(api_key=os.getenv("GEMINI_API_KEY"))

gemini_model = genai.GenerativeModel("gemini-2.5-flash")


def list_azure_blob_contents(
    client_id: str,
    client_secret: str,
    tenant_id: str,
    storage_account_name: str,
    container_name: str
) -> List[Dict]:
    """
    List all blobs in an Azure Blob Storage container using Service Principal authentication
    
    Args:
        client_id (str): Azure AD Application (Client) ID
        client_secret (str): Azure AD Application Client Secret
        tenant_id (str): Azure AD Tenant ID
        storage_account_name (str): Azure Storage Account name
        container_name (str): Container name in the storage account
    
    Returns:
        List[Dict]: List of dictionaries containing blob information
    """
    try:
        # Create credential object using Service Principal
        credential = ClientSecretCredential(
            tenant_id=tenant_id,
            client_id=client_id,
            client_secret=client_secret
        )
        
        # Create blob service client
        account_url = f"https://{storage_account_name}.blob.core.windows.net"
        blob_service_client = BlobServiceClient(
            account_url=account_url,
            credential=credential
        )
        
        # Get container client
        container_client = blob_service_client.get_container_client(container_name)
        
        # List all blobs in the container
        blobs_list = []
        blob_list = container_client.list_blobs()
        
        print(f"\nListing contents of container '{container_name}' in storage account '{storage_account_name}':")
        print("-" * 80)
        
        for blob in blob_list:
            blob_info = {
                'name': blob.name,
                'size': blob.size,
                'last_modified': blob.last_modified,
                'content_type': blob.content_settings.content_type if blob.content_settings else 'Unknown',
                'etag': blob.etag,
                'blob_type': blob.blob_type
            }
            blobs_list.append(blob_info)
            
            # Print blob information
            print(f"Name: {blob.name}")
            print(f"  Size: {blob.size} bytes")
            print(f"  Last Modified: {blob.last_modified}")
            print(f"  Content Type: {blob.content_settings.content_type if blob.content_settings else 'Unknown'}")
            print(f"  Blob Type: {blob.blob_type}")
            print("-" * 40)
        
        print(f"\nTotal blobs found: {len(blobs_list)}")
        return blobs_list
        
    except Exception as e:
        print(f"Error occurred: {str(e)}")
        return []

def list_blobs_by_prefix(
    client_id: str,
    client_secret: str,
    tenant_id: str,
    storage_account_name: str,
    container_name: str,
    prefix: str = ""
) -> List[Dict]:
    """
    List blobs with a specific prefix (useful for listing contents of a "folder")
    
    Args:
        client_id (str): Azure AD Application (Client) ID
        client_secret (str): Azure AD Application Client Secret
        tenant_id (str): Azure AD Tenant ID
        storage_account_name (str): Azure Storage Account name
        container_name (str): Container name in the storage account
        prefix (str): Prefix to filter blobs (e.g., "folder1/" to list contents of folder1)
    
    Returns:
        List[Dict]: List of dictionaries containing blob information
    """
    try:
        # Create credential object using Service Principal
        credential = ClientSecretCredential(
            tenant_id=tenant_id,
            client_id=client_id,
            client_secret=client_secret
        )
        
        # Create blob service client
        account_url = f"https://{storage_account_name}.blob.core.windows.net"
        blob_service_client = BlobServiceClient(
            account_url=account_url,
            credential=credential
        )
        
        # Get container client
        container_client = blob_service_client.get_container_client(container_name)
        
        # List blobs with prefix
        blobs_list = []
        blob_list = container_client.list_blobs(name_starts_with=prefix)
        
        print(f"\nListing contents with prefix '{prefix}' in container '{container_name}':")
        print("-" * 80)
        
        for blob in blob_list:
            blob_info = {
                'name': blob.name,
                'size': blob.size,
                'last_modified': blob.last_modified,
                'content_type': blob.content_settings.content_type if blob.content_settings else 'Unknown',
                'etag': blob.etag,
                'blob_type': blob.blob_type
            }
            blobs_list.append(blob_info)
            
            # Print blob information
            print(f"Name: {blob.name}")
            print(f"  Size: {blob.size} bytes")
            print(f"  Last Modified: {blob.last_modified}")
            print(f"  Content Type: {blob.content_settings.content_type if blob.content_settings else 'Unknown'}")
            print("-" * 40)
        
        print(f"\nTotal blobs found with prefix '{prefix}': {len(blobs_list)}")
        return blobs_list
        
    except Exception as e:
        print(f"Error occurred: {str(e)}")
        return []

def get_folder_structure(
    client_id: str,
    client_secret: str,
    tenant_id: str,
    storage_account_name: str,
    container_name: str
) -> Dict:
    """
    Get a hierarchical view of the blob storage (simulating folders)
    
    Args:
        client_id (str): Azure AD Application (Client) ID
        client_secret (str): Azure AD Application Client Secret
        tenant_id (str): Azure AD Tenant ID
        storage_account_name (str): Azure Storage Account name
        container_name (str): Container name in the storage account
    
    Returns:
        Dict: Hierarchical structure of blobs
    """
    try:
        # Create credential object using Service Principal
        credential = ClientSecretCredential(
            tenant_id=tenant_id,
            client_id=client_id,
            client_secret=client_secret
        )
        
        # Create blob service client
        account_url = f"https://{storage_account_name}.blob.core.windows.net"
        blob_service_client = BlobServiceClient(
            account_url=account_url,
            credential=credential
        )
        
        # Get container client
        container_client = blob_service_client.get_container_client(container_name)
        
        # Get all blobs and organize them in a hierarchical structure
        blob_list = container_client.list_blobs()
        folder_structure = {}
        
        for blob in blob_list:
            path_parts = blob.name.split('/')
            current_level = folder_structure
            
            # Navigate through the folder structure
            for i, part in enumerate(path_parts[:-1]):  # All parts except the last (filename)
                if part not in current_level:
                    current_level[part] = {}
                current_level = current_level[part]
            
            # Add the file to the current level
            if len(path_parts) > 1:
                current_level[path_parts[-1]] = {
                    'type': 'file',
                    'size': blob.size,
                    'last_modified': blob.last_modified
                }
            else:
                # File in root
                folder_structure[blob.name] = {
                    'type': 'file',
                    'size': blob.size,
                    'last_modified': blob.last_modified
                }
        
        return folder_structure
        
    except Exception as e:
        print(f"Error occurred: {str(e)}")
        return {}

def print_folder_structure(structure: Dict, indent: int = 0):
    """
    Print the folder structure in a tree-like format
    
    Args:
        structure (Dict): Folder structure dictionary
        indent (int): Current indentation level
    """
    for name, content in structure.items():
        print("  " * indent + f"├── {name}")
        if isinstance(content, dict) and 'type' in content and content['type'] == 'file':
            print("  " * (indent + 1) + f"    Size: {content['size']} bytes")
            print("  " * (indent + 1) + f"    Modified: {content['last_modified']}")
        elif isinstance(content, dict):
            print_folder_structure(content, indent + 1)

def read_blob_content(
    client_id: str,
    client_secret: str,
    tenant_id: str,
    storage_account_name: str,
    container_name: str,
    blob_name: str
) -> str:
    """
    Read the content of a specific blob
    
    Args:
        client_id (str): Azure AD Application (Client) ID
        client_secret (str): Azure AD Application Client Secret
        tenant_id (str): Azure AD Tenant ID
        storage_account_name (str): Azure Storage Account name
        container_name (str): Container name in the storage account
        blob_name (str): Name of the blob to read
    
    Returns:
        str: Content of the blob as string
    """
    try:
        # Create credential object using Service Principal
        credential = ClientSecretCredential(
            tenant_id=tenant_id,
            client_id=client_id,
            client_secret=client_secret
        )
        
        # Create blob service client
        account_url = f"https://{storage_account_name}.blob.core.windows.net"
        blob_service_client = BlobServiceClient(
            account_url=account_url,
            credential=credential
        )
        
        # Get blob client
        blob_client = blob_service_client.get_blob_client(
            container=container_name,
            blob=blob_name
        )
        
        # Download blob content
        blob_data = blob_client.download_blob()
        content = blob_data.readall()
        
        # Try to decode as text (assuming UTF-8)
        try:
            return content.decode('utf-8')
        except UnicodeDecodeError:
            # If it's not text, return the first 500 bytes as string representation
            return f"Binary content (first 500 bytes): {str(content[:500])}"
            
    except Exception as e:
        return f"Error reading blob '{blob_name}': {str(e)}"

def read_all_blobs_content(
    client_id: str,
    client_secret: str,
    tenant_id: str,
    storage_account_name: str,
    container_name: str,
    max_file_size: int = 1024 * 1024  # 1MB default limit
) -> Dict[str, str]:
    """
    Read content of all blobs in the container
    
    Args:
        client_id (str): Azure AD Application (Client) ID
        client_secret (str): Azure AD Application Client Secret
        tenant_id (str): Azure AD Tenant ID
        storage_account_name (str): Azure Storage Account name
        container_name (str): Container name in the storage account
        max_file_size (int): Maximum file size to read (in bytes)
    
    Returns:
        Dict[str, str]: Dictionary with blob names as keys and content as values
    """
    try:
        # Create credential object using Service Principal
        credential = ClientSecretCredential(
            tenant_id=tenant_id,
            client_id=client_id,
            client_secret=client_secret
        )
        
        # Create blob service client
        account_url = f"https://{storage_account_name}.blob.core.windows.net"
        blob_service_client = BlobServiceClient(
            account_url=account_url,
            credential=credential
        )
        
        # Get container client
        container_client = blob_service_client.get_container_client(container_name)
        
        # Get all blobs and read their content
        blob_contents = {}
        blob_list = container_client.list_blobs()
        
        print(f"\nReading content of all blobs in container '{container_name}':")
        print("-" * 80)
        
        for blob in blob_list:
            print(f"\nReading: {blob.name}")
            
            # Skip large files
            if blob.size > max_file_size:
                content = f"File too large to read ({blob.size} bytes > {max_file_size} bytes limit)"
                print(f"  Status: Skipped - {content}")
            else:
                content = read_blob_content(
                    client_id, client_secret, tenant_id,
                    storage_account_name, container_name, blob.name
                )
                print(f"  Status: Read successfully ({len(content)} characters)")
                
                # Show first 200 characters as preview
                if len(content) > 200:
                    print(f"  Preview: {content[:200]}...")
                else:
                    print(f"  Content: {content}")
            
            blob_contents[blob.name] = content
            print("-" * 40)
        
        print(f"\nTotal blobs processed: {len(blob_contents)}")
        return blob_contents
        
    except Exception as e:
        print(f"Error occurred while reading blobs: {str(e)}")
        return {}

# def download_blob_to_file(
#     client_id: str,
#     client_secret: str,
#     tenant_id: str,
#     storage_account_name: str,
#     container_name: str,
#     blob_name: str,
#     local_file_path: str
# ) -> bool:
#     """
#     Download a blob to a local file
    
#     Args:
#         client_id (str): Azure AD Application (Client) ID
#         client_secret (str): Azure AD Application Client Secret
#         tenant_id (str): Azure AD Tenant ID
#         storage_account_name (str): Azure Storage Account name
#         container_name (str): Container name in the storage account
#         blob_name (str): Name of the blob to download
#         local_file_path (str): Local path where to save the file
    
#     Returns:
#         bool: True if successful, False otherwise
#     """
#     try:
#         # Create credential object using Service Principal
#         credential = ClientSecretCredential(
#             tenant_id=tenant_id,
#             client_id=client_id,
#             client_secret=client_secret
#         )
        
#         # Create blob service client
#         account_url = f"https://{storage_account_name}.blob.core.windows.net"
#         blob_service_client = BlobServiceClient(
#             account_url=account_url,
#             credential=credential
#         )
        
#         # Get blob client
#         blob_client = blob_service_client.get_blob_client(
#             container=container_name,
#             blob=blob_name
#         )
        
        # Download blob to file
        # with open(local_file_path, "wb") as download_file:
        #     blob_data = blob_client.download_blob()
        #     download_file.write(blob_data.readall())
        
        # print(f"Successfully downloaded '{blob_name}' to '{local_file_path}'")
        return True
        
    # except Exception as e:
    #     print(f"Error downloading blob '{blob_name}': {str(e)}")
    #     return False
    

def build_prompt(file_name: str, file_content: str) -> str:
    return f"""
You are an enterprise code &  devops document analysis assistant.

Analyze the following file content and extract the details **strictly in JSON format**.

Rules:
- Do NOT add explanations
- Do NOT add markdown
- Return ONLY valid JSON
- If a value is missing, return null
- The summary should contain detailed analysis 

Required JSON schema:
{{
  "repo_name": string | null,
  "tool_name": string | null,
  "summary": string,
  "date": string | null
}}

File Name:
{file_name}

File Content:
{file_content}
"""





def extract_metadata_with_gemini(file_name: str, file_content: str) -> dict:
    try:
        response = gemini_model.generate_content(
            build_prompt(file_name, file_content)
        )

        # Gemini returns text → parse JSON
        return json.loads(response.text)

    except Exception as e:
        return {
            "repo_name": None,
            "tool_name": file_name,
            "summary": f"Extraction failed: {str(e)}",
            "date": None
        }





def process_all_blobs_with_gemini(blob_contents: dict) -> list:
    extracted_results = []

    for blob_name, content in blob_contents.items():
        print(f"🔍 Sending to Gemini: {blob_name}")

        # Skip binary or error content
        if content.startswith("Binary content") or content.startswith("Error"):
            continue

        metadata = extract_metadata_with_gemini(blob_name, content)

        extracted_results.append({
            "file_name": blob_name,
            "repo_name": metadata.get("repo_name"),
            "tool_name": metadata.get("tool_name"),
            "summary": metadata.get("summary"),
            "date": metadata.get("date")
        })

    return extracted_results



def build_email_body(results: list) -> str:
    rows = ""

    for r in results:
        rows += f"""
        <tr>
            <td>{r['file_name']}</td>
            <td>{r['repo_name'] or '-'}</td>
            <td>{r['tool_name']}</td>
            <td>{r['date'] or '-'}</td>
            <td>{r['summary']}</td>
        </tr>
        """

    return f"""
    <html>
    <body>
        <h2>Azure Blob Scan Report (Gemini 2.5 Flash)</h2>
        <table border="1" cellpadding="8" cellspacing="0" style="border-collapse:collapse;">
            <tr style="background-color:#f2f2f2;">
                <th>File Name</th>
                <th>Repo Name</th>
                <th>Tool Name</th>
                <th>Date</th>
                <th>Summary</th>
            </tr>
            {rows}
        </table>
        <br/>
        # <p><i>Auto-generated using Azure Blob Storage and Gemini AI</i></p>
    </body>
    </html>
    """


def send_outlook_email_win32(
    to_emails: list,
    subject: str,
    body_html: str,
    cc_emails: list = None,
    send: bool = True
):
    outlook = win32.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)  # Mail item

    mail.To = ";".join(to_emails)
    mail.Subject = subject
    mail.HTMLBody = body_html

    if cc_emails:
        mail.CC = ";".join(cc_emails)

    if send:
        mail.Send()
        print("✅ Email sent successfully")
    else:
        mail.Display()
        print("📝 Email opened for review")












def main():
    """
    Main function - Update these values with your Azure credentials and storage details
    """
    
    
    CLIENT_ID = os.getenv("AZURE_CLIENT_ID")
    CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET")
    TENANT_ID = os.getenv("AZURE_TENANT_ID")
    STORAGE_ACCOUNT_NAME = os.getenv("AZURE_STORAGE_ACCOUNT_NAME")
    CONTAINER_NAME = os.getenv("AZURE_CONTAINER_NAME")
    
    print("Azure Blob Storage - List Files and Folders")
    print("=" * 50)
    
    # Option 1: List all blobs in the container
    print("\n1. Listing all blobs in the container:")
    blobs = list_azure_blob_contents(
        CLIENT_ID, 
        CLIENT_SECRET, 
        TENANT_ID, 
        STORAGE_ACCOUNT_NAME, 
        CONTAINER_NAME
    )
    
    # Option 2: List blobs with a specific prefix (folder-like structure)
    print("\n2. Listing blobs with prefix 'documents/':")
    folder_blobs = list_blobs_by_prefix(
        CLIENT_ID, 
        CLIENT_SECRET, 
        TENANT_ID, 
        STORAGE_ACCOUNT_NAME, 
        CONTAINER_NAME,
        prefix="documents/"  # Change this to your desired folder prefix
    )
    
    # Option 3: Get hierarchical folder structure
    print("\n3. Hierarchical folder structure:")
    structure = get_folder_structure(
        CLIENT_ID, 
        CLIENT_SECRET, 
        TENANT_ID, 
        STORAGE_ACCOUNT_NAME, 
        CONTAINER_NAME
    )
    
    if structure:
        print(f"\nFolder structure for container '{CONTAINER_NAME}':")
        print_folder_structure(structure)
    
    # Option 4: Read content of all files in the container
    print("\n4. Reading content of all files:")
    blob_contents = read_all_blobs_content(
        CLIENT_ID, 
        CLIENT_SECRET, 
        TENANT_ID, 
        STORAGE_ACCOUNT_NAME, 
        CONTAINER_NAME,
        max_file_size=1024 * 1024  # 1MB limit
    )
    
    # Option 5: Read specific file content
    print("\n5. Reading specific file content (example):")
    if blobs:  # If we have any blobs from the first listing
        first_blob_name = blobs[0]['name']
        print(f"Reading content of '{first_blob_name}':")
        content = read_blob_content(
            CLIENT_ID, 
            CLIENT_SECRET, 
            TENANT_ID, 
            STORAGE_ACCOUNT_NAME, 
            CONTAINER_NAME,
            first_blob_name
        )
        print(f"Content (first 500 characters): {content[:500]}")
        if len(content) > 500:
            print("... (truncated)")
    
    # Option 6: Download files to local directory
    # print("\n6. Downloading files to local directory:")
    # download_dir = "downloaded_files"
    # if not os.path.exists(download_dir):
    #     os.makedirs(download_dir)
    #     print(f"Created directory: {download_dir}")
        
    
    # Download first 3 files as example
    # downloaded_count = 0
    # for blob_info in blobs[:3]:  # Download first 3 files
    #     blob_name = blob_info['name']
    #     # Create safe filename for local storage
    #     safe_filename = blob_name.replace('/', '_').replace('\\', '_')
    #     local_path = os.path.join(download_dir, safe_filename)
        
    #     success = download_blob_to_file(
    #         CLIENT_ID, 
    #         CLIENT_SECRET, 
    #         TENANT_ID, 
    #         STORAGE_ACCOUNT_NAME, 
    #         CONTAINER_NAME,
    #         blob_name,
    #         local_path
    #     )
        
    #     if success:
    #         downloaded_count += 1
    
    # print(f"Downloaded {downloaded_count} files to '{download_dir}' directory")
    
    print("\n" + "=" * 50)
    print("Script execution completed!")

    print("\n7. Extracting metadata using Gemini 2.5 Flash")

    structured_results = process_all_blobs_with_gemini(blob_contents)

    print("\nFinal Extracted Results:")
    for item in structured_results:
        print("-" * 60)
        print(f"File      : {item['file_name']}")
        print(f"Repo      : {item['repo_name']}")
        print(f"Tool      : {item['tool_name']}")
        print(f"Date      : {item['date']}")
        print(f"Summary   : {item['summary']}")

    # email_body = build_email_body(structured_results)

    # send_outlook_email_win32(
    #     to_emails=["Shashank.Tudum@valuemomentum.com"],
    #     # cc_emails=["manager@company.com"],
    #     subject="Azure Blob Scan - Gemini Extracted Summary",
    #     body_html=email_body,
    #     send=True  # set True once verified
    # )


if __name__ == "__main__":
    main()
