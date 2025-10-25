import uuid
from office365.sharepoint.files.file import File
from office365.runtime.client_request_exception import ClientRequestException

import os
from pathlib import Path
from SharepointUtils.sharepoint_config import SharepointConfig



class Sharepoint:
    """
    Class for performing operations on SharePoint, such as listing, uploading,
    downloading, and deleting files. This class uses an instance of `SharepointConfig`
    to manage authentication and context.
    """

    def __init__(self, domain, tenant_id, client_id, client_secret, team_name):
        """
        Initializes the SharePoint class with the required configurations.
        """
        self.app_config = SharepointConfig(
            domain, client_id, client_secret, team_name, tenant_id
        )
        self.app_config.set_context()

    def test_sharepoint_connection(self):
        """
        Tests the connection to SharePoint.
        """
        self.app_config.test_connection()

    def list_file_names(self, folder_name='General') -> list[str]:
        """
        Lists the names of files in a specific folder on SharePoint.

        :param folder_name: The name of the folder on SharePoint.
        :return: List of file names.
        """
        folder_name = folder_name.strip('/')

        with self.app_config.no_ssl_verification():
            ctx = self.app_config.context
            folder = ctx.web.get_folder_by_server_relative_url(f'{self.app_config.relative_url}{folder_name}')
            ctx.load(folder)
            ctx.execute_query()

            files = folder.files
            ctx.load(files)
            ctx.execute_query()

        return [file.name for file in files]

    def download_file(self, file_destiny: Path, relative_path: str):
        """
        Downloads a file from SharePoint to a local destination.

        :param file_destiny: Local destination path to save the file.
        :param relative_path: Relative path of the file on SharePoint.
        :return: True if the download is successful, False otherwise.
        """
        try:

            with self.app_config.no_ssl_verification():
                ctx = self.app_config.context
                relative_path = relative_path.strip('/')
                file_path = f'{self.app_config.relative_url}{relative_path}'

                with open(file_destiny, 'wb') as output_file:
                    response = File.open_binary(ctx, file_path)
                    output_file.write(response.content)        
        
            return True 
    
        except ClientRequestException as e: 
            print(f"Error uploading file: {e}") 
            return False 
        except Exception as e: 
            print(f"Unexpected error: {e}") 
            return False


    def upload_file(self, file_origin: Path, sharepoint_destination: str):
        """
        Uploads a local file to SharePoint.

        :param file_origin: Path of the local file.
        :param sharepoint_destination: Destination path on SharePoint.
        :return: True if the upload is successful, False otherwise.
        """

        try:

            with self.app_config.no_ssl_verification():
                ctx = self.app_config.context

                sharepoint_destination = sharepoint_destination.strip('/')
                sharepoint_path = f'Shared Documents/{sharepoint_destination}'

                folder = ctx.web.get_folder_by_server_relative_path(sharepoint_path)
                ctx.load(folder)
                ctx.execute_query()

                with open(file_origin, "rb") as file_content:
                    file = folder.files.upload(file_content).execute_query()

            return True 
    
        except ClientRequestException as e: 
            print(f"Error uploading file: {e}") 
            return False 
        except Exception as e: 
            print(f"Unexpected error: {e}") 
            return False

    def delete_file(self, path: str):
        """
        Deletes a file from SharePoint.

        :param path: Relative path of the file on SharePoint.
        :return: True if the file is deleted, False otherwise.
        """
        try:
            with self.app_config.no_ssl_verification():
    
                ctx = self.app_config.context

                path = path.strip('/')
                sharepoint_path = f'Shared Documents/{path}'

                file = ctx.web.get_file_by_server_relative_path(sharepoint_path)
                ctx.load(file)
                ctx.execute_query()

                file.delete_object().execute_query()

                return True 
    
        except ClientRequestException as e: 
            print(f"Error uploading file: {e}") 
            return False 
        except Exception as e: 
            print(f"Unexpected error: {e}") 
            return False


    
    def upload_large_file(self, file_origin: Path, sharepoint_destination: str):

        """
        Uploads a large file to a specified SharePoint destination using an upload session.

        Args:
            file_origin (Path): The local file path of the file to be uploaded.
            sharepoint_destination (str): The destination path on SharePoint where the file will be uploaded.
        """

        def print_upload_progress(offset, **kwargs):

            local_path = kwargs['local_path']
            file_size = os.path.getsize(local_path) 
            print("Uploaded '{0}' bytes from '{1}'...[{2}%]".format(offset, file_size, round(offset / file_size * 100, 2)))

        sharepoint_path = f'Shared Documents/{sharepoint_destination}'
        size_chunk = 1000000

        try:

            with self.app_config.no_ssl_verification():
                ctx = self.app_config.context
                folder = ctx.web.get_folder_by_server_relative_path(sharepoint_path)
                ctx.load(folder)
                ctx.execute_query()

                with open(file_origin, 'rb') as f:
                    folder.files.create_upload_session(f, size_chunk, print_upload_progress, local_path=file_origin).execute_query()

                return True

        except ClientRequestException as e: 
            print(f"Error uploading file: {e}") 
            return False 
        except Exception as e: 
            print(f"Unexpected error: {e}") 
            return False


    def create_folder(self, folder_path):

        """
        Creates a folder in a SharePoint document library.

        Args:
            folder_path (str): The relative path of the folder to be created under 'Shared Documents'.

        Returns:
            bool: True if the folder was successfully created, False otherwise.
        """

        try:

            with self.app_config.no_ssl_verification():
                ctx = self.app_config.context
                folder_path = folder_path.strip('/')

                folder_url = f"Shared Documents/{folder_path}"
                (
                    ctx.web.ensure_folder_path(folder_url)
                    .get()
                    .select(["ServerRelativePath"])
                    .execute_query()
                )

            return True

        except ClientRequestException as e: 
            print(f"Error uploading file: {e}") 
            return False 
        except Exception as e: 
            print(f"Unexpected error: {e}") 
            return False