import os
import re
import traceback
import logging
from cryptography.fernet import Fernet
from azure.storage.blob import BlobServiceClient
from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.client_credential import ClientCredential
import azure.functions as func

def main(req: func.HttpRequest) -> func.HttpResponse:
    logging.info('🔔 HTTP trigger: Upload to SharePoint initiated.')

    try:
        AZURE_CONNECTION_STRING = os.environ.get("AZURE_CONNECTION_STRING")
        CONTAINER_NAME = os.environ.get("CONTAINER_NAME")
        SHAREPOINT_SITE_URL = os.environ.get("SHAREPOINT_SITE_URL")
        CLIENT_ID = os.environ.get("CLIENT_ID")
        CLIENT_SECRET = os.environ.get("CLIENT_SECRET")
        SHAREPOINT_DOC_LIB = os.environ.get("SHAREPOINT_DOC_LIB")
        ARCHIVE_CONTAINER = os.environ.get("ARCHIVE_CONTAINER", "archive")
        fernet_key = os.environ.get("fernet_key")

        if not fernet_key:
            raise ValueError("Fernet key not found in environment variables.")

        cipher = Fernet(fernet_key.encode() if isinstance(fernet_key, str) else fernet_key)

        blob_service_client = BlobServiceClient.from_connection_string(AZURE_CONNECTION_STRING)
        container_client = blob_service_client.get_container_client(CONTAINER_NAME)
        archive_container_client = blob_service_client.get_container_client(ARCHIVE_CONTAINER)

        if not container_client.exists():
            return func.HttpResponse("❌ Source container does not exist.", status_code=404)

        results = []

        for blob in container_client.list_blobs():
            blob_name = blob.name
            if not blob_name.startswith("upload/trullion_upload/"):
                continue

            logging.info(f"🔍 Processing blob: {blob_name}")
            blob_client = container_client.get_blob_client(blob_name)

            try:
                encrypted_data = blob_client.download_blob().readall()
                decrypted_data = cipher.decrypt(encrypted_data)

                date_match = re.search(r'(\d{4}-\d{2}-\d{2})', blob_name)
                date_str = date_match.group(1) if date_match else "UnknownDate"
                target_file_name = f"Lease Report_{date_str}.csv"

                credentials = ClientCredential(CLIENT_ID, CLIENT_SECRET)
                ctx = ClientContext(SHAREPOINT_SITE_URL).with_credentials(credentials)
                doc_lib = ctx.web.lists.get_by_title(SHAREPOINT_DOC_LIB)
                subfolder = doc_lib.root_folder.folders.get_by_url("FY24 Field Lease Reports")
                upload_result = subfolder.upload_file(target_file_name, decrypted_data)
                ctx.execute_query()

                logging.info(f"✅ Uploaded to SharePoint: {target_file_name}")
                results.append(f"✅ Uploaded to SharePoint: {target_file_name}")

                archive_blob_client = archive_container_client.get_blob_client(blob_name)
                archive_blob_client.upload_blob(decrypted_data, overwrite=True)
                logging.info(f"✅ Saved decrypted to archive: {blob_name}")
                results.append(f"✅ Archived: {blob_name}")

                blob_client.delete_blob()
                logging.info(f"🗑️ Deleted original blob: {blob_name}")
                results.append(f"🗑️ Deleted: {blob_name}")

            except Exception as e:
                error_msg = f"❌ Error processing '{blob_name}': {e}"
                logging.error(error_msg)
                logging.error(traceback.format_exc())
                results.append(error_msg)

        return func.HttpResponse("\n".join(results), status_code=200)

    except Exception as e:
        logging.error(f"❌ Fatal error: {e}")
        logging.error(traceback.format_exc())
        return func.HttpResponse(f"❌ Fatal error: {e}", status_code=500)
