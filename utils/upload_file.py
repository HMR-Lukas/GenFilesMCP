import time
import re

from utils.logger import get_logger
from requests import Timeout, post, get
from json import dumps
from io import BytesIO

logger = get_logger(__name__)

def upload_file(url: str, token: str, file_data: BytesIO, filename:str, file_type:str) -> dict:
    """ 
    Upload a file to the specified URL with the provided token.
    Args:
        url (str): The URL to which the file will be uploaded.
        token (str): The authorization token for the request.
        file_data (BytesIO):  with .name attribute set to the full filename.
        filename (str): The desired filename for the uploaded file (without extension).
        file_type (str): The file extension/type (e.g., 'pptx', 'xlsx', 'docx', 'md').
    Returns:
        dict: Contains 'file_path_download' with a markdown hyperlink for downloading the uploaded file.
              Format: "[Download {filename}.{file_type}](/api/v1/files/{id}/content)"
              On error: {"error": {"message": "error description"}}
    """
    if len(file_data.getbuffer()) > 32 * 1024 * 1024:
        raise ValueError("Output exceeds 32 MiB.")
    filename = re.sub(r"[<>:/\\|?*\x00-\x1f\[\]\x60]", "_", filename)[:180]
    # MIME type mapping
    mime_types = {
        'pdf': 'application/pdf',
        'png': 'image/png',
        'pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        'xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        'md': 'text/markdown'
    }
    
    mime_type = mime_types.get(file_type, 'application/octet-stream')

    # Ensure the URL ends with '/api/v1/files/'
    url = f'{url}/api/v1/files/'

    # Prepare headers and files for the request
    headers = {
        'Authorization': token,
        'Accept': 'application/json'
    }
 
    # Handle file_like: assume it's a file-like object (e.g., BytesIO) with .name attribute set
    files = {'file': (f"{filename}.{file_type}", file_data, mime_type)}
    # files = {'file': file_data}

    # params for the request
    params={"process": "false" if file_type == "png" else "true", "process_in_background": "false"}

    # Make the POST request to upload the file
    response = post(url, headers=headers, files=files, params=params, timeout=60, allow_redirects=False)
    # response = post(url, headers=headers, files=files, timeout=30)

    if response.status_code != 200:
       logger.error(f"=> Error uploading generated file: {response.status_code}")
       return dumps({"error":{"message": f'Error uploading file: {response.status_code}'}}), response
    elif response.status_code == 200:

        file_data = response.json()
        file_id = file_data['id']
        if not re.fullmatch(r"[a-zA-Z0-9_-]+", file_id):
            raise ValueError("Invalid Open WebUI file ID.")
        if file_type == "png":
            link = f"/api/v1/files/{file_id}/content"
            return dumps({"url": link, "markdown": f"![Document preview]({link})"}), file_data
        logger.info(f"=> File uploaded with ID: {file_id}")

        logger.info("=> Waiting for file processing...")
        start_time = time.time()
        timeout=300  # 5 minutes timeout for processing

        while time.time() - start_time < timeout:
                try:
                    status_response = get(
                        f'{url}{file_id}/process/status',
                        headers=headers, timeout=(5, 15), allow_redirects=False
                    )
                except Timeout:
                    raise TimeoutError("File uploaded, but Open WebUI processing status timed out.") from None
                status_response.raise_for_status()
                status_data = status_response.json()
                status = status_data.get('status')

                logger.info(f"=> Current file processing status: {status} file id: {file_id}")
                
                if status == 'completed':
                    logger.info(f"=> File processing completed! file id: {file_id}")
                    break
                elif status == 'failed':
                    raise RuntimeError("Open WebUI file processing failed.")
                
                time.sleep(2)  # Poll every 2 seconds
        else:
            logger.error(f"=> File processing timed out. file id: {file_id}")
            raise TimeoutError("File processing timed out")

        logger.info(f"=> Generated file uploaded successfully. file id: {file_id}")
        response_path_download = f"The file has been generated successfully! Provide to the user the following markdown hyperlink format `[Download {filename}.{file_type}](/api/v1/files/{file_id}/content)`. If you modify this hyperlink users will not be able to download the file."
        return dumps({
            "file_path_download": response_path_download,
            },
            indent=4,
            ensure_ascii=False
        ), response.json()
