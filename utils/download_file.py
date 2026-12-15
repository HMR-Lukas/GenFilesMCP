"""
Utility functions for downloading files from the server.
"""

from requests import Timeout, get
from time import monotonic
import re
from utils.file_limits import MAX_DOWNLOAD
from io import BytesIO
from utils.logger import get_logger

logger = get_logger(__name__)

def download_file(url: str, token: str, file_id: str) -> BytesIO:
    """
    Download a file from the specified URL with the provided token and file ID.
    Args:
        url (str): The base URL from which the file will be downloaded.
        token (str): The authorization token for the request.
        file_id (str): The ID of the file to be downloaded.
    """
    # Ensure the URL ends with '/api/v1/files/'
    if not re.fullmatch(r"[a-zA-Z0-9_-]+", file_id):
        return {"error": {"message": "Invalid file ID."}}
    url = f'{url}/api/v1/files/{file_id}/content'

    # Prepare headers and files for the request
    headers = {
        'Authorization': token,
        'Accept': 'application/json'
    }
    # Send the GET request
    try:
        deadline = monotonic() + 60
        with get(url, headers=headers, timeout=(5, 15), stream=True, allow_redirects=False) as response:
            if response.status_code != 200:
                return {"error": {"message": f"File download failed (HTTP {response.status_code})."}}
            stream = BytesIO()
            for block in response.iter_content(65536):
                if monotonic() > deadline:
                    raise Timeout()
                if stream.tell() + len(block) > MAX_DOWNLOAD:
                    return {"error": {"message": "File exceeds the 32 MiB download limit."}}
                stream.write(block)
            stream.seek(0)
            return stream
    except Timeout:
        return {"error": {"message": "Open WebUI file download timed out. Please retry."}}
    except Exception:
        return {"error": {"message": "Error downloading the file."}}
