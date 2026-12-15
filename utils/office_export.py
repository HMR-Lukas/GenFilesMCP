"""Publish editable Office files and PDF exports to Open WebUI."""

import json
import os
import shutil
import subprocess
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import BoundedSemaphore

from utils.authorization import _get_bearer_token
from utils.design_library import font_environment
from utils.download_file import download_file
from utils.get_user_id import get_user_id
from utils.request_guard import current_owner
from utils.file_limits import PARTS, check_office
from utils.knowledge import create_knowledge
from utils.logger import get_logger
from utils.upload_file import upload_file
from utils.word_pdf import prepare_word_pdf

logger = get_logger(__name__)
_conversion = BoundedSemaphore(1)


def convert_to_pdf(source: BytesIO, extension: str, user_id=None) -> BytesIO:
    if extension not in PARTS:
        raise ValueError("PDF export supports DOCX, XLSX and PPTX files.")
    if not _conversion.acquire(timeout=30):
        raise RuntimeError("PDF converter busy. Retry later.")
    try:
        check_office(source, extension)
        return _convert(source, extension, user_id)
    finally:
        _conversion.release()


def _convert(source, extension, user_id):
    binary = shutil.which("libreoffice") or shutil.which("soffice")
    if not binary:
        raise RuntimeError("PDF export requires LibreOffice on the server PATH.")
    with TemporaryDirectory(prefix="genfiles-") as directory:
        root = Path(directory)
        document = root / f"source.{extension}"
        prepared = prepare_word_pdf(source) if extension == "docx" else source
        document.write_bytes(prepared.getvalue())
        prefix = []
        env = font_environment(root, user_id)
        if os.getenv("GENFILES_OFFLINE_PDF") == "1":
            prefix = ["/usr/bin/python3", "-I", str(Path(__file__).with_name("offline_pdf.py"))]
            env = {"HOME": directory, "TMPDIR": directory, "PATH": os.defpath,
                   "LANG": "C.UTF-8", "FONTCONFIG_FILE": env["FONTCONFIG_FILE"]}
        # A separate profile prevents concurrent conversions sharing a running instance.
        try:
            subprocess.run(
                prefix + [binary, f"-env:UserInstallation={(root / 'profile').as_uri()}",
                 "--headless", "--norestore", "--convert-to", "pdf",
                 "--outdir", directory, str(document)],
                check=True, timeout=90, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                env=env,
            )
        except subprocess.TimeoutExpired:
            raise RuntimeError("PDF export timed out after 90 seconds.") from None
        except subprocess.CalledProcessError:
            raise RuntimeError("LibreOffice failed to export the Office file.") from None
        output = root / "source.pdf"
        data = output.read_bytes() if output.is_file() else b""
        if not data.startswith(b"%PDF-") or not data.rstrip().endswith(b"%%EOF"):
            raise RuntimeError("LibreOffice did not produce a valid PDF.")
        return BytesIO(data)


def publish_office(source, extension, filename, request, url, enable_knowledge, knowledge_name,
                   output_format="original"):
    """Keep the original single-file response and return both links on dual export."""
    token = _get_bearer_token(request)
    user_id = current_owner.get() or get_user_id(url, token)
    if not user_id:
        return json.dumps({"error": {"message": "Error obtaining user id from token"}})

    formats = {"original": [extension], "pdf": ["pdf"], "both": [extension, "pdf"]}
    results = {}
    for kind in formats[output_format]:
        try:
            owner = user_id if isinstance(request.get("headers"), dict) else None
            data = convert_to_pdf(source, extension, owner) if kind == "pdf" else source
            data.seek(0)
            data.name = f"{filename}.{kind}"
            response, metadata = upload_file(
                url=url, token=token, file_data=data, filename=filename, file_type=kind
            )
            result = json.loads(response) if isinstance(response, str) else response
        except Exception as exc:
            logger.exception("Could not publish %s", kind)
            result = {"error": {"message": str(exc)}}
            response = json.dumps(result, ensure_ascii=False)
        if enable_knowledge and "file_path_download" in result:
            try:
                create_knowledge(url=url, token=token, file_id=metadata["id"],
                                 user_id=user_id, knowledge_name=knowledge_name)
            except Exception:
                logger.exception("Could not add %s to knowledge collection", kind)
        if output_format != "both":
            return response
        results[kind] = result
    return json.dumps(results, ensure_ascii=False)


def export_uploaded_pdf(file_id, file_name, request, url, enable_knowledge, knowledge_name):
    filename, _, extension = file_name.rpartition(".")
    if not filename or extension.lower() not in PARTS:
        return {"error": {"message": "Provide the full filename including .docx, .xlsx or .pptx."}}
    source = download_file(url, _get_bearer_token(request), file_id)
    if isinstance(source, dict):
        return source
    return publish_office(source, extension.lower(), filename, request, url,
                          enable_knowledge, knowledge_name, "pdf")
