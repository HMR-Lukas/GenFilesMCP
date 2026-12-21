"""Publish editable Office files and PDF exports to Open WebUI."""

import json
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
from utils.pdf_inspection import inspect_pdf, worker_command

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


def recalculate_generated_excel(source):
    """Recalculate only server-generated XLSX files in a separate output directory."""
    if not _conversion.acquire(timeout=30):
        raise RuntimeError("Spreadsheet calculator busy.")
    try:
        check_office(source, "xlsx")
        return _convert(source, "xlsx", current_owner.get(), target="xlsx")
    finally:
        _conversion.release()


def _pdf_filter(extension):
    # Keep searchable text, document structure and full-resolution images.
    module = {"docx": "writer", "xlsx": "calc", "pptx": "impress"}[extension]
    settings = {
        "UseTaggedPDF": {"type": "boolean", "value": "true"},
        "ExportBookmarks": {"type": "boolean", "value": "true"},
        "EmbedStandardFonts": {"type": "boolean", "value": "true"},
        "ReduceImageResolution": {"type": "boolean", "value": "false"},
        "Quality": {"type": "long", "value": "95"},
    }
    return f"pdf:{module}_pdf_Export:" + json.dumps(settings, separators=(",", ":"))


def _convert(source, extension, user_id, target="pdf"):
    binary = shutil.which("libreoffice") or shutil.which("soffice")
    if not binary:
        raise RuntimeError("PDF export requires LibreOffice on the server PATH.")
    with TemporaryDirectory(prefix="genfiles-") as directory:
        root = Path(directory)
        document = root / f"source.{extension}"
        destination = root / "calculated" if target == "xlsx" else root
        destination.mkdir(exist_ok=True)
        prepared = prepare_word_pdf(source) if extension == "docx" else source
        document.write_bytes(prepared.getvalue())
        command, env = worker_command([binary], root, font_environment(root, user_id))
        # A separate profile prevents concurrent conversions sharing a running instance.
        try:
            subprocess.run(
                command + [f"-env:UserInstallation={(root / 'profile').as_uri()}",
                 "--headless", "--norestore", "--convert-to", _pdf_filter(extension) if target == "pdf" else target,
                 "--outdir", str(destination), str(document)],
                check=True, timeout=90, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                env=env,
            )
        except subprocess.TimeoutExpired:
            raise RuntimeError("PDF export timed out after 90 seconds.") from None
        except subprocess.CalledProcessError:
            raise RuntimeError("LibreOffice failed to export the Office file.") from None
        output = destination / f"source.{target}"
        data = output.read_bytes() if output.is_file() else b""
        if target == "xlsx":
            result = BytesIO(data)
            check_office(result, "xlsx")
            return result
        if not data.startswith(b"%PDF-") or not data.rstrip().endswith(b"%%EOF"):
            raise RuntimeError("LibreOffice did not produce a valid PDF.")
        return BytesIO(data)


def publish_office(source, extension, filename, request, url, enable_knowledge, knowledge_name,
                   output_format="original", quality_check=False, *, checked=None, optimize_excel=False,
                   template_check=None, pptx_repair=None, word_repair=None, story_report=None):
    """Keep the original single-file response and return both links on dual export."""
    token = _get_bearer_token(request)
    user_id = current_owner.get() or get_user_id(url, token)
    if not user_id:
        return json.dumps({"error": {"message": "Error obtaining user id from token"}})

    formats = {"original": [extension], "pdf": ["pdf"], "both": [extension, "pdf"]}
    results = {}
    pdf = preview = None
    pdf_error = None
    owner = user_id if isinstance(request.get("headers"), dict) else None
    if checked is not None:
        pdf, results["quality"], preview = checked
    elif quality_check:
        try:
            pdf = convert_to_pdf(source, extension, owner)
            if extension == "pptx" and pptx_repair is not None:
                from utils.powerpoint_repair import verified_copy
                words = []
                report, preview = inspect_pdf(pdf, source, extension, page_content=words)
                source, (pdf, results["quality"], preview) = verified_copy(
                    source, (pdf, report, preview), owner, words, pptx_repair)
            elif extension == "docx" and word_repair:
                from utils.word_repair import verified_copy
                report, preview = inspect_pdf(pdf, source, extension, word_bounds=word_repair["bounds"])
                source, (pdf, results["quality"], preview) = verified_copy(
                    source, (pdf, report, preview), owner, word_repair)
            else:
                results["quality"], preview = inspect_pdf(pdf, source, extension)
        except Exception as exc:
            logger.warning("Quality check failed (%s)", type(exc).__name__)
            pdf_error = "PDF conversion failed." if pdf is None else None
            results["quality"] = {"status": "unavailable", "reason": pdf_error or "PDF inspection failed."}
    if extension == "pptx" and quality_check and results["quality"].get("status") == "unavailable":
        from utils.powerpoint_schema import attach_schema
        attach_schema(results["quality"], source)
    if template_check is not None and quality_check:
        report = results["quality"]
        report["template"] = template_check
        if template_check["warnings"] and report["status"] != "unavailable":
            report["status"] = "review"
    if optimize_excel and extension == "xlsx" and quality_check and results["quality"].get("warnings"):
        from utils.excel_quality import improved, wider_copy
        try:
            trial = wider_copy(source, results["quality"])
            if trial:
                candidate, changes = trial
                candidate_pdf = convert_to_pdf(candidate, extension, owner)
                report, image = inspect_pdf(candidate_pdf, candidate, extension)
                accepted = improved(results["quality"], report)
                if accepted:
                    source, pdf, preview, results["quality"] = candidate, candidate_pdf, image, report
                results["quality"]["layout_adjustment"] = {"applied": accepted, "columns": changes if accepted else []}
        except Exception as exc:
            logger.warning("Excel layout check failed (%s)", type(exc).__name__)
            results["quality"]["unverified"].append("layout_adjustment_failed")
    if story_report and quality_check:
        results["quality"]["story"] = story_report
        if story_report["warnings"] and results["quality"]["status"] == "no_issues_detected":
            results["quality"]["status"] = "review"
    for kind in formats[output_format]:
        try:
            data = source
            if kind == "pdf":
                if pdf_error:
                    raise RuntimeError(pdf_error)
                data = pdf if pdf is not None else convert_to_pdf(source, extension, owner)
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
        if output_format != "both" and not quality_check:
            return response
        results[kind] = result
    if preview is not None:
        _attach_preview(results["quality"], preview, url, token, filename)
    if output_format != "both":
        return json.dumps({**results[kind], "quality": results["quality"]}, ensure_ascii=False)
    return json.dumps(results, ensure_ascii=False)


def _attach_preview(report, preview, url, token, filename):
    try:
        response, _ = upload_file(url=url, token=token, file_data=preview,
                                  filename=f"{filename}_preview", file_type="png")
        result = json.loads(response) if isinstance(response, str) else response
        if "url" not in result:
            raise ValueError("No preview URL")
        report["preview"] = result
    except Exception:
        report["unverified"].append("preview_upload_failed")
        if report["status"] == "no_issues_detected":
            report["status"] = "partial"


def inspect_uploaded(file_id, file_name, request, url, preview_page=None, compare_pdf_id=None):
    filename, _, extension = file_name.rpartition(".")
    extension = extension.lower()
    if not filename or extension not in (*PARTS, "pdf"):
        raise ValueError("Provide the original DOCX, XLSX, PPTX or PDF filename.")
    if extension == "pdf" and compare_pdf_id:
        raise ValueError("For comparisons use the Office file as the source.")
    token = _get_bearer_token(request)
    source = download_file(url, token, file_id)
    if isinstance(source, dict):
        return source
    if extension == "pdf":
        pdf, source = source, None
    elif compare_pdf_id:
        pdf = download_file(url, token, compare_pdf_id)
        if isinstance(pdf, dict):
            return pdf
    else:
        owner = current_owner.get() if isinstance(request.get("headers"), dict) else None
        try:
            pdf = convert_to_pdf(source, extension, owner)
        except RuntimeError:
            if extension != "pptx":
                raise
            from utils.powerpoint_schema import attach_schema
            report = {"status": "unavailable", "reason": "PDF conversion failed."}
            attach_schema(report, source)
            return report
    report, preview = inspect_pdf(pdf, source, extension, preview_page)
    _attach_preview(report, preview, url, token, filename)
    return report


def export_uploaded_pdf(file_id, file_name, request, url, enable_knowledge, knowledge_name, quality_check=False):
    filename, _, extension = file_name.rpartition(".")
    if not filename or extension.lower() not in PARTS:
        return {"error": {"message": "Provide the full filename including .docx, .xlsx or .pptx."}}
    source = download_file(url, _get_bearer_token(request), file_id)
    if isinstance(source, dict):
        return source
    return publish_office(source, extension.lower(), filename, request, url,
                          enable_knowledge, knowledge_name, "pdf", quality_check)
