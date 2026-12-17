from io import BytesIO
from hashlib import sha256
from json import dumps, loads
from pathlib import Path
from docx import Document
from utils.logger import get_logger

from utils.design_library import load_design
from utils.word_placeholders import fill_template
from utils.file_limits import check_office
from utils.download_file import download_file
from utils.upload_file import upload_file
from utils.office_export import publish_office, convert_to_pdf, _attach_preview
from utils.pdf_inspection import inspect_pdf
from utils.request_guard import current_owner
from utils.word_revisions import proposed_view
from utils.word_versions import compare_versions, version
from utils.word_review import apply_comments, list_blocks, list_supplementary_content
from utils.word_edit import edit_document
from utils.knowledge import create_knowledge
from utils.get_user_id import get_user_id
from utils.authorization import _get_bearer_token

logger = get_logger(__name__)


def full_context_docx(file_id, file_name, request, URL):
    """
    Return the structure of a DOCX document including index, style, and text of each element.

    Returns:
        str: JSON-formatted string with the document structure or an error object.
    """
    bearer_token = _get_bearer_token(request)

    try:
        docx_file = download_file(
            url=URL,
            token=bearer_token,
            file_id=file_id
        )

        if isinstance(docx_file, dict) and "error" in docx_file:
            return dumps(docx_file, indent=4, ensure_ascii=False)

        check_office(docx_file, "docx")
        doc = Document(docx_file)
        has_revisions = proposed_view(doc.element)
        text_body = {
            "proposed_revision_view": has_revisions,
            "file_name": file_name,
            "source_version": version(docx_file),
            "file_id": file_id,
            "body": list_blocks(doc),
            "read_only": list_supplementary_content(doc),
        }

        return dumps(text_body, indent=4, ensure_ascii=False)

    except Exception as e:
        return dumps({"error": {"message": str(e)}}, indent=4, ensure_ascii=False)

def fill_word_template(body, request, url, enable_knowledge, knowledge_name):
    if body.template_file_id:
        source = download_file(url, _get_bearer_token(request), body.template_file_id)
        if isinstance(source, dict):
            return source
    else:
        _, source = load_design({"template_name": body.template_name}, request, url)
    fingerprint = version(source)
    if body.expected_version and body.expected_version != fingerprint:
        raise ValueError("Template changed. Inspect the fields again.")
    result = fill_template(source, body.values, body.records, body.inspect_only)
    if body.inspect_only:
        return {"source_version": fingerprint, "fields": result}
    response = publish_office(result, "docx", body.file_name, request, url,
                              enable_knowledge, knowledge_name, body.output_format, body.quality_check)
    return loads(response) if isinstance(response, str) else response


def compare_docx(original_id, revised_id, request, url):
    files = []
    for file_id in (original_id, revised_id):
        stream = download_file(url, _get_bearer_token(request), file_id)
        if isinstance(stream, dict):
            return stream
        check_office(stream, "docx")
        files.append(stream)
    return compare_versions(*files)


def _preview_id(body, source_version):
    # Bind the preview to the actual input, not a mutable filename or ZIP timestamps.
    plan = body.model_dump(mode="json", include={"file_id", "edits", "table_edit", "track_changes", "revision_author"}, exclude_none=True)
    data = dumps([source_version, plan], sort_keys=True, ensure_ascii=False).encode()
    return sha256(data).hexdigest()


def edit_docx(body, request, url, enable_knowledge, knowledge_name):
    token = _get_bearer_token(request)
    source = download_file(url, token, body.file_id)
    if isinstance(source, dict):
        return source
    filename = f"{Path(body.file_name).stem}_edited"
    try:
        check_office(source, "docx")
        source_version = version(source)
        preview_id = _preview_id(body, source_version)
        if body.expected_version and body.expected_version != source_version:
            raise ValueError("Source version changed. Run list_docx_elements again.")
        if body.preview_id and body.preview_id != preview_id:
            raise ValueError("Source or edits changed since the preview. Request a fresh preview.")
        result = edit_document(source, body.edits, body.table_edit, body.revision_author if body.track_changes else None)
        check_office(result, "docx")
        comparison = compare_versions(source, result, edits=body.edits, table_edit=body.table_edit,
                                      tracked=body.track_changes)
        comparison["tracked"] = body.track_changes
        repair = body.table_edit is not None and body.table_edit.action == "repair_page_breaks"
        quality = preview = None
        if repair or (body.preview_only and body.quality_check):
            owner = current_owner.get() if isinstance(request.get("headers"), dict) else None
            pdf = convert_to_pdf(result, "docx", owner)
            quality, preview = inspect_pdf(pdf, result, "docx")
            if repair:
                table = body.table_edit.table
                checks = quality.get("tables", [])
                safe = (table < len(checks) and checks[table]["matched"] == checks[table]["data_rows"]
                        and checks[table]["matched"] > 0
                        and not any(w["code"] != "possible_font_substitution" for w in quality["warnings"]))
                if not safe:
                    return {"error": {"message": "Could not verify the layout correction. No file published.",
                                      "uploaded": False}, "quality": quality}
        if body.preview_only:
            response = {"preview_only": True, "preview_id": preview_id,
                        "document_uploaded": False, "comparison": comparison}
            if quality is not None:
                _attach_preview(quality, preview, url, token, filename)
                response["quality"] = quality
            return response
    except ValueError as exc:
        return {"error": {"message": str(exc), "uploaded": False}}
    except Exception:
        logger.exception("Could not edit DOCX")
        return {"error": {"message": "Could not verify this DOCX. Check the original file.", "uploaded": False}}
    checked = (pdf, quality, preview) if repair else None
    response = publish_office(result, "docx", filename, request, url, enable_knowledge, knowledge_name,
                              body.output_format, body.quality_check or repair, checked=checked)
    payload = loads(response) if isinstance(response, str) else response
    return dumps({**payload, "comparison": comparison}, ensure_ascii=False)


def review_docx(file_id, file_name, review_comments, request, URL, ENABLE_CREATE_KNOWLEDGE, REVIEWER_AI_ASSISTANT_NAME, knowledge_name):
    """
    Review an existing DOCX document and add comments to specified elements.

    Returns:
        dict or str: Upload response dict (with 'file_path_download') or JSON-formatted error string.
    """
    bearer_token = _get_bearer_token(request)

    user_id = get_user_id(URL, bearer_token)
    if not user_id:
        return dumps({"error": {"message": "Error obtaining user id from token"}}, indent=4, ensure_ascii=False)

    try:
        docx_file = download_file(URL, bearer_token, file_id)
        if isinstance(docx_file, dict) and "error" in docx_file:
            return dumps(docx_file, indent=4, ensure_ascii=False)

        check_office(docx_file, "docx")
        doc = Document(docx_file)
        summary = apply_comments(doc, review_comments, REVIEWER_AI_ASSISTANT_NAME)
        if not summary["applied"]:
            return dumps({"error": {"message": "No comments applied. Check the targets with list_docx_elements."},
                          "review": summary}, ensure_ascii=False)

        buffer = BytesIO()
        buffer.name = f'{Path(file_name).stem}_reviewed.docx'
        doc.save(buffer)
        buffer.seek(0)

        response, request_data = upload_file(
            url=URL,
            token=bearer_token,
            file_data=buffer,
            filename=f"{Path(file_name).stem}_reviewed",
            file_type="docx"
        )

        if "file_path_download" in response and ENABLE_CREATE_KNOWLEDGE:
            create_knowledge_status = create_knowledge(
                url=URL,
                token=bearer_token,
                file_id=request_data['id'],
                user_id=user_id,
                knowledge_name=knowledge_name
            )
            if create_knowledge_status:
                logger.info("=> Knowledge base updated successfully.")
            else:
                logger.error("=> Error creating or updating knowledge base")
        elif "error" in response:
            logger.error("=> Error uploading the file.")
        else:
            logger.info("=> Skipping knowledge creation because ENABLE_CREATE_KNOWLEDGE is false")

        result = loads(response) if isinstance(response, str) else response
        return dumps({**result, "review": summary}, ensure_ascii=False)

    except Exception as e:
        return dumps({"error": {"message": str(e)}}, indent=4, ensure_ascii=False)

def generate_word_from_template(doc_metadata, columns_body, doc_dict, file_name, request, URL, ENABLE_CREATE_KNOWLEDGE, knowledge_name, output_format="original", *, layout=None, include_cover=None, quality_check=False, repair_layout=True):
    """
    Generate a Word document from metadata and a list of sections.

    Returns:
        dict: Contains 'file_path_download' with a markdown hyperlink for downloading the generated Word file.
    """
    try:
        # Convert Pydantic models to dicts
        metadata_data = doc_metadata.model_dump(exclude_none=True) if doc_metadata else {}
        sections_data = [section if isinstance(section, dict) else section.model_dump(exclude_none=True) for section in doc_dict]
        
        # Create full doc dict
        doc_full = {
            "metadata": metadata_data,
            "sections": sections_data,
            "include_cover": include_cover,
            "layout": layout,
            "file_name": file_name,
            "columns_body": columns_body
        }
        
        # Create buffer
        buffer = BytesIO()
        buffer.name = f'{file_name}.docx'
        
        # Build the document
        from utils.document_builder import build_docx_from_dict
        buffer = build_docx_from_dict(doc_full, buffer, request, URL)
        
        options = {}
        if quality_check and repair_layout:
            from utils.word_repair import repair_plan
            options["word_repair"] = repair_plan(buffer, doc_full)
        return publish_office(buffer, "docx", file_name, request, URL,
                              ENABLE_CREATE_KNOWLEDGE, knowledge_name, output_format, quality_check, **options)

    except Exception as e:
        logger.error("=> An unknown error occurred during DOCX document generation.")
        return dumps({"error": {"message": str(e)}}, indent=4, ensure_ascii=False)
