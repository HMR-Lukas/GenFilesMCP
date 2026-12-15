"""Reproduce the Word audit with in-memory files and no external API calls.

Run from the repository root with python -m docs.audits.check_word.
"""

import json
from io import BytesIO
from unittest.mock import patch

from docx import Document
from docx.shared import Cm

from tools.docx_tool import full_context_docx, review_docx
from utils.document_builder import build_docx_from_dict
from utils.generate_word_template_body_check import generate_word_template_body_check
from utils.pydantic_models_arguments import ReviewComment
from utils.pydantic_models_endpoints import DocxBodyElements


def main():
    body = DocxBodyElements(
        document_cover=dict(title="Audit", subtitle="", description="", author="",
                            month="", year="", page_break=False),
        columns_body=1, file_name="Audit",
        document_elements=[
            {"header": {"level": 1, "text": "Test"}, "paragraph": {"text": "Alpha."}},
            {"paragraph": {"text": "Beta."}},
            {"table": {"table_headers": ["Product", "Price"], "table_rows": [["Tea", "4.90"]],
                       "column_weights": [1, 1]}},
        ],
    )
    sections = generate_word_template_body_check(body)
    stream = build_docx_from_dict(
        {"metadata": body.document_cover.model_dump(), "sections": sections}, BytesIO(), {}, ""
    )
    doc = Document(stream)
    page = doc.sections[0]
    width = Cm(page.page_width.cm - page.left_margin.cm - page.right_margin.cm)
    result = {
        "section_types": [s["type"] for s in sections],
        "paragraphs": [p.text for p in doc.paragraphs],
        "text_width_cm": round(width.cm, 2),
        "table_width_cm": round(sum(c.width.cm for c in doc.tables[0].columns), 2),
        "direct_cell_text": doc.tables[0].cell(1, 1).text,
    }
    for key, value in [("column_widths_cm", [12, 12]), ("unknown_color", "990000")]:
        data = body.model_dump(exclude_none=True)
        table = data["document_elements"][-1]["table"]
        table.pop("column_weights")
        table[key] = value
        try:
            probe = generate_word_template_body_check(DocxBodyElements(**data))
            build_docx_from_dict({"sections": probe}, BytesIO(), {}, "")
            result[key] = "accepted" if key in probe[-1] else "ignored"
        except ValueError as exc:
            result[key] = str(exc).splitlines()[-1] if key == "column_widths_cm" else "rejected"

    with patch("tools.docx_tool.download_file", return_value=BytesIO(stream.getvalue())):
        listed = json.loads(full_context_docx("test", "Audit.docx", {}, ""))
    result["price_in_review"] = any(
        cell["text"] == "4.90" for block in listed["body"] for row in block.get("rows", []) for cell in row
    )

    with patch("tools.docx_tool.download_file", return_value=BytesIO(stream.getvalue())), \
         patch("tools.docx_tool.get_user_id", return_value="demo"), \
         patch("tools.docx_tool.upload_file", return_value=("{}", {})) as upload:
        review_docx("test", "Audit.docx", [ReviewComment(index=999, comment="Check")],
                    {}, "", False, "Reviewer", "")
        result["uploaded_despite_invalid_index"] = upload.called
        if upload.called:
            result["comments_in_upload"] = len(Document(upload.call_args.kwargs["file_data"]).comments)
    print(json.dumps(result, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
