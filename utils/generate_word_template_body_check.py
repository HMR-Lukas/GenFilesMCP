from utils.pydantic_models_arguments import ELEMENT_FIELDS
from utils.pydantic_models_endpoints import DocxBodyElements


def generate_word_template_body_check(body: DocxBodyElements) -> list[dict]:
    """Flatten the validated content of each element for the Word builder."""
    sections = []
    for element in body.document_elements:
        content = getattr(element, ELEMENT_FIELDS[element.type])
        sections.append({"type": element.type, **content.model_dump(exclude_none=True)})
    return sections
