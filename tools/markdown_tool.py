from io import BytesIO

from utils.office_export import publish_office


def generate_markdown(content, file_name, request, url, enable_knowledge, knowledge_name):
    return publish_office(BytesIO(content.encode("utf-8")), "md", file_name,
                          request, url, enable_knowledge, knowledge_name)
