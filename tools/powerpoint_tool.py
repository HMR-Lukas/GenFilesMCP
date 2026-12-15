from io import BytesIO
from utils.office_export import publish_office
from json import dumps
from utils.logger import get_logger

logger = get_logger(__name__)

def generate_powerpoint(python_script, file_name, request, URL, ENABLE_CREATE_KNOWLEDGE, knowledge_name, output_format="original"):
    """
    Generate a PowerPoint file using an AI-generated Python script.

    Returns:
        dict: Contains 'file_path_download' with a markdown hyperlink for downloading the generated PowerPoint file.
    """
    try:
        buffer = BytesIO()
        buffer.name = f'{file_name}.pptx'
        context = {"pptx_buffer": buffer}
        try:
            exec(python_script, context)
        except Exception as exec_e:
            return {"error": {"message": f"Error executing script: {str(exec_e)}"}}

        return publish_office(buffer, "pptx", file_name, request, URL,
                              ENABLE_CREATE_KNOWLEDGE, knowledge_name, output_format)

    except Exception as e:
        logger.error("=> An unknown error occurred during .PPTX document generation.")
        return dumps(
            {
                "error": {
                    "message": str(e)
                }
            }, 
            indent=4, 
            ensure_ascii=False
        )