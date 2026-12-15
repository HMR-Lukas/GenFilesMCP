from utils.logger import get_logger

logger = get_logger(__name__)

# Centralized argument descriptions for tools
try:
    ARGUMENT_DESCRIPTIONS = {
        "common_args": {
            "file_name": "Desired name for the generated file without the extension.",
            "python_script": "Complete Python script that generates the PowerPoint presentation using the provided template.",
            "images_list": "Ordered list of uploaded image IDs or direct public HTTP(S) image URLs supplied by the user."
        },
        "full_context_docx": {
            "file_id": "ID of the existing docx file to analyze (from a previous chat upload).",
            "file_name": "The name of the original docx file"
        },
        "review_docx": {
            "file_id": "ID of the existing docx file to review (from a previous chat upload).",
            "file_name": "The name of the original docx file",
            "review_comments": "Provide comment and either index for a paragraph or cell for a table cell. Copy targets from list_docx_elements. Example: [{'cell': {'table': 0, 'row': 1, 'column': 2}, 'comment': 'Check price'}].",
        }
    }

    SERVER_VERSION = "v0.3.0⚡"

    SERVER_BANNER = f"""
    
    🛠️ Gen Files MCP  Server
    ⚙️ Processing & Generating Documents
    🔄 Transforming Ideas into Files               
    You can generate '.md', '.docx', '.pptx' y '.xlsx' 🚀 Powered by AI   
    🤖 AI-Powered Document Review System (DOCX Only)          
    📝 Intelligent Comments & Suggestions Added               

    {SERVER_VERSION}
    🌐 https://github.com/Baronco/GenFilesMCP
    """

    MCP_SERVER_NAME = f"Gen Files MCP Server"

except Exception as e:
    logger.error("Error initializing ARGUMENT_DESCRIPTIONS")
    raise