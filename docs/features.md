# MCP tool reference

Enable GenFiles in Open WebUI to use these tools from chat. For direct calls, use the input schema returned by the connected server.

| Task | Tools |
| --- | --- |
| Find uploads in a [saved chat](installation.md#chat-attachments-over-mcp) | `chat_context` |
| Manage [designs and fonts](design-library.md) | `list_design_assets`, `save_design_asset`, `delete_design_asset` |
| Generate [Word documents](word-layout.md) | `generate_word_structured`, `fill_word_template` |
| Review and [edit Word files](word-versions.md) | `list_docx_elements`, `review_docx`, `edit_docx`, `compare_docx` |
| Create and analyze [workbooks](excel.md) | `generate_excel`, `inspect_xlsx`, `analyze_xlsx` |
| Update and compare workbooks | `edit_xlsx`, `compare_xlsx` |
| Plan [presentations](powerpoint.md) | `plan_powerpoint_story`, `inspect_powerpoint_template`, `list_powerpoint_media` |
| Create and edit slides | `generate_powerpoint`, `analyze_powerpoint`, `edit_powerpoint` |
| Save Markdown | `generate_markdown` |
| Export and [check documents](quality-checks.md) | `export_pdf`, `inspect_document` |

Chat attachment lookup and personal library changes require an individual Open WebUI session over Streamable HTTP. Availability depends on the configured transport.
