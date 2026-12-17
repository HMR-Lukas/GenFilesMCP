import os
import shutil
from io import BytesIO
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from fastmcp import Client
from openpyxl import load_workbook
from pptx import Presentation
from pydantic import ValidationError

import server
from utils import design_library as library
from utils.file_limits import check_office
from utils.download_file import download_file
from utils.pydantic_models_endpoints import GenerateExcelRequest, GeneratePowerPointRequest
from utils.upload_file import upload_file


class ToolTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self):
        self.headers = self.enterContext(patch("server.get_http_headers", return_value={"authorization": "Bearer test"}))
        self.identity = self.enterContext(patch("utils.request_guard.get_user_id", return_value="alice"))
        self.enterContext(patch("utils.office_export.get_user_id", return_value="alice"))
        self.enterContext(patch("utils.office_export.create_knowledge"))
        self.upload = self.enterContext(patch("utils.office_export.upload_file", return_value=('{"file_path_download":"ok"}', {})))
        self.client = await self.enterAsyncContext(Client(server.mcp))

    async def test_protocol(self):
        tools = {t.name: t for t in await self.client.list_tools()}
        self.assertIn("generate_word_structured", tools)
        self.assertNotIn("generate_word", tools)
        for t in tools.values():
            self.assertNotIn("python_script", str(t.inputSchema))
        for tool in ("generate_excel", "generate_powerpoint", "generate_markdown", "generate_word_structured"):
            result = await self.client.call_tool(tool, {"body": {"file_name": "A", "python_script": "unused"}},
                                                 raise_on_error=False)
            self.assertTrue(result.is_error)
        self.upload.assert_not_called()

    async def test_excel_example_discovery(self):
        assets = (await self.client.call_tool("list_design_assets", {"excel_example": "project"})).data
        self.assertEqual(set(assets["excel_examples"]), {"budget", "invoice", "project", "quote"})
        body = assets["excel_example"]
        self.assertEqual(body["layout"]["preset"], "project")
        src = await self.render("excel", **{k: body[k] for k in ("layout", "sheets")})
        ws = load_workbook(src).active
        self.assertEqual(ws.tables["Aufgaben"].ref, "B5:F10")
        self.assertIn("B1:F2", ws.merged_cells)
        invalid = await self.client.call_tool("list_design_assets", {"excel_example": "../server"}, raise_on_error=False)
        self.assertTrue(invalid.is_error)

    async def test_invalid_session(self):
        self.identity.return_value = None
        for headers in ({}, {"authorization": "Bearer expired"}):
            self.headers.return_value = headers
            result = await self.client.call_tool("generate_markdown", {"body": {"file_name": "x", "content": "text"}},
                                                 raise_on_error=False)
            self.assertTrue(result.is_error)
        self.upload.assert_not_called()

    async def render(self, name, **values):
        await self.client.call_tool("generate_" + name, {"body": {"file_name": "Test", **values}})
        self.upload.assert_called_once()
        data = self.upload.call_args.kwargs["file_data"]
        self.upload.reset_mock()
        return data

    async def test_request_budget(self):
        with patch("utils.request_guard.MAX_ARGUMENT_BYTES", 10):
            result = await self.client.call_tool("generate_markdown",
                {"body": {"file_name": "A", "content": "text"}}, raise_on_error=False)
            self.assertTrue(result.is_error)
            self.upload.assert_not_called()

    async def test_excel_template_and_read_only_inspection(self):
        root = Path(self.enterContext(TemporaryDirectory()))
        self.enterContext(patch.object(library, "PERSONAL", root))
        self.enterContext(patch.object(library, "_fonts", return_value={}))
        design = b'{"preset":"finance","font_name":"Example","header_color":"112233"}'
        with patch.object(library, "_fetch", return_value=design):
            await self.client.call_tool("save_design_asset", {"file_id": "design", "file_name": "Team.excel.json"})
        assets = (await self.client.call_tool("list_design_assets", {})).data
        self.assertIn("Team.excel.json", assets["excel_templates"])
        self.assertNotIn("Team.excel.json", assets["templates"])
        src = await self.render("excel", layout={"template_name": "Team.excel.json", "font_size": 13},
                                sheets=[{"name": "Preise", "headers": ["Artikel", "Preis"], "rows": [["001", 4.9]]}])
        sheet = load_workbook(src).active
        self.assertEqual(sheet["A1"].fill.fgColor.rgb, "FF112233")
        self.assertEqual(sheet["A2"].font.name, "Example")
        self.assertEqual(sheet["A2"].font.sz, 13)
        with patch("tools.excel_tool.download_file", return_value=src) as download:
            args = {"file_id": "upload", "file_name": "Preise.xlsx"}
            info = (await self.client.call_tool("inspect_xlsx", args)).structured_content
            download.assert_called_once_with(server.OWUI_URL, "Bearer test", "upload")
            self.assertEqual(info["sheets"][0]["used_range"], "A1:B2")
            args.update(sheet="Preise", range="B2")
            data = (await self.client.call_tool("inspect_xlsx", args)).structured_content
            self.assertEqual(data["cells"][0]["value"], 4.9)
            self.assertEqual(data["source_version"], info["source_version"])
            self.upload.assert_not_called()
        self.identity.return_value = "bob"
        self.assertNotIn("Team.excel.json", (await self.client.call_tool("list_design_assets", {})).data["excel_templates"])

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    async def test_excel_calculation(self):
        body = {"name": "Sales", "headers": ["Item", "Quantity", "Price", "Total"],
                "table_name": "SalesTable", "total_label": "Total",
                "columns": {"Total": {"type": "currency", "formula": "[Quantity]*[Price]", "total": "sum"}},
                "rows": [["Tea", 3, {"formula": "5-0.1"}, None]]}
        src = await self.render("excel", sheets=[body])
        self.assertAlmostEqual(load_workbook(src, data_only=True).active["D3"].value, 14.7)
        body["rows"][0][2] = {"formula": "1/0"}
        result = await self.client.call_tool("generate_excel", {"body": {"file_name": "Test", "sheets": [body]}})
        self.assertIn("Sales!C2", result.content[0].text)
        self.upload.assert_not_called()

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    async def test_excel_summary_functions(self):
        sales = dict(name="Sales", headers=["Region", "Revenue"], rows=[["North", 40], ["South", 25]])
        summary = dict(name="Report", headers=["Region", "Sum", "Lookup", "Change"],
                       columns={"Change": {"type": "percent", "formula": "PERCENT_CHANGE([Sum],20)"}},
                       rows=[["North", {"formula": "SUMIF(Sales!A2:A3,A2,Sales!B2:B3)"},
                              {"formula": "XLOOKUP(A2,Sales!A2:A3,Sales!B2:B3)"}, None]])
        src = await self.render("excel", sheets=[sales, summary])
        self.assertEqual(list(load_workbook(src, data_only=True)["Report"].values)[1], ("North", 40, 40, 1))
        summary["rows"][0][1]["formula"] = "SUMIF(Sales!A2:A3,A2,Sales!B2)"
        result = await self.client.call_tool("generate_excel", {"body": {"file_name": "Test", "sheets": [sales, summary]}})
        self.assertIn("Report!B2", result.content[0].text)
        self.assertIn("equally sized", result.content[0].text)
        self.upload.assert_not_called()

    async def test_excel_quality_only_when_saving_approved_copy(self):
        src = await self.render("excel", sheets=[{"name": "Sales", "headers": ["Price"], "rows": [[10]]}])
        args = {"file_id": "original", "file_name": "Sales.xlsx"}
        with patch("tools.excel_tool.download_file", return_value=src), \
                patch("utils.office_export.convert_to_pdf", return_value=BytesIO()) as render, \
                patch("utils.office_export.inspect_pdf", return_value=({"status": "partial", "unverified": [],
                        "warnings": [], "sheets": [{"name": "Sales"}]}, BytesIO())):
            info = (await self.client.call_tool("inspect_xlsx", args)).structured_content
            body = {**args, "expected_version": info["source_version"],
                    "changes": [{"sheet": "Sales", "range": "A2", "values": [[11]]}]}
            preview = (await self.client.call_tool("edit_xlsx", {"body": body})).structured_content
            render.assert_not_called()
            self.upload.assert_not_called()
            body.update(preview_only=False, preview_id=preview["preview_id"], quality_check=True)
            result = (await self.client.call_tool("edit_xlsx", {"body": body})).structured_content
            render.assert_called_once()
            self.assertEqual(result["quality"]["sheets"][0]["name"], "Sales")
            self.assertEqual(result["comparison"]["changes"], preview["comparison"]["changes"])

    async def test_excel_output_name_can_be_chosen_after_preview(self):
        src = await self.render("excel", sheets=[{"name": "Sales", "headers": ["Price"], "rows": [[10], [20]]}])
        args = {"file_id": "original", "file_name": "Sales.xlsx"}
        with patch("tools.excel_tool.download_file", return_value=src):
            info = (await self.client.call_tool("inspect_xlsx", args)).structured_content
            body = {**args, "expected_version": info["source_version"], "preview_only": True,
                    "changes": [{"sheet": "Sales", "range": "A2:A3", "values": [[11], [22]]}]}
            preview = (await self.client.call_tool("edit_xlsx", {"body": body})).structured_content
            self.upload.assert_not_called()
            body.update(preview_only=False, preview_id=preview["preview_id"], output_name="Sales_Plus10")
            result = (await self.client.call_tool("edit_xlsx", {"body": body})).structured_content
            self.assertNotIn("error", result)
            self.upload.assert_called_once()
            self.assertEqual(self.upload.call_args.kwargs["filename"], "Sales_Plus10")
            self.assertEqual(result["comparison"]["changes"], preview["comparison"]["changes"])
            self.assertEqual(load_workbook(self.upload.call_args.kwargs["file_data"]).active["A3"].value, 22)

    async def test_excel_edit_preview_and_compare(self):
        src = await self.render("excel", sheets=[{"name": "Daten", "headers": ["Preis"], "rows": [[4.9]]}])
        # A second file with identical bytes must still require its own preview.
        sources = {"original": src, "different-source": BytesIO(src.getvalue())}
        with patch("tools.excel_tool.download_file", side_effect=lambda url, token, fid: sources[fid]):
            args = {"file_id": "original", "file_name": "Preise.xlsx"}
            info = (await self.client.call_tool("inspect_xlsx", args)).structured_content
            body = {**args, "expected_version": info["source_version"],
                    "changes": [{"sheet": "Daten", "range": "A2", "values": [[5.1]]}]}

            async def edit(**override):
                result = await self.client.call_tool("edit_xlsx", {"body": {**body, **override}})
                return result.structured_content

            preview = await edit()
            self.assertTrue(preview["preview_only"])
            self.assertEqual(preview["expected_version"], info["source_version"])
            self.assertEqual(preview["comparison"]["changes"][0]["before"]["value"], 4.9)
            body.update(preview_only=False, preview_id=preview["preview_id"])
            self.assertIn("error", await edit(expected_version="0"*64))
            self.assertIn("error", await edit(file_id="different-source", output_name="new"))
            self.assertIn("error", await edit(changes=[{"sheet": "Daten", "range": "A2", "values": [[7]]}]))
            self.identity.return_value = "bob"
            self.assertIn("error", await edit())
            self.identity.return_value = "alice"
            self.upload.assert_not_called()
            result = await edit(file_name="Preise", output_name="Kopie.xlsx")
            self.assertEqual(self.upload.call_args.kwargs["filename"], "Kopie")
            self.assertEqual(result["file_path_download"], "ok")
            self.upload.assert_called_once()
            sources["after"] = self.upload.call_args.kwargs["file_data"]
            self.assertEqual(load_workbook(src).active["A2"].value, 4.9)
            self.assertEqual(load_workbook(sources["after"]).active["A2"].value, 5.1)
            diff = await self.client.call_tool("compare_xlsx", {"before_id": "original", "after_id": "after"})
            self.assertEqual(diff.structured_content["change_count"], 1)
            self.assertEqual(diff.structured_content["result_version"], result["comparison"]["result_version"])
            self.upload.assert_called_once()

    async def test_excel_append_preview_and_save(self):
        src = await self.render("excel", sheets=[{"name": "Sales", "headers": ["Item", "Price"],
                                                   "table_name": "Items", "rows": [["Tea", 5]]}])
        with patch("tools.excel_tool.download_file", return_value=src):
            args = {"file_id": "original", "file_name": "Sales.xlsx"}
            info = (await self.client.call_tool("inspect_xlsx", args)).structured_content
            body = {**args, "expected_version": info["source_version"],
                    "append_rows": {"sheet": "Sales", "table_name": "Items", "rows": [["Coffee", 7]]}}
            preview = (await self.client.call_tool("edit_xlsx", {"body": body})).structured_content
            self.assertEqual(preview["comparison"]["table_expansion"]["range"], "A1:B3")
            body.update(preview_only=False, preview_id=preview["preview_id"], output_name="Extended")
            body["append_rows"]["rows"] = [["Coffee", 10]]
            rejected = await self.client.call_tool("edit_xlsx", {"body": body})
            self.assertIn("error", rejected.structured_content)
            self.upload.assert_not_called()
            body["append_rows"]["rows"] = [["Coffee", 7]]
            result = await self.client.call_tool("edit_xlsx", {"body": body})
            self.assertEqual(result.structured_content["file_path_download"], "ok")
            self.upload.assert_called_once()
            self.assertEqual(load_workbook(self.upload.call_args.kwargs["file_data"]).active["B3"].value, 7)
            self.assertEqual(load_workbook(src).active.max_row, 2)

    async def test_excel_dashboard_analysis(self):
        src = await self.render("excel", sheets=[{"name": "Sales", "headers": ["Item", "Price"],
                    "rows": [["Tea", 5], ["Coffee", 7]]}], dashboard={"source_sheet": "Sales", "title": "Prices",
                    "charts": [{"type": "bar", "category": "Item", "series": ["Price"], "title": "Price per item"}]})
        self.assertEqual(load_workbook(src).sheetnames, ["Dashboard", "Sales"])
        with patch("tools.excel_tool.download_file", return_value=src):
            body = {"file_id": "upload", "sheet": "Sales", "range": "A1:B3", "column": "Price"}
            result = await self.client.call_tool("analyze_xlsx", {"body": body})
            self.assertEqual(result.structured_content["groups"][0]["sum"], 12)
            self.upload.assert_not_called()

    async def test_native_excel_table(self):
        src = await self.render("excel", layout={"preset": "modern"}, sheets=[{
            "name": "Verkauf", "title": "Verkauf im Dezember", "table_name": "Verkaufsdaten",
            "headers": ["Datum", "Preis"], "rows": [["2026-12-16", 4.9]],
            "columns": {"Datum": {"type": "date"}, "Preis": {"type": "currency", "currency": "EUR"}}
        }])
        with patch("tools.excel_tool.download_file", return_value=src):
            args = {"file_id": "upload", "file_name": "Verkauf.xlsx"}
            info = (await self.client.call_tool("inspect_xlsx", args)).structured_content
            self.assertEqual(info["sheets"][0]["tables"], [{"name": "Verkaufsdaten", "range": "A2:B3"}])
            self.upload.assert_not_called()

    async def test_word_template_workflow(self):
        src = await self.render("word_structured", layout={"watermark": {"text": "DRAFT"}},
            document_elements=[{"paragraph": {"text": "Hello {{name}}"}},
                               {"section_break": {"orientation": "landscape"}},
                               {"table": {"table_headers": ["Product"], "table_rows": [["{{pos.item}}"]]}}])
        with patch("tools.docx_tool.download_file", return_value=src):
            body = {"template_file_id": "upload"}
            info = await self.client.call_tool("fill_word_template", {"body": {**body, "inspect_only": True}})
            self.assertEqual(info.structured_content["fields"], ["name", "pos.item"])
            self.upload.assert_not_called()
            body.update(values={"name": "Anne"}, records={"pos": [{"item": "Coffee"}, {"item": "Tea"}]},
                        expected_version=info.structured_content["source_version"])
            await self.client.call_tool("fill_word_template", {"body": body})
            self.upload.assert_called_once()
            result = Document(self.upload.call_args.kwargs["file_data"])
            self.assertEqual(result.paragraphs[0].text, "Hello Anne")
            self.assertEqual(result.tables[0].cell(2, 0).text, "Tea")
            self.assertGreater(result.sections[-1].page_width, result.sections[-1].page_height)
            self.assertIn("DRAFT", result.sections[0].header._element.xml)

    async def test_real_documents(self):
        md = await self.render("markdown", content="# Café\n")
        self.assertEqual(md.read().decode(), "# Café\n")
        doc = await self.render("word_structured", document_elements=[{"paragraph": {"text": "Test"}}])
        check_office(doc, "docx")
        xlsx = await self.render("excel", sheets=[
            {"name": "Products", "headers": ["Item", "Price"], "rows": [["=1+1", 3.5]]},
            {"name": "Notes", "headers": ["Notes"], "rows": []}])
        book = load_workbook(xlsx)
        self.assertEqual(book.sheetnames, ["Products", "Notes"])
        self.assertEqual(book.active["A2"].data_type, "s")
        self.assertEqual(book.active["B2"].value, 3.5)
        pptx = await self.render("powerpoint", slides=[{"title": "Title"}, {"title": "Page", "bullets": ["A", "B"]}])
        slides = Presentation(pptx).slides
        self.assertEqual(slides[0].shapes.title.text, "Title")
        self.assertEqual(slides[1].placeholders[1].text, "A\nB")

    async def test_personal_quota_preview_and_account_boundary(self):
        root = Path(self.enterContext(TemporaryDirectory()))
        self.enterContext(patch.object(library, "PERSONAL", root))
        self.enterContext(patch.object(library, "_fetch", return_value=b"{}"))
        self.enterContext(patch.object(library, "QUOTA", 2))
        self.enterContext(patch.object(library, "_fonts", return_value={}))
        await self.client.call_tool("save_design_asset", {"file_id": "test", "file_name": "a.json"})
        result = await self.client.call_tool("save_design_asset", {"file_id": "test", "file_name": "b.json"},
                                             raise_on_error=False)
        self.assertTrue(result.is_error)

        async def personal():
            return (await self.client.call_tool("list_design_assets", {})).data["personal"]

        data = await personal()
        self.assertEqual(data["used_bytes"], 2)
        args = {"asset_id": data["files"][0]["asset_id"]}
        preview = (await self.client.call_tool("delete_design_asset", args)).data
        self.assertFalse(preview["deleted"])
        args["confirm"] = True
        self.assertTrue((await self.client.call_tool("delete_design_asset", args, raise_on_error=False)).is_error)
        args["preview_id"] = preview["preview_id"]
        self.identity.return_value = "bob"
        self.assertEqual((await personal())["files"], [])
        self.assertTrue((await self.client.call_tool("delete_design_asset", args, raise_on_error=False)).is_error)
        self.identity.return_value = "alice"
        self.assertTrue((await self.client.call_tool("delete_design_asset", args)).data["deleted"])
        self.assertEqual((await personal())["used_bytes"], 0)


class LimitTests(unittest.TestCase):
    def test_reject_insecure_image(self):
        from utils.web_image import WebImageError, download_web_image
        with self.assertRaises(WebImageError):
            download_web_image("http://example.org/photo.png")

    def test_bad_workbook(self):
        sheet = {"name": "Notes", "headers": ["Name"], "rows": []}
        for sheets in ([sheet, sheet], [{**sheet, "rows": [["A", "B"]]}]):
            with self.assertRaises(ValidationError):
                GenerateExcelRequest(file_name="Test", sheets=sheets)
        with self.assertRaises(ValidationError):
            GeneratePowerPointRequest(file_name="Test", slides=[])

    def test_archive_budget(self):
        buf = BytesIO()
        with ZipFile(buf, "w") as archive:
            archive.writestr("word/document.xml", b"test")
        with patch("utils.file_limits.MAX_EXPANDED", 3), self.assertRaisesRegex(ValueError, "uncompressed"):
            check_office(buf, "docx")
        self.assertEqual(buf.tell(), 0)

    @patch("utils.download_file.MAX_DOWNLOAD", 3)
    @patch("utils.download_file.get")
    def test_download_size(self, get):
        response = get.return_value.__enter__.return_value
        response.status_code = 200
        response.iter_content.return_value = [b"ab", b"cd"]
        self.assertIn("error", download_file("url", "token", "abc"))
        self.assertFalse(get.call_args.kwargs["allow_redirects"])

    @patch("utils.upload_file.post")
    def test_error_redaction(self, post):
        post.return_value.status_code = 403
        post.return_value.text = "private content"
        with self.assertLogs("utils.upload_file", level="ERROR") as log:
            result, _ = upload_file("url", "token", BytesIO(), "test", "md")
        self.assertNotIn("private content", result + str(log.output))

    @unittest.skipUnless(os.getenv("GENFILES_OFFLINE_PDF") == "1", "Docker worker")
    def test_pdf_child_has_no_ip_sockets(self):
        script = Path(__file__).resolve().parents[1] / "utils" / "offline_pdf.py"
        code = ("import socket\nfor family in (socket.AF_INET, socket.AF_INET6):\n"
                " try: socket.socket(family)\n except PermissionError: continue\n"
                " raise AssertionError('Network enabled')")
        subprocess.run(["/usr/bin/python3", "-I", str(script), "/usr/bin/python3", "-c", code],
                       check=True, timeout=10)
