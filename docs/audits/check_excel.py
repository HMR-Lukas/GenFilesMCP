"""Exercise Excel tools with synthetic inputs, local LibreOffice and in-memory file transfers.

Run from the repository root with python -m docs.audits.check_excel.
Use --preview to print the generated PNG as base64 instead of the JSON observations.
"""
import asyncio
import base64
from contextlib import ExitStack
from io import BytesIO
import json
import logging
import subprocess
import sys
from time import perf_counter
from unittest.mock import patch
from zipfile import ZipFile

from fastmcp import Client
from openpyxl import load_workbook

import server


def annual_report():
    rows = [[f"2026-{i:02}-01", 10000 + 500*i, 15000 if i == 4 else 8000, None]
            for i in range(1, 13)]
    return dict(file_name="Vertrieb", output_format="both", quality_check=True, layout={"preset": "modern"},
                sheets=[dict(name="Monate", title="Monatswerte 2026", table_name="Monatswerte",
                             headers=["Datum", "Umsatz", "Kosten", "Ergebnis"], rows=rows,
                             columns={"Datum": {"type": "date"}, "Umsatz": {"type": "currency", "highlight": "data_bar"},
                                      "Kosten": {"type": "currency"},
                                      "Ergebnis": {"type": "currency", "formula": "[Umsatz]-[Kosten]",
                                                   "total": "sum", "highlight": "negative"}})],
                dashboard=dict(source_sheet="Monate", title="Vertriebsbericht 2026",
                               metrics=[dict(label=k, column=k) for k in ("Umsatz", "Kosten", "Ergebnis")] +
                                       [dict(label="Monatsumsatz im Mittel", column="Umsatz", aggregate="average")],
                               charts=[dict(type="column", title="Umsatz und Kosten", category="Datum",
                                            series=["Umsatz", "Kosten"]),
                                       dict(type="line", title="Ergebnis pro Monat", category="Datum", series=["Ergebnis"])]))


async def audit(client, files, preview):
    results = {}
    timings = []

    async def call(tool, **params):
        start = perf_counter()
        response = await client.call_tool(tool, params)
        timings.append([tool, round(perf_counter()-start, 3)])
        return response.structured_content or json.loads(response.content[0].text)

    async def create(name, rows, **options):
        sheet = dict(name="Daten", headers=["Artikel", "Preis"], rows=rows, **options)
        return await call("generate_excel", body=dict(file_name=name, sheets=[sheet]))

    def workbook(key):
        return load_workbook(BytesIO(files[key]), data_only=True)

    def upload(key):
        return dict(file_id=key, file_name=key+".xlsx")

    report = await call("generate_excel", body=annual_report())
    if preview:
        print(base64.b64encode(files["Vertrieb_preview"]).decode())
        return
    quality = report["quality"]
    wb = workbook("Vertrieb")
    source = await call("inspect_xlsx", **upload("Vertrieb"))
    results["annual"] = dict(metrics=[c.value for c in wb.active[3]], expected=[159000, 103000, 56000, 13250],
                             charts=len(source["sheets"][0]["charts"]), status=quality["status"],
                             warnings=quality["warnings"][:5], unchecked=quality["unverified"],
                             pages=quality["preview_pages"], sheets=quality.get("sheets"))
    analysis = await call("analyze_xlsx", body=dict(file_id="Vertrieb", sheet="Monate", range="A2:D14",
                                                   column="Ergebnis", group_by="Datum", by_month=True))
    results["analysis"] = dict(groups=len(analysis["groups"]), april=analysis["groups"][3],
                               sum=sum(group["sum"] for group in analysis["groups"]),
                               cached=analysis["cached_cells"], warnings=analysis["warnings"])
    body = dict(**upload("Vertrieb"), expected_version=source["source_version"],
                append_rows=dict(sheet="Monate", table_name="Monatswerte", rows=[["2027-01-01", 18000, 9000, None]]))
    proposal = await call("edit_xlsx", body=body)
    if "preview_id" in proposal:
        applied = await call("edit_xlsx", body=dict(body, preview_only=False, preview_id=proposal["preview_id"],
                                                   output_name="Erweitert", quality_check=True))
        copied = workbook("Erweitert")
        results["append"] = dict(expansion=applied["comparison"]["table_expansion"],
                                 unchanged=workbook("Vertrieb").active["C3"].value,
                                 total=copied["Monate"]["D16"].value, dashboard=copied.active["C3"].value,
                                 warnings=applied["quality"]["warnings"][:4])
    else:
        results["append"] = proposal

    await create("Preise", [["Tee", 5], ["Kaffee", 10]], table_name="Preise")
    info = await call("inspect_xlsx", **upload("Preise"))
    edit = dict(**upload("Preise"), expected_version=info["source_version"],
                changes=[dict(sheet="Daten", range="B2:B3", values=[[5.5], [11]])])
    before = len(files)
    plan = await call("edit_xlsx", body=edit)
    apply = dict(edit, preview_id=plan["preview_id"], preview_only=False, output_name="Plus10")
    wrong = await call("edit_xlsx", body=dict(apply, changes=[dict(sheet="Daten", range="B2", values=[[55]])]))
    saved_before_approval = len(files)-before
    await call("edit_xlsx", body=apply)
    diff = await call("compare_xlsx", before_id="Preise", after_id="Plus10")
    results["approval"] = dict(changed_plan_rejected="error" in wrong, early_uploads=saved_before_approval,
                               saved=[c.value for c in workbook("Plus10").active["B"][1:]],
                               differences=diff["change_count"])

    await call("generate_excel", body=dict(file_name="Liste", sheets=[
        dict(name="Daten", headers=["Region", "Datum"], rows=[["Nord", "2026-01-01"]], table_name="Liste",
             columns={"Region": {"type": "text", "choices": ["Nord", "Süd"]}, "Datum": {"type": "date"}})]))
    info = await call("inspect_xlsx", **upload("Liste"))
    base = dict(**upload("Liste"), expected_version=info["source_version"])
    results["types"] = {}
    for key, address, value in [("choice", "A2", "West"), ("date", "B2", "2026-02-01")]:
        plan = dict(base, changes=[dict(sheet="Daten", range=address, values=[[value]])])
        proposed = await call("edit_xlsx", body=plan)
        if "preview_id" in proposed:
            await call("edit_xlsx", body=dict(plan, preview_id=proposed["preview_id"], preview_only=False, output_name=key))
            cell = workbook(key).active[address]
            results["types"][key] = dict(value=str(cell.value), type=cell.data_type, number_format=cell.number_format)
        else:
            results["types"][key] = proposed
    results["types"]["append"] = await call("edit_xlsx", body=dict(base, append_rows=dict(
        sheet="Daten", table_name="Liste", rows=[["West", "2026-02-01"]])))

    await call("generate_excel", body=dict(file_name="Swap", output_format="both", sheets=[
        dict(name="Daten", table_name="Preise", headers=["Artikel", "Preis"], rows=[["Tee", 10], ["Kaffee", 5]])]))
    compared = await call("inspect_document", **upload("Preise"), compare_pdf_id="Swap_pdf")
    results["swapped_pdf"] = {k: compared.get(k) for k in ("status", "text", "warnings", "unverified")}
    flat = await call("generate_excel", body=dict(file_name="Summe", sheets=[
        dict(name="Daten", headers=["Artikel", "Preis"], rows=[["Tee", 5], ["Kaffee", 10]],
             columns={"Preis": {"total": "sum"}}, total_label="Gesamt")]))
    if "error" not in flat:
        for area in ("A1:B3", "A1:B4"):
            total = await call("analyze_xlsx", body=dict(file_id="Summe", sheet="Daten", range=area, column="Preis"))
            results["plain_total_"+area] = total.get("groups", total)
    results["unsupported"] = await create("Function", [["A", {"formula": "SUMIF(A2:A3,1,B2:B3)"}], ["B", 3]])
    large = dict(file_name="Lager", sheets=[dict(name="Bestand", headers=["Anzahl"]+[f"Feld{i}" for i in range(9)],
                 rows=[[i]+["Artikel"]*9 for i in range(8000)])])
    await call("generate_excel", body=large)
    with ZipFile(BytesIO(files["Lager"])) as archive:
        xml_bytes = archive.getinfo("xl/worksheets/sheet1.xml").file_size
    overview = await call("inspect_xlsx", **upload("Lager"))
    aggregation = await call("analyze_xlsx", body=dict(file_id="Lager", sheet="Bestand", range="A1:A8001", column="Anzahl"))
    results["large"] = dict(arguments_bytes=len(json.dumps({"body": large}).encode()), sheet_bytes=xml_bytes,
                            used=overview["sheets"][0]["used_range"], analysis=aggregation)
    print(json.dumps(dict(observations=results, timings=timings), ensure_ascii=False, default=str))


async def main():
    logging.disable(logging.INFO)
    files = {}

    def upload_file(**kwargs):
        suffix = "_pdf" if kwargs["file_type"] == "pdf" else ""
        key = kwargs["filename"] + suffix
        files[key] = kwargs["file_data"].getvalue()
        return ({"url": key, "file_path_download": key}, {"id": key})

    def download_file(url, token, file_id):
        return BytesIO(files[file_id])

    preview = "--preview" in sys.argv
    if not preview:
        print(sys.version.split()[0], subprocess.check_output(["libreoffice", "--version"]).decode().strip())
    with ExitStack() as stack:
        stack.enter_context(patch("server.get_http_headers", return_value={"authorization": "Bearer audit"}))
        for module in ("utils.request_guard", "utils.office_export"):
            stack.enter_context(patch(module+".get_user_id", return_value="audit"))
        for module in ("tools.excel_tool", "utils.office_export"):
            stack.enter_context(patch(module+".download_file", side_effect=download_file))
        stack.enter_context(patch("utils.office_export.upload_file", side_effect=upload_file))
        stack.enter_context(patch("utils.office_export.create_knowledge"))
        async with Client(server.mcp) as client:
            await audit(client, files, preview)


if __name__ == "__main__":
    asyncio.run(main())
