"""Bounded local Poppler analysis and page previews for the PDF actually exported."""

from io import BytesIO
from collections import Counter
import os
from pathlib import Path
import re
import shutil
import subprocess
import unicodedata
from tempfile import TemporaryDirectory
from threading import BoundedSemaphore
from time import monotonic

from lxml import etree
from PIL import Image, ImageDraw, ImageFont

from utils.file_limits import MAX_DOWNLOAD, check_office
from utils.quality_comparison import compare_content

_LIMIT = BoundedSemaphore(1)
MAX_PAGES = 60
MAX_TEXT = 12 * 1024**2


def worker_command(command, root, env):
    """Apply the same network restrictions to every child in the Docker image."""
    if os.getenv("GENFILES_OFFLINE_PDF") != "1":
        return command, env
    clean = {"HOME": str(root), "TMPDIR": str(root), "PATH": os.defpath, "LANG": "C.UTF-8"}
    if "FONTCONFIG_FILE" in env:
        clean["FONTCONFIG_FILE"] = env["FONTCONFIG_FILE"]
    return ["/usr/bin/python3", "-I", str(Path(__file__).with_name("offline_pdf.py")), *command], clean


def _run(root, deadline, program, *args):
    binary = shutil.which(program)
    if not binary:
        raise RuntimeError("Quality checks require poppler-utils.")
    command, env = worker_command([binary, *map(str, args)], root, {"LANG": "C.UTF-8", "PATH": os.defpath})
    path = root / "report.txt"
    with path.open("wb") as out:
        subprocess.run(command, cwd=root, env=env, stdout=out, stderr=subprocess.DEVNULL,
                       check=True, timeout=max(0.1, deadline - monotonic()))
    if path.stat().st_size > MAX_TEXT:
        raise ValueError("PDF text exceeds inspection limits.")
    return path.read_bytes()


def _logical_word(text):
    # Poppler's bounding-box output gives RTL words in visual order.
    if text and unicodedata.bidirectional(text[0]) in ("R", "AL") and all(
            unicodedata.bidirectional(c) in ("R", "AL", "NSM") for c in text):
        return text[::-1]
    return text


def _preview(run, directory, pages, single, *, raster_end=None, word_bounds=None, fills=None, contrast=None):
    size = 1600 if single else 440 if len(pages) > 6 else 600
    start, end = (1, raster_end) if raster_end else (pages[0], pages[-1])
    run("pdftoppm", "-png", "-scale-to", size, "-f", start, "-l", end, "input.pdf", "page")
    paths = sorted(directory.glob("page-*.png"), key=lambda p: int(p.stem.split("-")[-1]))
    if len(paths) != end-start+1:
        raise ValueError("Incomplete page preview.")
    files, blank = [], []
    for number, path in enumerate(paths, start):
        with Image.open(path) as image:
            if max(image.size) > size + 2:
                raise ValueError("Preview exceeds size limit.")
            if image.convert("L").getextrema()[0] >= 250:
                blank.append(number)
            if word_bounds and fills is not None:
                # Read visible ink, including diagrams and photos, excluding running bands.
                start_y, end_y = word_bounds
                body = image.convert("L").crop((0, int(start_y * image.height), image.width,
                                                int(end_y * image.height)))
                ink = body.point(lambda value: 255 if value < 230 else 0).getbbox()
                fills.append(round(100 * ink[3] / body.height) if ink else 0)
            if contrast is not None:
                contrast.measure(number, image)
            if number in pages:
                files.append(image.convert("RGB"))
    output = BytesIO()
    if single:
        files[0].save(output, "PNG")
    else:
        width = max(i.width for i in files) + 32
        height = max(i.height for i in files) + 54
        cols = min(3 if len(files) > 4 else 2, len(files))
        canvas = Image.new("RGB", (cols * width, height * ((len(files)+cols-1)//cols)), "#E5EBEF")
        draw = ImageDraw.Draw(canvas)
        font = ImageFont.load_default(size=17)
        for i, image in enumerate(files):
            x = i % cols * width + (width - image.width) // 2
            y = i // cols * height
            draw.text((x, y + 9), f"{pages[i]:02d}", fill="#224457", font=font)
            canvas.paste(image, (x, y + 36))
        canvas.save(output, "PNG")
    output.seek(0)
    return output, blank


def _sheet_outline(run, end):
    try:
        raw = run("pdftohtml", "-q", "-xml", "-i", "-stdout", "-l", end, "input.pdf")
        root = etree.fromstring(raw, etree.XMLParser(resolve_entities=False, no_network=True))
        items = [(node.text, int(node.get("page", 0))) for node in root.findall("outline/item")]
        starts = [page for _, page in items]
        if (not starts or starts != sorted(set(starts)) or starts[0] != 1 or starts[-1] > end
                or len(set(title for title, _ in items)) != len(items)):
            return {}
        return {name: list(range(start, stop)) for (name, start), stop in zip(items, starts[1:]+[end+1])}
    except (ValueError, RuntimeError, subprocess.SubprocessError, etree.XMLSyntaxError):
        return {}


def inspect_pdf(pdf, source=None, extension=None, preview_page=None, *, page_content=None, word_bounds=None):
    if len(pdf.getbuffer()) > MAX_DOWNLOAD or not pdf.getvalue().startswith(b"%PDF-"):
        raise ValueError("Provide a valid PDF up to 32 MiB.")
    if source is not None:
        check_office(source, extension)
    if not _LIMIT.acquire(timeout=15):
        raise RuntimeError("Document inspection busy. Retry later.")
    try:
        with TemporaryDirectory(prefix="genfiles-check-") as tmp:
            root = Path(tmp)
            (root / "input.pdf").write_bytes(pdf.getvalue())
            deadline = monotonic() + 45

            def run(program, *args):
                return _run(root, deadline, program, *args)

            info = run("pdfinfo", "input.pdf")
            match = re.search(rb"^Pages:\s+([0-9]+)", info, re.M)
            if not match or not int(match[1]):
                raise ValueError("PDF has no readable pages.")
            count = int(match[1])
            if preview_page is not None and not 1 <= preview_page <= count:
                raise ValueError(f"Choose a page from 1 to {count}.")
            pages = [preview_page] if preview_page else list(range(1, min(count, 6)+1))
            end = min(MAX_PAGES, count)
            xml = run("pdftotext", "-enc", "UTF-8", "-bbox-layout", "-l", end, "input.pdf", "-")
            root_xml = etree.fromstring(xml, parser=etree.XMLParser(no_network=True, resolve_entities=False))
            rendered = []
            slide_boxes = []
            edges = []
            for number, page in enumerate(root_xml.iter("{*}page"), 1):
                width, height = float(page.get("width")), float(page.get("height"))
                words = []
                boxes = []
                for word in page.iter("{*}word"):
                    x, y, right, bottom = (float(word.get(k)) for k in ("xMin", "yMin", "xMax", "yMax"))
                    if min(x, y, width-right, height-bottom) < 1:
                        edges.append(number)
                    words.append((_logical_word(word.text or ""), x, y))
                    if extension == "pptx":
                        boxes.append((word.text or "", x, y, right, bottom))
                rendered.append(words)
                if extension == "pptx":
                    slide_boxes.append((width, height, boxes))
                    if page_content is not None:
                        page_content.append(Counter(text for text, _, _ in words))
            if len(rendered) != end:
                raise ValueError("PDF text extraction did not cover all requested pages.")
            font_lines = run("pdffonts", "-l", end, "input.pdf").decode(errors="replace").splitlines()[2:]
            fonts = sorted({line.split()[0].split("+")[-1] for line in font_lines if line.strip()})
            excel = source is not None and extension == "xlsx"
            contrast = None
            if extension == "pptx" and source is not None and end == count:
                from utils.powerpoint_contrast import ContrastReview
                contrast = ContrastReview()
            if excel:
                from utils.excel_quality import inspect_workbook
                outline = _sheet_outline(run, end)
                try:
                    report = inspect_workbook(source, rendered, outline, complete=end == count)
                except Exception:
                    report = {"warnings": [], "unverified": ["workbook_inspection_unavailable"]}
                if not preview_page:
                    starts = [p[0] for p in outline.values()]
                    pages = sorted(list(dict.fromkeys(starts + pages))[:max(6, min(len(starts), 12))])
            else:
                report = compare_content(rendered, fonts, source, extension, complete=end == count,
                                         slide_boxes=slide_boxes, contrast=contrast)
            report.update(page_count=count, pages_checked=end, preview_pages=pages, pdf_fonts=[name[:120] for name in fonts[:80]])
            if edges:
                report["warnings"].append({"code": "text_near_page_edge", "pages": sorted(set(edges))})
            raster_end = end if (excel or extension == "pptx") and preview_page is None else None
            if word_bounds and 1 < count <= 12 and preview_page is None:
                raster_end = count
                report["body_fill_percent"] = []
            preview, blank = _preview(run, root, pages, preview_page is not None, raster_end=raster_end,
                                      word_bounds=word_bounds, fills=report.get("body_fill_percent"), contrast=contrast)
            if contrast is not None:
                report["visual"] = {"contrast_checked": contrast.checked, "low_contrast": len(contrast.warnings)}
                report["warnings"].extend(contrast.warnings)
                if contrast.truncated:
                    report["unverified"].append("slide_contrast_limit")
            broken = [i for i, words in enumerate(rendered, 1) if any("\ufffd" in text for text, _, _ in words)]
            if broken:
                report["warnings"].append({"code": "replacement_characters", "pages": broken})
            if excel or extension == "pptx":
                report["rasterized_pages"] = list(range(1, end+1)) if raster_end else pages
            if blank:
                report["warnings"].append({"code": "possibly_blank_page", "pages": blank})
            if extension == "pptx" and source is not None:
                from utils.powerpoint_schema import attach_schema
                attach_schema(report, source)
            report["status"] = ("review" if report["warnings"] else
                                "partial" if report["unverified"] else "no_issues_detected")
            return report, preview
    except (subprocess.CalledProcessError, subprocess.TimeoutExpired, etree.XMLSyntaxError):
        raise ValueError("Could not inspect this PDF. Check encryption, file validity and size.") from None
    finally:
        _LIMIT.release()
