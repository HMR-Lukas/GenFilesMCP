"""Common checks before parsing Office packages and embedded images."""
from io import BytesIO
from pathlib import PurePosixPath
from zipfile import BadZipFile, ZipFile

from PIL import Image, UnidentifiedImageError

MAX_DOWNLOAD = 32 * 1024**2
MAX_EXPANDED = 64 * 1024**2
MAX_ENTRIES = 2048
MAX_PIXELS = 25_000_000
PARTS = {"docx": "word/document.xml", "xlsx": "xl/workbook.xml", "pptx": "ppt/presentation.xml"}


def check_image(stream):
    try:
        with Image.open(stream, formats=["PNG", "JPEG", "GIF", "WEBP", "BMP", "TIFF"]) as image:
            if image.width * image.height > MAX_PIXELS:
                raise ValueError("Image exceeds 25 megapixels.")
            image.verify()
    except (UnidentifiedImageError, OSError, Image.DecompressionBombError, SyntaxError):
        raise ValueError("Invalid or unsupported image.") from None
    finally:
        stream.seek(0)


def check_office(source, extension):
    try:
        if len(source.getbuffer()) > MAX_DOWNLOAD:
            raise ValueError("Office file exceeds 32 MiB.")
        with ZipFile(source) as archive:
            entries = archive.infolist()
            if len(entries) > MAX_ENTRIES or sum(e.file_size for e in entries) > MAX_EXPANDED:
                raise ValueError("Office package exceeds 2048 entries or 64 MiB uncompressed.")
            if PARTS[extension] not in archive.namelist():
                raise ValueError("The Office file does not match its extension.")
            seen = set()
            for entry in entries:
                name = entry.filename.lower()
                if (entry.flag_bits & 1 or name in seen or name.startswith("/") or
                        ".." in PurePosixPath(name).parts or "\\" in name):
                    raise ValueError("Invalid or encrypted Office package.")
                seen.add(name)
                if name.endswith("vbaproject.bin") or "/activex/" in name:
                    raise ValueError("Macro-enabled files and ActiveX objects are not supported.")
                if "/media/" in name and name.endswith((".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".tif", ".tiff")):
                    check_image(BytesIO(archive.read(entry)))
    except BadZipFile:
        raise ValueError("Provide a valid, unencrypted Office file.") from None
    finally:
        source.seek(0)
