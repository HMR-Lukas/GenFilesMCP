"""Shared designs and persistent, session-scoped Open WebUI assets."""

from hashlib import sha256
from io import BytesIO
import os
from pathlib import Path
import re
import shutil
import subprocess
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile

from docx import Document
import requests

from utils.authorization import _get_bearer_token
from utils.google_fonts import google_files
from utils.get_user_id import get_user_id
from utils.word_design import PRESETS, WordLayout, resolve_layout

SHARED = Path(__file__).resolve().parents[1] / "designs"
PERSONAL = Path.home() / ".genfiles"
LIMIT = 16 * 1024 * 1024
TEMPLATES = {".docx", ".json"}
FONTS = {".ttf", ".otf"}


def session_owner(request, url):
    # A configured server API key is shared, so it cannot identify a caller.
    if not isinstance(request.get("headers"), dict):
        return None
    token = _get_bearer_token(request)
    return get_user_id(url, token) if token else None


def personal_root(owner):
    return PERSONAL / sha256(str(owner).encode()).hexdigest()


def roots(owner):
    if owner:
        yield personal_root(owner)
    yield SHARED


def font_environment(work, owner):
    """Use a separate fontconfig configuration for each LibreOffice process."""
    config = ET.Element("fontconfig")
    ET.SubElement(config, "include").text = "/etc/fonts/fonts.conf"
    for base in roots(owner):
        directory = base / "fonts"
        if directory.is_dir():
            ET.SubElement(config, "dir").text = str(directory)
    path = work / "fonts.conf"
    ET.ElementTree(config).write(path, encoding="utf-8")
    return dict(os.environ, FONTCONFIG_FILE=str(path))


def _name(name):
    if not re.fullmatch(r"[\w(][\w .()@+-]{0,99}", name) or Path(name).suffix.lower() not in TEMPLATES | FONTS:
        raise ValueError("Use a plain .docx, .json, .ttf or .otf filename up to 100 characters.")
    return name


def _templates(owner):
    for base in roots(owner):
        for path in sorted((base / "templates").glob("*")):
            if path.is_file() and not path.is_symlink() and path.suffix.lower() in TEMPLATES:
                yield path


def list_assets(owner):
    fonts = []
    if shutil.which("fc-list"):
        with TemporaryDirectory() as tmp:
            result = subprocess.run(["fc-list", r"--format=%{family[0]}\n"],
                                    env=font_environment(Path(tmp), owner),
                                    capture_output=True, check=True, timeout=15)
            fonts = sorted(set(result.stdout.decode().splitlines()))
    return {"presets": list(PRESETS), "templates": sorted({p.name for p in _templates(owner)}),
            "font_families": fonts, "personal_storage": bool(owner)}


def _settings(data):
    layout = WordLayout.model_validate_json(data)
    if layout.uses_template:
        raise ValueError("A JSON design cannot reference other templates.")
    return layout.model_dump(exclude_none=True, exclude_unset=True)


def load_design(options, request, url):
    layout = WordLayout.model_validate(options or {})
    if not layout.template_name:
        return resolve_layout(layout), None
    if layout.template_file_id:
        raise ValueError("Choose either template_name or template_file_id.")
    name = _name(layout.template_name)
    owner = session_owner(request, url)
    path = next((p for p in _templates(owner) if p.name == name), None)
    if not path:
        raise ValueError("Unknown template. Use an exact filename from list_design_assets.")
    if path.suffix.lower() == ".json":
        custom = layout.model_dump(exclude_unset=True, exclude_none=True, exclude={"template_name"})
        return resolve_layout({**_settings(path.read_bytes()), **custom}), None
    return resolve_layout(layout), BytesIO(path.read_bytes())


def _fetch(url, *, headers=None, params=None, limit=LIMIT):
    with requests.get(url, headers=headers, params=params, timeout=(5, 15),
                      stream=True, allow_redirects=False) as response:
        if response.status_code != 200:
            raise ValueError(f"Asset download failed (HTTP {response.status_code}).")
        data = bytearray()
        for block in response.iter_content(65536):
            if len(data) + len(block) > limit:
                raise ValueError("Asset exceeds the download size limit.")
            data.extend(block)
        return bytes(data)


def _validate_template(data, suffix):
    if suffix == ".json":
        _settings(data)
        return
    try:
        with ZipFile(BytesIO(data)) as archive:
            if (sum(entry.file_size for entry in archive.infolist()) > 64 * 1024 * 1024
                    or any(n.lower().endswith("vbaproject.bin") for n in archive.namelist())):
                raise ValueError("Unsupported template.")
        Document(BytesIO(data))
    except (BadZipFile, KeyError, ValueError, RuntimeError, SyntaxError):
        raise ValueError("Provide a valid macro-free DOCX under 64 MiB uncompressed.") from None


def _font_family(path):
    if not shutil.which("ots-sanitize"):
        raise ValueError("Font upload requires OpenType Sanitizer on the server.")
    clean = path.with_suffix(".sanitized")
    result = subprocess.run(["ots-sanitize", str(path), str(clean)], timeout=12,
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    if result.returncode or not clean.is_file() or clean.stat().st_size > LIMIT:
        raise ValueError("Font failed OpenType validation.")
    clean.replace(path)
    if not shutil.which("fc-scan"):
        raise ValueError("Font upload requires fontconfig on the server.")
    result = subprocess.run(["fc-scan", r"--format=%{family[0]}\n", str(path)],
                            capture_output=True, timeout=10)
    family = result.stdout.decode().strip()
    if result.returncode or not family:
        raise ValueError("Invalid font. Upload a TTF or OTF file.")
    return family.splitlines()[0]


def save_asset(request, url, file_id=None, file_name=None, google_font=None):
    owner = session_owner(request, url)
    if not owner:
        raise ValueError("Personal storage requires a verified Open WebUI user session.")
    if google_font and not (file_id or file_name):
        files = google_files(google_font.strip())
    elif not google_font and file_name and re.fullmatch(r"[\w-]+", file_id or ""):
        name = _name(file_name)
        files = {name: _fetch(f"{url.rstrip('/')}/api/v1/files/{file_id}/content",
                              headers={"Authorization": _get_bearer_token(request)})}
    else:
        raise ValueError("Pass google_font alone or both file_id and file_name.")
    base = personal_root(owner)
    base.mkdir(parents=True, exist_ok=True)
    families = set()
    templates = []
    with TemporaryDirectory(dir=base) as tmp:
        pending = []
        for name, data in files.items():
            suffix = Path(name).suffix.lower()
            path = Path(tmp) / name
            path.write_bytes(data)
            if suffix in FONTS:
                if data[:4] not in (b"\x00\x01\x00\x00", b"OTTO"):
                    raise ValueError("Expected a TTF or OTF font.")
                family = _font_family(path)
                if google_font and family.casefold() != google_font.strip().casefold():
                    raise ValueError("Downloaded font family differs from the requested family.")
                families.add(family)
                dest = base / "fonts" / name
            else:
                _validate_template(data, suffix)
                templates.append(name)
                dest = base / "templates" / name
            dest.parent.mkdir(exist_ok=True)
            pending.append((path, dest))
        for path, dest in pending:
            try:
                os.link(path, dest)
            except FileExistsError:
                existing = dest.read_bytes()
                if existing == files[path.name] and path.suffix.lower() in FONTS:
                    # Upgrade a byte-identical upload from before OTS was enabled.
                    path.replace(dest)
                elif path.read_bytes() != existing:
                    raise ValueError("Filename already used. Choose a different name.") from None
    return {"templates": templates, "font_families": sorted(families), "scope": "personal"}
