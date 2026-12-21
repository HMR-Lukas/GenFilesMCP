"""Shared designs and persistent, session-scoped Open WebUI assets."""

import base64
from typing import get_args
from hashlib import sha256
from io import BytesIO
import os
from pathlib import Path
import re
import shutil
import subprocess
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from threading import RLock
from secrets import token_urlsafe
from time import monotonic
from utils.brand import StoredBrand, logo_png
from utils.powerpoint_design import Preset, legible
from utils.request_guard import current_owner
from utils.file_limits import check_office
from utils.powerpoint_template import open_template
from utils.web_image import download_web_template

from docx import Document
import requests

from utils.authorization import _get_bearer_token
from utils.google_fonts import google_files
from utils.get_user_id import get_user_id
from utils.word_design import PRESETS, WordLayout, resolve_layout
from utils.excel_design import PRESETS as EXCEL_PRESETS, ExcelStyle, resolve_excel
from utils.excel_read import ExcelError

SHARED = Path(__file__).resolve().parents[1] / "designs"
PERSONAL = Path.home() / ".genfiles"
QUOTA = int(os.getenv("DESIGN_QUOTA_MIB", "128")) * 1024**2
_LOCK = RLock()
_PREVIEWS = {}
LIMIT = 16 * 1024 * 1024
POWERPOINT = {".pptx", ".potx"}
TEMPLATES = {".docx", ".json"} | POWERPOINT
FONTS = {".ttf", ".otf"}


def session_owner(request, url):
    # A configured server API key is shared, so it cannot identify a caller.
    if not isinstance(request.get("headers"), dict):
        return None
    token = _get_bearer_token(request)
    return (current_owner.get() or get_user_id(url, token)) if token else None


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
        raise ValueError("Use a plain .docx, .pptx, .potx, .json, .ttf or .otf filename up to 100 characters.")
    return name


def _templates(owner):
    for base in roots(owner):
        for path in sorted((base / "templates").glob("*")):
            if path.is_file() and not path.is_symlink() and path.suffix.lower() in TEMPLATES:
                yield path


def _personal_files(owner):
    base = personal_root(owner)
    for folder in ("fonts", "templates"):
        for path in sorted((base / folder).glob("*")):
            if not path.is_symlink() and path.is_file() and path.suffix.lower() in FONTS | TEMPLATES:
                yield path


def _entry(path, font_info):
    stat = path.stat()
    identity = f"{path}:{stat.st_size}:{stat.st_mtime_ns}"
    return {"asset_id": sha256(identity.encode()).hexdigest()[:24],
            "name": path.name, "bytes": stat.st_size, "kind": path.parent.name,
            **font_info.get(str(path), {})}


def _fonts(owner):
    if not shutil.which("fc-list"):
        return {}
    with TemporaryDirectory() as tmp:
        result = subprocess.run(["fc-list", r"--format=%{file}\t%{family[0]}\t%{style[0]}\n"],
                                env=font_environment(Path(tmp), owner),
                                capture_output=True, check=True, timeout=15)
    records = {}
    for line in result.stdout.decode().splitlines():
        fields = line.split("\t")
        if len(fields) == 3:
            records.setdefault(fields[0], {"family": fields[1], "style": fields[2]})
    return records


def list_assets(owner):
    fonts = _fonts(owner)
    names = {p.name for p in _templates(owner)}
    excel = {n for n in names if n.lower().endswith(".excel.json")}
    powerpoint = {n for n in names if Path(n).suffix.lower() in POWERPOINT}
    profiles = {n for n in names if n.lower().endswith(".brand.json")}
    word = names - excel - powerpoint - profiles
    result = {"presets": list(PRESETS), "templates": sorted(word),
              "brands": sorted(profiles), "powerpoint_presets": list(get_args(Preset)),
              "powerpoint_templates": sorted(powerpoint),
              "excel_presets": list(EXCEL_PRESETS), "excel_templates": sorted(excel),
              "font_families": sorted({v["family"] for v in fonts.values()}), "personal_storage": bool(owner)}
    result["shared_templates"] = [p.name for p in _templates(None)]
    if owner:
        with _LOCK:
            files = [_entry(p, fonts) for p in _personal_files(owner)]
        result["personal"] = {"files": files, "used_bytes": sum(f["bytes"] for f in files),
                              "limit_bytes": QUOTA}
    return result


def delete_asset(request, url, asset_id, confirm=False, preview_id=None):
    owner = session_owner(request, url)
    if not owner:
        raise ValueError("A personal session is required.")
    with _LOCK:
        for path in _personal_files(owner):
            info = _entry(path, {})
            if info["asset_id"] == asset_id:
                now = monotonic()
                for key, (_, expiry) in list(_PREVIEWS.items()):
                    if expiry <= now:
                        _PREVIEWS.pop(key)
                key = (owner, asset_id)
                if confirm is not True:
                    if len(_PREVIEWS) >= 1024:
                        _PREVIEWS.pop(next(iter(_PREVIEWS)))
                    preview = token_urlsafe(18)
                    _PREVIEWS[key] = (preview, now + 300)
                    return {"file": info, "deleted": False, "preview_id": preview, "expires_in": 300}
                if not preview_id or _PREVIEWS.get(key, (None,))[0] != preview_id:
                    raise ValueError("A fresh preview for this file is required.")
                _PREVIEWS.pop(key)
                path.unlink()
                return {"file": info, "deleted": True, "scope": "personal"}
    raise ValueError("Personal file unavailable or changed. Refresh list_design_assets.")


def _store(owner, pending, files):
    # One MCP process owns this volume. Check the entire family before publishing any face.
    with _LOCK:
        current = {p: p.stat().st_size for p in _personal_files(owner)}
        plan = []
        for path, dest in pending:
            if dest.is_symlink():
                raise ValueError("Unsupported library entry.")
            if dest.exists():
                existing = dest.read_bytes()
                if path.read_bytes() == existing:
                    continue
                if existing != files[path.name] or path.suffix.lower() not in FONTS:
                    raise ValueError("Filename already used. Choose a different name.")
            current[dest] = path.stat().st_size
            plan.append((path, dest))
        if plan and (len(current) > 256 or sum(current.values()) > QUOTA):
            raise ValueError("Personal library full. Check list_design_assets and remove unused files.")
        for path, dest in plan:
            path.replace(dest)


def _settings(data):
    layout = WordLayout.model_validate_json(data)
    if layout.uses_template or layout.brand_name:
        raise ValueError("A JSON design cannot reference other templates.")
    return layout.model_dump(exclude_none=True, exclude_unset=True)


def load_brand(name, request, url):
    if not name:
        return {}, None
    if not _name(name).lower().endswith(".brand.json"):
        raise ValueError("Choose an exact filename from list_design_assets.brands.")
    path = next((p for p in _templates(session_owner(request, url)) if p.name == name), None)
    if not path or path.stat().st_size > LIMIT:
        raise ValueError("Unknown or oversized brand. Choose a filename from list_design_assets.brands.")
    try:
        brand = StoredBrand.model_validate_json(path.read_bytes())
        return brand.settings(), brand.logo()
    except (ValueError, OSError):
        raise ValueError("Invalid brand file. Check the settings and embedded logo.") from None


def load_excel_design(layout, request, url):
    template = {}
    if layout.template_name:
        name = _name(layout.template_name)
        path = next((p for p in _templates(session_owner(request, url)) if p.name == name), None)
        if not path:
            raise ExcelError("Unknown Excel design. Choose a filename from excel_templates.")
        try:
            settings = ExcelStyle.model_validate_json(path.read_bytes())
        except (ValueError, OSError) as exc:
            raise ExcelError("Cannot load this Excel design. Check the template settings.") from exc
        template = settings.model_dump(exclude_unset=True, exclude_none=True)
    brand, logo = load_brand(layout.brand_name, request, url)
    if "chart_colors" in brand:
        brand["chart_colors"] = brand["chart_colors"][:6]
    if "accent_color" in brand:
        brand["header_color"] = brand["accent_color"]
        brand["header_text_color"] = legible("FFFFFF", brand["header_color"])
    design = resolve_excel(layout, {**template, **brand})
    design._brand_logo = logo
    return design


def load_powerpoint_template(layout, request, url):
    if layout.template_url:
        data = download_web_template(layout.template_url, LIMIT).getvalue()
    elif layout.template_file_id:
        data = _fetch(f"{url.rstrip('/')}/api/v1/files/{layout.template_file_id}/content",
                      headers={"Authorization": _get_bearer_token(request)})
    else:
        name = _name(layout.template_name)
        path = next((p for p in _templates(session_owner(request, url)) if p.name == name), None)
        if not path or path.suffix.lower() not in POWERPOINT:
            raise ValueError("Choose a filename from powerpoint_templates.")
        if path.stat().st_size > LIMIT:
            raise ValueError("Template exceeds 16 MiB.")
        data = path.read_bytes()
    return open_template(data, analyze=layout.template_mode != "master")


def load_design(options, request, url):
    layout = WordLayout.model_validate(options or {})
    brand, logo = load_brand(layout.brand_name, request, url)
    brand.pop("chart_colors", None)

    def merged(defaults=None):
        opts = layout.model_dump(exclude_unset=True, exclude_none=True)
        if defaults is not None:
            opts.pop("template_name", None)
        design = resolve_layout({**(defaults or {}), **brand, **opts})
        design._brand_logo = logo
        return design

    if not layout.template_name:
        return merged(), None
    if layout.template_file_id:
        raise ValueError("Choose either template_name or template_file_id.")
    name = _name(layout.template_name)
    if name.lower().endswith(".brand.json"):
        raise ValueError("Use brand_name for a brand file.")
    if name.lower().endswith(".excel.json"):
        raise ValueError("Excel designs cannot be used for Word.")
    if Path(name).suffix.lower() in POWERPOINT:
        raise ValueError("PowerPoint designs cannot be used for Word.")
    owner = session_owner(request, url)
    path = next((p for p in _templates(owner) if p.name == name), None)
    if not path:
        raise ValueError("Unknown template. Use an exact filename from list_design_assets.")
    if path.suffix.lower() == ".json":
        return merged(_settings(path.read_bytes())), None
    return merged(), BytesIO(path.read_bytes())


def _fetch(url, *, headers=None, params=None, limit=LIMIT):
    deadline = monotonic() + 60
    with requests.get(url, headers=headers, params=params, timeout=(5, 15),
                      stream=True, allow_redirects=False) as response:
        if response.status_code != 200:
            raise ValueError(f"Asset download failed (HTTP {response.status_code}).")
        data = bytearray()
        for block in response.iter_content(65536):
            if monotonic() > deadline:
                raise ValueError("Asset download timed out.")
            if len(data) + len(block) > limit:
                raise ValueError("Asset exceeds the download size limit.")
            data.extend(block)
        return bytes(data)


def _validate_template(data, suffix):
    if suffix in POWERPOINT:
        open_template(data, analyze=False)
        return
    if suffix == ".json":
        _settings(data)
        return
    check_office(BytesIO(data), "docx")
    Document(BytesIO(data))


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


def save_asset(request, url, file_id=None, file_name=None, google_font=None, template_url=None, brand=None, logo_file_id=None):
    owner = session_owner(request, url)
    if not owner:
        raise ValueError("Personal storage requires a verified Open WebUI user session.")
    if brand is not None:
        if file_id or google_font or template_url or not file_name or not _name(file_name).lower().endswith(".brand.json"):
            raise ValueError("Use brand with a .brand.json file_name and optionally logo_file_id.")
        values = brand.settings()
        if logo_file_id:
            if not re.fullmatch(r"[a-zA-Z0-9_-]+", logo_file_id):
                raise ValueError("Invalid logo file ID.")
            payload = _fetch(f"{url.rstrip('/')}/api/v1/files/{logo_file_id}/content",
                             headers={"Authorization": _get_bearer_token(request)}, limit=2*1024**2)
            values["logo_base64"] = base64.b64encode(logo_png(payload)).decode("ascii")
        files = {file_name: StoredBrand(**values).model_dump_json(exclude_none=True).encode()}
    elif logo_file_id:
        raise ValueError("Use logo_file_id only with brand.")
    elif template_url:
        if file_id or google_font or not file_name or Path(_name(file_name)).suffix.lower() not in POWERPOINT:
            raise ValueError("Use template_url with only a .pptx or .potx file_name.")
        files = {file_name: download_web_template(template_url, LIMIT).getvalue()}
    elif google_font and not (file_id or file_name):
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
                if name.lower().endswith(".brand.json"):
                    StoredBrand.model_validate_json(data).logo()
                elif name.lower().endswith(".excel.json"):
                    ExcelStyle.model_validate_json(data)
                else:
                    _validate_template(data, suffix)
                templates.append(name)
                dest = base / "templates" / name
            dest.parent.mkdir(exist_ok=True)
            pending.append((path, dest))
        _store(owner, pending, files)
    return {"templates": templates, "font_families": sorted(families), "scope": "personal"}
