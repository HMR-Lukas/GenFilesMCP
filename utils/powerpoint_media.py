"""Local SVG icons and opt-in providers. Credentials never accompany image downloads."""
import base64
from functools import lru_cache
from importlib import resources
from io import BytesIO
import json
import os
import re
from time import monotonic
from urllib.parse import urlencode, urlsplit

from PIL import Image, ImageOps
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.oxml import parse_xml
import urllib3

from utils.file_limits import check_image
from utils.web_image import _connection, download_web_image


@lru_cache(maxsize=1)
def _library():
    return json.loads(resources.files("src").joinpath("feather.json").read_text(encoding="utf-8"))


def icons():
    return _library()["icons"]


def media_options(query=""):
    terms = query[:120].lower().split()
    provider = os.getenv("GENFILES_PHOTO_PROVIDER", "off").lower()
    if provider != "openverse" and not (provider == "pexels" and os.getenv("GENFILES_PEXELS_KEY")):
        provider = "off"
    return {"icons": [name for name in icons() if all(t in name for t in terms)],
            "photo_provider": provider,
            "image_generation": bool(os.getenv("GENFILES_IMAGE_MODEL") and os.getenv("GENFILES_IMAGE_API_KEY"))}


def icon_data(name, color):
    import cairosvg
    if name not in icons() or not re.fullmatch("[0-9a-fA-F]{6}", color):
        raise ValueError("Unknown icon or color. Use list_powerpoint_media for icon names.")
    svg = (f'<svg xmlns="http://www.w3.org/2000/svg" width="384" height="384" viewBox="0 0 24 24" '
           f'fill="none" stroke="#{color}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round">'
           f'<!--{_library()["license"]}-->{icons()[name]}</svg>').encode()
    return BytesIO(cairosvg.svg2png(bytestring=svg)), svg


def attach_svg(slide, picture, svg):
    # Office uses the SVG extension, older readers retain the PNG fallback.
    package = slide.part.package
    part = Part(package.next_partname("/ppt/media/icon%d.svg"), "image/svg+xml", package, svg)
    rid = slide.part.relate_to(part, RT.IMAGE)
    blip = picture._element.blipFill.blip
    blip.append(parse_xml(
        '<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
        '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" '
        f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="{rid}"/>'
        '</a:ext></a:extLst>'))


def _api(endpoint, *, auth=None, payload=None):
    """Fixed HTTPS endpoints only, pinned IP, no redirects, retries, cookies or HTTP proxies."""
    parts = urlsplit(endpoint)
    headers = {"Host": parts.hostname, "Accept": "application/json", "Accept-Encoding": "identity",
               "User-Agent": "GenFilesMCP/1"}
    if auth:
        headers["Authorization"] = auth
    if payload:
        headers["Content-Type"] = "application/json"
    timeout = 120 if payload else 15
    limit = (16 if payload else 1) * 1024**2
    deadline = monotonic() + timeout
    with _connection(parts, "Image provider") as pool:
        with pool.urlopen("POST" if payload else "GET", parts.path + ("?"+parts.query if parts.query else ""),
                          body=json.dumps(payload).encode() if payload else None, headers=headers,
                          timeout=urllib3.Timeout(connect=5, read=timeout), retries=False, redirect=False,
                          preload_content=False) as response:
            if response.status != 200:
                raise ValueError(f"Image provider returned HTTP {response.status}.")
            buf = bytearray()
            for chunk in response.stream(65536, decode_content=False):
                if len(buf)+len(chunk) > limit or monotonic() > deadline:
                    raise ValueError("Image provider exceeded time or size limit.")
                buf.extend(chunk)
            return json.loads(buf)


def _search(provider, query):
    if provider == "pexels":
        result = _api("https://api.pexels.com/v1/search?" + urlencode({"query": query, "per_page": 5}),
                      auth=os.environ["GENFILES_PEXELS_KEY"])
        for item in result["photos"]:
            yield item["src"]["large2x"], item["photographer"], item["url"], "Pexels"
    else:
        params = urlencode({"q": query, "license": "cc0", "page_size": 5, "mature": "false"})
        result = _api("https://api.openverse.org/v1/images/?" + params)
        for item in result["results"]:
            if item.get("license") == "cc0" and not item.get("mature"):
                yield item["url"], item.get("creator") or "Openverse", item["foreign_landing_url"], "Openverse CC0"


def provider_image(spec):
    options = media_options()
    if spec.search and options["photo_provider"] == "off":
        raise ValueError("Photo search is disabled. Supply an image ID or public HTTPS URL.")
    if spec.prompt and not options["image_generation"]:
        raise ValueError("Image generation is disabled. Supply an image ID or public HTTPS URL.")
    try:
        if spec.search:
            for index, (url, author, source, origin) in enumerate(_search(options["photo_provider"], spec.search)):
                if index >= 3:
                    break
                if not source or not source.startswith("https://") or len(source) > 400 or not url:
                    continue
                try:
                    photo = download_web_image(url)
                except ValueError:
                    continue
                name = " ".join(str(author).split())[:90]
                return photo, f"{name} ({origin}) {source.split('?')[0]}"
            raise ValueError("No matching image with a usable credit. Try a different query.")
        model = os.environ["GENFILES_IMAGE_MODEL"]
        result = _api("https://api.openai.com/v1/images/generations",
                      auth="Bearer "+os.environ["GENFILES_IMAGE_API_KEY"],
                      payload={"model": model, "prompt": spec.prompt, "n": 1})
        stream = BytesIO(base64.b64decode(result["data"][0]["b64_json"], validate=True))
        check_image(stream)
        out = BytesIO()
        with Image.open(stream) as image:
            ImageOps.exif_transpose(image).convert("RGB").save(out, "JPEG", quality=94)
        out.seek(0)
        return out, f"OpenAI ({model})"
    except (OSError, KeyError, TypeError, IndexError, AttributeError, SyntaxError,
            urllib3.exceptions.HTTPError, Image.DecompressionBombError, json.JSONDecodeError):
        raise ValueError("Image provider unavailable or response invalid.") from None
