"""Direct, authenticated downloads from Google Fonts, independent of OWUI credentials."""

from contextlib import closing
from hashlib import sha256
from http.client import HTTPSConnection
import re
import ssl
from urllib.parse import urlencode

import requests

# DER fingerprints of GTS Root R1-R4, https://pki.goog/repository/
# Intersect these with the shipped CA bundle so a removed root stays removed.
_ROOTS = {
    "d947432abde7b7fa90fc2e6b59101b1280e0e1c7e4e40fa3c6887fff57a7f4cf",
    "8d25cd97229dbf70356bda4eb3cc734031e24cf00fafcfd32dc76eb5841c7ea8",
    "34d8a73ee208d9bcdb0d956520934b4e40e69482596e8b6f73c8426b010a6f48",
    "349dfa4058c5e263123b398ae795573c4e1313c83fe68f93556cd5e8031b3c7d",
}
_FONT_PATH = re.compile(r"/s/[a-z0-9]+/v[0-9]+/[a-zA-Z0-9_-]+\.ttf")


def _context():
    bundle = ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
    bundle.load_verify_locations(cafile=requests.certs.where())
    ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
    ctx.minimum_version = ssl.TLSVersion.TLSv1_2
    for der in bundle.get_ca_certs(binary_form=True):
        if sha256(der).hexdigest() in _ROOTS:
            ctx.load_verify_locations(cadata=der)
    if not ctx.get_ca_certs():
        raise ValueError("Google Fonts trust anchors unavailable. Update the server CA bundle.")
    return ctx


def _download(ctx, path, *, family=None):
    if family is not None and path == "/css2":
        host = "fonts.googleapis.com"
        path += "?" + urlencode({"family": family})
        limit = 256 * 1024
    elif family is None and _FONT_PATH.fullmatch(path):
        host = "fonts.gstatic.com"
        limit = 16 * 1024 * 1024
    else:
        raise ValueError("Unexpected Google Fonts endpoint.")
    # No redirect handling, environment proxies, cookies or automatic credentials.
    with closing(HTTPSConnection(host, timeout=12, context=ctx)) as conn:
        conn.request("GET", path)
        with conn.getresponse() as response:
            if family is not None and response.status == 400:
                return None  # Try the next supported set of styles.
            if response.status != 200:
                raise ValueError(f"Google Fonts download failed (HTTP {response.status}).")
            if family is not None and response.headers.get_content_type() != "text/css":
                raise ValueError("Expected a Google Fonts stylesheet.")
            data = response.read(limit + 1)
            if len(data) > limit or response.length:
                raise ValueError("Oversized or incomplete Google Fonts response.")
            return data


def google_files(family):
    if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9 -]{0,79}", family):
        raise ValueError("Provide the Google Fonts family name, e.g. Open Sans.")
    ctx = _context()
    for styles in (":ital,wght@0,400;0,700;1,400;1,700", ":wght@400;700", ""):
        css = _download(ctx, "/css2", family=family + styles)
        if not css:
            continue
        urls = list(dict.fromkeys(re.findall(r"url\(([^)]+)\)", css.decode())))
        paths = [url.removeprefix("https://fonts.gstatic.com") for url in urls]
        if not 1 <= len(paths) <= 4 or any(
                url == path or not _FONT_PATH.fullmatch(path) for url, path in zip(urls, paths)):
            continue
        files = {}
        for path in paths:
            data = _download(ctx, path)
            files["google-" + sha256(data).hexdigest() + ".ttf"] = data
        return files
    raise ValueError("Google Fonts supplied no compatible TTF. Check the family name or upload a TTF/OTF.")
