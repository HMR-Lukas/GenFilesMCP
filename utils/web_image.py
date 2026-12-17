"""Fetch public images and PowerPoint templates without Open WebUI credentials or cookies."""

import socket
from io import BytesIO
from ipaddress import ip_address
from time import monotonic
from urllib.parse import urljoin, urlsplit

import urllib3
from PIL import Image, ImageOps

MAX_BYTES = 10 * 1024 * 1024
MAX_PIXELS = 25_000_000
MAX_REDIRECTS = 3


class WebImageError(ValueError):
    """Public error message safe to return without disclosing URL parameters."""


def _connection(parts, kind):
    port = 443 if parts.scheme == "https" else None
    if not port or not parts.hostname or parts.username is not None or parts.port not in (None, port):
        raise WebImageError(f"Use a public HTTPS {kind.lower()} URL on its default port without credentials.")
    host = parts.hostname.encode("idna").decode("ascii")
    addresses = socket.getaddrinfo(host, port, type=socket.SOCK_STREAM)
    # Pin the connection to the checked address, including after redirects.
    # Prefer IPv4 for Docker networks without an IPv6 route.
    address = ip_address(min(addresses, key=lambda a: a[0] != socket.AF_INET)[4][0])
    if not address.is_global or address.is_multicast or address.is_reserved:
        raise WebImageError(f"{kind} URLs must point to a public Internet address.")
    return urllib3.HTTPSConnectionPool(
        str(address), port, server_hostname=host, assert_hostname=host, cert_reqs="CERT_REQUIRED"
    )


def _download(url, *, kind="Image", accept="image/*", limit=None):
    limit = MAX_BYTES if limit is None else limit
    deadline = monotonic() + 20
    for _ in range(MAX_REDIRECTS + 1):
        if monotonic() > deadline:
            raise WebImageError(f"{kind} download timed out.")
        parts = urlsplit(url)
        with _connection(parts, kind) as pool:
            target = parts.path or "/"
            if parts.query:
                target += "?" + parts.query
            with pool.urlopen(
                "GET", target, redirect=False, retries=False, preload_content=False,
                timeout=urllib3.Timeout(connect=5, read=8),
                headers={"Host": parts.netloc.encode("idna").decode("ascii"),
                         "Accept": accept, "Accept-Encoding": "identity", "User-Agent": "GenFilesMCP/1"},
            ) as response:
                if response.status in (301, 302, 303, 307, 308) and response.headers.get("Location"):
                    url = urljoin(url, response.headers["Location"])
                    continue
                if response.status != 200:
                    raise WebImageError(f"{kind} download failed (HTTP {response.status}).")
                data = BytesIO()
                for chunk in response.stream(65536, decode_content=False):
                    if monotonic() > deadline:
                        raise WebImageError(f"{kind} download timed out.")
                    if data.tell() + len(chunk) > limit:
                        raise WebImageError(f"{kind} exceeds the {limit / 1024**2:g} MiB download limit.")
                    data.write(chunk)
                data.seek(0)
                return data
    raise WebImageError(f"Too many redirects for the {kind.lower()} URL.")


def download_web_template(url: str, limit: int) -> BytesIO:
    """Apply the same public address checks and redirect policy as for images."""
    try:
        return _download(url, kind="Template", accept="*/*", limit=limit)
    except WebImageError:
        raise
    except (OSError, ValueError, urllib3.exceptions.HTTPError):
        raise ValueError("Cannot download the template. Use a public HTTPS direct link.") from None


def download_web_image(url: str) -> BytesIO:
    try:
        data = _download(url)
    except WebImageError:
        raise
    except (OSError, ValueError, urllib3.exceptions.HTTPError):
        raise WebImageError("Could not download the image. Check the public URL and try again.") from None

    try:
        with Image.open(data, formats=["PNG", "JPEG", "GIF", "WEBP", "BMP"]) as image:
            if image.width * image.height > MAX_PIXELS:
                raise WebImageError("Image exceeds the 25 megapixel limit.")
            image.load()
            # Word cannot display WebP. Embed the first frame of animated images.
            output = BytesIO()
            frame = ImageOps.exif_transpose(image)
            if image.format == "JPEG":
                frame.convert("RGB").save(output, "JPEG", quality=95)
            else:
                frame.convert("RGBA").save(output, "PNG")
            output.seek(0)
            return output
    except WebImageError:
        raise
    except (OSError, ValueError, SyntaxError, Image.DecompressionBombError):
        raise WebImageError("Use a direct link to a valid PNG, JPEG, GIF, WebP or BMP image.") from None
