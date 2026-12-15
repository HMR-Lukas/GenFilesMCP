from contextlib import closing
from hashlib import sha256
import os
from pathlib import Path
import shutil
import socket
import ssl
import subprocess
from tempfile import TemporaryDirectory
from threading import Thread
import unittest
from unittest.mock import patch

from utils import google_fonts as google


class FontDownloadTests(unittest.TestCase):
    def test_limited_trust(self):
        ctx = google._context()
        self.assertTrue(ctx.check_hostname)
        self.assertEqual(ctx.verify_mode, ssl.CERT_REQUIRED)
        roots = {sha256(c).hexdigest() for c in ctx.get_ca_certs(True)}
        self.assertTrue(roots and roots <= google._ROOTS)

    def test_only_exact_google_paths(self):
        for url in ["http://fonts.gstatic.com/s/a/v1/a.ttf", "https://fonts.gstatic.com.evil.invalid/s/a/v1/a.ttf",
                    "https://fonts.gstatic.com/s/a/v1/../a.ttf", "/s/a/v1/file.ttf"]:
            with self.subTest(url=url), patch.object(google, "_download", return_value=f"url({url})".encode()) as get:
                with self.assertRaises(ValueError):
                    google.google_files("Example")
                self.assertTrue(all(call.args[1] == "/css2" for call in get.call_args_list))
        with patch.object(google, "_download", side_effect=[b"url(https://fonts.gstatic.com/s/a/v1/a.ttf)", b"font"]) as get:
            self.assertEqual(list(google.google_files("Example").values()), [b"font"])
            self.assertEqual(get.call_args.args[1], "/s/a/v1/a.ttf")

    def test_no_redirect(self):
        with patch.object(google, "HTTPSConnection") as connection:
            client = connection.return_value
            client.getresponse.return_value.__enter__.return_value.status = 302
            with self.assertRaisesRegex(ValueError, "302"):
                google._download(google._context(), "/css2", family="Inter")
            client.request.assert_called_once_with("GET", "/css2?family=Inter")

    @unittest.skipUnless(shutil.which("openssl"), "OpenSSL CLI required")
    def test_untrusted_certificate_for_correct_hostname(self):
        with TemporaryDirectory() as tmp, closing(socket.socket()) as listener:
            cert, key = Path(tmp) / "cert.pem", Path(tmp) / "key.pem"
            subprocess.run(["openssl", "req", "-x509", "-nodes", "-newkey", "rsa:2048",
                            "-keyout", str(key), "-out", str(cert), "-days", "1",
                            "-subj", "/CN=fonts.googleapis.com", "-addext", "subjectAltName=DNS:fonts.googleapis.com"],
                           capture_output=True, check=True, timeout=10)
            server = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
            server.load_cert_chain(cert, key)
            listener.bind(("127.0.0.1", 0))
            listener.listen()
            listener.settimeout(4)

            def accept():
                with listener.accept()[0] as peer:
                    try:
                        server.wrap_socket(peer, server_side=True).close()
                    except ssl.SSLError:
                        pass

            thread = Thread(target=accept)
            thread.start()
            connect = socket.create_connection
            with patch.dict(os.environ, SSL_CERT_FILE=str(cert), REQUESTS_CA_BUNDLE=str(cert)), \
                    patch("socket.create_connection", side_effect=lambda *a, **k: connect(listener.getsockname(), 4)):
                with self.assertRaises(ssl.SSLCertVerificationError):
                    google.google_files("Inter")
            thread.join(5)
