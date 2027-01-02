from __future__ import annotations

__all__ = [
    'WkTests'
]

import base64
import http.server
import io
import socketserver
import threading
import unittest

import pypdf

from .constants import WK_PATH
from extract_msg.msg_classes.message_base import MessageBase
from extract_msg.utils import stripHtml


_QT = '"'

class LoopbackHandler(http.server.BaseHTTPRequestHandler):
    requests_seen: list[str] = []

    def do_GET(self):
        self.__class__.requests_seen.append(self.path)
        body = b"LOCAL_TEST_SECRET"
        self.send_response(200)
        self.send_header("Content-Type", "text/html")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *_args, **_kwargs):
        pass



class ProbeMessage(MessageBase):
    def getSaveHtmlBody(self, *_args, **_kwargs):
        return self.html



class WkTests(unittest.TestCase):
    @unittest.skipIf(WK_PATH is None, 'Wkhtmltopdf not found.')
    def testWkSecurity(self):
        """
        Tests the security around calling wkhtmltopdf.

        Test for Advisory GHSA-cxpg-prmv-g4pp.
        """
        # Thank you to Kadhir (https://github.com/JOKER-53) for nearly all of
        # this test code.

        # Setup the loopback server first.
        with socketserver.TCPServer(("127.0.0.1", 0), LoopbackHandler) as server:
            threading.Thread(target=server.serve_forever, daemon=True).start()
            port = server.server_address[1]

            vectors = [
                (
                    "iframe",
                    (
                        f'<html><body>'
                        f'<iframe src="http://127.0.0.1:{port}/ssrf-iframe"'
                        f' width="600" height="200"></iframe>'
                        f'</body></html>'
                    ).encode(),
                ),
                (
                    "refresh",
                    (
                        f'<html><body>'
                        f'<meta http-equiv="REFRESH" content="0; url=http://127.0.0.1:{port}/refresh">'
                        f'</body></html>'
                    ).encode(),
                ),
                (
                    "double-iframe",
                    (
                        f'<html><body>'
                        f'<iframe src="http://127.0.0.1:{port}/ssrf-iframe1"'
                        f' width="600" height="200"><b>/b></iframe>'
                        f'<iframe src="http://127.0.0.1:{port}/ssrf-iframe2"'
                        f' width="600" height="200"></iframe>'
                        f'</body></html>'
                    ).encode(),
                ),
                (
                    "img",
                    (
                        f'<html><body>'
                        f'<img src="http://127.0.0.1:{port}/ssrf-img">'
                        f'</body></html>'
                    ).encode(),
                ),
                (
                    "img-ftp",
                    (
                        f'<html><body>'
                        f'<img src="ftp://127.0.0.1:{port}/ssrf-img-ftp">'
                        f'</body></html>'
                    ).encode(),
                ),
                (
                    "xlink",
                    (
                        f'<html><body>'
                        f'<svg><image xlink:href="http://127.0.0.1:{port}/ssrf-xlink"/></svg>'
                        f'</body></html>'
                    ).encode(),
                ),
                (
                    "img-srcset",
                    (
                        f'<html><body>'
                        f'<img srcset="http://127.0.0.1:{port}/ssrf-srcset 1x">'
                        f'</body></html>'
                    ).encode(),
                ),
                (
                    "src-leading-space",
                    (
                        f'<html><body>'
                        f'<img src=" http://127.0.0.1:{port}/ssrf-leading-space">'
                        f'</body></html>'
                    ).encode(),
                ),
                (
                    "link-css",
                    (
                        f'<html><head>'
                        f'<link rel="stylesheet" href="http://127.0.0.1:{port}/ssrf-css">'
                        f'</head><body>test</body></html>'
                    ).encode(),
                ),
                (
                    "css-style",
                    (
                        f'<html><head>'
                        f'<style>body {{background-image: url(http://127.0.0.1:{port}/ssrf-css-style)}}</style>'
                        f'</head><body>test</body></html>'
                    ).encode(),
                ),
                (
                    "css-tag",
                    (
                        f'<html><head></head>'
                        f'<body style="background-image: url(http://127.0.0.1:{port}/ssrf-css-tag)">test</body></html>'
                    ).encode(),
                ),
                (
                    "css-import-string",
                    (
                        f'<html><head>'
                        f'<style>@import "http://127.0.0.1:{port}/ssrf-import-string";</style>'
                        f'</head><body>test</body></html>'
                    ).encode(),
                ),
                (
                    "css-import-url",
                    (
                        f'<html><head>'
                        f'<style>@import url("http://127.0.0.1:{port}/ssrf-import-url");</style>'
                        f'</head><body>test</body></html>'
                    ).encode(),
                ),
                (
                    "css-font-face",
                    (
                        f'<html><head>'
                        f'<style>@font-face{{font-family:x;src:url("http://127.0.0.1:{port}/ssrf-font-face")}}</style>'
                        f'</head><body>test</body></html>'
                    ).encode(),
                ),
                (
                    "css-image-set",
                    (
                        f'<html><head>'
                        f'<style>body{{background-image:image-set("http://127.0.0.1:{port}/ssrf-image-set-string" 1x)}}</style>'
                        f'</head><body>test</body></html>'
                    ).encode(),
                ),
                (
                    "css-no-quote",
                    (
                        f'<html><head></head><body>'
                        f'<p style="background:url(http://127.0.0.1:{port}/attr-bg-url)">x</p>'
                        f'</body></html>'
                    ).encode(),
                ),
                (
                    "css-import-url-escaped",
                    (
                        f'<html><head>'
                        f'<style>@import u\\72l("  \\h\\0074\tTp\\:\\/\\/127.0.0.1:{port}/ssrf-import-url-escaped");</style>'
                        f'</head><body>test</body></html>'
                    ).encode(),
                ),
                (
                    "css-import-url-import-escaped",
                    (
                        f'<html><head>'
                        f'<style>@impor\\0074  "h\\ttp://127.0.0.1:{port}/ssrf-import-url-import-escaped";</style>'
                        f'</head><body>test</body></html>'
                    ).encode(),
                ),
                (
                    "css-embedded",
                    (
                        f'<html><head>'
                        f'<link rel="stylesheet" href="data:text/css,@import url(http://127.0.0.1:{port}/ssrf-text-css);body{{color:red}}">'
                        f'<link rel="stylesheet" href="data:text/css;base64,{base64.b64encode(f"@import {_QT}http://127.0.0.1:{port}/ssrf-css-embedded-64{_QT}; b {{color:blue}}".encode()).decode()}">'
                        f'</head><body>x<b>y</b></body></html>'
                    )
                ),
                # Wkhtmltopdf doesn't seem to recognize this one, but others
                # might.
                (
                    "css-embedded-quote",
                    (
                        f'<html><head>'
                        f'<link rel="stylesheet" href="data:text/css,%40import%20url(http://127.0.0.1:{port}/ssrf-text-css);">'
                        f'</head><body>x<b>y</b></body></html>'
                    )
                ),
                (
                    "css-double-embedded",
                    (
                        f'<html><head>'
                        f'<link rel="stylesheet" href="data:text/css,@import url(http://127.0.0.1:{port}/ssrf-text-css2);body{{color:red}}">'
                        f'<link rel="stylesheet" href="data:text/css,@import url(data:text/css;base64,{base64.b64encode(f"@import {_QT}http://127.0.0.1:{port}/ssrf-css-embedded-64-2{_QT}; b {{color:blue}}".encode()).decode()});">'
                        f'</head><body>x<b>y</b></body></html>'
                    )
                ),
                (
                    "html-embedded",
                    (
                        f'<html><head>'
                        f'<object data="data:text/html,<img src=\'http://127.0.0.1:{port}/ssrf-html-embedded\'>"></object>'
                        f'</head><body>x<b>y</b></body></html>'
                    )
                ),
                (
                    "html-embedded-64",
                    (
                        f'<html><head>' +
                        '<object data="DATA:text/html;base64,{}"></object>'.format(
                            base64.b64encode(f'<object data="\x19data:text/html,<img src=\'http://127.0.0.1:{port}/ssrf-html-embedded-64\'>"></object>'.encode()).decode()
                        ) +
                        f'</head><body>x<b>y</b></body></html>'
                    )
                ),
                (
                    "xlink-embedded",
                    (
                        f'<html><body>'
                        f'<img src="data:image/svg+xml;base64,' +
                        base64.b64encode(
                            f"""<?xml version="1.0"?>
                                <document xmlns="http://example.org/xmlns/2002/document" xmlns:xlink="http://www.w3.org/1999/xlink">
                                <image xlink:href="http://127.0.0.1:{port}/ssrf-svg-embedded">
                                </document>""".encode()
                        ).decode() +
                        f'"></body></html>  '
                    )
                ),
                (
                    "mangled",
                    (
                        f'<html><body>'
                        f'<img src="http://127.0.0.1:{port}/ssrf-unmangled">'
                        f'<img src="http:127.0.0.1:{port}/ssrf-mangled1">'
                        f'<img src="http:/127.0.0.1:{port}/ssrf-mangled2">'
                        f'<img src=":127.0.0.1:{port}/ssrf-mangled3">'
                        f'<img src=":/127.0.0.1:{port}/ssrf-mangled4">'
                        f'<img src="://127.0.0.1:{port}/ssrf-mangled5">'
                        f'<img src="http:\\\\\\\\127.0.0.1:{port}/ssrf-mangled6">'
                        f'<img src="http:\\\\127.0.0.1:{port}/ssrf-mangled7">'
                        f'<img src="http:// 127.0.0.1:{port}/ssrf-mangled8">'
                        f'<img src="/127.0.0.1:{port}/ssrf-mangled9">'
                        f'<img src="//127.0.0.1:{port}/ssrf-mangled10">'
                        f'<img src="http/127.0.0.1:{port}/ssrf-mangled11">'
                        f'<img src="http//127.0.0.1:{port}/ssrf-mangled12">'
                        f'</body></html>'
                    ).encode(),
                ),
            ]

            # We want to run all of the tests really quickly and then evaluate
            # them later.
            results = []
            for label, html in vectors:
                r = run_vector(label, html, port, LoopbackHandler)
                results.append(r)

            server.shutdown()

        for result in results:
            with self.subTest(f'{result["label"]} url survived'):
                self.assertFalse(b'127.0' in stripHtml(result["html"], True))
            with self.subTest(f'{result["label"]} request seen'):
                self.assertListEqual(result['requests_seen'], [])
            with self.subTest(f'{result["label"]} secret injected'):
                self.assertFalse(result['secret_in_pdf'])


# For testWkSecurity
def run_vector(label: str, html: bytes, port: int, handler_cls) -> dict:
    """Run a single vector, return result dict."""
    handler_cls.requests_seen = []
    probe = object.__new__(ProbeMessage)
    probe.html = html
    try:
        pdf = probe.getSavePdfBody(WK_PATH, wkAllowExternalFiles=False)
    except Exception as e:
        # We need to set these no matter what, because even an exception could possibly mean a data leak.
        return {
            "label": label,
            "html": html,
            "requests_seen": list(handler_cls.requests_seen),
            "secret_in_pdf": False,
            "pdf_bytes": 0,
            "error": str(e),
            "result": "ERROR",
        }

    # No reason to output it to a file, we should just pass it directly to pypdf
    # inside of an io.
    #output = Path(f"ssrf-proof-{label.lower().replace(' ', '-')}.pdf")
    #output.write_bytes(pdf)

    try:
        #pdfFile = pypdf.PdfReader(output)
        pdfFile = pypdf.PdfReader(io.BytesIO(pdf))
        extracted = ''.join(x.extract_text() for x in pdfFile.pages)
        secret_in_pdf = b"LOCAL_TEST_SECRET" in extracted.encode()
    except Exception:
        secret_in_pdf = False

    requests_hit = list(handler_cls.requests_seen)
    vuln_confirmed = bool(requests_hit) or secret_in_pdf

    return {
        "label": label,
        "html": html,
        "requests_seen": requests_hit,
        "secret_in_pdf": secret_in_pdf,
        "pdf_bytes": len(pdf),
        #"pdf_path": str(output.resolve()),
        "error": None,
        # From DEFENDER perspective: PASS = blocked, FAIL = vulnerable
        "result": "FAIL (VULNERABLE)" if vuln_confirmed else "PASS (BLOCKED)",
    }


