import base64
import gzip
import re
import unittest
from unittest.mock import patch

import build_release as release


class ReleaseTest(unittest.TestCase):
    def test_offline_payload(self):
        html = release.build_html().decode('utf-8')
        data = re.search(r"const data = '([^']+)'", html).group(1)
        self.assertNotIn('<', data)
        packed = base64.b85decode(data.replace('.', '<'))
        css, body, scripts = gzip.decompress(packed).decode('utf-8').split('\0')
        self.assertEqual(css, (release.WEB / 'style.css').read_text(encoding='utf-8'))
        self.assertEqual(body.count('download="input.xlsx"'), 2)
        self.assertEqual(html.count(release.encode((release.ROOT / 'input.xlsx').read_bytes())), 1)
        self.assertEqual(scripts.count('JSZip v3.10.1 -'), 1)
        self.assertIn('globalThis.JSZip=', scripts)
        self.assertIn('function drawPayment(', scripts)

    def test_changed_vendor_keeps_standalone_jszip(self):
        paths = ['vendor/exceljs.min.js', 'vendor/jszip.min.js']
        files = [(release.WEB / p).read_text(encoding='utf-8') for p in paths]
        for i, path in enumerate(paths):
            changed = files.copy()
            changed[i] += '\n// updated'
            with self.subTest(path=path), patch('pathlib.Path.read_text', side_effect=changed):
                scripts = release.bundle_scripts(paths)
                self.assertEqual(scripts.count('JSZip v3.10.1 -'), 2)
                self.assertNotIn('globalThis.JSZip=', scripts)
