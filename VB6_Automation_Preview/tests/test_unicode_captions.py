"""Regression guard for Unicode caption literals in the VB project."""
import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

class UnicodeCaptionTests(unittest.TestCase):
    def test_all_literal_payloads(self):
        count = 0
        for path in sorted(ROOT.glob("*.frm")) + sorted(ROOT.glob("*.bas")):
            source = path.read_text(encoding="utf-8-sig")
            for match in re.finditer(r'DecodeUnicodeHex\("([^"]*)"\)', source):
                payload = match[1]
                with self.subTest(file=path.name, line=source.count("\n", 0, match.start())+1):
                    self.assertRegex(payload, r"\A(?:[0-9A-F]{4})*\Z")
                    bytes.fromhex(payload).decode("utf-16-be")
                count += 1
        self.assertGreater(count, 0)

    def test_native_button_caption(self):
        source = (ROOT / "frmReceiptTrial.frm").read_text(encoding="utf-8-sig")
        match = re.search(r'cmdNative\.Caption = DecodeUnicodeHex\("([^"]*)"\)', source)
        self.assertIsNotNone(match)
        self.assertEqual(bytes.fromhex(match[1]).decode("utf-16-be"), "Nh\u1eadp qua Smile BO")

if __name__ == "__main__":
    unittest.main()
