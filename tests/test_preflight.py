import io
import json
import sys
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

from scripts.run_recon import main, preflight


FIXTURES = Path(__file__).parent / "fixtures"


class PreflightTests(unittest.TestCase):
    def test_preflight_lists_files_companies_and_amount_fields_without_report(self):
        result = preflight(FIXTURES / "batch", {})
        self.assertEqual({item["company"] for item in result["files"]}, {"示例甲公司", "示例乙公司"})
        self.assertEqual(len(result["files"]), 2)
        self.assertTrue(all("opening_dr" in item["amount_fields"] for item in result["files"]))
        self.assertEqual(result["nonstandard_roots"], [])
        self.assertEqual(result["ambiguous_parties"], [])

    def test_preflight_surfaces_nonstandard_internal_account(self):
        result = preflight(FIXTURES / "nonstandard", {})
        self.assertEqual(result["nonstandard_roots"], ["1222"])

    def test_cli_preflight_needs_no_output_path_and_prints_json(self):
        output = io.StringIO()
        argv = ["run_recon.py", "--dir", str(FIXTURES / "batch"), "--preflight"]
        with mock.patch.object(sys, "argv", argv), redirect_stdout(output):
            main()
        result = json.loads(output.getvalue())
        self.assertEqual(len(result["files"]), 2)


if __name__ == "__main__":
    unittest.main()
