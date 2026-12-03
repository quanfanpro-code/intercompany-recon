import io
import sys
import unittest
from contextlib import redirect_stderr
from pathlib import Path
from unittest import mock

from scripts.run_recon import ReconError, build, main


FIXTURES = Path(__file__).parent / "fixtures"


class AdditionalErrorTests(unittest.TestCase):
    def test_empty_balance_table_is_rejected(self):
        with self.assertRaisesRegex(ReconError, "没有可核对的数据行"):
            build(
                FIXTURES / "empty", {}, "2026-12-31", "ending", 0.01, set(),
                nonstandard_confirmed=True,
            )

    def test_file_access_error_is_reported_without_traceback(self):
        error = io.StringIO()
        argv = ["run_recon.py", "--dir", "示例目录", "--preflight"]
        with mock.patch.object(sys, "argv", argv), mock.patch(
            "scripts.run_recon.preflight", side_effect=PermissionError("拒绝访问")
        ), redirect_stderr(error), self.assertRaises(SystemExit) as stopped:
            main()
        self.assertEqual(stopped.exception.code, 1)
        self.assertIn("核对未完成", error.getvalue())
        self.assertIn("拒绝访问", error.getvalue())
        self.assertNotIn("Traceback", error.getvalue())


if __name__ == "__main__":
    unittest.main()
