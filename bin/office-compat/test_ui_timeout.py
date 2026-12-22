# SPDX-License-Identifier: MPL-2.0

"""Check the CI watchdog with isolated, short-lived test processes."""

import contextlib
from pathlib import Path
import sys
import tempfile
import unittest

from ui_timeout import run


class UITimeoutTest(unittest.TestCase):
    def setUp(self):
        root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        (root / "user/user").mkdir(parents=True)
        (root / "user/user/registrymodifications.xcu").write_text("original")
        (root / "done.core").mkdir()
        self.enterContext(contextlib.chdir(root / "done.core"))

    def batch(self, source, status, attempts):
        command = [sys.executable, "-c", """
import sys
import time
from pathlib import Path
profile = Path("../user/user/registrymodifications.xcu")
assert profile.read_text() == "original"
profile.write_text("changed")
count = Path("attempts")
with count.open("a") as out:
    out.write("x")
""" + source]
        self.assertEqual(run(command, seconds=0.5), status)
        self.assertEqual(Path("attempts").read_text(), "x" * attempts)

    def test_success(self):
        self.batch("sys.exit(0)", 0, 1)

    def test_exit_status_is_not_a_timeout(self):
        self.batch("sys.exit(124)", 124, 1)

    def test_failure_before_timeout(self):
        self.batch("print('test_one ... FAIL'); time.sleep(20)", 124, 1)

    def test_fresh_profile_after_timeout(self):
        self.batch("if count.read_text() == 'x': time.sleep(20)", 0, 2)

    def test_second_timeout(self):
        self.batch("time.sleep(20)", 124, 2)

    def test_failure_on_retry(self):
        self.batch("if count.read_text() == 'x': time.sleep(20)\nsys.exit(1)", 1, 2)


if __name__ == "__main__":
    unittest.main()
