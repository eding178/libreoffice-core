# SPDX-License-Identifier: MPL-2.0

"""Bound a Linux gbuild UITest batch, including any blocked office process."""

import os
from pathlib import Path
import re
import shutil
import signal
import subprocess
import sys
import tempfile


FAILURE = re.compile(rb"(?m)(?:^|\s)(?:FAIL|ERROR|FAILED|unexpected success)(?:$|[: ])")


def run(command, seconds=720):
    # gbuild creates a separate done.core and a fresh profile for each batch.
    # Some batches preinstall custom configuration in that profile.
    profile = Path("../user")
    pristine = Path("pristine-profile")
    shutil.copytree(profile, pristine)
    for attempt in (1, 2):
        with tempfile.TemporaryFile() as output:
            with subprocess.Popen(command, start_new_session=True, stdout=output,
                                  stderr=subprocess.STDOUT,
                                  env=dict(os.environ, PYTHONUNBUFFERED="1")) as process:
                try:
                    status = process.wait(timeout=seconds)
                except subprocess.TimeoutExpired:
                    # The UI driver and soffice must both be gone before a retry.
                    os.killpg(process.pid, signal.SIGKILL)
                    process.wait()
                    status = None
            output.seek(0)
            log = output.read()
        sys.stdout.buffer.write(log)
        sys.stdout.buffer.flush()
        if status is not None:
            return status
        print(f"UITest timeout after {seconds}s on attempt {attempt}", flush=True)
        if attempt == 2 or FAILURE.search(log):
            return 124
        profile.rename("stalled-profile")
        pristine.rename(profile)
        print("Retrying the complete UITest batch with its original profile", flush=True)


if __name__ == "__main__":
    sys.exit(run(sys.argv[1:]))
