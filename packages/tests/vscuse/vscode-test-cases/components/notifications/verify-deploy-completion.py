# Copyright (c) Microsoft Corporation.
# Licensed under the MIT license.

import hashlib
from fnmatch import fnmatchcase
import json
import os
from pathlib import Path
import re
import sys
import tempfile
import time

LOG_ROOT = Path("/tmp")
LOG_PATTERN = (
    "vscode-userdata-*/logs/*/window*/exthost/output_logging*/"
    "*Microsoft 365 Agents Toolkit.log"
)
STATE_ROOT = Path(tempfile.gettempdir()) / "vscuse-deploy-checkpoints"


def checkpoint_path(project_dir):
    if not Path(project_dir).is_absolute():
        raise ValueError("The project directory must be absolute")
    key = hashlib.sha256(project_dir.encode("utf-8")).hexdigest()
    return STATE_ROOT / (key + ".json")


def capture_checkpoint(project_dir):
    files = {}
    for path in sorted(LOG_ROOT.glob(LOG_PATTERN)):
        with path.open("rb") as stream:
            stat = os.fstat(stream.fileno())
            boundary = True
            if stat.st_size:
                stream.seek(-1, os.SEEK_END)
                boundary = stream.read(1) == b"\n"
            files[str(path.resolve())] = {
                "size": stat.st_size,
                "inode": stat.st_ino,
                "boundary": boundary,
            }
    if not files:
        raise RuntimeError("Toolkit lifecycle logs are unavailable before Deploy")
    STATE_ROOT.mkdir(parents=True, exist_ok=True)
    checkpoint_path(project_dir).write_text(json.dumps(files), encoding="utf-8")


def wait_for_completion(project_dir, timeout=900):
    checkpoint = checkpoint_path(project_dir)
    files = json.loads(checkpoint.read_text(encoding="utf-8"))
    if not isinstance(files, dict) or not files:
        raise ValueError("Invalid Deploy log checkpoint")
    for name, record in files.items():
        if (
            not isinstance(name, str)
            or not Path(name).resolve().is_relative_to(LOG_ROOT.resolve())
            or not fnmatchcase(
                Path(name).resolve().relative_to(LOG_ROOT.resolve()).as_posix(),
                LOG_PATTERN,
            )
            or not isinstance(record, dict)
            or type(record.get("size")) is not int
            or record["size"] < 0
            or type(record.get("inode")) is not int
            or type(record.get("boundary")) is not bool
        ):
            raise ValueError("Invalid Deploy log checkpoint")
    deadline = time.monotonic() + timeout
    while True:
        for name, record in files.items():
            with Path(name).open("rb") as stream:
                stat = os.fstat(stream.fileno())
                if stat.st_ino != record["inode"] or stat.st_size < record["size"]:
                    raise RuntimeError("Toolkit log changed during Deploy; rerun the case")
                stream.seek(record["size"])
                data = stream.read()
            if not record["boundary"]:
                data = data.partition(b"\n")[2]
            text = data.rpartition(b"\n")[0].decode("utf-8")
            started = False
            summary = False
            for line in text.splitlines():
                line = re.sub(r"\x1b\[[0-?]*[ -/]*[@-~]", "", line).strip()
                if line.endswith("Executing deploy"):
                    started = True
                    summary = False
                elif started and line.endswith("Execution summary:"):
                    summary = True
                elif summary and line.endswith(
                    "Lifecycle stage deploy was executed successfully."
                ):
                    checkpoint.unlink()
                    return
                elif summary and (
                    line.endswith("Lifecycle stage deploy failed.")
                    or line.endswith("Lifecycle stage deploy was not executed.")
                ):
                    raise RuntimeError("The current Deploy operation did not succeed")
        if time.monotonic() >= deadline:
            raise TimeoutError(
                f"Deploy did not log successful completion within {timeout} seconds"
            )
        time.sleep(1)


def main(argv):
    if len(argv) != 2 or argv[1] not in ("capture", "wait"):
        raise SystemExit("Usage: verify-deploy-completion.py <project_dir> <capture|wait>")
    if argv[1] == "capture":
        capture_checkpoint(argv[0])
        print("Captured Toolkit log positions before Deploy")
    else:
        wait_for_completion(argv[0])
        print("Verified fresh successful Deploy completion")


if __name__ == "__main__":
    main(sys.argv[1:])
