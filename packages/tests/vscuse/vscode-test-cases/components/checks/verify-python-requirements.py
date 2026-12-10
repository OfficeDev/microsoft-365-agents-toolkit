import os
import subprocess
import sys
import time
from pathlib import Path

USAGE = (
    "Usage: verify-python-requirements.py <project_dir> <requirements_path> "
    "[--wait-seconds <seconds>]"
)

VENV_CHECK = """\
import os
import sys
from importlib.metadata import version
from pathlib import Path
from pip._vendor.packaging.requirements import Requirement

project = Path(os.environ["PROJECT_DIR"]).resolve()
if Path(sys.prefix).resolve() != project / ".venv":
    raise AssertionError("The project virtual environment is not active")
requirements = (project / os.environ["REQUIREMENTS_PATH"]).read_text(encoding="utf-8")
checked = 0
for line in requirements.splitlines():
    line = line.strip()
    if not line or line.startswith("#"):
        continue
    requirement = Requirement(line)
    if requirement.marker and not requirement.marker.evaluate():
        continue
    installed = version(requirement.name)
    if not requirement.specifier.contains(installed, prereleases=True):
        raise AssertionError(f"Installed version does not satisfy {requirement.name}")
    checked += 1
if checked == 0:
    raise AssertionError("No active Python requirements were verified")
print(f"Verified {checked} installed Python requirements")
"""


def parse_args(argv):
    if len(argv) not in (2, 4):
        raise SystemExit(USAGE)
    project_dir, requirements_path = argv[0], argv[1]
    wait_seconds = 0.0
    if len(argv) == 4:
        if argv[2] != "--wait-seconds":
            raise SystemExit(USAGE)
        try:
            wait_seconds = float(argv[3])
        except ValueError as error:
            raise SystemExit(USAGE) from error
        if wait_seconds < 0:
            raise SystemExit(USAGE)
    return project_dir, requirements_path, wait_seconds


def check_once(project, requirements_path):
    venv_python = project / ".venv" / "bin" / "python"
    if not venv_python.is_file():
        raise AssertionError("Project virtual environment Python executable does not exist")
    env = {**os.environ, "PROJECT_DIR": str(project), "REQUIREMENTS_PATH": requirements_path}
    first = subprocess.run(
        [str(venv_python), "-c", VENV_CHECK],
        env=env,
        capture_output=True,
        text=True,
    )
    if first.returncode != 0:
        detail = (first.stderr or first.stdout or "venv check failed").strip()
        raise AssertionError(detail)
    second = subprocess.run(
        [str(venv_python), "-m", "pip", "check"],
        env=env,
        capture_output=True,
        text=True,
    )
    if second.returncode != 0:
        detail = (second.stderr or second.stdout or "pip check failed").strip()
        raise AssertionError(detail)
    return first.stdout.strip()


def main(argv):
    project_dir, requirements_path, wait_seconds = parse_args(argv)
    project = Path(project_dir).resolve()
    deadline = time.monotonic() + wait_seconds
    while True:
        try:
            summary = check_once(project, requirements_path)
            if summary:
                print(summary)
            return
        except (AssertionError, OSError):
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                raise
            time.sleep(min(2.0, remaining))


if __name__ == "__main__":
    main(sys.argv[1:])
