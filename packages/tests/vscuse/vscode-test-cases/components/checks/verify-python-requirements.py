import os
import subprocess
import sys
from pathlib import Path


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


def main(project_dir, requirements_path):
    project = Path(project_dir).resolve()
    venv_python = project / ".venv" / "bin" / "python"
    if not venv_python.is_file():
        raise AssertionError("Project virtual environment Python executable does not exist")
    env = {**os.environ, "PROJECT_DIR": str(project), "REQUIREMENTS_PATH": requirements_path}
    subprocess.run([str(venv_python), "-c", VENV_CHECK], env=env, check=True)
    subprocess.run([str(venv_python), "-m", "pip", "check"], env=env, check=True)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        raise SystemExit("Usage: verify-python-requirements.py <project_dir> <requirements_path>")
    main(sys.argv[1], sys.argv[2])
