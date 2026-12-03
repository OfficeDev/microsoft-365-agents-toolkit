import sys
from pathlib import Path


project, name, value = sys.argv[1:]
if not value or any(char in value for char in "\r\n'"):
    sys.exit("Expected a non-empty, single-line project environment value without single quotes")

env_file = Path(project) / "env" / ".env.dev"
lines = env_file.read_bytes().decode("utf-8").splitlines(keepends=True)
prefix = name + "="
matches = [i for i, line in enumerate(lines) if line.startswith(prefix)]
if len(matches) != 1:
    sys.exit("The project environment variable must already exist exactly once")

expected = f"{name}='{value}'"
index = matches[0]
old = lines[index]
lines[index] = expected + old[len(old.rstrip("\r\n")):]
env_file.write_bytes("".join(lines).encode("utf-8"))
saved = env_file.read_text(encoding="utf-8").splitlines()
if [line for line in saved if line.startswith(prefix)] != [expected]:
    sys.exit("The project environment entry did not match after writing")
print("VSCUSE_PROJECT_ENVIRONMENT_UPDATED")
