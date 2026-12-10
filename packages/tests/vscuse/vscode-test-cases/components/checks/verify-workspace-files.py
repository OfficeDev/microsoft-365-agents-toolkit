import sys
from pathlib import Path

USAGE = (
    "Usage: verify-workspace-files.py <project_dir> --path <relative_path> "
    "(--exists | --absent) [--contains <text> ...] [--not-contains <text> ...]"
)


def parse_args(argv):
    if len(argv) < 4:
        raise SystemExit(USAGE)
    project_dir = argv[0]
    rel_path = None
    expected_exists = None
    contains = []
    not_contains = []
    index = 1
    while index < len(argv):
        flag = argv[index]
        if flag == "--path":
            if rel_path is not None or index + 1 >= len(argv):
                raise SystemExit(USAGE)
            rel_path = argv[index + 1]
            index += 2
        elif flag == "--exists":
            if expected_exists is not None:
                raise SystemExit(USAGE)
            expected_exists = True
            index += 1
        elif flag == "--absent":
            if expected_exists is not None:
                raise SystemExit(USAGE)
            expected_exists = False
            index += 1
        elif flag == "--contains":
            if index + 1 >= len(argv):
                raise SystemExit(USAGE)
            contains.append(argv[index + 1])
            index += 2
        elif flag == "--not-contains":
            if index + 1 >= len(argv):
                raise SystemExit(USAGE)
            not_contains.append(argv[index + 1])
            index += 2
        else:
            raise SystemExit(f"Unknown argument: {flag}\n{USAGE}")
    if not rel_path or expected_exists is None:
        raise SystemExit(USAGE)
    if not expected_exists and (contains or not_contains):
        raise SystemExit("--absent cannot be combined with --contains or --not-contains")
    return project_dir, rel_path, expected_exists, contains, not_contains


def main(argv):
    project_dir, rel_path, expected_exists, contains, not_contains = parse_args(argv)
    if Path(rel_path).is_absolute():
        raise AssertionError("File assertion escaped the project directory")
    project = Path(project_dir).resolve()
    target = (project / rel_path).resolve()
    try:
        target.relative_to(project)
    except ValueError as error:
        raise AssertionError("File assertion escaped the project directory") from error
    exists = target.is_file()
    if exists != expected_exists:
        raise AssertionError(f"Unexpected file existence for {rel_path}")
    if exists:
        content = target.read_text(encoding="utf-8")
        for expected in contains:
            if expected not in content:
                raise AssertionError(f"Expected content is absent from {rel_path}")
        for unexpected in not_contains:
            if unexpected in content:
                raise AssertionError(f"Unexpected content is present in {rel_path}")
    print(f"Verified workspace file assertion for {rel_path}")


if __name__ == "__main__":
    main(sys.argv[1:])
