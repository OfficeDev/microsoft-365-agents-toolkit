import sys
from pathlib import Path


def set_lifecycle_env(lifecycle_path, targets, name, value):
    if not value:
        raise AssertionError("The variable value resolved to nothing")
    lines = lifecycle_path.read_text(encoding="utf-8").splitlines()
    target = next((index for index, line in enumerate(lines) if line.strip() in targets), None)
    if target is None:
        raise AssertionError(f"{lifecycle_path.name} writes no matching runtime environment file")
    header = next((index for index in range(target + 1, len(lines)) if lines[index].strip() == "envs:"), None)
    if header is None:
        raise AssertionError(f"{lifecycle_path.name} declares no envs mapping")
    indent = " " * (len(lines[header]) - len(lines[header].lstrip()) + 2)
    end = header + 1
    while end < len(lines) and (not lines[end].strip() or lines[end].startswith(indent)):
        end += 1
    kept = [line for line in lines[header + 1 : end] if not line.strip().startswith(name + ":")]
    lines[header + 1 : end] = kept + [indent + name + ": " + value]
    lifecycle_path.write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    written = [line for line in lifecycle_path.read_text(encoding="utf-8").splitlines() if line.strip().startswith(name + ":")]
    if written != [indent + name + ": " + value]:
        raise AssertionError("The variable was not written exactly once with its value")
    print(f"Updated {name} in {lifecycle_path.name}")


def set_remote_env(project_dir, name, value):
    if not value:
        raise AssertionError("The variable value resolved to nothing")
    bicep = Path(project_dir).resolve() / "infra" / "azure.bicep"
    lines = bicep.read_text(encoding="utf-8").splitlines()
    headers = [index for index, line in enumerate(lines) if line.strip() == "appSettings: ["]
    if len(headers) != 1:
        raise AssertionError("The App Service must declare exactly one appSettings array")
    name_line = "name: '" + name + "'"
    if any(line.strip() == name_line for line in lines):
        raise AssertionError("The remote environment variable already exists")
    header = headers[0]
    indent = " " * (len(lines[header]) - len(lines[header].lstrip()) + 2)
    entry = [
        indent + "{",
        indent + "  " + name_line,
        indent + "  value: '" + value + "'",
        indent + "}",
    ]
    lines[header + 1 : header + 1] = entry
    bicep.write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    written = bicep.read_text(encoding="utf-8").splitlines()
    if sum(line.strip() == name_line for line in written) != 1:
        raise AssertionError("The remote environment variable was not written exactly once")
    print(f"Updated {name} in infra/azure.bicep")


def set_openai_model(project_dir, relative_path, current):
    project = Path(project_dir).resolve()
    source_file = (project / relative_path).resolve()
    if project not in source_file.parents:
        raise AssertionError("The model file must remain inside the project")
    target = "gpt-4o-mini"
    text = source_file.read_text(encoding="utf-8")
    if text.count(current) != 1:
        raise AssertionError("The current OpenAI model must occur exactly once")
    source_file.write_text(text.replace(current, target), encoding="utf-8", newline="\n")
    written = source_file.read_text(encoding="utf-8")
    if current in written or written.count(target) != 1:
        raise AssertionError("The OpenAI model was not replaced exactly once")
    print(f"Updated model in {relative_path} to {target}")


def remove_file(project_dir, relative_path):
    project = Path(project_dir).resolve()
    target = (project / relative_path).resolve()
    try:
        target.relative_to(project)
    except ValueError as error:
        raise AssertionError("The removal path escaped the project directory") from error
    if not target.is_file():
        raise AssertionError("The file to remove does not exist")
    target.unlink()
    if target.exists():
        raise AssertionError("The file was not removed")
    print(f"Removed {relative_path}")


def set_workflow_version(project_dir, workflow_version):
    workflow_file = Path(project_dir).resolve() / "m365agents.yml"
    target = "version: " + workflow_version
    source_schema = "# yaml-language-server: $schema=https://aka.ms/m365-agents-toolkits/v1.12/yaml.schema.json"
    target_schema = source_schema.replace("v1.12", workflow_version)
    lines = workflow_file.read_text(encoding="utf-8").splitlines()
    matches = [index for index, line in enumerate(lines) if line.startswith("version:")]
    if len(matches) != 1:
        raise AssertionError("The workflow must contain exactly one top-level version")
    if lines.count(source_schema) != 1:
        raise AssertionError("The workflow must contain exactly one v1.12 schema directive")
    lines[matches[0]] = target
    lines[lines.index(source_schema)] = target_schema
    text = "\n".join(lines) + "\n"
    source_action = "  - uses: copilotAgent/publish"
    target_action = "  - uses: teamsApp/shareToOthers"
    if text.count(source_action) != 2:
        raise AssertionError("The workflow must contain exactly two copilotAgent/publish actions")
    text = text.replace(source_action, target_action)
    for scope in ("      scope: ${{AGENT_SCOPE}}\n", "      scope: tenant\n"):
        if text.count(scope) != 1:
            raise AssertionError("The workflow must contain the expected publish scope")
        text = text.replace(scope, "")
    published_app_id = "      appId: M365_PUBLISHED_APP_ID\n"
    if text.count(published_app_id) != 1:
        raise AssertionError("The workflow must contain the expected published app output")
    text = text.replace(published_app_id, published_app_id + "      shareLink: SHARE_LINK\n")
    workflow_file.write_text(text, encoding="utf-8", newline="\n")
    written = workflow_file.read_text(encoding="utf-8")
    written_lines = written.splitlines()
    if [line for line in written_lines if line.startswith("version:")] != [target]:
        raise AssertionError("The workflow version was not written exactly once")
    if [line for line in written_lines if line.startswith("# yaml-language-server:")] != [target_schema]:
        raise AssertionError("The workflow schema directive was not written exactly once")
    if source_action in written or written.count(target_action) != 2:
        raise AssertionError("The workflow actions were not converted exactly twice")
    if any(line.strip().startswith("scope:") for line in written_lines):
        raise AssertionError("The unsupported publish scopes were not removed")
    if written.count("      shareLink: SHARE_LINK") != 2:
        raise AssertionError("The legacy share outputs were not written exactly twice")
    print(f"Updated m365agents.yml to {workflow_version}")


def main(args):
    if len(args) < 3:
        raise SystemExit("Usage: update-workspace-config.py <action> <project_dir> <args...>")
    action, project_dir, *rest = args
    if action == "local-env" and len(rest) == 2:
        set_lifecycle_env(
            Path(project_dir).resolve() / "m365agents.local.yml",
            ("target: ./.localConfigs", "target: ./.env"),
            rest[0],
            rest[1],
        )
    elif action == "playground-env" and len(rest) == 2:
        set_lifecycle_env(
            Path(project_dir).resolve() / "m365agents.playground.yml",
            ("target: ./.localConfigs.playground",),
            rest[0],
            rest[1],
        )
    elif action == "remote-env" and len(rest) == 2:
        set_remote_env(project_dir, rest[0], rest[1])
    elif action == "openai-model" and len(rest) == 2:
        set_openai_model(project_dir, rest[0], rest[1])
    elif action == "remove-file" and len(rest) == 1:
        remove_file(project_dir, rest[0])
    elif action == "workflow-version" and len(rest) == 1:
        set_workflow_version(project_dir, rest[0])
    else:
        raise SystemExit(f"Unsupported workspace config action or arguments: {action}")


if __name__ == "__main__":
    main(sys.argv[1:])
