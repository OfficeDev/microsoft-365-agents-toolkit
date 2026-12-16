import json
import os
from pathlib import Path
import re
import subprocess
import sys


CLI_LOGIN = r"""
import contextlib
import io
import json
import re
import sys
from azure.cli.core import get_default_cli

request = json.load(sys.stdin)
cli = get_default_cli()

def invoke(arguments):
    output, errors = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(output), contextlib.redirect_stderr(errors):
        status = cli.invoke(arguments, out_file=output)
    if status != 0:
        code = re.search(r"AADSTS\d+", output.getvalue() + errors.getvalue())
        raise RuntimeError(code.group() if code else "AzureCliAuthenticationFailed")
    return output.getvalue()

try:
    invoke(["login", "--username", request["account"], "--password", request["password"],
            "--tenant", request["tenant"], "--allow-no-subscriptions",
            "--output", "none", "--only-show-errors"])
    request["password"] = None
    account = json.loads(invoke(["account", "show", "--output", "json"]))
    if (account.get("tenantId", "").lower() != request["tenant"].lower()
            or account.get("user", {}).get("type") != "user"
            or account.get("user", {}).get("name", "").lower() != request["account"].lower()):
        raise RuntimeError("AzureCliIdentityMismatch")
    tenant = invoke(["account", "get-access-token", "--resource", "https://ai.azure.com",
                     "--query", "tenant", "--output", "tsv"]).strip()
    if tenant.lower() != request["tenant"].lower():
        raise RuntimeError("AzureCliTokenTenantMismatch")
    print(json.dumps({"account": account["user"]["name"], "tenant": tenant}))
except Exception as error:
    code = re.search(r"AADSTS\d+", str(error))
    print(code.group() if code else "AzureCliAuthenticationFailed", file=sys.stderr)
    sys.exit(1)
"""


def login_user(account, tenant, password):
    if not account or not re.fullmatch(r"[a-fA-F0-9-]{36}", tenant) or not password:
        raise RuntimeError("The intended CLI account, tenant and password are required.")
    environment = os.environ.copy()
    environment.pop("AZURE_ACCOUNT_PASSWORD", None)
    environment.update({
        "AZURE_LOGGING_ENABLE_LOG_FILE": "false",
        "AZURE_CORE_COLLECT_TELEMETRY": "false",
        "AZURE_CORE_ONLY_SHOW_ERRORS": "true",
        "AZURE_CORE_LOGIN_EXPERIENCE_V2": "off",
    })
    try:
        result = subprocess.run(
            ["/opt/az/bin/python3", "-I", "-c", CLI_LOGIN],
            input=json.dumps({"account": account, "tenant": tenant, "password": password}),
            text=True,
            capture_output=True,
            timeout=120,
            env=environment,
            check=False,
        )
    except (OSError, subprocess.TimeoutExpired) as error:
        raise RuntimeError("The app container could not complete Azure CLI user authentication.") from error
    if result.returncode:
        code = re.search(r"AADSTS\d+", result.stderr)
        diagnostic = code.group() if code else "AzureCliAuthenticationFailed"
        raise RuntimeError(f"Azure CLI user sign-in failed ({diagnostic}); no identity fallback or role changes were attempted.")
    try:
        metadata = json.loads(result.stdout)
    except json.JSONDecodeError as error:
        raise RuntimeError("Azure CLI authentication returned invalid identity metadata.") from error
    if (
        not isinstance(metadata, dict)
        or not isinstance(metadata.get("account"), str)
        or not isinstance(metadata.get("tenant"), str)
        or metadata.get("account", "").lower() != account.lower()
        or metadata.get("tenant", "").lower() != tenant.lower()
    ):
        raise RuntimeError("Azure CLI authentication returned a different account or tenant.")
    return metadata


def main(arguments):
    if len(arguments) != 3:
        raise RuntimeError("Expected the generated project, intended account and tenant.")
    project_dir, account, tenant = arguments
    project = Path(project_dir).resolve(strict=True)
    if Path.home() != Path("/home/vscode") or project.parent != Path("/home/vscode/AgentsToolkitProjects"):
        raise RuntimeError("Foundry CLI login must run as the app's VS Code user in its generated workspace.")
    workflow = (project / "m365agents.playground.yml").read_text(encoding="utf-8")
    if "foundry/prepare" not in workflow or "FOUNDRY_PROJECT_ENDPOINT" not in workflow:
        raise RuntimeError("The generated workspace is not configured for Foundry.")
    if os.environ.get("AZURE_ACCOUNT_NAME", "").lower() != account.lower():
        raise RuntimeError("The container's test account does not match the intended CLI user.")
    login_user(account, tenant, os.environ.get("AZURE_ACCOUNT_PASSWORD", ""))
    print("Verified the intended Foundry Azure CLI user and tenant.")


if __name__ == "__main__":
    main(sys.argv[1:])
