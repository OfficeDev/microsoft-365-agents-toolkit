const assert = require("node:assert/strict");
const path = require("node:path");
const { spawnSync } = require("node:child_process");
const test = require("node:test");

const helper = path.resolve(
  __dirname,
  "../components/authentication/azure/cli-user-login.py",
);
const harness = String.raw`
import importlib.util
import json
import os
import sys
from types import SimpleNamespace
from unittest.mock import patch

spec = importlib.util.spec_from_file_location("foundry_cli_user", sys.argv[1])
module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(module)
account = "test004@tenant.example.com"
tenant = "11111111-1111-1111-1111-111111111111"
secret = "test-secret-must-not-be-logged"
mode = sys.argv[2]
metadata = {"account": account, "tenant": tenant}
response = SimpleNamespace(returncode=0, stdout=json.dumps(metadata), stderr="")
if mode == "mfa":
    response = SimpleNamespace(returncode=1, stdout="", stderr="AADSTS50079 " + secret)
elif mode == "wrong-account":
    response.stdout = json.dumps({**metadata, "account": "other@tenant.example.com"})
elif mode == "wrong-tenant":
    response.stdout = json.dumps({**metadata, "tenant": "wrong"})
elif mode == "malformed":
    response.stdout = secret

with patch.object(module.subprocess, "run", return_value=response) as run:
    if mode == "success":
        assert module.login_user(account, tenant, secret) == metadata
        args, kwargs = run.call_args
        assert secret not in json.dumps(args)
        assert json.loads(kwargs["input"])["password"] == secret
        assert kwargs["env"]["AZURE_LOGGING_ENABLE_LOG_FILE"] == "false"
        assert "AZURE_ACCOUNT_PASSWORD" not in kwargs["env"]
        assert kwargs["capture_output"] is True
    else:
        try:
            module.login_user(account, tenant, "" if mode == "missing" else secret)
        except RuntimeError as error:
            assert secret not in str(error)
            if mode == "mfa":
                assert "AADSTS50079" in str(error)
            if mode == "missing":
                run.assert_not_called()
        else:
            raise AssertionError("Invalid authentication must fail")
print("Verified CLI-user authentication boundary")
`;

for (const mode of [
  "success",
  "mfa",
  "wrong-account",
  "wrong-tenant",
  "malformed",
  "missing",
]) {
  test(`VCB-243: CLI-user helper ${mode} preserves credential and identity boundaries`, () => {
    const result = spawnSync("python", ["-c", harness, helper, mode], {
      encoding: "utf8",
      timeout: 10000,
    });
    assert.ifError(result.error);
    assert.equal(result.status, 0, result.stderr);
    assert.match(result.stdout, /Verified CLI-user authentication boundary/);
    assert.ok(!result.stdout.includes("test-secret-must-not-be-logged"));
  });
}
