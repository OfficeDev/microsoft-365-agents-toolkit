const assert = require("node:assert/strict");
const { test } = require("node:test");
const { spawnSync } = require("node:child_process");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const crypto = require("node:crypto");

const root = path.resolve(__dirname, "../../..");
const cd = fs.readFileSync(path.join(root, ".github/workflows/cd.yml"), "utf8").replaceAll("\r\n", "\n");
const ado = fs.readFileSync(path.join(root, ".azure-pipelines/microsoftgraph/esrp-publish.yml"), "utf8").replaceAll("\r\n", "\n");
const packer = path.join(root, ".github/scripts/pack-npm-packages.sh");
const lane = cd.split("      - name: Validate npm release lane\n")[1]
  .split("        run: |\n")[1].split("\n      - name:")[0]
  .replace(/^          /gm, "");
function powerShellStep(name) {
  const step = ado.split("              - pwsh: |\n").slice(1)
    .find(block => block.includes(`displayName: "[ATK] ${name}"\n`));
  assert.ok(step, `Missing PowerShell step: ${name}`);
  return step.split("\n                env:")[0].replace(/^                  /gm, "");
}
const authenticate = powerShellStep("Generate GitHub App installation token");
const download = powerShellStep("Download .tgz release assets");

function run(command, args, env, cwd) {
  const result = spawnSync(command, args, {
    cwd, env: { ...process.env, ...env }, encoding: "utf8", timeout: 30000,
  });
  if (result.error) throw result.error;
  return result;
}

function scratch(t) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "atk-npm-release-"));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  return dir;
}

test("release lanes reject invalid contexts and map only explicit stable to latest", (t) => {
  const dir = scratch(t);
  const output = path.join(dir, "output").replaceAll("\\", "/");
  for (const [ref, preid, expected] of [
    ["refs/heads/dev", "alpha", "alpha"],
    ["refs/heads/feature", "preview", "beta"],
    ["refs/heads/release/6.16", "rc", "rc"],
    ["refs/heads/feature", "stable", "latest"],
    ["refs/heads/feature", "alpha", null],
    ["refs/heads/feature", "typo", null],
    ["refs/heads/dev", "stable", null],
  ]) {
    fs.writeFileSync(output, "");
    const result = run("bash", ["-c", lane], {
      GITHUB_REF: ref, RELEASE_PREID: preid, GITHUB_OUTPUT: output,
    }, dir);
    assert.equal(result.status, expected ? 0 : 1, result.stderr);
    assert.equal(fs.readFileSync(output, "utf8").trim(), expected ? `tag=${expected}` : "");
  }
  assert.ok(cd.indexOf("Validate npm release lane") < cd.indexOf("version alpha npm packages"));
  assert.ok(cd.includes("Validate npm release lane\n        if: ${{ inputs.publishnpm }}"));
});

test("published stable packages are skipped before prerelease checks; registry errors fail closed", (t) => {
  const dir = scratch(t);
  fs.writeFileSync(path.join(dir, "package.json"), '{"name":"root","private":true}');
  const mocks = `
pnpm() { printf '%s\\n' '[{"name":"example","version":"1.0.0","path":"unused"}]'; }
npm() {
  case "$REGISTRY_RESULT" in
    published) echo 1.0.0; return 0 ;;
    missing) echo 'npm error code E404' >&2; return 1 ;;
    *) echo 'npm error code E401' >&2; return 1 ;;
  esac
}
export -f pnpm npm
bash "$PACKER" "$OUTPUT" alpha
`;
  for (const [value, status, message] of [
    ["published", 0, "already on registry"],
    ["missing", 1, "is stable but would be published"],
    ["error", 1, "unable to determine"],
  ]) {
    const result = run("bash", ["-c", mocks], {
      PACKER: packer.replaceAll("\\", "/"),
      OUTPUT: path.join(dir, "out").replaceAll("\\", "/"), REGISTRY_RESULT: value,
    }, dir);
    assert.equal(result.status, status, result.stderr);
    assert.ok((result.stdout + result.stderr).includes(message));
  }
});

test("handoff tag is unique per attempt and completion manifest is uploaded last", (t) => {
  const dir = scratch(t);
  fs.mkdirSync(path.join(dir, "npm-packages"));
  fs.writeFileSync(path.join(dir, "npm-packages/a.tgz"), "package");
  const code = cd.split("node - <<'NODE'\n")[1].split("\n          NODE")[0]
    .replace(/^          /gm, "");
  const tag = "npm-packages-123-2";
  const result = run(process.execPath, ["-e", code], {
    GITHUB_WORKSPACE: dir, RELEASE_TAG: tag,
  }, dir);
  assert.equal(result.status, 0, result.stderr);
  const manifest = JSON.parse(fs.readFileSync(path.join(dir, "npm-packages/npm-release-manifest.json")));
  assert.deepEqual(manifest, {
    schemaVersion: 1, tag,
    packages: [{ name: "a.tgz", size: 7, sha256: crypto.createHash("sha256").update("package").digest("hex") }],
  });
  assert.ok(cd.includes("tag: npm-packages-${{ github.run_id }}-${{ github.run_attempt }}"));
  assert.ok(cd.includes("allowUpdates: false"));
  assert.ok(cd.indexOf("Complete npm package handoff") > cd.indexOf("attach packed npm packages"));
  assert.ok(cd.includes('gh release upload "$RELEASE_TAG"'));
});

test("AzDO creates a scoped installation token using a signed GitHub App JWT", (t) => {
  const dir = scratch(t);
  const { privateKey, publicKey } = crypto.generateKeyPairSync("rsa", { modulusLength: 2048 });
  const privateBytes = privateKey.export({ type: "pkcs1", format: "der" }).toString("base64");
  const publicBytes = publicKey.export({ type: "spki", format: "der" }).toString("base64");
  assert.ok(ado.includes("azureSubscription: 'ATK-GitHubApp-KeyVault-SC'"));
  assert.ok(ado.includes("KeyVaultName: 'KeyVaultForOneCert'"));
  assert.ok(ado.includes("SecretsFilter: 'ATK-GitHubAPP-PrivateKey'"));
  assert.ok(ado.includes("GITHUB_APP_ID: $(ATK_GitHubAPP_ID)"));
  assert.ok(ado.includes("GITHUB_APP_INSTALLATION_ID: $(ATK-GitHubAPP-InstallationId)"));
  assert.doesNotMatch(ado, /- name: githubApp(?:Id|InstallationId)\b/);
  const mocks = `
function Invoke-RestMethod {
  param($Method, $Uri, $Headers, $Body, $ContentType, $TimeoutSec)
  if ($Method -ne 'Post' -or $Uri -cne 'https://api.github.com/app/installations/456/access_tokens') {
    throw 'Unexpected token endpoint'
  }
  $request = $Body | ConvertFrom-Json
  if ($request.repositories.Count -ne 1 -or $request.repositories[0] -cne 'microsoft-365-agents-toolkit' -or
      $request.permissions.contents -cne 'read' -or $request.permissions.PSObject.Properties.Name.Count -ne 1) {
    throw 'Installation token must be restricted to read-only repository contents'
  }
  $jwt = $Headers.Authorization -replace '^Bearer ', ''
  $parts = $jwt.Split('.')
  function Decode([string]$Value) {
    $value = $Value.Replace('-', '+').Replace('_', '/')
    [Convert]::FromBase64String($value.PadRight([int]([Math]::Ceiling($value.Length / 4.0) * 4), '='))
  }
  $public = [Security.Cryptography.RSA]::Create()
  try {
    $read = 0
    $public.ImportSubjectPublicKeyInfo([Convert]::FromBase64String($env:TEST_PUBLIC_KEY), [ref]$read)
    if (-not $public.VerifyData([Text.Encoding]::UTF8.GetBytes("$($parts[0]).$($parts[1])"), (Decode $parts[2]),
        [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)) {
      throw 'Invalid JWT signature'
    }
  } finally { $public.Dispose() }
  $claims = [Text.Encoding]::UTF8.GetString((Decode $parts[1])) | ConvertFrom-Json
  $now = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
  if ($claims.iss -ne '123' -or $claims.iat -gt $now -or $claims.exp -le $now -or $claims.exp - $claims.iat -gt 600) {
    throw 'Invalid JWT claims'
  }
  if ($env:TEST_CASE -eq 'api-error') { throw 'sensitive-request-value' }
  return @{ token = $(if ($env:TEST_CASE -eq 'empty-token') { '' } else { 'test-installation-token' }) }
}
`;
  for (const scenario of ["valid", "invalid-id", "missing-key", "empty-token", "api-error"]) {
    const script = path.join(dir, "authenticate.ps1");
    fs.writeFileSync(script, mocks + authenticate);
    const result = run("pwsh", ["-NoProfile", "-File", script], {
      GITHUB_APP_ID: scenario === "invalid-id" ? "unresolved" : "123",
      GITHUB_APP_INSTALLATION_ID: "456",
      GITHUB_APP_PRIVATE_KEY: scenario === "missing-key" ? "" : privateBytes,
      TEST_PUBLIC_KEY: publicBytes, TEST_CASE: scenario,
    }, dir);
    assert.equal(result.status, scenario === "valid" ? 0 : 1, result.stdout + result.stderr);
    assert.ok(!result.stdout.includes(privateBytes));
    assert.ok(!result.stderr.includes(privateBytes));
    assert.ok(!result.stderr.includes("sensitive-request-value"));
    const visibleOutput = result.stdout.split(/\r?\n/)
      .filter(line => !line.startsWith("##vso[task.setvariable variable=GH_TOKEN;issecret=true]"))
      .join("\n");
    assert.ok(!visibleOutput.includes("test-installation-token"));
    assert.doesNotMatch(visibleOutput, /eyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+/);
    if (scenario === "valid") {
      assert.match(result.stdout, /variable=GH_TOKEN;issecret=true]test-installation-token/);
      assert.match(visibleOutput, /Installation token acquired/);
    } else {
      assert.ok(!result.stdout.includes("task.setvariable"));
    }
  }
});

test("AzDO authenticates release queries and preserves handoff validation and error handling", (t) => {
  const dir = scratch(t);
  const mocks = `
$ErrorActionPreference = 'Stop'
$script:polls = 0
$script:sleeps = 0
function Start-Sleep {
  param($Seconds)
  $script:sleeps++
  if ($Seconds -ne 15) { throw 'Changed the original polling interval' }
}
function Invoke-RestMethod {
  param($Uri, $Headers, $TimeoutSec)
  if ($Uri -ceq 'https://example.test/manifest') {
    if ($Headers) { throw 'Token was forwarded to a public manifest download' }
    return (Get-Content $env:TEST_MANIFEST -Raw | ConvertFrom-Json)
  }
  if ($Uri -cne 'https://api.github.com/repos/OfficeDev/microsoft-365-agents-toolkit/releases/tags/npm-packages-123-2' -or
      $Headers.Authorization -cne 'Bearer test-token') {
    throw 'Release query was not authenticated correctly'
  }
  $script:polls++
  if (($script:polls -eq 1 -and $env:TEST_CASE -in @('notfound', 'rate403', 'rate429', 'server')) -or
      $env:TEST_CASE -in @('timeout', 'forbidden', 'unauthorized')) {
    $status = switch ($env:TEST_CASE) {
      'forbidden' { 403 }; 'unauthorized' { 401 }; 'rate403' { 403 }
      'rate429' { 429 }; 'server' { 503 }; default { 404 }
    }
    $response = [System.Net.Http.HttpResponseMessage]::new($status)
    if ($env:TEST_CASE -in @('rate403', 'rate429')) {
      $response.Headers.TryAddWithoutValidation('Retry-After', '120') | Out-Null
    }
    if ($env:TEST_CASE -eq 'rate403') {
      $response.Headers.TryAddWithoutValidation('X-RateLimit-Remaining', '0') | Out-Null
    }
    throw [Microsoft.PowerShell.Commands.HttpResponseException]::new('HTTP failure', $response)
  }
  $assets = @([pscustomobject]@{name='a.tgz';size=7;browser_download_url='https://example.test/package'})
  if ($script:polls -gt 1) {
    $assets += [pscustomobject]@{name='npm-release-manifest.json';browser_download_url='https://example.test/manifest'}
  }
  if ($env:TEST_CASE -eq 'extra') { $assets += [pscustomobject]@{name='b.tgz';size=7} }
  if ($env:TEST_CASE -eq 'asset-size') { $assets[0].size = 8 }
  return [pscustomobject]@{assets=$assets}
}
function Invoke-WebRequest {
  param($Uri, $Headers, $OutFile, $TimeoutSec)
  if ($Headers) { throw 'Token was forwarded to a public package download' }
  if ($Uri -cne 'https://example.test/package') {
    throw "Missing or unexpected asset URL: $Uri"
  }
  if ($env:TEST_CASE -eq 'download') { throw 'Asset download failed' }
  [IO.File]::WriteAllText($OutFile, $(if ($env:TEST_CASE -eq 'size') { 'truncated' } else { 'package' }))
}
`;
  assert.ok(ado.includes("GITHUB_RELEASE_TAG: ${{ parameters.githubReleaseTag }}"));
  assert.ok(!download.includes("${{ parameters.githubReleaseTag }}"));
  for (const scenario of [
    "valid", "triggered", "hash", "size", "missing", "duplicate", "unsafe",
    "filename", "schema", "tag", "empty", "zero", "download", "timeout", "forbidden", "unauthorized",
    "extra", "asset-size", "notfound", "rate403", "rate429", "server", "missing-token",
  ]) {
    const out = path.join(dir, scenario);
    const entry = { name: scenario === "missing" ? "b.tgz" : scenario === "filename" ? "../a.tgz" : "a.tgz",
      size: scenario === "zero" ? 0 : 7,
      sha256: scenario === "hash" ? "0".repeat(64) : crypto.createHash("sha256").update("package").digest("hex") };
    const manifest = { schemaVersion: scenario === "schema" ? 2 : 1,
      tag: scenario === "tag" ? "npm-packages-456-1" : "npm-packages-123-2",
      packages: scenario === "duplicate" ? [entry, entry] : scenario === "empty" ? [] : [entry] };
    const file = path.join(dir, "manifest.json");
    fs.writeFileSync(file, JSON.stringify(manifest));
    const script = path.join(dir, "validate.ps1");
    const scriptBody = scenario === "timeout" ? download.replace("AddMinutes(10)", "AddMinutes(-1)") : download;
    fs.writeFileSync(script, mocks + scriptBody
      .replaceAll("$(githubRepo)", "OfficeDev/microsoft-365-agents-toolkit")
      .replaceAll("$(npmPackagesDir)", out.replaceAll("'", "''")) +
      '\nif ($script:sleeps -ne 1 -or $script:polls -ne 2) { throw "Did not wait for manifest" }\n');
    const result = run("pwsh", ["-NoProfile", "-File", script], {
      GITHUB_RELEASE_TAG: scenario === "unsafe" ? "npm-packages-1-1'; throw 'injected"
        : scenario === "triggered" ? "" : "npm-packages-123-2",
      BUILD_SOURCEBRANCH: "refs/tags/npm-packages-123-2",
      GH_TOKEN: scenario === "missing-token" ? "" : "test-token",
      TEST_MANIFEST: file, TEST_CASE: scenario,
    }, dir);
    const valid = ["valid", "triggered", "notfound"].includes(scenario);
    assert.equal(result.status, valid ? 0 : 1, result.stdout + result.stderr);
    if (scenario === "unsafe") assert.ok(!fs.existsSync(out));
    if (valid) {
      assert.equal(fs.readFileSync(path.join(out, "a.tgz"), "utf8"), "package");
      assert.doesNotMatch(result.stdout, /Downloading a.tgz|Download complete; checking/);
      assert.match(result.stdout, /Verified a.tgz: 7 bytes; SHA256=/);
      assert.match(result.stdout, /Downloaded and verified all 1 npm package/);
    } else {
      assert.doesNotMatch(result.stdout, /Downloaded and verified all/);
    }
    if (scenario === "hash" || scenario === "size") assert.match(result.stderr, /Downloaded package does not match manifest/);
    if (scenario === "timeout") assert.match(result.stderr, /Timed out waiting/);
    if (["forbidden", "unauthorized", "rate403", "rate429", "server"].includes(scenario)) {
      assert.match(result.stderr, /HTTP failure/);
    }
    if (scenario === "extra" || scenario === "duplicate") assert.match(result.stderr, /Release assets do not match/);
    if (scenario === "asset-size" || scenario === "missing") assert.match(result.stderr, /Missing or unexpected release asset/);
  }
});
