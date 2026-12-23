const assert = require("node:assert/strict");
const { spawn, spawnSync } = require("node:child_process");
const fs = require("node:fs/promises");
const os = require("node:os");
const path = require("node:path");
const test = require("node:test");

const { compileCaseBundle } = require("./compile-case-bundle.cjs");
const { createSemanticStepCompiler } = require("./semantic-step-compiler.cjs");

const testCasesRoot = path.join(__dirname, "..");
const casesDirectory = path.join(testCasesRoot, "cases");
const pythonCommand = process.platform === "win32" ? "python" : "python3";

function runHelper(relativePath, args) {
  return spawnSync(
    pythonCommand,
    [path.join(testCasesRoot, relativePath), ...args],
    { encoding: "utf8" },
  );
}

test("VCB-247: Foundry remote setup persists lifecycle inputs without rewriting app settings", async (t) => {
  const compiled = compileCaseBundle({
    compileStep: createSemanticStepCompiler(),
    sourcePath: "cases/basic-custom-engine-agent.yml",
    sourceText: await fs.readFile(
      path.join(casesDirectory, "basic-custom-engine-agent.yml"),
      "utf8",
    ),
  });
  assert.ok(compiled.ok, JSON.stringify(compiled.diagnostics));
  const cases = compiled.value.filter(
    ({ caseId }) => caseId.includes("-foundry-") && caseId.includes("-remote-"),
  );
  assert.equal(cases.length, 5);
  const values = {
    AZURE_AI_FOUNDRY_PROJECT_ENDPOINT:
      "https://example.services.ai.azure.com/api/projects/example",
    FOUNDRY_MODEL_DEPLOYMENT_NAME: "chat-deployment",
    AZURE_AI_FOUNDRY_PROJECT_RESOURCE_ID:
      "/subscriptions/11111111-1111-1111-1111-111111111111/resourceGroups/example/providers/Microsoft.CognitiveServices/accounts/example/projects/example",
  };
  const bicep = [
    "resource webApp 'Microsoft.Web/sites@2021-02-01' = {",
    "  properties: {",
    "    siteConfig: {",
    "      appSettings: [",
    "        {",
    "          name: 'FOUNDRY_MODEL_DEPLOYMENT_NAME'",
    "          value: foundryModelDeploymentName",
    "        }",
    "      ]",
    "    }",
    "  }",
    "}",
    "",
  ].join("\n");
  for (const { caseId, plan } of cases) {
    const project = await fs.mkdtemp(
      path.join(os.tmpdir(), "vscuse-foundry-remote-"),
    );
    t.after(() => fs.rm(project, { recursive: true, force: true }));
    await fs.mkdir(path.join(project, "env"));
    await fs.mkdir(path.join(project, "infra"));
    const environmentFile = path.join(project, "env", ".env.dev");
    await fs.writeFile(
      environmentFile,
      [
        "TEAMSFX_ENV=dev",
        "FOUNDRY_PROJECT_ENDPOINT=previous-endpoint",
        "FOUNDRY_MODEL_DEPLOYMENT_NAME=previous-deployment",
        "FOUNDRY_PROJECT_RESOURCE_ID=",
        "FOUNDRY_RBAC_MODE=automatic",
        "",
      ].join("\n"),
    );
    await fs.writeFile(path.join(project, "infra", "azure.bicep"), bicep);
    const mutations = plan.steps.filter((step) =>
      step.tags?.some((tag) =>
        [
          "operation:remote-environment",
          "operation:project-environment",
        ].includes(tag),
      ),
    );
    assert.equal(mutations.length, 4, caseId);
    for (const step of mutations) {
      const args = step.parameters.args.map((argument) =>
        argument
          .replace(
            "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
            project,
          )
          .replace(/\$\{\{env:([A-Z_]+)\}\}/g, (_match, name) => {
            assert.ok(Object.hasOwn(values, name), name);
            return values[name];
          }),
      );
      const result = runHelper(step.parameters.path, args);
      assert.equal(result.status, 0, `${caseId}: ${result.stderr}`);
    }
    const environment = require("dotenv").parse(
      await fs.readFile(environmentFile),
    );
    assert.equal(
      environment.FOUNDRY_PROJECT_ENDPOINT,
      values.AZURE_AI_FOUNDRY_PROJECT_ENDPOINT,
    );
    assert.equal(
      environment.FOUNDRY_MODEL_DEPLOYMENT_NAME,
      values.FOUNDRY_MODEL_DEPLOYMENT_NAME,
    );
    assert.equal(
      environment.FOUNDRY_PROJECT_RESOURCE_ID,
      values.AZURE_AI_FOUNDRY_PROJECT_RESOURCE_ID,
    );
    assert.equal(environment.FOUNDRY_RBAC_MODE, "automatic");
    assert.equal(environment.TEAMSFX_ENV, "dev");
    assert.equal(
      Object.hasOwn(environment, "FOUNDRY_MANAGE_ROLE_ASSIGNMENTS"),
      false,
    );
    assert.equal(
      await fs.readFile(path.join(project, "infra", "azure.bicep"), "utf8"),
      bicep,
      caseId,
    );
  }
});

test("VCB-233: generated plans emit zero agent: code steps and execute checked-in Python helpers with show_script", async () => {
  const files = (await fs.readdir(casesDirectory))
    .filter((name) => name.endsWith(".yml"))
    .sort();
  let scriptStepCount = 0;

  for (const fileName of files) {
    const sourceText = await fs.readFile(
      path.join(casesDirectory, fileName),
      "utf8",
    );
    const compiled = compileCaseBundle({
      compileStep: createSemanticStepCompiler(),
      sourcePath: `cases/${fileName}`,
      sourceText,
    });
    assert.equal(
      compiled.ok,
      true,
      `${fileName}: ${JSON.stringify(compiled.diagnostics)}`,
    );
    for (const { caseId, plan } of compiled.value) {
      const codeSteps = plan.steps.filter((step) => step.agent === "code");
      assert.deepEqual(
        codeSteps.map((step) => step.step_id),
        [],
        `${caseId} must not emit agent: code steps`,
      );
      for (const step of plan.steps) {
        if (step.agent !== "script") continue;
        scriptStepCount += 1;
        assert.equal(step.tool, "python", `${caseId}: ${step.step_id}`);
        assert.equal(
          step.parameters.show_script,
          true,
          `${caseId}: ${step.step_id}`,
        );
        assert.equal(
          Array.isArray(step.parameters.args),
          true,
          `${caseId}: ${step.step_id}`,
        );
        await fs.access(path.join(testCasesRoot, step.parameters.path));
      }
    }
  }
  assert.ok(
    scriptStepCount > 1200,
    `Expected >1200 script steps, got ${scriptStepCount}`,
  );
});

test("VCB-233: verify-workspace-files.py validates file existence, content, leading-dash values, and path containment", async (t) => {
  const project = await fs.mkdtemp(path.join(os.tmpdir(), "vscuse-files-"));
  t.after(() => fs.rm(project, { recursive: true, force: true }));
  await fs.mkdir(path.join(project, "appPackage"));
  await fs.writeFile(
    path.join(project, "appPackage", "manifest.json"),
    `{"name":"${path.basename(project)}\${{APP_NAME_SUFFIX}}"}\n- uses: teamsApp/create\n`,
    "utf8",
  );

  const ok = runHelper("components/checks/verify-workspace-files.py", [
    project,
    "--path",
    "appPackage/manifest.json",
    "--exists",
    "--contains",
    `"name":"${path.basename(project)}\${{APP_NAME_SUFFIX}}"`,
    "--contains",
    "- uses: teamsApp/create",
    "--not-contains",
    "FORBIDDEN",
  ]);
  assert.equal(ok.status, 0, ok.stderr);

  const absentOk = runHelper("components/checks/verify-workspace-files.py", [
    project,
    "--path",
    "missing.txt",
    "--absent",
  ]);
  assert.equal(absentOk.status, 0, absentOk.stderr);

  const missingContent = runHelper(
    "components/checks/verify-workspace-files.py",
    [
      project,
      "--path",
      "appPackage/manifest.json",
      "--exists",
      "--contains",
      "ABSENT_VALUE",
    ],
  );
  assert.notEqual(missingContent.status, 0);

  const unexpectedContent = runHelper(
    "components/checks/verify-workspace-files.py",
    [
      project,
      "--path",
      "appPackage/manifest.json",
      "--exists",
      "--not-contains",
      "- uses: teamsApp/create",
    ],
  );
  assert.notEqual(unexpectedContent.status, 0);

  const escapeAttempt = runHelper(
    "components/checks/verify-workspace-files.py",
    [project, "--path", "../outside.txt", "--absent"],
  );
  assert.notEqual(escapeAttempt.status, 0);

  const absoluteEscape = runHelper(
    "components/checks/verify-workspace-files.py",
    [
      project,
      "--path",
      path.join(project, "appPackage", "manifest.json"),
      "--exists",
    ],
  );
  assert.notEqual(absoluteEscape.status, 0);

  // Asynchronous creation succeeds when --wait-seconds covers the delay
  const delayedPath = path.join(project, "appPackage", "ai-plugin.json");
  const child = spawn(pythonCommand, [
    path.join(testCasesRoot, "components/checks/verify-workspace-files.py"),
    project,
    "--path",
    "appPackage/ai-plugin.json",
    "--exists",
    "--contains",
    '"type": "RemoteMCPServer"',
    "--wait-seconds",
    "5",
  ]);
  setTimeout(() => {
    fs.writeFile(delayedPath, '{"type": "RemoteMCPServer"}\n', "utf8").catch(
      () => {},
    );
  }, 400);
  const exitCode = await new Promise((resolve, reject) => {
    child.on("error", reject);
    child.on("close", resolve);
  });
  assert.equal(exitCode, 0);

  const missingVenv = runHelper(
    "components/checks/verify-python-requirements.py",
    [project, "requirements.txt", "--wait-seconds", "0"],
  );
  assert.notEqual(missingVenv.status, 0);
});

test("VCB-236: existence-only checks accept binary documents without treating them as UTF-8", async (t) => {
  const project = await fs.mkdtemp(path.join(os.tmpdir(), "vscuse-binary-"));
  t.after(() => fs.rm(project, { recursive: true, force: true }));
  const helper = "components/checks/verify-workspace-files.py";
  const args = [project, "--path", "Document.docx", "--exists"];
  assert.notEqual(runHelper(helper, args).status, 0);
  await fs.writeFile(
    path.join(project, "Document.docx"),
    Buffer.from([0x50, 0x4b, 0x03, 0x04, 0xff]),
  );
  const result = runHelper(helper, args);
  assert.equal(result.status, 0, result.stderr);
  const content = runHelper(helper, [...args, "--contains", "PK"]);
  assert.notEqual(content.status, 0);
});

test("VCB-233: local environment updates replace keys across blank lines", async (t) => {
  const project = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-foundry-local-env-"),
  );
  t.after(() => fs.rm(project, { recursive: true, force: true }));
  const file = path.join(project, "m365agents.local.yml");
  await fs.writeFile(
    file,
    [
      "deploy:",
      "  - uses: file/createOrUpdateEnvironmentFile",
      "    with:",
      "      foundryProject: true",
      "      target: ./.localConfigs",
      "      envs:",
      "",
      "        FOUNDRY_PROJECT_ENDPOINT: ${{FOUNDRY_PROJECT_ENDPOINT}}",
      "",
      "        AZURE_SEARCH_ENDPOINT: ${{AZURE_SEARCH_ENDPOINT}}",
      "        AZURE_SEARCH_KEY: ${{SECRET_AZURE_SEARCH_KEY}}",
      "",
    ].join("\n"),
  );
  const result = runHelper("components/workspace/update-workspace-config.py", [
    "local-env",
    project,
    "AZURE_SEARCH_ENDPOINT",
    "https://fixture.search.windows.net",
  ]);
  assert.equal(result.status, 0, result.stderr);
  const saved = await fs.readFile(file, "utf8");
  assert.equal((saved.match(/^\s+AZURE_SEARCH_ENDPOINT:/gm) ?? []).length, 1);
  assert.match(
    saved,
    /AZURE_SEARCH_ENDPOINT: https:\/\/fixture\.search\.windows\.net/,
  );
  assert.match(saved, /AZURE_SEARCH_KEY: \$\{\{SECRET_AZURE_SEARCH_KEY\}\}/);
  assert.match(
    saved,
    /FOUNDRY_PROJECT_ENDPOINT: \$\{\{FOUNDRY_PROJECT_ENDPOINT\}\}/,
  );
});

test("VCB-233: update-workspace-config.py updates and verifies all six workspace config mutations", async (t) => {
  const project = await fs.mkdtemp(path.join(os.tmpdir(), "vscuse-cfg-"));
  t.after(() => fs.rm(project, { recursive: true, force: true }));

  // 1. local-env (supports both ./.localConfigs and ./.env)
  await fs.writeFile(
    path.join(project, "m365agents.local.yml"),
    [
      "provision:",
      "  - uses: file/createOrUpdateEnvironmentFile",
      "    with:",
      "      target: ./.localConfigs",
      "      envs:",
      "        OPENAI_API_KEY: ${{SECRET_OPENAI_API_KEY}}",
      "",
    ].join("\n"),
    "utf8",
  );
  const localOk = runHelper("components/workspace/update-workspace-config.py", [
    "local-env",
    project,
    "OPENAI_BASE_URL",
    "https://example.test/openai/v1",
  ]);
  assert.equal(localOk.status, 0, localOk.stderr);
  assert.equal(localOk.stdout.includes("example.test"), false);
  assert.match(
    await fs.readFile(path.join(project, "m365agents.local.yml"), "utf8"),
    /        OPENAI_BASE_URL: https:\/\/example\.test\/openai\/v1/,
  );

  // 2. playground-env
  await fs.writeFile(
    path.join(project, "m365agents.playground.yml"),
    [
      "provision:",
      "  - uses: file/createOrUpdateEnvironmentFile",
      "    with:",
      "      target: ./.localConfigs.playground",
      "      envs:",
      "        OPENAI_API_KEY: ${{SECRET_OPENAI_API_KEY}}",
      "",
    ].join("\n"),
    "utf8",
  );
  const pgOk = runHelper("components/workspace/update-workspace-config.py", [
    "playground-env",
    project,
    "OPENAI_BASE_URL",
    "https://example.test/openai/v1",
  ]);
  assert.equal(pgOk.status, 0, pgOk.stderr);
  assert.match(
    await fs.readFile(path.join(project, "m365agents.playground.yml"), "utf8"),
    /        OPENAI_BASE_URL: https:\/\/example\.test\/openai\/v1/,
  );

  // 3. remote-env
  await fs.mkdir(path.join(project, "infra"));
  await fs.writeFile(
    path.join(project, "infra", "azure.bicep"),
    [
      "resource webApp 'Microsoft.Web/sites@2021-02-01' = {",
      "  properties: {",
      "    siteConfig: {",
      "      appSettings: [",
      "        {",
      "          name: 'EXISTING'",
      "          value: '1'",
      "        }",
      "      ]",
      "    }",
      "  }",
      "}",
      "",
    ].join("\n"),
    "utf8",
  );
  const remoteOk = runHelper(
    "components/workspace/update-workspace-config.py",
    [
      "remote-env",
      project,
      "OPENAI_BASE_URL",
      "https://example.test/openai/v1",
    ],
  );
  assert.equal(remoteOk.status, 0, remoteOk.stderr);
  const bicepText = await fs.readFile(
    path.join(project, "infra", "azure.bicep"),
    "utf8",
  );
  assert.match(bicepText, /name: 'OPENAI_BASE_URL'/);
  assert.match(bicepText, /value: 'https:\/\/example\.test\/openai\/v1'/);
  const duplicateRemote = runHelper(
    "components/workspace/update-workspace-config.py",
    [
      "remote-env",
      project,
      "OPENAI_BASE_URL",
      "https://example.test/openai/v1",
    ],
  );
  assert.notEqual(duplicateRemote.status, 0);

  // 4. openai-model
  await fs.mkdir(path.join(project, "src"));
  await fs.writeFile(
    path.join(project, "src", "config.ts"),
    'export const model = "gpt-3.5-turbo";\n',
    "utf8",
  );
  const modelOk = runHelper("components/workspace/update-workspace-config.py", [
    "openai-model",
    project,
    "src/config.ts",
    "gpt-3.5-turbo",
  ]);
  assert.equal(modelOk.status, 0, modelOk.stderr);
  assert.equal(
    await fs.readFile(path.join(project, "src", "config.ts"), "utf8"),
    'export const model = "gpt-4o-mini";\n',
  );

  // 5. remove-file
  await fs.mkdir(path.join(project, "env"));
  const removable = path.join(project, "env", ".env.local");
  await fs.writeFile(removable, "FOO=bar\n", "utf8");
  const rmOk = runHelper("components/workspace/update-workspace-config.py", [
    "remove-file",
    project,
    "env/.env.local",
  ]);
  assert.equal(rmOk.status, 0, rmOk.stderr);
  await assert.rejects(fs.access(removable));
  const rmEscape = runHelper(
    "components/workspace/update-workspace-config.py",
    ["remove-file", project, "../escape.txt"],
  );
  assert.notEqual(rmEscape.status, 0);

  // 6. workflow-version
  await fs.writeFile(
    path.join(project, "m365agents.yml"),
    [
      "# yaml-language-server: $schema=https://aka.ms/m365-agents-toolkits/v1.12/yaml.schema.json",
      "version: v1.12",
      "provision:",
      "  - uses: copilotAgent/publish",
      "    with:",
      "      scope: ${{AGENT_SCOPE}}",
      "    writeToEnvironmentFile:",
      "      appId: M365_PUBLISHED_APP_ID",
      "  - uses: copilotAgent/publish",
      "    with:",
      "      scope: tenant",
      "    writeToEnvironmentFile:",
      "      shareLink: SHARE_LINK",
      "",
    ].join("\n"),
    "utf8",
  );
  const wfOk = runHelper("components/workspace/update-workspace-config.py", [
    "workflow-version",
    project,
    "v1.9",
  ]);
  assert.equal(wfOk.status, 0, wfOk.stderr);
  const wfWritten = await fs.readFile(
    path.join(project, "m365agents.yml"),
    "utf8",
  );
  assert.match(wfWritten, /^version: v1\.9$/m);
  assert.match(wfWritten, /v1\.9\/yaml\.schema\.json/);
  assert.equal(wfWritten.includes("copilotAgent/publish"), false);
  assert.equal(wfWritten.match(/teamsApp\/shareToOthers/g)?.length, 2);
});
