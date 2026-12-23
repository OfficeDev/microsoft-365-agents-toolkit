const assert = require("node:assert/strict");
const { spawnSync } = require("node:child_process");
const fs = require("node:fs");
const { createServer } = require("node:http");
const os = require("node:os");
const path = require("node:path");
const test = require("node:test");
const { parse } = require("yaml");

const workflowsDirectory = path.resolve(
  __dirname,
  "../../../../../.github/workflows",
);

function readWorkflow(fileName) {
  return parse(
    fs.readFileSync(path.join(workflowsDirectory, fileName), "utf8"),
  );
}

test("Image prerequisites: explicitly install every toolkit extension dependency", () => {
  const toolkit = JSON.parse(
    fs.readFileSync(
      path.resolve(__dirname, "../../../../vscode-extension/package.json"),
      "utf8",
    ),
  );
  const installed = fs
    .readFileSync(
      path.join(__dirname, "build-extensions/extensions.txt"),
      "utf8",
    )
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line && !line.startsWith("#"));
  for (const dependency of toolkit.extensionDependencies) {
    assert.ok(
      installed.includes(dependency),
      `Missing required extension: ${dependency}`,
    );
  }
});

test("VTR-01: template workflow excludes separately scheduled plans", () => {
  const workflow = readWorkflow("ui-test-vscuse-template.yml");

  assert.equal(
    workflow.jobs.run.with.plan_find_args,
    '-name "*.json" ! -name "Feature_*" ! -name "feature-*" ! -name "Sample_*" ! -name "Regular_*"',
  );
});

test("VTR-04: feature workflow selects legacy and generated feature plans", () => {
  const workflow = readWorkflow("ui-test-vscuse-features.yml");

  assert.equal(
    workflow.jobs.run.with.plan_find_args,
    '\\( -name "Feature_*.json" -o -name "feature-*.json" \\)',
  );
});

test("VTR-05: PR selector recognizes generated feature plan names", () => {
  const workflow = readWorkflow("pr-vscuse-test.yml");
  const selectorStep = workflow.jobs["select-plans-and-run"].steps.find(
    (step) => step.id === "ai-select",
  );

  assert.ok(selectorStep);
  assert.match(selectorStep.run, /GENERATED FEATURE PLAN RULE/);
  assert.match(selectorStep.run, /feature-\*/);
  assert.match(selectorStep.run, /feature-da-\*/);
  assert.match(selectorStep.run, /do not require.*_ts.*_js.*_py/i);

  const basePromptIndex = selectorStep.run.indexOf(
    "SYSTEM_PROMPT='You are a test plan selector",
  );
  const generatedFeatureRuleIndex = selectorStep.run.indexOf(
    "GENERATED FEATURE PLAN RULE",
  );
  const userPromptIndex = selectorStep.run.indexOf("USER_PROMPT=$(printf");

  assert.ok(basePromptIndex >= 0);
  assert.ok(generatedFeatureRuleIndex > basePromptIndex);
  assert.ok(userPromptIndex > generatedFeatureRuleIndex);
});

test("VTR-06: shared workflow supplies retained feature auth fixtures", () => {
  const workflow = readWorkflow("ui-test-vscuse-common.yml");
  const environment = workflow.jobs.main.env;

  assert.equal(
    environment.EXISTING_ENTRA_CLIENT_ID,
    "${{ secrets.EXISTING_ENTRA_CLIENT_ID || '4cfde729-32e4-4862-a409-07e14dbfd296' }}",
  );
  assert.equal(
    environment.EXISTING_GITHUB_OAUTH_CLIENT_ID,
    "${{ secrets.EXISTING_GITHUB_OAUTH_CLIENT_ID || 'fakefakefakefakeid1' }}",
  );
  assert.equal(
    environment.EXISTING_GITHUB_OAUTH_CLIENT_SECRET,
    "${{ secrets.EXISTING_GITHUB_OAUTH_CLIENT_SECRET || 'fakefakefakefakefakefakefakefakefakefake' }}",
  );
});

test("VTR-02: regular workflow supports manual and weekly runs", () => {
  const workflow = readWorkflow("ui-test-vscuse-regular.yml");

  assert.ok(workflow.on.workflow_dispatch);
  assert.deepEqual(workflow.on.schedule, [{ cron: "0 2 * * 1" }]);
});

test("VTR-03: regular workflow selects Regular plans through the shared workflow", () => {
  const workflow = readWorkflow("ui-test-vscuse-regular.yml");

  assert.equal(
    workflow.jobs.run.uses,
    "./.github/workflows/ui-test-vscuse-common.yml",
  );
  assert.equal(workflow.jobs.run.with.plan_find_args, '-name "Regular_*.json"');
  assert.equal(
    workflow.jobs.run.with.schedule_trigger,
    "${{ github.event_name == 'schedule' || github.event.inputs.schedule_trigger == 'true' }}",
  );
  assert.equal(workflow.jobs.run.with.email_subject_suffix, "[Regular]");
});

const bashExecutable =
  process.platform === "win32"
    ? path.join(process.env.ProgramFiles, "Git", "bin", "bash.exe")
    : "bash";

test("VTR-15: retry a transient image pull but fail closed on persistent or permanent errors", (t) => {
  const { steps } = readWorkflow("ui-test-vscuse-common.yml").jobs.main;
  const pull = steps.find(
    (step) => step.name === "Pull pre-built Docker image",
  );
  const cwd = reportFixture(t);
  for (const [reason, failures, attempts, status] of [
    ["connection reset by peer", 1, 2, 0],
    ["unexpected EOF", 4, 3, 1],
    ["unauthorized", 1, 1, 1],
  ]) {
    const result = spawnSync(
      bashExecutable,
      [
        "-eo",
        "pipefail",
        "-c",
        `
      sleep() { :; }
      docker() {
        if [ "$1" = pull ]; then
          echo "$2" >> pulls
          if [ "$(wc -l < pulls)" -le "$FAILURES" ]; then
            echo "$REASON" >&2
            return 1
          fi
        fi
      }
      ${pull.run}
    `,
      ],
      {
        cwd,
        encoding: "utf8",
        env: {
          ...process.env,
          IMAGE_TAG: "fixture",
          GITHUB_ENV: "env",
          REASON: reason,
          FAILURES: String(failures),
        },
      },
    );
    assert.equal(result.status, status, result.stderr);
    const images = fs
      .readFileSync(path.join(cwd, "pulls"), "utf8")
      .trim()
      .split(/\r?\n/);
    assert.deepEqual(
      images,
      Array(attempts).fill("ghcr.io/officedev/vscuse-atk-vscode:fixture"),
    );
    fs.unlinkSync(path.join(cwd, "pulls"));
  }
});

test("VTR-15: publish a failed test's report if present, never hide a missing success report", (t) => {
  const { steps } = readWorkflow("ui-test-vscuse-common.yml").jobs.main;
  const rename = steps.find((step) => step.id === "case-report");
  const cwd = reportFixture(t);
  const dir = path.join(
    cwd,
    "packages/tests/vscuse/vscode-test-cases/test_report",
  );
  const run = (outcome) =>
    spawnSync(bashExecutable, ["-e", "-c", rename.run], {
      cwd,
      encoding: "utf8",
      env: { ...process.env, GITHUB_OUTPUT: "outputs", TEST_OUTCOME: outcome },
    });
  assert.equal(run("failure").status, 0);
  assert.equal(run("success").status, 1);
  assert.ok(!fs.existsSync(path.join(cwd, "outputs")));
  fs.mkdirSync(dir, { recursive: true });
  fs.writeFileSync(path.join(dir, "test_report.html"), "failure details");
  assert.equal(run("failure").status, 0);
  assert.equal(
    fs.readFileSync(path.join(cwd, "outputs"), "utf8").trim(),
    "ready=true",
  );
  assert.equal(
    fs.readFileSync(path.join(dir, "index.html"), "utf8"),
    "failure details",
  );
});

test("VTR-07: all vscuse callers use APIM reporting without an authentication switch", () => {
  const shared = readWorkflow("ui-test-vscuse-common.yml");
  for (const group of ["template", "features", "regular", "samples"]) {
    const caller = readWorkflow(`ui-test-vscuse-${group}.yml`);
    assert.equal(
      caller.jobs.run.uses,
      "./.github/workflows/ui-test-vscuse-common.yml",
    );
    assert.doesNotMatch(JSON.stringify(caller), /\buse_apim\b/i);
  }
  assert.doesNotMatch(JSON.stringify(shared), /\buse_apim\b/i);
  assert.doesNotMatch(JSON.stringify(shared), /az storage blob upload/);
  assert.ok(
    shared.jobs.main.steps.every(
      (step) => !step.uses?.startsWith("azure/login@"),
    ),
  );
});

test("VTR-10: APIM uses distinct runner keys and preserves test-case config", (context) => {
  const workflow = readWorkflow("ui-test-vscuse-common.yml");
  const steps = workflow.jobs.main.steps;
  const configure = steps.find(
    (step) => step.name === "Configure vscuse APIM clients",
  );
  const verify = steps.find(
    (step) => step.name === "Verify Azure Configuration",
  );
  const run = steps.find((step) => step.name === "Run test");

  assert.equal(configure.if, undefined);
  assert.equal(
    workflow.jobs.main.env.VSCUSE_AZURE_OPENAI_ENDPOINT,
    "https://apim-ai-atktest1022.azure-api.net",
  );
  assert.equal(
    workflow.jobs.main.env.VSCUSE_AZURE_VISION_ENDPOINT,
    "https://apim-ai-atktest1022.azure-api.net/vscuse-vision",
  );
  const runnerKeys = {
    VSCUSE_FOUNDRY_APIM_KEY: "${{ secrets.VSCUSE_TEST_APIM_AZURE_OPENAI_KEY }}",
    VSCUSE_VISION_APIM_KEY: "${{ secrets.VSCUSE_VISION_APIM_KEY }}",
  };
  for (const [name, secret] of Object.entries(runnerKeys)) {
    assert.equal(verify.env[name], secret);
    assert.equal(run.env[name], secret);
  }

  const directory = reportFixture(context);
  const source = path.resolve(
    workflowsDirectory,
    "../../packages/tests/vscuse/vscode-test-cases/config.yaml",
  );
  const config = path.join(directory, "config.yaml");
  fs.copyFileSync(source, config);
  const before = parse(fs.readFileSync(config, "utf8"));
  const node = configure.run.match(/node <<'NODE'\n([\s\S]+?)\nNODE/)[1];
  const result = spawnSync(process.execPath, ["-"], {
    cwd: directory,
    input: node,
    encoding: "utf8",
    env: {
      ...process.env,
      NODE_PATH: path.dirname(
        path.dirname(require.resolve("yaml/package.json")),
      ),
    },
  });
  assert.equal(result.status, 0, result.stderr);
  const after = parse(fs.readFileSync(config, "utf8"));
  assert.deepEqual(after.docker, before.docker);
  assert.deepEqual(after.azure_openai, {
    ...before.azure_openai,
    use_azure_credential: false,
    api_key: "${VSCUSE_FOUNDRY_APIM_KEY}",
  });
  assert.deepEqual(after.azure_vision, {
    ...before.azure_vision,
    use_azure_credential: false,
    api_key: "${VSCUSE_VISION_APIM_KEY}",
  });
});

test("VTR-14: select one script-capable runner before dispatching cases", (context) => {
  const workflow = readWorkflow("ui-test-vscuse-common.yml");
  const baseline = "v1.1.1";
  assert.equal(
    workflow.on.workflow_call.inputs.vscuse_version?.default,
    baseline,
  );
  for (const group of ["template", "features", "samples", "regular"]) {
    const caller = readWorkflow(`ui-test-vscuse-${group}.yml`);
    assert.equal(
      caller.on.workflow_dispatch.inputs.vscuse_version.default,
      baseline,
    );
    assert.equal(
      caller.jobs.run.with.vscuse_version,
      "${{ inputs.vscuse_version }}",
    );
    for (const [name, job] of Object.entries(caller.jobs)) {
      if (!name.startsWith("trigger-ui-test-")) continue;
      const step = job.steps.at(-1);
      assert.equal(step.env.VSCUSE_VERSION, "${{ inputs.vscuse_version }}");
      assert.match(step.run, /-f vscuse_version="\$VSCUSE_VERSION"/);
    }
  }
  const discovery = workflow.jobs["discover-test-plans"];
  const resolve = discovery.steps.find((step) => step.id === "runner");
  assert.equal(resolve.env.VSCUSE_VERSION, "${{ inputs.vscuse_version }}");
  assert.equal(discovery.outputs.runner_tag, "${{ steps.runner.outputs.tag }}");
  const download = workflow.jobs.main.steps.find(
    (step) => step.name === "Run download script",
  );
  assert.equal(
    download.env.RUNNER_TAG,
    "${{ needs.discover-test-plans.outputs.runner_tag }}",
  );
  assert.match(download.run, /node download-vscuse-python\.js "\$RUNNER_TAG" /);
  const run = workflow.jobs.main.steps.find((step) => step.name === "Run test");
  assert.match(
    run.run,
    /vscuse execute [^\n]*--project-path \. --groups-dir groups/,
  );

  const dir = reportFixture(context);
  const bash =
    process.platform === "win32"
      ? path.join(process.env.ProgramFiles, "Git", "bin", "bash.exe")
      : "bash";
  for (const [input, expected] of [
    ["", baseline],
    ["1.1.1", baseline],
    [baseline, baseline],
    ["v1.10.0", "v1.10.0"],
    ["v0.2.67", null],
    ["v1.1.0", null],
    ["auto", null],
    ["latest", null],
    ["1.1", null],
  ]) {
    const output = "version.txt";
    fs.writeFileSync(path.join(dir, output), "");
    const result = spawnSync(bash, ["-eo", "pipefail", "-c", resolve.run], {
      cwd: dir,
      encoding: "utf8",
      env: { ...process.env, VSCUSE_VERSION: input, GITHUB_OUTPUT: output },
    });
    assert.equal(result.status, expected === null ? 1 : 0, input);
    assert.equal(
      fs.readFileSync(path.join(dir, output), "utf8").trim(),
      expected ? `tag=${expected}` : "",
    );
    if (!expected) assert.match(result.stdout, /::error::/);
  }
});

test("VTR-12: all plans receive the shared template APIM root and key without a direct fallback", () => {
  const { env, steps } = readWorkflow("ui-test-vscuse-common.yml").jobs.main;
  assert.equal(
    env.AZURE_OPENAI_ENDPOINT,
    "${{ vars.TEST_TENANT_AZURE_OPENAI_ENDPOINT }}",
  );
  assert.equal(
    env.AZURE_OPENAI_API_KEY,
    "${{ secrets.TEST_TENANT_AZURE_OPENAI_KEY }}",
  );
  const verify = steps.find(
    (step) => step.name === "Verify Azure Configuration",
  );
  assert.match(
    verify.run,
    /if \[ "\$AZURE_OPENAI_ENDPOINT" != "\$VSCUSE_AZURE_OPENAI_ENDPOINT" \] \|\| \[ -z "\$AZURE_OPENAI_API_KEY" \]; then[\s\S]*?exit 1/,
  );
});

test("VTR-13: opt-in template probe checks shared CI settings without running UI plans", () => {
  const workflow = readWorkflow("ui-test-vscuse-template.yml");
  assert.equal(
    workflow.on.workflow_dispatch.inputs.template_apim_probe_only?.default,
    false,
  );
  const probe = workflow.jobs["template-apim-probe"];
  assert.equal(probe.if, "${{ inputs.template_apim_probe_only }}");
  assert.equal(workflow.jobs.run.if, "${{ !inputs.template_apim_probe_only }}");
  assert.equal(
    probe.environment,
    readWorkflow("ui-test-vscuse-common.yml").jobs.main.environment,
  );
  assert.deepEqual(probe.permissions, { contents: "read" });
  const check = probe.steps.at(-1);
  assert.equal(
    check.run,
    "python packages/tests/vscuse/check-template-apim.py",
  );
  assert.deepEqual(check.env, {
    AZURE_OPENAI_ENDPOINT: "${{ vars.TEST_TENANT_AZURE_OPENAI_ENDPOINT }}",
    AZURE_OPENAI_API_KEY: "${{ secrets.TEST_TENANT_AZURE_OPENAI_KEY }}",
  });
  assert.doesNotMatch(JSON.stringify(probe.steps.slice(0, -1)), /secrets\./);
});

test("VTR-11: vscuse workflows do not request OIDC or query Azure DevOps", () => {
  for (const group of [
    "common",
    "template",
    "features",
    "regular",
    "samples",
  ]) {
    const workflow = readWorkflow(`ui-test-vscuse-${group}.yml`);
    const forbidden =
      /azure\/login@|id-token|DEVOPS_|get-access-token|_apis\/wit|dev\.azure\.com|app\.vssps|LINKED BUG\(S\)/i;
    assert.equal(
      JSON.stringify(workflow).match(forbidden)?.[0],
      undefined,
      group,
    );
  }
  const { permissions, steps } = readWorkflow("ui-test-vscuse-common.yml").jobs
    .report;
  assert.equal(permissions.actions, "read");
  const listJobs = steps.find((step) => step.id === "list-jobs");
  const upload = steps.find(
    (step) => step.name === "Upload aggregated report to Azure Blob Storage",
  );
  assert.equal(listJobs.if, undefined);
  assert.match(upload.if, /steps\.list-jobs\.outcome == 'success'/);
  assert.match(upload.run, /Report Summary URL:/);
  assert.equal(
    steps.find((step) => step.name === "Send E-mail").env.TO,
    "${{ steps.list-jobs.outputs.to }}",
  );
});

test("VTR-11: summary renders full case IDs, static work items and failure artifacts from GitHub jobs", (context) => {
  const dir = reportFixture(context);
  const { run } = readWorkflow(
    "ui-test-vscuse-common.yml",
  ).jobs.report.steps.find((step) => step.id === "list-jobs");
  const id = "da-no-action--da-no-action-local-copilot";
  const passed = "Regular_Passed";
  const plans = path.join(dir, "vscode-test-cases", "plans");
  fs.mkdirSync(plans, { recursive: true });
  fs.writeFileSync(
    path.join(plans, `${id}.json`),
    JSON.stringify({
      plan_metadata: {
        description: { owner: "Fixture Owner", workitem: "123;456" },
      },
    }),
  );
  const jobs = [
    { name: `run / Case-${id}`, conclusion: "failure" },
    { name: `Case-${passed}`, conclusion: "success" },
    { name: "unrelated-Case-setup", conclusion: "success" },
  ].map((job) => ({
    ...job,
    run_id: 42,
    html_url: "https://github.com/example/job",
  }));
  const url = "https://report.example/fixture/index.html";
  for (const [file, value] of Object.entries({
    "jobs.json": { jobs },
    "url_mapping.json": { [`${id}-42`]: url },
    "error_mapping.json": {
      [`${id}-42`]: "missing <agent> reply",
      [`${passed}-42`]: "stale error",
    },
  }))
    fs.writeFileSync(path.join(dir, file), JSON.stringify(value));

  const bash =
    process.platform === "win32"
      ? path.join(process.env.ProgramFiles, "Git", "bin", "bash.exe")
      : "bash";
  if (
    process.platform === "win32" &&
    spawnSync(bash, ["-c", "command -v jq"]).status !== 0
  ) {
    return context.skip(
      "The GitHub runner uses Bash and jq; install both for the Windows fixture.",
    );
  }
  const script = run
    .replaceAll("/tmp/", "./")
    .replace(/\$\{\{[^}]+\}\}/g, "fixture");
  const result = spawnSync(
    bash,
    [
      "-e",
      "-c",
      [
        'curl() { [[ "${!#}" == "https://api.github.com/repos/fixture/actions/runs/fixture/attempts/fixture/jobs?per_page=50&page=1" ]] || return 1; : > ./gh_headers_1; cat jobs.json; }',
        script,
      ].join("\n"),
    ],
    {
      cwd: dir,
      encoding: "utf8",
      env: {
        PATH: process.env.PATH,
        SystemRoot: process.env.SystemRoot,
        GITHUB_ENV: "env.txt",
        GITHUB_OUTPUT: "out.txt",
        EMAIL_SUBJECT_SUFFIX: "[fixture]",
      },
    },
  );
  assert.equal(result.status, 0, result.stderr);
  const html = fs.readFileSync(path.join(dir, "email-body.html"), "utf8");
  for (const text of [
    id,
    passed,
    "Fixture Owner",
    "/_workitems/edit/123",
    "/_workitems/edit/456",
    url,
    "missing &lt;agent&gt; reply",
  ]) {
    assert.ok(html.includes(text), text);
  }
  assert.doesNotMatch(html, /LINKED BUG|stale error|unrelated-Case-setup/);
  assert.equal((html.match(/<th /g) || []).length, 7);
  assert.equal((html.match(/<td /g) || []).length, 14);
  assert.match(
    fs.readFileSync(path.join(dir, "out.txt"), "utf8"),
    /\[FAILED\].*\(1\/2 Passed\)/,
  );
});

async function captureUploads(context, status = 201) {
  const uploads = [];
  const server = createServer(async (request, response) => {
    const buffers = [];
    for await (const chunk of request) {
      buffers.push(chunk);
    }
    uploads.push({
      method: request.method,
      url: request.url,
      key: request.headers["ocp-apim-subscription-key"],
      length: Number(request.headers["content-length"]),
      type: request.headers["content-type"],
      body: Buffer.concat(buffers),
    });
    response.writeHead(status);
    response.end();
  });
  await new Promise((resolve) => server.listen(0, "127.0.0.1", resolve));
  context.after(() => new Promise((resolve) => server.close(resolve)));
  return {
    uploads,
    endpoint: `http://127.0.0.1:${server.address().port}/vscuse-report-upload`,
  };
}

function reportFixture(context) {
  const directory = fs.mkdtempSync(
    path.join(os.tmpdir(), "vscuse-upload-test-"),
  );
  context.after(() => fs.rmSync(directory, { recursive: true, force: true }));
  return directory;
}

test("VTR-08: reports stream their original bytes to APIM and preserve report URLs", async (context) => {
  const {
    uploadReport,
  } = require("../../../../../.github/scripts/upload-vscuse-report.cjs");
  const directory = reportFixture(context);
  const casePath = path.join(directory, "case");
  const assetPath = path.join(casePath, "assets");
  const summaryPath = path.join(directory, "email-body.html");
  const asset = Buffer.from([0, 1, 255]);
  fs.mkdirSync(assetPath, { recursive: true });
  fs.writeFileSync(path.join(casePath, "index.html"), "<p>case</p>");
  fs.writeFileSync(path.join(assetPath, "test image.png"), asset);
  fs.writeFileSync(summaryPath, "<p>summary</p>");

  const { endpoint, uploads } = await captureUploads(context);
  const guid = "16efbb47-18da-4baa-8493-20781ef8d664";
  const options = { endpoint, key: "test-key" };
  await uploadReport(casePath, guid, options);
  await uploadReport(summaryPath, guid, options);
  const upload = (filePath, type, body) => ({
    method: "PUT",
    url: `/vscuse-report-upload/${guid}/${filePath}`,
    key: "test-key",
    length: body.length,
    type,
    body,
  });
  const expectedCase = [
    upload("index.html", "text/html", Buffer.from("<p>case</p>")),
    upload("assets/test%20image.png", "image/png", asset),
  ];
  assert.deepEqual(
    uploads.slice(0, 2).sort((a, b) => a.url.localeCompare(b.url)),
    expectedCase.sort((a, b) => a.url.localeCompare(b.url)),
  );
  assert.deepEqual(uploads.slice(2), [
    upload("index.html", "text/html", Buffer.from("<p>summary</p>")),
  ]);

  const shared = readWorkflow("ui-test-vscuse-common.yml");
  for (const [job, name, marker] of [
    ["main", "🌐Upload files to Azure Blob Storage", "Here is the report:"],
    [
      "report",
      "Upload aggregated report to Azure Blob Storage",
      "Report Summary URL:",
    ],
  ]) {
    const script = shared.jobs[job].steps.find(
      (step) => step.name === name,
    ).run;
    assert.match(
      script,
      /storproxy-app-voazuxhhvtgiq\.azurewebsites\.net\/\$guid\/index\.html/,
    );
    assert.match(
      script,
      /upload-vscuse-report\.cjs[^\n]*\n\s*if \(\$LASTEXITCODE -ne 0\) \{ exit \$LASTEXITCODE \}/,
    );
    assert.ok(
      script.indexOf(marker) > script.indexOf("upload-vscuse-report.cjs"),
    );
  }
});

test("VTR-08: APIM uploads report files and assets larger than 100 MiB", async (context) => {
  const {
    uploadReport,
  } = require("../../../../../.github/scripts/upload-vscuse-report.cjs");
  const directory = reportFixture(context);
  fs.writeFileSync(path.join(directory, "index.html"), "<p>report</p>");
  const assetPath = path.join(directory, "recording.webm");
  const size = 100 * 1024 * 1024 + 1;
  fs.writeFileSync(assetPath, "");
  fs.truncateSync(assetPath, size);

  const { endpoint, uploads } = await captureUploads(context);
  const guid = "16efbb47-18da-4baa-8493-20781ef8d664";
  const options = { endpoint, key: "test-key" };
  await uploadReport(directory, guid, options);
  await uploadReport(assetPath, guid, options);

  assert.equal(uploads.length, 3);
  assert.deepEqual(
    uploads
      .filter(({ length }) => length === size)
      .map(({ url, body }) => [url, body.length]),
    [
      [`/vscuse-report-upload/${guid}/recording.webm`, size],
      [`/vscuse-report-upload/${guid}/index.html`, size],
    ],
  );
});

test("VTR-09: APIM uploads fail for missing inputs or a non-201 response", async (context) => {
  const {
    uploadReport,
  } = require("../../../../../.github/scripts/upload-vscuse-report.cjs");
  const directory = reportFixture(context);
  const { endpoint, uploads } = await captureUploads(context, 200);
  const guid = "98c559dd-db07-4464-9d1a-ef8bd11d7550";
  const options = { endpoint, key: "test-key" };
  await assert.rejects(
    uploadReport(directory, guid, { endpoint, key: "" }),
    /VSCUSE_REPORT_APIM_KEY/,
  );
  await assert.rejects(uploadReport(directory, guid, options), /index\.html/);
  const indexPath = path.join(directory, "index.html");
  fs.writeFileSync(indexPath, "");
  await assert.rejects(uploadReport(directory, guid, options), /index\.html/);
  assert.equal(uploads.length, 0);

  fs.writeFileSync(indexPath, "<p>report</p>");
  await assert.rejects(uploadReport(directory, guid, options), /HTTP 200/);
  assert.equal(uploads.length, 1);
});

test("VTR-09: APIM report uploads retry transient 5xx responses and fail immediately on 4xx", async (context) => {
  const {
    uploadReport,
  } = require("../../../../../.github/scripts/upload-vscuse-report.cjs");
  const directory = reportFixture(context);
  fs.writeFileSync(path.join(directory, "index.html"), "<p>retry report</p>");
  const guid = "98c559dd-db07-4464-9d1a-ef8bd11d7550";

  const makeServer = async (statuses) => {
    const http = require("node:http");
    const received = [];
    const server = http.createServer((request, response) => {
      const chunks = [];
      request.on("data", (chunk) => chunks.push(chunk));
      request.on("end", () => {
        const status = statuses[Math.min(received.length, statuses.length - 1)];
        received.push(Buffer.concat(chunks).toString("utf8"));
        response.writeHead(status);
        response.end();
      });
    });
    await new Promise((resolve) => server.listen(0, "127.0.0.1", resolve));
    context.after(() => new Promise((resolve) => server.close(resolve)));
    return {
      endpoint: `http://127.0.0.1:${server.address().port}/vscuse-report-upload`,
      received,
    };
  };

  const transient = await makeServer([500, 503, 201]);
  await uploadReport(directory, guid, {
    endpoint: transient.endpoint,
    key: "test-key",
    retryDelaysMs: [1, 1],
  });
  assert.deepEqual(transient.received, [
    "<p>retry report</p>",
    "<p>retry report</p>",
    "<p>retry report</p>",
  ]);

  const forbidden = await makeServer([403, 201]);
  await assert.rejects(
    uploadReport(directory, guid, {
      endpoint: forbidden.endpoint,
      key: "test-key",
      retryDelaysMs: [1, 1],
    }),
    /HTTP 403/,
  );
  assert.equal(forbidden.received.length, 1);
});
