const assert = require("node:assert/strict");
const { test } = require("node:test");
const fs = require("node:fs");
const path = require("node:path");

const workflow = fs
  .readFileSync(
    path.resolve(__dirname, "..", "..", "workflows", "e2e-test.yml"),
    "utf8",
  )
  .replaceAll("\r\n", "\n");
const setup = workflow.split("\n  setup:\n")[1].split("\n  execute-case:\n")[0];
const executeCase = workflow
  .split("\n  execute-case:\n")[1]
  .split("\n  tear-down:\n")[0];
const tearDown = workflow.split("\n  tear-down:\n")[1].split("\n  rerun:\n")[0];

test("E2E-01: selection and execution have no ADO or OIDC dependency", () => {
  assert.doesNotMatch(
    workflow,
    /azure\/login@|id-token:|DEVOPS_|target-testplan-|AUTO_TEST_PLAN_ID|testPlan\.ts|\btestplan\b/,
  );
});

test("E2E-02: GitHub/Copilot selection feeds a matrix gated on a nonempty case array", () => {
  assert.match(setup, /uses: \.\/\.github\/actions\/ai-select-e2e-cases/);
  assert.match(setup, /github-token: \$\{\{ secrets\.GITHUB_TOKEN \}\}/);
  assert.match(
    setup,
    /copilot-token: \$\{\{ secrets\.COPILOT_CLI_RUNNER_TOKEN \}\}/,
  );
  assert.match(
    setup,
    /cases: \$\{\{ steps\.schedule-cases\.outputs\.cases \|\| steps\.ai-pr-cases\.outputs\.cases \|\| steps\.dispatch-cases\.outputs\.cases \}\}/,
  );
  assert.match(executeCase, /needs: setup/);
  assert.match(
    executeCase,
    /if: \$\{\{ needs\.setup\.outputs\.cases && fromJson\(needs\.setup\.outputs\.cases\)\[0\] != null \}\}/,
  );
  assert.match(
    executeCase,
    /cases: \$\{\{ fromJson\(needs\.setup\.outputs\.cases\) \}\}/,
  );
  assert.match(
    executeCase,
    /npx mocha --reporter mochawesome --timeout 1200000 \$file/,
  );
});

test("E2E-03: test credentials and lifecycle modes remain independent of ADO reporting", () => {
  for (const job of [executeCase, tearDown]) {
    assert.match(
      job,
      /AZURE_ACCOUNT_PASSWORD: \$\{\{ secrets\.TEST_USER_PASSWORD \}\}/,
    );
    assert.match(
      job,
      /M365_ACCOUNT_PASSWORD: \$\{\{ secrets\.TEST_M365_PASSWORD \}\}/,
    );
  }
  assert.match(workflow, /^  schedule:\n    - cron:/m);
  assert.match(setup, /inputCases='\$\{\{ github\.event\.inputs\.cases \}\}'/);
  assert.match(setup, /if: \$\{\{ github\.event_name != 'pull_request' \}\}/);
  assert.match(setup, /npm run test:e2e:clean/);
  assert.match(
    executeCase,
    /name: test-result-\$\{\{ steps\.get-report-name\.outputs\.name \}\}/,
  );
  assert.match(
    tearDown,
    /if: \$\{\{ always\(\) && \(needs\.execute-case\.result != 'skipped' \|\| needs\.e2e-coverage\.result != 'skipped'\) \}\}/,
  );
  assert.match(tearDown, /E2E_CLEANUP_PREFIX:/);
  assert.match(tearDown, /npm run test:e2e:clean/);
  assert.match(
    workflow,
    /e2e-coverage:\n    if: \$\{\{github\.event_name == 'workflow_dispatch' && github\.event\.inputs\.get-coverage == 'true' \}\}/,
  );
});
