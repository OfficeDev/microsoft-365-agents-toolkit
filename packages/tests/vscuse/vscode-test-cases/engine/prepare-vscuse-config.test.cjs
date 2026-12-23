const assert = require("node:assert/strict");
const test = require("node:test");
const { parse } = require("yaml");

const { prepareVscuseConfig } = require("./prepare-vscuse-config.cjs");

test("VCB-101: run config contains only the selected plan feature flags", () => {
  const configText = `docker:
  image_name: test-image
  environment:
    EXISTING_FLAG: keep
execution:
  stop_on_error: true
`;
  const planText = JSON.stringify({
    plan_metadata: {
      tags: [
        "case_id:copilot-case",
        "feature_flag:TEAMSFX_CEA_ENABLED=true",
        "feature_flag:TEAMSFX_OTHER_FLAG=false",
      ],
    },
  });

  const preparedText = prepareVscuseConfig(configText, planText);
  const prepared = parse(preparedText);

  assert.deepEqual(prepared.docker.environment, {
    EXISTING_FLAG: "keep",
    TEAMSFX_CEA_ENABLED: "true",
    TEAMSFX_OTHER_FLAG: "false",
  });
  assert.equal(configText.includes("TEAMSFX_CEA_ENABLED"), false);
});

test("VCB-245: only Foundry CLI-user plans forward the fixture and clear app model keys", () => {
  const configText = `docker:
  environment:
    EXISTING: keep
`;
  const normal = parse(
    prepareVscuseConfig(
      configText,
      JSON.stringify({ plan_metadata: { tags: [] } }),
    ),
  );
  assert.deepEqual(normal.docker.environment, { EXISTING: "keep" });
  const prepared = parse(
    prepareVscuseConfig(
      configText,
      JSON.stringify({
        plan_metadata: { tags: ["app_auth:foundry-cli-user"] },
      }),
    ),
  );
  assert.equal(
    prepared.docker.environment.AZURE_ACCOUNT_NAME,
    "${AZURE_ACCOUNT_NAME}",
  );
  assert.equal(
    prepared.docker.environment.AZURE_ACCOUNT_PASSWORD,
    "${AZURE_ACCOUNT_PASSWORD}",
  );
  assert.equal(prepared.docker.environment.M365_TENANT_ID, "${M365_TENANT_ID}");
  assert.equal(prepared.docker.environment.AZURE_OPENAI_API_KEY, "");
  assert.equal(prepared.docker.environment.AZURE_OPENAI_ENDPOINT, "");
  assert.equal(prepared.docker.environment.OPENAI_API_KEY, "");
  assert.equal(prepared.docker.environment.EXISTING, "keep");
});
