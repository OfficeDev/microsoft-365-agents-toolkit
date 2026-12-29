const assert = require("node:assert/strict");
const fsSync = require("node:fs");
const fs = require("node:fs/promises");
const os = require("node:os");
const path = require("node:path");
const test = require("node:test");

const casesDirectory = path.join(__dirname, "..", "cases");
const componentsDirectory = path.join(__dirname, "..", "components");
const invalidOpenAIKeyCase =
  "feature-local-debug-ai-search-without-openai-keys";
const nodeModulesDirectory = path.join(
  __dirname,
  "..",
  "..",
  "..",
  "..",
  "..",
  "node_modules",
);
const allowedEngineModules = new Set(
  [
    "compile-case-bundle.cjs",
    "diagnostics.cjs",
    "expand-case-bundle.cjs",
    "load-case-sources.cjs",
    "mcp-auth-fixture.cjs",
    "dcr-update-fixture.cjs",
    "parse-case-bundle.cjs",
    "preflight-output-paths.cjs",
    "render-component.cjs",
    "render-plan-diff.cjs",
    "semantic-step-compiler.cjs",
    "setup-generated-plans.cjs",
    "validate-case-bundle.cjs",
    "write-generated-plans.cjs",
  ].map((fileName) => path.join(__dirname, fileName)),
);

function compileCaseBundle(options) {
  return require("./compile-case-bundle.cjs").compileCaseBundle(options);
}

function createSemanticStepCompiler() {
  return require("./semantic-step-compiler.cjs").createSemanticStepCompiler();
}

function setupGeneratedPlans(options) {
  return require("./setup-generated-plans.cjs").setupGeneratedPlans(options);
}

function isWithin(filePath, directory) {
  const relativePath = path.relative(directory, path.resolve(String(filePath)));
  return (
    relativePath === "" ||
    (!relativePath.startsWith("..") && !path.isAbsolute(relativePath))
  );
}

function compileSkillFeature(sourceText, transform = () => {}) {
  const bundle = require("yaml").parse(sourceText);
  transform(bundle);
  return compileInlineSource(
    JSON.stringify(bundle),
    "feature-da-add-skill-mcp.yml",
  );
}

test("VCB-210: addDaSkill validates closed inputs and checked pre-lifecycle MCP state", async () => {
  const source = await fs.readFile(
    path.join(casesDirectory, "feature-da-add-skill-mcp.yml"),
    "utf8",
  );
  const valid = compileSkillFeature(source);
  assert.equal(valid.ok, true, JSON.stringify(valid.diagnostics));

  const invalidInputs = [
    ["empty name", { name: "" }],
    ["non-string name", { name: 42 }],
    ["uppercase name", { name: "testSkill" }],
    ["overlong name", { name: "a".repeat(65) }],
    ["leading hyphen", { name: "-test-skill" }],
    ["trailing hyphen", { name: "test-skill-" }],
    ["consecutive hyphens", { name: "test--skill" }],
    ["path-like name", { name: "../test-skill" }],
    ["empty description", { description: "" }],
    ["non-string description", { description: false }],
    ["overlong description", { description: "a".repeat(1025) }],
    ["multiline description", { description: "first\nsecond" }],
    ["expression description", { description: "${{env:SKILL_DESCRIPTION}}" }],
    ["valid rejected name", { rejectedName: "another-skill" }],
    ["empty rejected name", { rejectedName: "" }],
    ["non-string rejected name", { rejectedName: {} }],
    ["multiline rejected name", { rejectedName: "test\nSkill" }],
    ["expression rejected name", { rejectedName: "${{env:INVALID_SKILL}}" }],
    ["Copilot exposure", { exposeToCopilot: true }],
    ["string exposure", { exposeToCopilot: "false" }],
    ["unknown field", { path: "other/SKILL.md" }],
  ];
  for (const [label, input] of invalidInputs) {
    const invalid = compileSkillFeature(source, (bundle) => {
      Object.assign(bundle.steps["add-skill"].with, input);
    });
    assert.equal(invalid.ok, false, label);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_ADD_DA_SKILL_INPUT_INVALID",
      label,
    );
  }
  for (const field of [
    "name",
    "description",
    "rejectedName",
    "exposeToCopilot",
  ]) {
    const invalid = compileSkillFeature(source, (bundle) => {
      delete bundle.steps["add-skill"].with[field];
    });
    assert.equal(invalid.ok, false, `missing ${field}`);
  }
  for (const [label, transform] of [
    [
      "unsupported template",
      (bundle) => {
        const scaffold = bundle.steps["scaffold-mcp"].with;
        scaffold.template = "da/no-action";
        scaffold.answers = scaffold.answers.filter(
          (answer) =>
            !["actionSource", "mcpServerUrl", "authType"].includes(
              answer.question,
            ),
        );
        scaffold.answers.find(
          (answer) => answer.question === "daTemplate",
        ).value = "no-action";
      },
    ],
    [
      "unchecked project",
      (bundle) => {
        bundle.cases[0].steps.splice(1, 1);
      },
    ],
    [
      "repeated addition",
      (bundle) => {
        bundle.cases[0].steps.splice(3, 0, "add-skill");
      },
    ],
    ...["provision", "preview"].map((operation) => [
      `after ${operation}`,
      (bundle) => {
        const order = bundle.cases[0].steps.filter(
          (step) => step !== "add-skill",
        );
        order.splice(order.indexOf(operation) + 1, 0, "add-skill");
        bundle.cases[0].steps = order;
      },
    ]),
  ]) {
    const invalid = compileSkillFeature(source, transform);
    assert.equal(invalid.ok, false, label);
    assert.equal(
      invalid.diagnostics[0].code,
      label === "unchecked project"
        ? "VCB_OPERATION_ORDER"
        : "VCB_ADD_DA_SKILL_INPUT_INVALID",
      label,
    );
  }
});

test("VCB-211: generated skill flow preserves recorded entry, name rejection, files, and named Copilot preview", async () => {
  const result = await compileFixture(
    "feature-da-add-skill-mcp.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  assert.equal(result.value.length, 1);
  const { plan } = result.value[0];
  assertRecordedClick(plan, 110, 490, [
    "dhash:110:490:16:5:b2c3c644474d0ea9",
    "dhash:110:490:96:5:6a4b676c6823ccd0",
  ]);
  assertRecordedClick(plan, 487, 98, [
    "dhash:487:98:16:5:a74695a5a5555ca3",
    "dhash:487:98:96:5:5824304c0dc24b93",
  ]);
  const rejected = plan.steps.findIndex(
    (step) => step.parameters.text === "testSkill",
  );
  const accepted = plan.steps.findIndex(
    (step) => step.parameters.text === "test-skill",
  );
  assert.ok(rejected >= 0 && accepted > rejected);
  const rejection = plan.steps.slice(rejected, accepted);
  assert.ok(
    rejection.some(
      (step) => step.tool === "key_press" && step.parameters.key === "enter",
    ),
  );
  assert.ok(
    rejection.some(
      (step) =>
        step.agent === "assertion" &&
        step.description.includes("Skill Name") &&
        step.description.includes(
          "Skill name may only contain lowercase letters, numbers, and hyphens.",
        ),
    ),
  );
  assert.ok(
    rejection.some(
      (step) =>
        step.tool === "keyboard_shortcut" && step.parameters.keys === "ctrl+a",
    ),
  );
  assert.ok(
    rejection.some(
      (step) =>
        step.tool === "key_press" && step.parameters.key === "backspace",
    ),
  );
  for (const text of [
    "Create a new skill",
    "A test skill for the MCP declarative agent.",
    "No",
    "manifest.json",
    "Preview in Copilot (Chrome)",
  ]) {
    assert.ok(
      plan.steps.some((step) => step.parameters.text === text),
      text,
    );
  }
  const skillSteps = plan.steps.filter((step) =>
    step.tags.includes("operation:add-da-skill"),
  );
  assert.ok(skillSteps.length > 0);
  assert.ok(
    skillSteps.every(
      (step) => !step.tags.some((tag) => tag === "force_run:true"),
    ),
  );
  const assertions = readFileAssertions(plan);
  assert.ok(
    assertions.some(
      (entry) =>
        entry.path === "appPackage/skills/test-skill/SKILL.md" &&
        entry.contains.includes("name: test-skill") &&
        entry.contains.includes(
          "description: A test skill for the MCP declarative agent.",
        ),
    ),
  );
  assert.ok(
    assertions.some(
      (entry) =>
        entry.path === "appPackage/skills/testSkill/SKILL.md" &&
        entry.exists === false,
    ),
  );
  assert.ok(
    assertions.some(
      (entry) =>
        entry.path === "appPackage/declarativeAgent.json" &&
        entry.contains.includes('"folder": "skills/test-skill"') &&
        entry.contains.includes('"id": "action_1"') &&
        entry.contains.includes('"file": "ai-plugin.json"'),
    ),
  );
  assert.ok(
    assertions.some(
      (entry) =>
        entry.path === "appPackage/manifest.json" &&
        entry.notContains.includes('"agentSkills"'),
    ),
  );
  const serialized = JSON.stringify(plan);
  assert.ok(serialized.includes("39611826"));
  assert.ok(
    plan.plan_metadata.tags.includes("feature_flag:TEAMSFX_MCP_FOR_DA_DT=true"),
  );
  assert.ok(
    plan.plan_metadata.tags.includes(
      "feature_flag:TEAMSFX_MCP_FOR_DA_DCR=true",
    ),
  );
  assert.ok(plan.plan_metadata.tags.includes("gate:scheduled"));
  assert.ok(!serialized.includes("ATK_FRONTIER=true"));
  assert.ok(!serialized.includes("AZURE_ACCOUNT"));
  assert.ok(!serialized.includes("New resource group"));
  assert.ok(!serialized.includes("Select an environment"));
  assert.ok(
    plan.steps.some((step) =>
      step.description.includes("provision stage executed successfully"),
    ),
  );
  assert.ok(plan.steps.at(-1).description.includes("${{var:app_name}}"));
  assert.ok(plan.steps.at(-1).description.includes("heading"));
  assert.ok(!plan.steps.some((step) => step.tags.includes("component:chat")));
});

test("VCB-212: semantic skill coverage owns its generated plan and records the retired hand plan", async () => {
  const result = await compileFixture(
    "feature-da-add-skill-mcp.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  assert.deepEqual(
    result.value.map(({ fileName }) => fileName),
    ["feature-da-add-skill-mcp.json"],
  );
  const plansDirectory = path.join(__dirname, "..", "plans");
  assert.equal(
    fsSync.existsSync(
      path.join(plansDirectory, "Feature_DA_Add_Skill_MCP.json"),
    ),
    false,
  );
  const owned = await fs.readFile(
    path.join(plansDirectory, ".vscuse-generated-plans"),
    "utf8",
  );
  assert.ok(JSON.parse(owned).files.includes("feature-da-add-skill-mcp.json"));
  const generated = JSON.parse(
    await fs.readFile(
      path.join(plansDirectory, "feature-da-add-skill-mcp.json"),
      "utf8",
    ),
  );
  assert.deepEqual(generated, JSON.parse(JSON.stringify(result.value[0].plan)));
  const mapping = await fs.readFile(
    path.join(casesDirectory, "legacy-case-mapping.md"),
    "utf8",
  );
  assert.match(
    mapping,
    /^\| `feature-da-add-skill-mcp\.yml`\s*\| `feature-da-add-skill-mcp`\s*\| `feature-da-add-skill-mcp\.json`\s*\| `Feature_DA_Add_Skill_MCP\.json`\s*\| Migrated\s*\|/m,
  );
  const index = await fs.readFile(
    path.join(casesDirectory, "..", "..", "Index.md"),
    "utf8",
  );
  assert.match(index, /^\| `feature-da-add-skill-mcp`\s*\|.*Add Skill/m);
});

function manifestFeatureSource(mode) {
  const validation = mode === "invalid-property";
  return `version: 1
cases:
  - id: feature-${mode}
    scenarioId: VCB-204
    workItemIds: [${validation ? 28041252 : 29307173}]
    gate: manual
    steps: [scaffold, check, login, ${validation ? "provision, configure, validate" : "configure, provision, check-built"}]
steps:
  scaffold:
    type: scaffold
    with:
      template: da/api-plugin-from-existing-api
      answers:
        - question: projectType
          value: copilot-agent-type
        - question: daTemplate
          value: add-action
        - question: actionSource
          value: openapi
        - question: openApiSpecType
          value: enter-url
        - question: apiSpecLocation
          type: text
          value: https://raw.githubusercontent.com/Alive-Fish/example-openapi-spec/main/real-no-auth.yaml
        - question: apiOperations
          type: multiSelect
          value: all
        - question: workspaceFolder
          value: default
        - question: appName
          type: text
          value: "\${{var:app_name:vscuse_app_#####}}"
  check:
    type: checks
    with:
      - type: file
        path: appPackage/ai-plugin.json
        expect:
          contains: ['"name_for_human"']
  login:
    type: login
    with:
      type: m365
      account: "\${{env:M365_ACCOUNT_NAME}}"
      password: "\${{secret:M365_ACCOUNT_PASSWORD}}"
  provision:
    type: provision
  configure:
    type: configurePluginManifest
    with:
      mode: ${mode}
  validate:
    type: validateManifest
  check-built:
    type: checks
    with:
      - type: file
        path: appPackage/build/manifest.dev.json
        expect:
          contains: [You are a declarative agent]
          notContains: ["$[file("]
      - type: file
        path: appPackage/build/ai-plugin.dev.json
        expect:
          contains: [You are a declarative agent]
          notContains: ["$[file("]
`;
}

test("VCB-204: independent manifest feature cases preserve structured mutations and M365-only coverage", async () => {
  for (const mode of ["invalid-property", "file-reference"]) {
    const result = compileInlineSource(manifestFeatureSource(mode));
    assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
    const { plan } = result.value[0];
    const serialized = JSON.stringify(plan);
    assert.ok(!serialized.includes("AZURE_ACCOUNT"));
    assert.ok(!serialized.includes("New resource group"));
    const mutation = plan.steps.find(
      (step) =>
        step.tool === "type_text" &&
        step.tags.includes("operation:configure-plugin-manifest"),
    );
    assert.ok(mutation);
    const encoded = mutation.parameters.text.match(/b64decode\("([^"]+)"\)/)[1];
    const script = Buffer.from(encoded, "base64").toString("utf8");
    assert.ok(script.includes("json.loads"));
    assert.ok(!script.includes("sed "));
    assert.ok(!script.includes("vscuse_app_hdNtv"));
    if (mode === "invalid-property") {
      assert.ok(script.includes('plugin.pop("name_for_human")'));
      assert.ok(script.includes('"name_for_humanaaaa"'));
      assert.ok(serialized.includes("28041252"));
    } else {
      assert.ok(script.includes('manifest["description"]["full"]'));
      assert.ok(script.includes('plugin["description_for_human"]'));
      assert.ok(script.includes("$[file('./instruction.txt')]"));
      assert.ok(serialized.includes("29307173"));
      const assertions = readFileAssertions(plan);
      for (const file of ["manifest", "ai-plugin"]) {
        const check = assertions.find(
          (entry) => entry.path === `appPackage/build/${file}.dev.json`,
        );
        assert.deepEqual(check.contains, ["You are a declarative agent"]);
        assert.deepEqual(check.notContains, ["$[file("]);
      }
    }
    for (const [label, invalidSource] of [
      [
        "unknown mode",
        manifestFeatureSource(mode).replace(`mode: ${mode}`, "mode: unknown"),
      ],
      [
        "extra field",
        manifestFeatureSource(mode).replace(
          `mode: ${mode}`,
          `mode: ${mode}\n      path: other.json`,
        ),
      ],
      [
        "missing mode",
        manifestFeatureSource(mode).replace(`mode: ${mode}`, ""),
      ],
      [
        "unchecked scaffold",
        manifestFeatureSource(mode).replace(
          "scaffold, check, login",
          "scaffold, login",
        ),
      ],
      [
        "repeated mutation",
        manifestFeatureSource(mode).replace(
          "configure,",
          "configure, configure,",
        ),
      ],
      [
        "wrong template",
        manifestFeatureSource(mode).replace(
          "template: da/api-plugin-from-existing-api",
          "template: da/no-action",
        ),
      ],
    ]) {
      const invalid = compileInlineSource(invalidSource);
      assert.equal(invalid.ok, false, `${mode}: ${label}`);
    }
  }
  const checkedIn = await compileFixture(
    "feature-plugin-manifest.yml",
    (sourceText) => sourceText,
  );
  assert.equal(checkedIn.ok, true, JSON.stringify(checkedIn.diagnostics));
  assert.deepEqual(
    checkedIn.value.map(({ fileName }) => fileName),
    [
      "feature-validate-plugin-manifest.json",
      "feature-da-manifest-file-function-manifest-plugin-support.json",
    ],
  );
});

test("VCB-206: generated manifest feature plans replace both legacy files independently of UI results", async () => {
  const result = await compileFixture(
    "feature-plugin-manifest.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const plansDirectory = path.join(__dirname, "..", "plans");
  const owned = await fs.readFile(
    path.join(plansDirectory, ".vscuse-generated-plans"),
    "utf8",
  );
  for (const { fileName } of result.value) {
    assert.ok(fsSync.existsSync(path.join(plansDirectory, fileName)), fileName);
    assert.ok(owned.includes(fileName), fileName);
  }
  for (const fileName of [
    "Feature_Validate_Plugin_Manifest.json",
    "Feature_DA_Manifest_File_Function_Manifest_Plugin_Support.json",
  ]) {
    assert.equal(
      fsSync.existsSync(path.join(plansDirectory, fileName)),
      false,
      fileName,
    );
  }
});

test("VCB-205: manifest validation requires provision and mutation and guards each keyboard choice", () => {
  const source = manifestFeatureSource("invalid-property");
  const result = compileInlineSource(source);
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const { plan } = result.value[0];
  for (const label of [
    "Microsoft 365 Agents: Validate Application",
    "Validate app manifest schema",
    "manifest.json",
    "dev",
    "Notifications: Clear All Notifications",
    "Output: Show Output Channels...",
    "Microsoft 365 Agents Toolkit",
  ]) {
    assert.ok(
      plan.steps.some(
        (step) =>
          step.agent === "assertion" && step.description.includes(label),
      ),
    );
  }
  const output = plan.steps.find((step) =>
    step.tags.includes("assertion:invalid-plugin-property"),
  );
  assert.ok(output.description.includes("name_for_humanaaaa"));
  assert.ok(output.description.includes("ai-plugin.json"));
  assert.ok(output.description.includes("property name must be valid"));
  const channelFilterIndex = plan.steps.findIndex(
    (step) =>
      step.tool === "type_text" &&
      step.parameters.text === "Microsoft 365 Agents Toolkit",
  );
  assert.ok(channelFilterIndex > 0);
  assert.ok(
    plan.steps[channelFilterIndex + 1].description.includes(
      "visible and selectable",
    ),
  );
  assert.equal(plan.steps[channelFilterIndex + 2].parameters.key, "enter");
  assert.ok(
    !plan.steps.some(
      (step) => step.parameters.text === "Output: Focus on Output View",
    ),
  );
  assert.ok(
    !plan.steps.some(
      (step) =>
        step.tags.includes("operation:validate-manifest") &&
        step.tool === "click",
    ),
  );
  for (const [label, invalidSource] of [
    [
      "missing provision",
      source.replace("provision, configure, validate", "configure, validate"),
    ],
    [
      "missing mutation",
      source.replace("provision, configure, validate", "provision, validate"),
    ],
    [
      "wrong order",
      source.replace(
        "provision, configure, validate",
        "configure, provision, validate",
      ),
    ],
    [
      "extra input",
      source.replace(
        "type: validateManifest",
        "type: validateManifest\n    with:\n      environment: dev",
      ),
    ],
    [
      "wrong mode",
      source.replace("mode: invalid-property", "mode: file-reference"),
    ],
  ]) {
    const invalid = compileInlineSource(invalidSource);
    assert.equal(invalid.ok, false, label);
    assert.equal(
      invalid.diagnostics[0].code,
      label === "wrong mode"
        ? "VCB_CONFIGURE_PLUGIN_MANIFEST_INPUT_INVALID"
        : "VCB_VALIDATE_MANIFEST_INPUT_INVALID",
      label,
    );
  }
});

async function compileBasicShareFeature(transform = (source) => source) {
  return compileFixture("da-no-action.yml", (sourceText) => {
    const yaml = require("yaml");
    const source = yaml.parse(sourceText);
    source.cases = [
      {
        id: "feature-da-share-basic",
        scenarioId: "VCB-208",
        workItemIds: [31339288],
        gate: "manual",
        steps: [
          "scaffold-da-no-action",
          "check-da-no-action",
          "login-m365",
          "provision",
          "share-users",
          "remove-user",
          "share-tenant",
        ],
      },
    ];
    source.steps["share-users"] = {
      type: "share",
      with: {
        operation: "grant",
        scope: "users",
        email: "${{env:M365_ACCOUNT_ADMIN_ACCOUNT}}",
      },
    };
    source.steps["remove-user"] = {
      type: "share",
      with: {
        operation: "revoke",
        scope: "users",
        email: "${{env:M365_ACCOUNT_ADMIN_ACCOUNT}}",
      },
    };
    source.steps["share-tenant"] = {
      type: "share",
      with: { operation: "grant", scope: "tenant" },
    };
    return yaml.stringify(transform(source));
  });
}

test("VCB-208: basic DA sharing grants, revokes the same user and grants the tenant with guarded success checks", async () => {
  const result = await compileBasicShareFeature();
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const { plan } = result.value[0];
  const recipient = "${{env:M365_ACCOUNT_ADMIN_ACCOUNT}}";
  const texts = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  const answers = new Set([
    "Share access",
    "Remove access",
    "Share to specified users(s) or user group",
    "Share to all tenant users",
    recipient,
  ]);
  assert.deepEqual(
    texts.filter((text) => answers.has(text)),
    [
      "Share access",
      "Share to specified users(s) or user group",
      recipient,
      "Remove access",
      recipient,
      "Share access",
      "Share to all tenant users",
    ],
  );
  assert.equal(
    texts.filter((text) => text === "Microsoft 365 Agents: Share").length,
    3,
  );
  assert.equal(
    plan.steps.filter((step) =>
      step.step_id.startsWith("step_executeSecondCommand_assertResults_"),
    ).length,
    1,
  );
  for (const notification of [
    `Agent successfully shared with users: [ '${recipient}' ].`,
    `Shared access successfully removed from users: [ '${recipient}' ].`,
    "Agent successfully shared with tenant.",
  ]) {
    assert.ok(
      plan.steps.some(
        (step) =>
          step.agent === "assertion" &&
          step.description.includes(JSON.stringify(notification)),
      ),
      notification,
    );
  }
  assert.equal(
    plan.steps.filter((step) =>
      step.step_id.startsWith("step_expandSharingNotification_expand_"),
    ).length,
    2,
  );
  assert.equal(
    plan.steps.filter(
      (step) =>
        step.step_id.startsWith("step_expandSharingNotification_focus_") &&
        step.description.includes("focused") &&
        !step.description.includes("first notification"),
    ).length,
    2,
  );
  const notificationClicks = plan.steps.filter((step) =>
    step.step_id.startsWith("step_expandSharingNotification_target_"),
  );
  assert.equal(notificationClicks.length, 2);
  for (const step of notificationClicks) {
    assert.equal(step.tool, "click");
    assert.ok(step.tags.includes("ocr:true"));
    assert.deepEqual(step.preconditions, []);
  }
  for (const fileName of [
    "expand-granted-sharing-notification.json.tpl",
    "expand-revoked-sharing-notification.json.tpl",
  ]) {
    const component = JSON.parse(
      await fs.readFile(
        path.join(componentsDirectory, "notifications", fileName),
        "utf8",
      ),
    );
    const click = component.steps[0];
    assert.ok(Number.isInteger(click.parameters.x));
    assert.ok(Number.isInteger(click.parameters.y));
    assert.match(component.component.recording.recordingId, /^r_/);
    assert.ok(component.component.recording.preconditions.length > 0);
    for (const hash of component.component.recording.preconditions) {
      assert.ok(
        hash.startsWith(`dhash:${click.parameters.x}:${click.parameters.y}:`),
      );
    }
  }
  assert.ok(!JSON.stringify(plan).includes("AZURE_ACCOUNT"));
  for (const [label, mutate] of [
    [
      "missing operation",
      (source) => delete source.steps["share-users"].with.operation,
    ],
    [
      "unknown operation",
      (source) => (source.steps["share-users"].with.operation = "update"),
    ],
    [
      "unknown scope",
      (source) => (source.steps["share-users"].with.scope = "everyone"),
    ],
    [
      "literal email",
      (source) => (source.steps["share-users"].with.email = "user@example.com"),
    ],
    [
      "secret email",
      (source) =>
        (source.steps["share-users"].with.email = "${{secret:RECIPIENT}}"),
    ],
    [
      "tenant email",
      (source) => (source.steps["share-tenant"].with.email = recipient),
    ],
    [
      "different removal recipient",
      (source) =>
        (source.steps["remove-user"].with.email = "${{env:M365_ACCOUNT_NAME}}"),
    ],
    [
      "unknown field",
      (source) => (source.steps["share-users"].with.path = "other-project"),
    ],
    [
      "unsupported template",
      (source) =>
        (source.steps["scaffold-da-no-action"].with.template = "default-bot"),
    ],
    ["removal before grant", (source) => source.cases[0].steps.splice(4, 1)],
    ["missing login", (source) => source.cases[0].steps.splice(2, 1)],
    ["missing provision", (source) => source.cases[0].steps.splice(3, 1)],
    [
      "tenant grant before revocation",
      (source) => source.cases[0].steps.splice(5, 1),
    ],
    [
      "downgraded workflow",
      (source) => {
        source.steps.downgrade = {
          type: "workflowVersion",
          with: { version: "v1.9" },
        };
        source.cases[0].steps.splice(4, 0, "downgrade");
      },
    ],
  ]) {
    const invalid = await compileBasicShareFeature((source) => {
      mutate(source);
      return source;
    });
    assert.equal(invalid.ok, false, label);
  }
});

test("VCB-209: generated positive sharing replaces its legacy plan without changing negative Share coverage", async () => {
  const positive = await compileFixture(
    "feature-da-share-basic.yml",
    (sourceText) => sourceText,
  );
  assert.equal(positive.ok, true, JSON.stringify(positive.diagnostics));
  assert.equal(positive.value.length, 1);
  assert.equal(positive.value[0].fileName, "feature-da-share-basic.json");
  const serialized = JSON.stringify(positive.value[0].plan);
  assert.ok(serialized.includes("31339288"));
  assert.ok(!serialized.includes("AZURE_ACCOUNT"));
  for (const notification of [
    "Agent successfully shared with users: [ '${{env:M365_ACCOUNT_ADMIN_ACCOUNT}}' ].",
    "Shared access successfully removed from users: [ '${{env:M365_ACCOUNT_ADMIN_ACCOUNT}}' ].",
    "Agent successfully shared with tenant.",
  ]) {
    assert.ok(serialized.includes(notification), notification);
  }
  const plansDirectory = path.join(casesDirectory, "..", "plans");
  assert.ok(
    fsSync.existsSync(path.join(plansDirectory, "feature-da-share-basic.json")),
  );
  assert.equal(
    fsSync.existsSync(
      path.join(plansDirectory, "Feature__Share_Basic_DA.json"),
    ),
    false,
  );
  const negative = await compileFixture(
    "feature-da-legacy-share-error.yml",
    (sourceText) => sourceText,
  );
  assert.equal(negative.ok, true, JSON.stringify(negative.diagnostics));
  assert.deepEqual(
    negative.value[0].plan,
    JSON.parse(
      await fs.readFile(
        path.join(plansDirectory, "da-no-action--da-legacy-share-error.json"),
        "utf8",
      ),
    ),
  );
});

async function compileFixture(fileName, transform) {
  const sourceText = await fs.readFile(
    path.join(casesDirectory, fileName),
    "utf8",
  );
  return compileCaseBundle({
    compileStep: createSemanticStepCompiler(),
    sourcePath: `cases/${fileName}`,
    sourceText: transform(sourceText),
  });
}

async function compileFoundryPilot(transform = () => {}) {
  const bundle = require("yaml").parse(
    await fs.readFile(
      path.join(casesDirectory, "basic-custom-engine-agent.yml"),
      "utf8",
    ),
  );
  bundle.cases = [
    bundle.cases.find(
      (entry) => entry.id === "basic-cea-ts-foundry-playground",
    ),
  ];
  transform(bundle);
  return compileCaseBundle({
    compileStep: createSemanticStepCompiler(),
    sourcePath: "cases/basic-custom-engine-agent.yml",
    sourceText: JSON.stringify(bundle),
  });
}

test("VCB-244: Foundry scaffolding emits project/model prompts instead of API keys", async () => {
  const result = await compileFoundryPilot();
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  const plan = result.value[0].plan;
  const typed = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.ok(typed.includes("Microsoft Foundry (project + Microsoft Entra ID)"));
  assert.ok(typed.includes("${{env:AZURE_AI_FOUNDRY_PROJECT_ENDPOINT}}"));
  assert.ok(typed.includes("${{env:FOUNDRY_MODEL_DEPLOYMENT_NAME}}"));
  assert.ok(!JSON.stringify(plan).includes("${{secret:AZURE_OPENAI_API_KEY}}"));
});

test("VCB-245: CLI-user authentication is a fixed script with no password argument", async () => {
  const result = await compileFoundryPilot();
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  const plan = result.value[0].plan;
  const step = plan.steps.find(
    (entry) =>
      entry.parameters.path ===
      "components/authentication/azure/cli-user-login.py",
  );
  assert.ok(step);
  assert.equal(step.agent, "script");
  assert.equal(step.tool, "python");
  assert.equal(step.parameters.show_script, true);
  assert.ok(step.parameters.args.includes("${{env:AZURE_ACCOUNT_NAME}}"));
  assert.ok(step.parameters.args.includes("${{env:M365_TENANT_ID}}"));
  assert.ok(!JSON.stringify(step.parameters.args).includes("PASSWORD"));
  assert.ok(plan.plan_metadata.tags.includes("app_auth:foundry-cli-user"));
});

test("VCB-245: CLI-user login rejects unsupported credentials and repeated authentication", async () => {
  for (const change of [
    (bundle) => {
      bundle.steps["login-foundry-cli"].with.password = "literal-password";
    },
    (bundle) => {
      bundle.steps["login-foundry-cli"].with.account =
        "${{env:M365_ACCOUNT_NAME}}";
    },
    (bundle) => {
      bundle.steps["login-foundry-cli"].with.tenant = "literal-tenant";
    },
    (bundle) => {
      bundle.steps["login-foundry-cli"].with.command = "arbitrary-command";
    },
    (bundle) => {
      bundle.cases[0].steps.splice(3, 0, "login-foundry-cli");
    },
  ]) {
    const result = await compileFoundryPilot(change);
    assert.equal(result.ok, false);
    assert.equal(result.diagnostics[0].code, "VCB_FOUNDRY_CLI_LOGIN_INVALID");
  }
});

test("VCB-246: Foundry Playground requires CLI-user preparation and rejects access-error replies", async () => {
  const valid = await compileFoundryPilot();
  assert.ok(valid.ok, JSON.stringify(valid.diagnostics));
  assert.ok(
    valid.value[0].plan.steps.some((step) =>
      step.description.includes("Foundry access failed"),
    ),
  );
  assert.ok(
    valid.value[0].plan.steps.some(
      (step) =>
        step.description.includes("current user message") &&
        step.description.includes(
          "Briefly explain a Teams agent in one sentence.",
        ) &&
        step.description.includes("startup greeting"),
    ),
  );
  const missing = await compileFoundryPilot((bundle) => {
    bundle.cases[0].steps = bundle.cases[0].steps.filter(
      (name) => name !== "login-foundry-cli",
    );
  });
  assert.equal(missing.ok, false);
  assert.equal(missing.diagnostics[0].code, "VCB_FOUNDRY_CLI_LOGIN_REQUIRED");
});

test("VCB-246: current-turn reply checks reject invalid or reply-free opt-ins", async () => {
  for (const expected of [
    { replied: true, currentTurn: false },
    { replied: true, currentTurn: "true" },
    { currentTurn: true },
  ]) {
    const result = await compileFoundryPilot((bundle) => {
      bundle.steps["check-basic-cea-foundry-chat"].with[0].expect = expected;
    });
    assert.equal(result.ok, false);
    assert.equal(result.diagnostics[0].code, "VCB_CHECK_ASSERTION_INVALID");
  }
});

test("VCB-247: Basic CEA adds the complete Foundry parity matrix with target-specific authentication", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  const foundry = result.value.filter(({ caseId }) =>
    caseId.includes("-foundry-"),
  );
  assert.equal(foundry.length, 13);
  const expected = ["ts", "js", "py"].flatMap((language) =>
    [
      "playground",
      "local-teams",
      "remote-teams",
      ...(language === "py" ? [] : ["local-copilot", "remote-copilot"]),
    ].map((target) => `basic-cea-${language}-foundry-${target}`),
  );
  assert.deepEqual(foundry.map(({ caseId }) => caseId).sort(), expected.sort());
  for (const { caseId, plan } of foundry) {
    const text = JSON.stringify(plan);
    assert.match(text, /Microsoft Foundry \(project \+ Microsoft Entra ID\)/);
    assert.doesNotMatch(text, /\$\{\{secret:(?:AZURE_)?OPENAI_API_KEY\}\}/);
    assert.ok(
      plan.steps.some((step) =>
        step.tags?.includes("action:assert-current-turn-reply"),
      ),
      caseId,
    );
    assert.match(text, /Foundry access failed/, caseId);
    const remote = caseId.includes("-remote-");
    assert.equal(
      plan.plan_metadata.tags.includes("app_auth:foundry-cli-user"),
      !remote,
      caseId,
    );
    if (remote) {
      assert.match(text, /AZURE_AI_FOUNDRY_PROJECT_RESOURCE_ID/, caseId);
      assert.match(text, /FOUNDRY_MANAGED_IDENTITY_CLIENT_ID/, caseId);
    }
  }
});

test("VCB-247: current-turn Copilot checks clear hover only after sending the owned message", async () => {
  const compiled = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );
  assert.ok(compiled.ok, JSON.stringify(compiled.diagnostics));
  for (const { caseId, plan } of compiled.value) {
    const cleanup = plan.steps.filter((step) =>
      step.tags?.includes("action:clear-chat-hover"),
    );
    const required =
      caseId.includes("-foundry-") && caseId.endsWith("-copilot");
    assert.equal(cleanup.length, required ? 1 : 0, caseId);
    if (!required) continue;
    const [step] = cleanup;
    const send = plan.steps.findIndex((entry) =>
      entry.step_id.startsWith("step_sendCopilotMessage_send_"),
    );
    const reply = plan.steps.findIndex((entry) =>
      entry.tags?.includes("action:assert-current-turn-reply"),
    );
    assert.equal(step.agent, "script");
    assert.equal(step.parameters.args[2], "clear-chat-hover");
    assert.equal(
      step.parameters.args[3],
      "Briefly explain a Teams agent in one sentence.",
    );
    assert.match(
      step.parameters.args[1],
      caseId.includes("-remote-")
        ? /manifest\.dev\.json$/
        : /manifest\.local\.json$/,
    );
    assert.ok(send < plan.steps.indexOf(step), caseId);
    assert.ok(plan.steps.indexOf(step) < reply, caseId);
  }
});

const remainingFoundryMatrices = [
  ["weather-agent.yml", "weather", ["ts", "js"], 5],
  ["general-teams-agent.yml", "general-teams", ["ts", "js", "py"], 5],
  ["custom-copilot-rag-customize.yml", "rag-customize", ["ts", "js", "py"], 5],
  [
    "custom-copilot-rag-azure-ai-search.yml",
    "rag-azure-ai-search",
    ["ts", "js", "py"],
    3,
  ],
  [
    "custom-copilot-rag-custom-api.yml",
    "rag-custom-api",
    ["ts", "js", "py"],
    3,
  ],
  ["teams-collaborator-agent.yml", "collaborator", ["ts"], 2],
];

test("VCB-248: all remaining advertised families have one Foundry case per supported language and target", async () => {
  let total = 0;
  for (const [
    fileName,
    prefix,
    languages,
    targetCount,
  ] of remainingFoundryMatrices) {
    const compiled = await compileFixture(fileName, (text) => text);
    assert.ok(compiled.ok, JSON.stringify(compiled.diagnostics));
    const foundry = compiled.value.filter(({ caseId }) =>
      caseId.includes("-foundry-"),
    );
    const targets = [
      "playground",
      "local-teams",
      ...(targetCount >= 3 ? ["remote-teams"] : []),
      ...(targetCount === 5 ? ["local-copilot", "remote-copilot"] : []),
    ];
    assert.deepEqual(
      foundry.map(({ caseId }) => caseId).sort(),
      languages
        .flatMap((language) =>
          targets.map((target) => `${prefix}-${language}-foundry-${target}`),
        )
        .sort(),
      fileName,
    );
    const bundle = require("yaml").parse(
      await fs.readFile(path.join(casesDirectory, fileName), "utf8"),
    );
    for (const { caseId, plan } of foundry) {
      const authored = bundle.cases.find((entry) => entry.id === caseId);
      const legacy = bundle.cases.find(
        (entry) => entry.id === caseId.replace("-foundry-", "-azure-openai-"),
      );
      assert.deepEqual(authored.featureFlags, legacy.featureFlags, caseId);
      const text = JSON.stringify(plan);
      assert.match(
        text,
        /Microsoft Foundry \(project \+ Microsoft Entra ID\)/,
        caseId,
      );
      assert.doesNotMatch(
        text,
        /\$\{\{secret:(?:AZURE_)?OPENAI_API_KEY\}\}/,
        caseId,
      );
      assert.equal(
        plan.plan_metadata.tags.includes("app_auth:foundry-cli-user"),
        !caseId.includes("-remote-"),
        caseId,
      );
      if (caseId.includes("-remote-")) {
        const setup = plan.steps.filter((step) =>
          step.tags?.includes("operation:project-environment"),
        );
        assert.ok(
          setup.some(
            (step) =>
              step.parameters.args[1] === "FOUNDRY_RBAC_MODE" &&
              step.parameters.args[2] === "automatic",
          ),
          caseId,
        );
        assert.ok(
          setup.some(
            (step) => step.parameters.args[1] === "FOUNDRY_PROJECT_RESOURCE_ID",
          ),
          caseId,
        );
      }
      if (caseId.includes("-py-")) {
        assert.ok(
          authored.steps.some(
            (name) => bundle.steps[name].type === "pythonEnvironment",
          ),
          caseId,
        );
      }
    }
    total += foundry.length;
  }
  assert.equal(total, 60);
});

test("VCB-248: remaining Foundry coverage preserves every existing generated plan byte", async (context) => {
  const plansDirectory = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-foundry-all-compat-"),
  );
  context.after(() => fs.rm(plansDirectory, { recursive: true, force: true }));
  const compiled = await setupGeneratedPlans({
    plansDirectory,
    onDiff: () => {},
  });
  assert.ok(compiled.ok, JSON.stringify(compiled.diagnostics));
  const added = compiled.value.files.filter((name) =>
    remainingFoundryMatrices.some(
      ([_fileName, prefix]) =>
        name.includes(`--${prefix}-`) && name.includes("-foundry-"),
    ),
  );
  assert.equal(added.length, 60);
  const existing = compiled.value.files.filter((name) => !added.includes(name));
  assert.equal(existing.length, 214);
  for (const name of existing) {
    assert.deepEqual(
      await fs.readFile(path.join(plansDirectory, name)),
      await fs.readFile(path.join(__dirname, "../plans", name)),
      name,
    );
  }
});

test("VCB-249: Foundry Search cases collect embeddings without borrowing legacy model credentials", async () => {
  const compiled = await compileFixture(
    "custom-copilot-rag-azure-ai-search.yml",
    (text) => text,
  );
  assert.ok(compiled.ok, JSON.stringify(compiled.diagnostics));
  const foundry = compiled.value.filter(({ caseId }) =>
    caseId.includes("-foundry-"),
  );
  assert.equal(foundry.length, 9);
  for (const { caseId, plan } of foundry) {
    const typed = plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    assert.ok(
      typed.includes("${{env:FOUNDRY_EMBEDDING_DEPLOYMENT_NAME}}"),
      caseId,
    );
    assert.ok(
      plan.steps.some((step) =>
        step.description.includes("Embedding deployment name"),
      ),
      caseId,
    );
    const text = JSON.stringify(plan);
    assert.match(text, /\$\{\{secret:AZURE_SEARCH_KEY\}\}/, caseId);
    assert.match(text, /\$\{\{env:AZURE_SEARCH_ENDPOINT\}\}/, caseId);
    assert.doesNotMatch(
      text,
      /\$\{\{env:AZURE_OPENAI_(?:ENDPOINT|EMBEDDING_DEPLOYMENT_NAME)\}\}/,
      caseId,
    );
  }
});

test("VCB-250: Foundry parity keeps template-specific model paths, capabilities and fresh reply navigation", async () => {
  for (const [
    fileName,
    prefix,
    languages,
    targetCount,
  ] of remainingFoundryMatrices) {
    const compiled = await compileFixture(fileName, (text) => text);
    assert.ok(compiled.ok, JSON.stringify(compiled.diagnostics));
    const foundry = compiled.value.filter(({ caseId }) =>
      caseId.includes("-foundry-"),
    );
    assert.equal(foundry.length, languages.length * targetCount, fileName);
    for (const { caseId, plan } of foundry) {
      const language = /-(ts|js|py)-foundry-/.exec(caseId)[1];
      const extension = language === "py" ? "py" : language;
      const checks = plan.steps.filter(
        (step) =>
          step.parameters.path ===
          "components/checks/verify-workspace-files.py",
      );
      const paths = checks.map((step) => step.parameters.args[2]);
      const model =
        prefix === "weather"
          ? `src/agent.${extension}`
          : prefix === "collaborator"
            ? "src/utils/config.ts"
            : `src/config.${extension}`;
      const dependency =
        language !== "py"
          ? "package.json"
          : prefix === "rag-custom-api"
            ? "requirements.txt"
            : "src/requirements.txt";
      assert.ok(paths.includes(model), caseId);
      assert.ok(paths.includes(dependency), caseId);
      if (language === "js") {
        assert.ok(
          checks
            .filter((step) => !step.parameters.args.includes("--absent"))
            .every((step) => !step.parameters.args[2].endsWith(".ts")),
          caseId,
        );
      }
      assert.ok(
        checks.some((step) => step.parameters.args.includes("AIProjectClient")),
        caseId,
      );
      assert.match(JSON.stringify(plan), /Foundry access failed/, caseId);
      if (prefix === "weather") {
        assert.ok(
          plan.steps.some((step) =>
            step.tags?.includes("expectation:weather-forecast"),
          ),
          caseId,
        );
        assert.ok(
          plan.steps.some(
            (step) =>
              step.tool === "type_text" &&
              step.parameters.text === "What is the weather in Seattle today?",
          ),
          caseId,
        );
      }
      if (prefix === "general-teams" && caseId.endsWith("-teams")) {
        assert.ok(
          plan.steps.some((step) =>
            step.tags?.includes("action:open-reply-thread"),
          ),
          caseId,
        );
        assert.ok(
          plan.steps.some((step) =>
            step.description.includes("current assistant turn is complete"),
          ),
          caseId,
        );
      } else {
        assert.ok(
          plan.steps.some((step) =>
            step.tags?.includes("action:assert-current-turn-reply"),
          ),
          caseId,
        );
      }
      if (caseId.endsWith("-copilot")) {
        assert.ok(
          plan.steps.some((step) =>
            step.tags?.includes("action:clear-chat-hover"),
          ),
          caseId,
        );
      }
      if (prefix === "rag-custom-api")
        assert.ok(
          paths.includes("appPackage/apiSpecificationFile/openapi.yaml"),
          caseId,
        );
      if (prefix === "collaborator")
        assert.ok(paths.includes("src/capabilities/registry.ts"), caseId);
      if (prefix === "rag-customize")
        assert.ok(
          paths.some((name) => name.startsWith("src/data/")),
          caseId,
        );
    }
  }
});

test("VCB-250: forecast expectations reject invalid opt-in values", async () => {
  for (const value of ["false", '"true"']) {
    const compiled = await compileFixture("weather-agent.yml", (text) =>
      text.replace("weatherForecast: true", `weatherForecast: ${value}`),
    );
    assert.equal(compiled.ok, false);
    assert.equal(compiled.diagnostics[0].code, "VCB_CHECK_ASSERTION_INVALID");
  }
});

test("VCB-250: Foundry cases do not require and forbid the same generated file", async () => {
  for (const [fileName] of remainingFoundryMatrices) {
    const bundle = require("yaml").parse(
      await fs.readFile(path.join(casesDirectory, fileName), "utf8"),
    );
    for (const entry of bundle.cases.filter((entry) =>
      entry.id.includes("-foundry-"),
    )) {
      const requirements = new Map();
      for (const stepName of entry.steps) {
        const definition = bundle.steps[stepName];
        if (definition.type !== "checks") continue;
        for (const check of definition.with.filter(
          (check) => check.type === "file",
        )) {
          const exists = check.expect.exists !== false;
          if (requirements.has(check.path)) {
            assert.equal(
              requirements.get(check.path),
              exists,
              `${entry.id}: ${check.path}`,
            );
          }
          requirements.set(check.path, exists);
        }
      }
    }
  }
});

test("VCB-250: the Foundry history question retrieves the shipped founding-year document", async () => {
  const bundle = require("yaml").parse(
    await fs.readFile(
      path.join(casesDirectory, "custom-copilot-rag-customize.yml"),
      "utf8",
    ),
  );
  const {
    MyDataSource,
  } = require("../../../../../templates/vsc/js/custom-copilot-rag-customize/src/app/myDataSource.js.tpl");
  const source = new MyDataSource("foundry-history");
  source.init();
  const check = bundle.steps["check-foundry-playground-chat"].with.find(
    (check) => check.expect.contains?.includes("1985"),
  );
  assert.ok(
    check,
    "The Foundry Playground flow must verify the founding year.",
  );
  assert.match(source.renderContext(check.send).content, /1985/);
});

test("VCB-247: Foundry expansion preserves all 23 legacy Basic CEA plan bytes", async (context) => {
  const plansDirectory = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-foundry-compat-"),
  );
  context.after(() => fs.rm(plansDirectory, { force: true, recursive: true }));
  const result = await setupGeneratedPlans({
    plansDirectory,
    sources: [
      {
        sourcePath: "cases/basic-custom-engine-agent.yml",
        sourceText: await fs.readFile(
          path.join(casesDirectory, "basic-custom-engine-agent.yml"),
          "utf8",
        ),
      },
    ],
    onDiff: () => {},
  });
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  const legacy = result.value.files.filter(
    (fileName) => !fileName.includes("-foundry-"),
  );
  assert.equal(legacy.length, 23);
  for (const fileName of legacy) {
    assert.deepEqual(
      await fs.readFile(path.join(plansDirectory, fileName)),
      await fs.readFile(path.join(__dirname, "../plans", fileName)),
      fileName,
    );
  }
});

test("VCB-213: local no-action preview checks for Add before requiring chat and a reply", async () => {
  const result = await compileFixture("da-no-action.yml", (text) => text);
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  const local = result.value.find(
    ({ caseId }) => caseId === "da-no-action-local-copilot",
  ).plan;
  const install = (step) => step.tags.includes("action:add-agent-if-offered");
  assert.equal(local.steps.filter(install).length, 1);
  const index = local.steps.findIndex(install);
  const [signIn, check, ready] = local.steps.slice(index - 1, index + 2);
  assert.match(signIn.step_id, /confirmStaySignedIn/);
  assert.equal(check.agent, "script");
  assert.deepEqual(check.depends_on, [signIn.step_id]);
  assert.deepEqual(ready.depends_on, [check.step_id]);
  assert.match(ready.description, /chat open.*visible message input/i);
  assert.equal(ready.continue_on_error, "false");
  assert.ok(
    local.steps
      .slice(index + 2)
      .some((step) =>
        /current assistant turn is complete and contains a non-empty response/.test(
          step.description,
        ),
      ),
  );
});

test("VCB-216 / VCB-220 / VCB-221 / VCB-222 / VCB-223: every Copilot Chrome target handles its own card before chat readiness", async () => {
  for (const file of (await fs.readdir(casesDirectory)).filter((name) =>
    name.endsWith(".yml"),
  )) {
    const source = await fs.readFile(path.join(casesDirectory, file), "utf8");
    const bundle = require("yaml").parse(source);
    const result = compileInlineSource(source, file);
    assert.ok(result.ok, JSON.stringify(result.diagnostics));
    for (const { caseId, plan, templateId } of result.value) {
      const { steps } = plan;
      const authored = bundle.cases
        .find((c) => c.id === caseId)
        .steps.map((key) => bundle.steps[key]);
      const targets = authored.filter(
        (step) =>
          step.type === "target" &&
          step.with.profile.endsWith("Copilot (Chrome)"),
      );
      const cards = steps.filter((step) =>
        step.tags?.includes("action:add-agent-if-offered"),
      );
      assert.equal(cards.length, targets.length, caseId);
      for (const [index, card] of cards.entries()) {
        const profile = targets[index].with.profile;
        const remoteDA = profile === "Preview in Copilot (Chrome)";
        const port =
          remoteDA && templateId !== "da/mcp-server" ? "9225" : "9223";
        const environment =
          remoteDA || profile.includes("Remote") ? "dev" : "local";
        assert.equal(card.agent, "script", caseId);
        assert.equal(card.continue_on_error, "false", caseId);
        assert.equal(card.tool, "python", caseId);
        assert.deepEqual(
          card.parameters,
          {
            path: "components/browser/copilot/add-if-offered.py",
            args: [
              port,
              `/home/vscode/AgentsToolkitProjects/\${{var:app_name}}/appPackage/build/manifest.${environment}.json`,
            ],
            show_script: true,
          },
          caseId,
        );
        const i = steps.indexOf(card);
        assert.match(steps[i - 1].step_id, /confirmStaySignedIn/);
        assert.deepEqual(card.depends_on, [steps[i - 1].step_id]);
        assert.deepEqual(steps[i + 1].depends_on, [card.step_id]);
        assert.equal(steps[i + 1].continue_on_error, "false");
        assert.match(
          steps[i + 1].description,
          /chat open.*visible message input/,
        );
        if (
          authored.some(
            (step) =>
              step.type === "checks" &&
              step.with.some((check) => check.type === "chat"),
          )
        ) {
          assert.ok(
            steps
              .slice(i + 2)
              .some((step) =>
                step.step_id?.startsWith("step_sendCopilotMessage_send_"),
              ),
            caseId,
          );
        }
      }
    }
  }
  const legacyFlag = "\n      openAgentCardIfOffered: true";
  const localProfile = 'profile: "Preview Local in Copilot (Chrome)"';
  const implicit = await compileFixture("da-no-action.yml", (source) => source);
  const explicit = await compileFixture("da-no-action.yml", (source) =>
    source.replace(localProfile, localProfile + legacyFlag),
  );
  assert.deepEqual(explicit, implicit);
  const teams = await compileFixture("da-no-action.yml", (source) =>
    source.replace(
      localProfile,
      'profile: "Debug in Teams (Chrome)"' + legacyFlag,
    ),
  );
  assert.equal(teams.ok, false);
  assert.equal(teams.diagnostics[0].code, "VCB_TARGET_INPUT_INVALID");
});

test("VCB-217: only declared fresh local Teams apps use the recorded confirmation before chat", async () => {
  const cases = [
    [
      "custom-copilot-rag-azure-ai-search.yml",
      [
        "rag-azure-ai-search-py-azure-openai-local-teams",
        "rag-azure-ai-search-py-foundry-local-teams",
      ],
    ],
    [
      "custom-copilot-rag-custom-api.yml",
      ["rag-custom-api-py-openai-local-teams"],
    ],
  ];
  const recording = JSON.parse(
    await fs.readFile(
      path.join(casesDirectory, "../groups/group__debug_in_teams_local.json"),
      "utf8",
    ),
  );
  const recordedOpen = recording.steps.find(
    (s) => s.step_id === "step_22db8609",
  );
  for (const [file, selected] of cases) {
    const result = await compileFixture(file, (source) => source);
    assert.ok(result.ok, JSON.stringify(result.diagnostics));
    assert.ok(
      selected.every((id) => result.value.some((r) => r.caseId === id)),
    );
    for (const {
      caseId,
      plan: { steps },
    } of result.value) {
      const fresh = steps.filter((s) =>
        s.step_id.startsWith("step_openFreshLocalApp_"),
      );
      if (!selected.includes(caseId)) {
        assert.equal(fresh.length, 0, caseId);
        continue;
      }
      assert.equal(fresh.length, 5, caseId);
      const [details, add, installed, open, ready] = fresh;
      assert.match(details.description, /\$\{\{var:app_name\}\}local.*Add/);
      assert.match(add.description, /"Add"/);
      assert.doesNotMatch(add.description, /Open/);
      assert.match(
        installed.description,
        /installation confirmation.*\$\{\{var:app_name\}\}local.*Open/,
      );
      assert.deepEqual(open.parameters, recordedOpen.parameters);
      assert.deepEqual(
        open.preconditions,
        recordedOpen.preconditions.filter((p) => !p.includes(":0:10:")),
      );
      assert.ok(!open.tags.includes("ocr:true"));
      assert.match(
        ready.description,
        /conversation.*\$\{\{var:app_name\}\}.*message box/,
      );
      for (let i = 1; i < fresh.length; i++) {
        assert.deepEqual(fresh[i].depends_on, [fresh[i - 1].step_id]);
        assert.equal(fresh[i].continue_on_error, "false");
      }
      assert.ok(
        !steps.some((s) => s.step_id.startsWith("step_addAndOpenApp_")),
      );
      assert.ok(
        steps
          .slice(steps.indexOf(ready) + 1)
          .some((s) =>
            s.tags.includes(
              caseId.includes("-foundry-")
                ? "action:assert-current-turn-reply"
                : "expectation:replied",
            ),
          ),
      );
    }
  }
});

test("VCB-217: a fresh local Teams entry cannot be used on another activation", async () => {
  const file = "custom-copilot-rag-custom-api.yml";
  for (const [from, to] of [
    ["entryState: fresh-local-app", "entryState: unknown"],
    [
      "destination: chat\n      entryState:",
      "destination: page\n      entryState:",
    ],
    [
      'profile: "Debug in Teams (Chrome)"',
      'profile: "Debug in Microsoft 365 Agents Playground"',
    ],
  ]) {
    const result = await compileFixture(file, (source) => {
      assert.ok(source.includes(from));
      return source.replace(from, to);
    });
    assert.equal(result.ok, false);
    assert.equal(result.diagnostics[0].code, "VCB_OPEN_ADAPTER_UNKNOWN");
  }
});

test("VCB-184 / DCR-UI-UPD-01: standalone DCR update owns three provisions and gated stages", async () => {
  const source = path.join(casesDirectory, "da-mcp-dcr-update.yml");
  assert.ok(fsSync.existsSync(source), "Missing independent DCR update case");
  const result = await compileFixture(
    "da-mcp-dcr-update.yml",
    (value) => value,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  assert.equal(result.value.length, 1);
  const { plan } = result.value[0];
  assert.equal(
    plan.steps.some((step) => step.agent === "code"),
    false,
  );
  const phases = plan.steps
    .filter((step) => step.tags.includes("operation:dcr-update-stage"))
    .map(
      (step) =>
        step.tags
          .find((tag) => tag.startsWith("dcr_update_phase:"))
          .split(":")[1],
    );
  assert.deepEqual(phases, ["prepare", "baseline", "apply", "verify", "noop"]);
  assert.ok(!JSON.stringify(plan).includes("feature_flag:"));
  assert.ok(!JSON.stringify(plan).includes("MCP_AUTH_INITIAL_ENDPOINT"));
  for (const tool of ["whoami", "auth_flow_probe", "add"]) {
    assert.ok(JSON.stringify(plan).includes(tool));
  }
});

test("VCB-191: the generated standalone update executes a real-endpoint policy transition", async () => {
  const result = await compileFixture(
    "da-mcp-dcr-update.yml",
    (value) => value,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const { plan } = result.value[0];
  const prepare = plan.steps.find((step) =>
    step.tags.includes("dcr_update_phase:prepare"),
  );
  const encoded = prepare.parameters.args[1];
  const script = Buffer.from(encoded, "base64").toString("utf8");
  assert.ok(
    script.includes('inputs["includePersonalMicrosoftAccounts"] = False'),
  );
  assert.ok(!script.includes("example.invalid"));
  const program = Buffer.from(
    script.match(/write_bytes\(base64\.b64decode\("([^"]+)"\)\)/)[1],
    "base64",
  ).toString("utf8");
  assert.ok(program.includes("includePersonalMicrosoftAccounts: true"));
  assert.ok(program.includes("Enterprise, Consumer"));
  assert.ok(!program.includes("fixedInitialEndpoint"));
  assert.equal(
    plan.steps.filter((step) => step.tags.includes("assertion:tool-called"))
      .length,
    3,
  );
});

test("VCB-232: DCR fixture scripts execute once and propagate output and exit status", async (t) => {
  const result = await compileFixture(
    "da-mcp-dcr-update.yml",
    (value) => value,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const { plan } = result.value[0];
  const stages = plan.steps.filter((step) =>
    step.tags.includes("operation:dcr-update-stage"),
  );
  assert.equal(stages.length, 5);
  const { dcrUpdateScript } = require("./dcr-update-fixture.cjs");
  for (const stage of stages) {
    const phase = stage.tags
      .find((tag) => tag.startsWith("dcr_update_phase:"))
      .split(":")[1];
    assert.equal(stage.agent, "script");
    assert.equal(stage.tool, "python");
    assert.equal(stage.parameters.show_script, true);
    assert.equal(
      stage.parameters.path,
      "components/workspace/run-dcr-update-stage.py",
    );
    assert.deepEqual(stage.parameters.args, [
      "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
      Buffer.from(dcrUpdateScript(phase), "utf8").toString("base64"),
    ]);
    assert.equal(stage.retry_count, 0);
    assert.equal(stage.timeout, 240);
    assert.ok(stage.tags.includes("step_retry_timeout:0"));
    assert.equal(stage.continue_on_error, "false");
  }
  assert.deepEqual(
    plan.steps
      .filter((step) => step.step_id.startsWith("step_dcrUpdate_"))
      .map((step) => step.agent),
    Array(5).fill("script"),
  );

  const directory = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-dcr-script-"),
  );
  t.after(() => fs.rm(directory, { recursive: true, force: true }));
  const project = path.join(directory, "project with 'quotes'");
  const entry = path.join(project, ".auth-test", "dcr-update.cjs");
  await fs.mkdir(path.dirname(entry), { recursive: true });
  const verify = stages.find((step) =>
    step.tags.includes("dcr_update_phase:verify"),
  );
  const run = () =>
    require("node:child_process").spawnSync(
      process.platform === "win32" ? "python" : "python3",
      [
        path.join(componentsDirectory, "..", verify.parameters.path),
        project,
        verify.parameters.args[1],
      ],
      { encoding: "utf8", cwd: os.tmpdir(), timeout: 10000 },
    );
  const marker =
    "VSCUSE_DCR_UPDATE_READY project with 'quotes' verify 00000000-0000-4000-8000-000000000001";
  await fs.writeFile(
    entry,
    `if (process.cwd() !== process.env.PROJECT_DIR || process.argv[2] !== "verify") process.exit(41);\nconsole.log(${JSON.stringify(marker)});\n`,
  );
  const success = run();
  assert.equal(success.status, 0, success.stderr);
  assert.equal(success.stdout.trim(), marker);

  const failureMessage =
    "DCR update fixture failed: Account-policy update was not persisted";
  await fs.writeFile(
    entry,
    `console.error(${JSON.stringify(failureMessage)});\nprocess.exitCode = 23;\n`,
  );
  const failure = run();
  assert.equal(failure.status, 23, failure.stderr);
  assert.equal(failure.stdout.trim(), failureMessage);
  assert.doesNotMatch(
    failure.stdout + failure.stderr,
    /VSCUSE_DCR_UPDATE_READY/,
  );

  await fs.unlink(entry);
  const missing = run();
  assert.notEqual(missing.status, 0);
  assert.doesNotMatch(
    missing.stdout + missing.stderr,
    /VSCUSE_DCR_UPDATE_READY/,
  );
});

test("VCB-192: a failed serialized DCR stage reports a compact root cause and no ready marker", async () => {
  const { dcrUpdateScript } = require("./dcr-update-fixture.cjs");
  const script = dcrUpdateScript("prepare");
  const program = Buffer.from(
    script.match(/write_bytes\(base64\.b64decode\("([^"]+)"\)\)/)[1],
    "base64",
  ).toString("utf8");
  const errors = [];
  const messages = [];
  const process = {
    argv: ["node", "stage.cjs", "verify"],
    cwd: () => "/fixture",
  };
  await require("node:vm").runInNewContext(program, {
    require: () => {
      throw new Error("root cause\nprivate diagnostic detail");
    },
    process,
    console: {
      error: (...args) => errors.push(args.join(" ")),
      log: (...args) => messages.push(args.join(" ")),
    },
  });
  assert.equal(process.exitCode, 1);
  assert.deepEqual(errors, ["DCR update fixture failed: root cause"]);
  assert.deepEqual(messages, []);
});

test("VCB-193: SSO bounds initialization retry without changing OAuth or accepting missing tool results", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (value) => value,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    const request = plan.steps.find(
      (step) =>
        step.tool === "type_text" &&
        step.parameters.text.startsWith("Call the remote whoami tool."),
    );
    assert.ok(request);
    const sso = caseId === "da-mcp-entra-sso-copilot";
    assert.equal(request.parameters.text.includes("retry it once"), sso);
    if (sso) {
      assert.ok(
        request.parameters.text.includes(
          "Do not retry sign-in or permission errors",
        ),
      );
      assert.ok(
        plan.steps.some((step) =>
          step.step_id.startsWith("step_allowCopilotAction_assert_"),
        ),
      );
    }
    assert.equal(
      plan.steps.filter((step) => step.tags.includes("assertion:tool-called"))
        .length,
      3,
    );
  }
});

test("VCB-194: DCR waits for the current six/seven-action operation, not a stale success", async () => {
  const result = await compileFixture(
    "da-mcp-dcr-update.yml",
    (value) => value,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const completions = result.value[0].plan.steps.filter((step) =>
    step.tags.includes("assertion:lifecycle-completed"),
  );
  assert.equal(completions.length, 3);
  for (const [index, count] of [6, 7, 7].entries()) {
    assert.ok(
      completions[index].description.includes(
        `${count}/${count} actions in provision stage executed successfully`,
      ),
    );
    assert.ok(
      completions[index].description.includes("no active Provision progress"),
    );
    assert.ok(completions[index].description.includes("older success"));
  }
});

test("VCB-196: the actual serialized DCR verifier requires stable readback rather than the old fifteen-second window", () => {
  const { dcrUpdateScript } = require("./dcr-update-fixture.cjs");
  const script = dcrUpdateScript("prepare");
  const program = Buffer.from(
    script.match(/write_bytes\(base64\.b64decode\("([^"]+)"\)\)/)[1],
    "base64",
  ).toString("utf8");
  assert.ok(program.includes("consecutive >= 3"));
  assert.ok(program.includes("attempt < 90"));
  assert.ok(program.includes("sleep(2000)"));
});

test("VCB-196 / VCB-219 / VCB-231: DCR Update and deferred OpenAI sources reproduce their checked-in plans", async () => {
  for (const [bundle, caseId] of [
    ["da-mcp-dcr-update.yml", "da-mcp-dcr-update-copilot"],
    [
      "custom-copilot-rag-custom-api.yml",
      "feature-local-debug-custom-api-without-openai-key",
    ],
    ["custom-copilot-rag-azure-ai-search.yml", invalidOpenAIKeyCase],
  ]) {
    const result = await compileFixture(bundle, (text) => text);
    assert.ok(result.ok, JSON.stringify(result.diagnostics));
    const generated = result.value.find((entry) => entry.caseId === caseId);
    assert.ok(generated, caseId);
    const committed = await fs.readFile(
      path.join(casesDirectory, "../plans", generated.fileName),
      "utf8",
    );
    assert.ok(
      committed === `${JSON.stringify(generated.plan, null, 2)}\n`,
      `${generated.fileName} differs from its source`,
    );
  }
});

test("VCB-200: MCP probe and addition retries stay bounded and retain real results", async () => {
  for (const file of ["da-mcp-auth-modes.yml", "da-mcp-dcr-update.yml"]) {
    const result = await compileFixture(file, (value) => value);
    assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
    for (const { caseId, plan } of result.value) {
      for (const prefix of [
        "Call the remote auth_flow_probe tool",
        "Call the remote add tool",
      ]) {
        const request = plan.steps.find(
          (step) =>
            step.tool === "type_text" &&
            step.parameters.text.startsWith(prefix),
        );
        assert.ok(request.parameters.text.includes("retry it once"), caseId);
        assert.ok(
          request.parameters.text.includes(
            "Do not retry sign-in or permission errors",
          ),
          caseId,
        );
      }
      assert.equal(
        plan.steps.filter((step) => step.tags.includes("assertion:tool-called"))
          .length,
        3,
        caseId,
      );
    }
  }
});

test("VCB-184: update verification cannot precede the second Provision", async () => {
  const { parse, stringify } = require("yaml");
  const result = await compileFixture("da-mcp-dcr-update.yml", (source) => {
    const bundle = parse(source);
    const steps = bundle.cases[0].steps;
    steps.splice(steps.indexOf("apply") + 1, 1);
    return stringify(bundle);
  });
  assert.equal(result.ok, false);
  assert.ok(
    result.diagnostics.some(
      (item) => item.code === "VCB_DCR_UPDATE_STAGE_INVALID",
    ),
  );
});

test("VCB-184: every DCR update stage clears notifications before script execution", async () => {
  const result = await compileFixture(
    "da-mcp-dcr-update.yml",
    (value) => value,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const { plan } = result.value[0];
  const stages = plan.steps.filter((step) =>
    step.tags.includes("operation:dcr-update-stage"),
  );
  assert.equal(stages.length, 5);
  for (const step of stages) {
    const previousText = plan.steps
      .slice(0, plan.steps.indexOf(step))
      .filter((item) => item.tool === "type_text")
      .at(-1);
    assert.equal(
      previousText.parameters.text,
      "Notifications: Clear All Notifications",
    );
  }
});

test("VCB-189: DCR sends a fresh tool request after OAuth instead of waiting on the stale turn", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (value) => value,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const { plan } = result.value.find(
    (item) => item.caseId === "da-mcp-dcr-copilot",
  );
  const requests = plan.steps
    .map((step, index) => ({ step, index }))
    .filter(
      ({ step }) =>
        step.tool === "type_text" &&
        step.parameters.text.startsWith("Call the remote whoami tool."),
    );
  assert.equal(requests.length, 2);
  assert.equal(
    requests[0].step.parameters.text,
    requests[1].step.parameters.text,
  );
  const returned = plan.steps.findIndex((step) =>
    step.step_id.startsWith("step_assertCopilotOAuthReturn_"),
  );
  const consent = plan.steps.findIndex((step) =>
    step.step_id.startsWith("step_allowCopilotAction_assert_"),
  );
  assert.ok(requests[0].index < returned && returned < requests[1].index);
  assert.ok(requests[1].index < consent);
});

test("VCB-190: static OAuth resumes the original tool request after the verified return", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (value) => value,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const { plan } = result.value.find(
    (item) => item.caseId === "da-mcp-static-entra-copilot",
  );
  const requests = plan.steps
    .map((step, index) => ({ step, index }))
    .filter(
      ({ step }) =>
        step.tool === "type_text" &&
        step.parameters.text.startsWith("Call the remote whoami tool."),
    );
  assert.equal(requests.length, 2);
  assert.equal(
    requests[0].step.parameters.text,
    requests[1].step.parameters.text,
  );
  const returned = plan.steps.findIndex((step) =>
    step.step_id.startsWith("step_assertCopilotOAuthReturn_"),
  );
  const consent = plan.steps.findIndex((step) =>
    step.step_id.startsWith("step_allowCopilotAction_assert_"),
  );
  assert.ok(requests[0].index < returned && returned < requests[1].index);
  assert.ok(requests[1].index < consent);
  assert.equal(
    plan.steps.some((step) =>
      step.step_id.startsWith("step_authorizeMcpClient_"),
    ),
    false,
  );
});

test("VCB-171: generated MCP fixtures reserve run ownership before mutating registration state", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    const step = plan.steps.find((item) =>
      item.tags.includes("operation:mcp-auth-fixture"),
    );
    assert.ok(step, caseId);
    const encoded = step.parameters.text.match(/SCRIPT_B64="([^"]+)"/)[1];
    const script = Buffer.from(encoded, "base64").toString("utf8");
    assert.ok(script.includes("run_id = str(uuid.uuid4())"), caseId);
    assert.ok(script.includes('"ownership.json").open("x"'), caseId);
    assert.ok(
      script.indexOf('"ownership.json").open("x"') <
        script.indexOf('assert_mode("'),
      caseId,
    );
    assert.ok(script.includes('"existedBefore"'), caseId);
    assert.ok(script.includes('"copilotAgent/publish"'), caseId);
  }
});

test("VCB-172: MCP setup is exact terminal input with a mandatory run-ready gate", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    assert.equal(
      plan.steps.some((step) => step.agent === "code"),
      false,
      caseId,
    );
    const command = plan.steps.find((step) =>
      step.tags.includes("operation:mcp-auth-fixture"),
    );
    assert.equal(command.agent, "interaction", caseId);
    assert.equal(command.tool, "type_text", caseId);
    assert.ok(
      command.parameters.text.includes(
        'PROJECT_DIR="/home/vscode/AgentsToolkitProjects/${{var:app_name}}"',
      ),
      caseId,
    );
    const ready = plan.steps.find((step) =>
      step.tags.includes("assertion:mcp-fixture-ready"),
    );
    assert.ok(ready, caseId);
    assert.equal(ready.continue_on_error, "false", caseId);
    assert.ok(ready.description.includes("${{var:app_name}}"), caseId);
    assert.ok(ready.description.includes("UUID"), caseId);
    assert.equal(
      JSON.stringify(plan).includes("${{env:MCP_AUTH_RUN_ID}}"),
      false,
      caseId,
    );
    assert.ok(plan.steps.indexOf(ready) > plan.steps.indexOf(command), caseId);
    assert.equal(
      command.parameters.text.includes("VSCUSE_MCP_AUTH_FIXTURE_READY"),
      false,
      caseId,
    );
  }
});

test("VCB-173: MCP OAuth connection is distinct from capability consent and SSO", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    const signIn = plan.steps.find((step) =>
      step.tags.includes("action:connect-oauth"),
    );
    const consent = plan.steps.find((step) =>
      step.tags.includes("action:authorize-mcp-client"),
    );
    assert.equal(Boolean(signIn), !caseId.includes("entra-sso"), caseId);
    assert.equal(Boolean(consent), caseId.includes("dcr"), caseId);
    assert.equal(
      plan.steps.some((step) => step.tags.includes("action:allow")),
      true,
      caseId,
    );
    if (!signIn) continue;
    assert.equal(signIn.tool, "click", caseId);
    assert.ok(
      signIn.preconditions.some((item) => item.startsWith("dhash:")),
      caseId,
    );
    assert.ok(signIn.description.includes("${{var:app_name}}"), caseId);
    assert.equal(signIn.continue_on_error, "false", caseId);
    const sendIndex = plan.steps.findIndex((step) =>
      step.description.includes("Press Enter to send the Copilot message"),
    );
    const resultIndex = plan.steps.findIndex((step) =>
      step.tags.includes("assertion:tool-called"),
    );
    assert.ok(plan.steps.indexOf(signIn) > sendIndex, caseId);
    assert.ok(plan.steps.indexOf(signIn) < resultIndex, caseId);
    if (consent) {
      assert.ok(
        plan.steps.indexOf(consent) > plan.steps.indexOf(signIn),
        caseId,
      );
      assert.ok(plan.steps.indexOf(consent) < resultIndex, caseId);
      assert.ok(
        consent.preconditions.some((item) => item.startsWith("dhash:")),
        caseId,
      );
    }
  }
});

test("VCB-173: OAuth connection rejects non-true settings and conflicting consent", async () => {
  for (const value of ["false", '"dcr"']) {
    const result = await compileFixture("da-mcp-auth-modes.yml", (source) =>
      source.replace("connectOAuth: true", `connectOAuth: ${value}`),
    );
    assert.equal(result.ok, false, value);
    assert.equal(
      result.diagnostics[0].code,
      "VCB_CHECK_ASSERTION_INVALID",
      value,
    );
  }
  for (const transform of [
    (source) =>
      source.replace(
        "connectOAuth: true",
        "connectOAuth: true\n        allowAction: true",
      ),
    (source) =>
      source.replace(
        "        check-whoami,\n",
        "        check-whoami-oauth,\n",
      ),
  ]) {
    const result = await compileFixture("da-mcp-auth-modes.yml", transform);
    assert.equal(result.ok, false);
    assert.equal(
      result.diagnostics[0].code,
      "VCB_CHAT_OAUTH_CONNECTION_UNKNOWN",
    );
  }
  const unprepared = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (source) => source.replace("allowAction: true", "connectOAuth: true"),
  );
  assert.equal(unprepared.ok, false);
  assert.equal(
    unprepared.diagnostics[0].code,
    "VCB_CHAT_OAUTH_CONNECTION_UNKNOWN",
  );
});

test("VCB-174: DCR selects the expected Microsoft account before returning to Copilot", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    const select = plan.steps.find((step) =>
      step.tags.includes("action:select-microsoft-account"),
    );
    const returned = plan.steps.find((step) =>
      step.tags.includes("assertion:copilot-oauth-return"),
    );
    assert.equal(Boolean(select), caseId.includes("dcr"), caseId);
    assert.equal(Boolean(returned), !caseId.includes("entra-sso"), caseId);
    if (!returned) continue;
    assert.equal(returned.agent, "assertion", caseId);
    assert.equal(returned.continue_on_error, "false", caseId);
    assert.ok(returned.description.includes("${{var:app_name}}"), caseId);
    const toolIndex = plan.steps.findIndex((step) =>
      step.tags.includes("assertion:tool-called"),
    );
    assert.ok(plan.steps.indexOf(returned) < toolIndex, caseId);
    if (!select) continue;
    const consentIndex = plan.steps.findIndex((step) =>
      step.tags.includes("action:authorize-mcp-client"),
    );
    assert.ok(plan.steps.indexOf(select) > consentIndex, caseId);
    assert.ok(
      plan.steps.indexOf(select) < plan.steps.indexOf(returned),
      caseId,
    );
    assert.ok(
      select.description.includes("${{env:M365_ACCOUNT_NAME}}"),
      caseId,
    );
    assert.equal(select.continue_on_error, "false", caseId);
  }
});

test("VCB-175: capability consent follows OAuth return and remains ordinary for SSO", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    const allows = plan.steps.filter((step) =>
      step.tags.includes("action:allow"),
    );
    assert.equal(allows.length, 1, caseId);
    const allowIndex = plan.steps.indexOf(allows[0]);
    const toolIndex = plan.steps.findIndex((step) =>
      step.tags.includes("assertion:tool-called"),
    );
    assert.ok(allowIndex < toolIndex, caseId);
    if (caseId.includes("entra-sso")) continue;
    const returnedIndex = plan.steps.findIndex((step) =>
      step.tags.includes("assertion:copilot-oauth-return"),
    );
    const neutralizeIndex = plan.steps.findIndex((step) =>
      step.tags.includes("action:clear-oauth-return-hover"),
    );
    assert.ok(returnedIndex < neutralizeIndex, caseId);
    assert.ok(neutralizeIndex < allowIndex, caseId);
    assert.equal(plan.steps[neutralizeIndex].tool, "key_press", caseId);
    assert.equal(plan.steps[neutralizeIndex].parameters.key, "esc", caseId);
  }
});

test("VCB-176: MCP preparation clears scaffold notifications before its terminal proof", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    const clearIndex = plan.steps.findIndex(
      (step) =>
        step.parameters.text === "Notifications: Clear All Notifications",
    );
    const prepareIndex = plan.steps.findIndex((step) =>
      step.tags.includes("operation:mcp-auth-fixture"),
    );
    assert.ok(clearIndex >= 0 && clearIndex < prepareIndex, caseId);
    const ready = plan.steps.find((step) =>
      step.tags.includes("assertion:mcp-fixture-ready"),
    );
    assert.ok(ready.description.includes("${{var:app_name}}"), caseId);
    assert.equal(ready.continue_on_error, "false", caseId);
  }
});

test("VCB-177 / VCB-251: authentication prompts project compact tool results without leaking answers", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (source) => source,
  );
  const update = await compileFixture(
    "da-mcp-dcr-update.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  assert.equal(update.ok, true, JSON.stringify(update.diagnostics));
  for (const { caseId, plan } of [...result.value, ...update.value]) {
    const messages = plan.steps
      .filter((step) =>
        step.step_id.startsWith("step_sendCopilotMessage_type_"),
      )
      .map((step) => step.parameters.text);
    const resumesOAuth = caseId !== "da-mcp-entra-sso-copilot";
    assert.equal(messages.length, resumesOAuth ? 4 : 3, caseId);
    if (resumesOAuth) {
      assert.equal(messages[0], messages[1], caseId);
      assert.match(messages[1], /three plain text lines/i, caseId);
      assert.match(messages[1], /no code blocks/i, caseId);
    }
    const toolMessages = resumesOAuth ? messages.slice(1) : messages;
    for (const field of [
      "tenant_id",
      "auth_method",
      "client_id",
      "only",
      "actual result",
    ]) {
      assert.ok(toolMessages[0].includes(field), `${caseId}: ${field}`);
    }
    for (const field of ["canary", "auth_flow", "only", "actual result"]) {
      assert.ok(toolMessages[1].includes(field), `${caseId}: ${field}`);
    }
    assert.equal(
      messages.join("\n").includes("16801f2e-7163-4bd5-8542-f083fa59993c"),
      false,
      caseId,
    );
    assert.equal(
      messages.join("\n").includes("7c5898c1-99fb-4d83-8474-02bf7985096c"),
      false,
      caseId,
    );
    assert.equal(
      messages.join("\n").includes("PURPLE-NARWHAL-7788"),
      false,
      caseId,
    );
    assert.equal(toolMessages[2].includes("27"), false, caseId);
    assert.equal(
      plan.steps.filter((step) => step.tags.includes("assertion:tool-called"))
        .length,
      3,
      caseId,
    );
  }
});

test("VCB-178: returned tool results do not depend on upstream debugger UI", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    const proofs = plan.steps.filter((step) =>
      step.tags.includes("assertion:tool-called"),
    );
    assert.equal(proofs.length, 3, caseId);
    for (const [index, tool] of [
      "whoami",
      "auth_flow_probe",
      "add",
    ].entries()) {
      const proof = proofs[index];
      assert.ok(proof.description.includes(tool), caseId);
      assert.ok(
        proof.description.includes("Returned tool-specific result data"),
        caseId,
      );
      assert.ok(proof.description.includes("inline JSON"), caseId);
      assert.ok(proof.description.includes("Do not require"), caseId);
      assert.ok(proof.description.includes("debugger information"), caseId);
      assert.ok(
        proof.description.includes("promise to call without a result"),
        caseId,
      );
      assert.equal(proof.continue_on_error, "false", caseId);
      assert.equal(
        proof.description.includes(
          "explicitly identify a completed invocation",
        ),
        false,
        caseId,
      );
    }
  }
});

test("VCB-179: MCP cases check fresh probe results without extra audit infrastructure", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    const message = plan.steps.find(
      (step) =>
        step.step_id.startsWith("step_sendCopilotMessage_type_") &&
        step.parameters.text.includes("auth_flow_probe"),
    );
    for (const field of ["probe_id", "server_time", "fresh"]) {
      assert.ok(message.parameters.text.includes(field), `${caseId}: ${field}`);
    }
    for (const field of ["probe_id", "server_time", "canary", "auth_flow"]) {
      assert.ok(
        plan.steps.some(
          (step) =>
            step.tags.includes("action:assert-chat-response") &&
            step.description.includes(`"${field}"`),
        ),
        `${caseId}: ${field}`,
      );
    }
    assert.equal(JSON.stringify(plan).includes("-developer on"), false, caseId);
    assert.equal(
      JSON.stringify(plan).includes("ATK_MCP_CALL_COMPLETED"),
      false,
      caseId,
    );
    assert.equal(
      JSON.stringify(plan).includes("/.auth-test/audit/"),
      false,
      caseId,
    );
    assert.equal(
      plan.steps.some((step) =>
        step.tags.includes("assertion:mcp-audited-call"),
      ),
      false,
      caseId,
    );
    assert.equal(
      plan.steps.some((step) => step.agent === "code"),
      false,
      caseId,
    );
  }
});

test("VCB-180: MCP client identity uses a non-empty result field, not a fixed JWT caller", async () => {
  const result = await compileFixture("da-mcp-auth-modes.yml", (source) =>
    source.includes("nonEmptyFields: [client_id]")
      ? source
      : source.replaceAll(
          "          toolCalled: whoami",
          "          toolCalled: whoami\n          nonEmptyFields: [client_id]",
        ),
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    const fields = plan.steps.filter((step) =>
      step.tags.includes("expectation:non-empty-field"),
    );
    assert.equal(fields.length, 1, caseId);
    assert.ok(fields[0].description.includes("client_id"), caseId);
    assert.ok(fields[0].description.includes("non-empty string"), caseId);
    assert.ok(fields[0].description.includes("whitespace-only"), caseId);
    assert.equal(fields[0].continue_on_error, "false", caseId);
    assert.equal(
      JSON.stringify(plan).includes("MCP_AUTH_EXPECTED_JWT_CLIENT_ID"),
      false,
      caseId,
    );
    assert.equal(JSON.stringify(plan).includes("ab3be6b7"), false, caseId);
    assert.ok(
      plan.steps.some((step) =>
        step.description.includes(
          '"tenant_id": "16801f2e-7163-4bd5-8542-f083fa59993c"',
        ),
      ),
      caseId,
    );
    assert.ok(
      plan.steps.some((step) => step.description.includes('"sum": 27')),
      caseId,
    );
  }
});

test("VCB-180: field-only checks imply a completed reply and reject invalid field declarations", async () => {
  const replaceCheck = (source, type, expected) =>
    source.replace(
      /  check-whoami-oauth:[\s\S]*?(?=\n  check-whoami:)/,
      `  check-whoami-oauth:\n    type: checks\n    with:\n      - type: ${type}\n${type === "chat" ? "        send: Identify the current caller.\n" : ""}        expect:\n${expected}\n`,
    );
  const valid = await compileFixture("da-mcp-auth-modes.yml", (source) =>
    replaceCheck(
      source,
      "chat",
      "          nonEmptyFields: [client_id, tenant_id]",
    ),
  );
  assert.equal(valid.ok, true, JSON.stringify(valid.diagnostics));
  const plan = valid.value[0].plan;
  const fields = plan.steps.filter((step) =>
    step.tags.includes("expectation:non-empty-field"),
  );
  assert.equal(fields.length, 2);
  const replyIndex = plan.steps.findIndex((step) =>
    step.step_id.startsWith("step_assertChatReplied_"),
  );
  assert.ok(replyIndex >= 0 && replyIndex < plan.steps.indexOf(fields[0]));
  assert.ok(fields[0].description.includes("client_id"));
  assert.ok(fields[1].description.includes("tenant_id"));
  for (const value of [
    "[]",
    "client_id",
    "[42]",
    '[""]',
    '["../client_id"]',
    "[client_id, client_id]",
  ]) {
    const invalid = await compileFixture("da-mcp-auth-modes.yml", (source) =>
      replaceCheck(source, "chat", `          nonEmptyFields: ${value}`),
    );
    assert.equal(invalid.ok, false, value);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_CHECK_ASSERTION_INVALID",
      value,
    );
  }
  const invalid = await compileFixture("da-mcp-auth-modes.yml", (source) =>
    replaceCheck(
      source,
      "browser",
      "          role: button\n          name: Send\n          nonEmptyFields: [client_id]",
    ),
  );
  assert.equal(invalid.ok, false);
  assert.equal(invalid.diagnostics[0].code, "VCB_CHECK_FIELD_UNKNOWN");
});

test("VCB-181: run ownership is generated inside preparation, not required at plan startup", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    const command = plan.steps.find((step) =>
      step.tags.includes("operation:mcp-auth-fixture"),
    );
    const script = Buffer.from(
      command.parameters.text.match(/SCRIPT_B64="([^"]+)"/)[1],
      "base64",
    ).toString("utf8");
    assert.ok(script.includes("run_id = str(uuid.uuid4())"), caseId);
    assert.equal(
      script.includes('os.environ.get("MCP_AUTH_RUN_ID"'),
      false,
      caseId,
    );
    assert.ok(
      script.includes('set_project_env("MCP_AUTH_RUN_ID", run_id)'),
      caseId,
    );
    assert.ok(script.includes('"runId": run_id'), caseId);
    assert.ok(
      script.includes(
        'print("VSCUSE_MCP_AUTH_FIXTURE_READY", project.name, run_id)',
      ),
      caseId,
    );
    assert.equal(
      JSON.stringify(plan).includes("${{env:MCP_AUTH_RUN_ID}}"),
      false,
      caseId,
    );
  }
});

test("VCB-182: static MCP OAuth scope follows the selected client without a separate environment input", async () => {
  const result = await compileFixture(
    "da-mcp-auth-modes.yml",
    (source) => source,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    assert.equal(
      JSON.stringify(plan).includes("${{env:DA_MCP_OAUTH_SCOPE}}"),
      false,
      caseId,
    );
    if (!caseId.includes("static-entra")) continue;
    assert.ok(
      plan.steps.some(
        (step) =>
          step.tool === "type_text" &&
          step.parameters.text ===
            "api://${{env:DA_MCP_OAUTH_CLIENTID}}/access_as_user",
      ),
      caseId,
    );
  }
});

test("VCB-128: numeric work item IDs remain distinct from scenario metadata", () => {
  const sourceText = `version: 1
cases:
  - id: remote
    scenarioId: SCN-REMOTE
    workItemIds: [1001, 1002]
    steps: [scaffold]
steps:
  scaffold:
    type: scaffold
    with:
      template: weather-agent
      answers: []
`;
  const compileStep = () => ({
    ok: true,
    value: [
      {
        step_id: "step_scaffold",
        agent: "assertion",
        tool: "",
        parameters: {},
        description: "Compiled scaffold",
        depends_on: [],
        tags: [],
      },
    ],
  });
  const result = compileCaseBundle({
    sourcePath: "cases/work-items.yml",
    sourceText,
    compileStep,
  });

  assert.equal(result.ok, true);
  assert.equal(
    result.value[0].plan.plan_metadata.description.workitem,
    "1001,1002",
  );
  assert.equal(
    result.value[0].plan.plan_metadata.tags.includes("scenario_id:SCN-REMOTE"),
    true,
  );

  for (const invalidWorkItemIds of [
    undefined,
    "[]",
    "[0]",
    "[-1]",
    "[1.5]",
    "[9007199254740992]",
    "[1001, 1001]",
    '["1001"]',
  ]) {
    const invalid = compileCaseBundle({
      sourcePath: "cases/work-items.yml",
      sourceText: sourceText.replace(
        "    workItemIds: [1001, 1002]\n",
        invalidWorkItemIds === undefined
          ? ""
          : `    workItemIds: ${invalidWorkItemIds}\n`,
      ),
      compileStep,
    });
    const label = invalidWorkItemIds ?? "missing";
    assert.equal(invalid.ok, false, label);
    assert.ok(
      invalid.diagnostics.some(
        ({ code, yamlPath }) =>
          code === "VCB_WORK_ITEM_IDS_INVALID" &&
          yamlPath === "$.cases[0].workItemIds",
      ),
      label,
    );
  }
});

test("VCB-34: semantic compiler does not read external template contracts", async (context) => {
  const plansDirectory = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-contract-reads-"),
  );
  context.after(() => fs.rm(plansDirectory, { force: true, recursive: true }));

  const originalReadFileSync = fsSync.readFileSync;
  const originalReadFile = fs.readFile;
  const readPaths = [];
  fsSync.readFileSync = (filePath, ...args) => {
    readPaths.push(path.resolve(String(filePath)));
    return originalReadFileSync(filePath, ...args);
  };
  fs.readFile = async (filePath, ...args) => {
    readPaths.push(path.resolve(String(filePath)));
    return originalReadFile(filePath, ...args);
  };

  try {
    const result = await setupGeneratedPlans({
      onDiff: () => {},
      plansDirectory,
    });
    assert.equal(result.ok, true);
  } finally {
    fsSync.readFileSync = originalReadFileSync;
    fs.readFile = originalReadFile;
  }

  assert.equal(readPaths.length > 0, true);
  for (const readPath of readPaths) {
    assert.equal(
      allowedEngineModules.has(readPath) ||
        isWithin(readPath, nodeModulesDirectory) ||
        [casesDirectory, componentsDirectory, plansDirectory].some(
          (directory) => isWithin(readPath, directory),
        ),
      true,
      `Unexpected compiler read: ${readPath}`,
    );
  }
});

test("VCB-34: default setup compiles the checked-in YAML sources into 274 plans", async (context) => {
  const plansDirectory = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-generated-"),
  );
  context.after(() => fs.rm(plansDirectory, { force: true, recursive: true }));

  const diffs = [];
  const first = await setupGeneratedPlans({
    onDiff: (diff) => diffs.push(diff),
    plansDirectory,
  });

  assert.equal(first.ok, true);
  const generatedFiles = first.value.files;
  assert.equal(generatedFiles.length, 274);
  assert.equal(
    generatedFiles.includes(
      "da-api-plugin-from-existing-api--da-api-plugin-from-existing-api-no-auth.json",
    ),
    false,
  );

  for (const fileName of generatedFiles) {
    const plan = JSON.parse(
      await fs.readFile(path.join(plansDirectory, fileName), "utf8"),
    );
    assert.equal(plan.plan_metadata.version, "1.1");
    assert.equal(plan.plan_metadata.total_steps, plan.steps.length);
    assert.deepEqual(
      plan.plan_metadata.execution_order,
      plan.steps.map((step) => step.step_id),
    );
    assert.equal(
      new Set(plan.plan_metadata.execution_order).size,
      plan.steps.length,
    );
  }

  const secondDiffs = [];
  const second = await setupGeneratedPlans({
    onDiff: (diff) => secondDiffs.push(diff),
    plansDirectory,
  });
  assert.equal(second.ok, true);
  assert.equal(second.value.diff, "");
  assert.deepEqual(secondDiffs, [""]);
  assert.equal(diffs.length, 1);
});

test("generated plans define app_name before reading it", async (context) => {
  const plansDirectory = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-generated-"),
  );
  context.after(() => fs.rm(plansDirectory, { force: true, recursive: true }));

  const result = await setupGeneratedPlans({
    onDiff: () => {},
    plansDirectory,
  });

  assert.equal(result.ok, true);
  for (const fileName of result.value.files) {
    const planText = await fs.readFile(
      path.join(plansDirectory, fileName),
      "utf8",
    );
    const firstReference = planText.indexOf("${{var:app_name");
    assert.notEqual(firstReference, -1, fileName);
    assert.equal(
      planText
        .slice(firstReference)
        .startsWith("${{var:app_name:vscuse_app_#####}}"),
      true,
      fileName,
    );
  }
});

test("scaffold focuses the toolkit view before the create command", async () => {
  const result = await compileFixture(
    "da-no-action.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const descriptions = result.value[0].plan.steps.map(
    (step) => step.description,
  );
  const focusIndex = descriptions.indexOf(
    "@assertion the Command Palette input box reads >Microsoft 365 Agents Toolkit: Focus on Microsoft 365 Agents Toolkit View and the highlighted command listed under it is titled Microsoft 365 Agents Toolkit: Focus on Microsoft 365 Agents Toolkit View.",
  );
  const settledIndex = descriptions.indexOf(
    "@assertion the Microsoft 365 Agents Toolkit view is open in the side bar and an editor tab labeled Welcome showing the Build a Declarative Agent walkthrough is open in the editor area.",
  );
  const createIndex = descriptions.indexOf(
    "@assertion the Command Palette input box reads >Microsoft 365 Agents: Create New Agent/App and the highlighted command listed under it is titled Microsoft 365 Agents: Create New Agent/App.",
  );
  const firstQuestionIndex = descriptions.indexOf(
    "@assertion the active prompt titled New Project is visible.",
  );

  assert.equal(focusIndex >= 0, true);
  assert.equal(focusIndex < settledIndex, true);
  assert.equal(settledIndex < createIndex, true);
  assert.equal(createIndex < firstQuestionIndex, true);
});

test("VCB-41: scaffold closes the Welcome editor before the create command", async () => {
  const result = await compileFixture(
    "da-no-action.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const descriptions = result.value[0].plan.steps.map(
    (step) => step.description,
  );
  const settledIndex = descriptions.indexOf(
    "@assertion the Microsoft 365 Agents Toolkit view is open in the side bar and an editor tab labeled Welcome showing the Build a Declarative Agent walkthrough is open in the editor area.",
  );
  const closeIndex = descriptions.indexOf(
    "Press Ctrl+W to close the Welcome editor tab.",
  );
  const closedIndex = descriptions.indexOf(
    "@assertion no editor tab is open in the Visual Studio Code editor area.",
  );
  const createIndex = descriptions.indexOf(
    "@assertion the Command Palette input box reads >Microsoft 365 Agents: Create New Agent/App and the highlighted command listed under it is titled Microsoft 365 Agents: Create New Agent/App.",
  );

  // The settled assertion guarantees the editor exists, so Ctrl+W targets it
  // instead of closing the window.
  assert.equal(settledIndex >= 0, true);
  assert.equal(settledIndex < closeIndex, true);
  assert.equal(closeIndex < closedIndex, true);
  assert.equal(closedIndex < createIndex, true);
});

test("VCB-42: login shows the side bar before the sign-in adapter runs", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const descriptions = result.value[0].plan.steps.map(
    (step) => step.description,
  );
  const entryIndex = descriptions.findIndex((description) =>
    /^@assertion the ACCOUNTS section of the side bar lists an entry/.test(
      description,
    ),
  );
  const showIndex = descriptions.findLastIndex(
    (description, index) =>
      index < entryIndex &&
      description ===
        "@assertion the Command Palette input box reads >View: Show Microsoft 365 Agents Toolkit and the highlighted command listed under it is titled View: Show Microsoft 365 Agents Toolkit.",
  );
  const createIndex = descriptions.indexOf(
    "@assertion the Command Palette input box reads >Microsoft 365 Agents: Create New Agent/App and the highlighted command listed under it is titled Microsoft 365 Agents: Create New Agent/App.",
  );
  const readinessIndex = descriptions.findIndex(
    (description, index) =>
      index > entryIndex &&
      description.includes('the "ACCOUNTS" section lists'),
  );

  // The side bar step must belong to the login block, not to the scaffold block
  // that ran in the window scaffolding replaced.
  assert.equal(entryIndex >= 0, true);
  assert.equal(createIndex < showIndex, true);
  assert.equal(showIndex < entryIndex, true);
  assert.equal(entryIndex < readinessIndex, true);
});

test("VCB-53: no login step selects a palette result by position", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const steps = result.value[0].plan.steps;

  for (const step of steps) {
    assert.equal(/the second result/.test(step.description), false);
    assert.equal(/selectSecond/.test(step.step_id), false);
  }
});

test("VCB-54: login opens the side bar with the container show command", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const steps = result.value[0].plan.steps;

  // Two logins share one case, and each one shows the container that renders
  // the ACCOUNTS section before its adapter clicks a sign-in entry.
  const showFilters = steps.filter(
    (step) =>
      step.tool === "type_text" &&
      step.parameters.text === "View: Show Microsoft 365 Agents Toolkit",
  );
  assert.equal(showFilters.length, 2);

  for (const step of steps) {
    assert.equal(/Focus on Accounts View/.test(step.description), false);
  }
});

test("VCB-57: login enters from the ACCOUNTS section, not the palette", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const steps = result.value[0].plan.steps;

  // Every word of `Microsoft 365 Agents: Accounts` is also a word of the
  // `Microsoft 365 Agents Toolkit: Focus on Accounts View` command VS Code
  // generates from the ACCOUNTS view, in the same order, so no filter text
  // lists one without the other and the highlighted result is VS Code's choice.
  for (const step of steps) {
    assert.equal(
      /Microsoft 365 Agents: Accounts/.test(step.parameters.text ?? ""),
      false,
    );
    assert.equal(
      /Microsoft 365 Agents: Accounts/.test(step.description),
      false,
    );
  }

  // Both logins enter from the labelled entry the ACCOUNTS section renders.
  const entrySteps = steps.filter((step) =>
    /^@assertion the ACCOUNTS section of the side bar lists an entry/.test(
      step.description,
    ),
  );
  assert.equal(entrySteps.length, 2);
});

test("DA scaffold filters its options before app name", async (context) => {
  const plansDirectory = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-generated-"),
  );
  context.after(() => fs.rm(plansDirectory, { force: true, recursive: true }));

  const result = await setupGeneratedPlans({
    onDiff: () => {},
    plansDirectory,
  });
  assert.equal(result.ok, true);

  const plan = JSON.parse(
    await fs.readFile(
      path.join(
        plansDirectory,
        "da-no-action--da-no-action-remote-preview.json",
      ),
      "utf8",
    ),
  );
  const optionLabels = ["Declarative Agent", "No Action"];
  const optionIndexes = optionLabels.map((label) =>
    plan.steps.findIndex(
      (step) =>
        step.tool === "type_text" &&
        step.description ===
          `Type the resolved option label ${label} into the active single-select prompt.`,
    ),
  );
  const appNameIndex = plan.steps.findIndex(
    (step) => step.parameters.text === "${{var:app_name:vscuse_app_#####}}",
  );
  const workspaceFolderIndex = plan.steps.findIndex(
    (step) =>
      step.tool === "key_press" &&
      step.parameters.key === "enter" &&
      step.description === "Press Enter to confirm the Default folder option.",
  );

  assert.deepEqual(
    optionIndexes.every((index) => index >= 0),
    true,
  );
  assert.deepEqual(
    optionIndexes,
    [...optionIndexes].sort((left, right) => left - right),
  );
  assert.equal(optionIndexes.at(-1) < workspaceFolderIndex, true);
  assert.equal(workspaceFolderIndex < appNameIndex, true);
});

test("VCB-105: New API auth IDs resolve to their visible labels", async () => {
  for (const [optionId, optionLabel] of [
    ["api-key", "API Key"],
    ["microsoft-entra", "Microsoft Entra"],
    ["oauth", "OAuth"],
  ]) {
    const result = await compileFixture(
      "da-api-plugin-from-scratch.yml",
      (sourceText) => sourceText.replace("value: none", `value: ${optionId}`),
    );

    assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
    const typedValues = result.value[0].plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    assert.equal(typedValues.includes(optionLabel), true, optionId);
  }
});

test("VCB-91: Teams Other scaffolds resolve the complete authored selector path", async () => {
  for (const { caseId, optionLabel, template } of [
    {
      caseId: "simple-bot-ts",
      optionLabel: "Simple Bot",
      template: "default-bot",
    },
    {
      caseId: "message-extension-ts",
      optionLabel: "Message Extension",
      template: "default-message-extension",
    },
  ]) {
    const sourceText = `version: 1
cases:
  - id: ${caseId}
    scenarioId: VCB-91
    workItemIds: [1001]
    steps: [scaffold, check]
steps:
  scaffold:
    type: scaffold
    with:
      template: ${template}
      answers:
        - question: projectType
          value: teams-agent-and-app-type
        - question: teamsAppType
          value: teams-other-app-type
        - question: teamsOtherAppType
          value: ${template}
        - question: language
          value: typescript
        - question: workspaceFolder
          value: default
        - question: appName
          type: text
          value: "\${{var:app_name:vscuse_app_#####}}"
  check:
    type: checks
    with:
      - type: file
        path: m365agents.yml
        expect:
          exists: true
`;
    const result = await compileCaseBundle({
      compileStep: createSemanticStepCompiler(),
      sourcePath: `cases/${template}.yml`,
      sourceText,
    });

    assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
    const typedValues = result.value[0].plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    const selectorIndexes = [
      "Teams Agents and Apps",
      "Other Teams Capabilities",
      optionLabel,
    ].map((label) => typedValues.indexOf(label));
    assert.equal(
      selectorIndexes.every((index) => index >= 0),
      true,
      template,
    );
    assert.deepEqual(
      selectorIndexes,
      [...selectorIndexes].sort((left, right) => left - right),
      template,
    );
  }
});

test("scaffold app names require a safe app_name initializer expression", async () => {
  const unsafeValues = [
    "literal-name",
    "${{var:app_name:../../outside}}",
    "${{var:app_name:folder/name}}",
    "${{var:app_name:folder\\\\name}}",
  ];

  for (const unsafeValue of unsafeValues) {
    const result = await compileFixture("da-no-action.yml", (sourceText) =>
      sourceText.replace(
        '"${{var:app_name:vscuse_app_#####}}"',
        JSON.stringify(unsafeValue),
      ),
    );

    assert.equal(result.ok, false, unsafeValue);
    assert.equal(
      result.diagnostics[0].code,
      "VCB_APP_NAME_EXPRESSION_REQUIRED",
      unsafeValue,
    );
  }
});

test("scaffold requires an app_name initializer answer", async () => {
  const result = await compileFixture("da-no-action.yml", (sourceText) =>
    sourceText.replace(
      /        - question: appName\n          type: text\n          value: "\$\{\{var:app_name:vscuse_app_#####\}\}"\n/,
      "",
    ),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_APP_NAME_EXPRESSION_REQUIRED");
});

test("VCB-235: MCP bearer Add Action answers the required API Key prompt before checking the plugin", async () => {
  const file = "feature-da-no-action-add-action.yml";
  const result = await compileFixture(file, (text) => text);
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  const { steps } = result.value.find(
    ({ caseId }) => caseId === "da-no-action-add-mcp-bearer-action",
  ).plan;
  const auth = steps.findIndex(
    (step) => step.parameters.text === "API Key (Bearer Token Auth)",
  );
  assert.ok(auth >= 0);
  const [prompt, input, confirm, check] = steps.slice(auth + 3, auth + 7);
  assert.match(prompt.description, /active prompt titled API Key is visible/);
  assert.equal(input.tool, "type_text");
  assert.equal(input.parameters.text, "${{secret:EXISTING_API_BEARER_TOKEN}}");
  assert.equal(confirm.parameters.key, "enter");
  assert.deepEqual(check.depends_on, [confirm.step_id]);
  assert.ok(check.parameters.args.includes("appPackage/ai-plugin.json"));

  for (const invalid of ["", "plaintext", "${{env:API_KEY}}"]) {
    const rejected = await compileFixture(file, (text) =>
      text.replace(
        '      apiKey: "${{secret:EXISTING_API_BEARER_TOKEN}}"',
        invalid ? `      apiKey: "${invalid}"` : "",
      ),
    );
    assert.equal(rejected.ok, false);
    assert.equal(
      rejected.diagnostics[0].code,
      "VCB_ADD_DA_ACTION_INPUT_INVALID",
    );
  }
});

test("the no-auth MCP preview verifies dynamic discovery outputs", async () => {
  const result = await compileFixture(
    "da-mcp-server.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  for (const generated of result.value) {
    const assertions = readFileAssertions(generated.plan);
    const assertionByPath = new Map(
      assertions.map((assertion) => [assertion.path, assertion]),
    );

    assert.equal(
      assertionByPath
        .get("appPackage/ai-plugin.json")
        ?.contains.includes('"functions": []'),
      true,
      generated.caseId,
    );
    assert.deepEqual(
      assertionByPath.get("appPackage/declarativeAgent.json")?.contains,
      ['"id": "action_1"', '"file": "ai-plugin.json"'],
      generated.caseId,
    );
    assert.equal(
      assertionByPath
        .get(".vscode/mcp.json")
        ?.contains.includes("https://learn.microsoft.com/api/mcp"),
      true,
      generated.caseId,
    );
  }
});

test("VCB-34: DA API plugin from scratch compiles complete remote branches in authored order", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  assert.equal(result.value.length, 4);
  const remoteCases = result.value.filter(
    (generated) => !generated.caseId.endsWith("-local-copilot"),
  );
  assert.equal(remoteCases.length, 2);
  for (const generated of remoteCases) {
    const descriptions = generated.plan.steps.map((step) => step.description);
    const language = generated.caseId.endsWith("-ts")
      ? "TypeScript"
      : "JavaScript";
    const authoredOptions = [
      "@assertion the option Declarative Agent is visible and selectable in the filtered single-select prompt.",
      "@assertion the option Add an Action is visible and selectable in the filtered single-select prompt.",
      "@assertion the option Start with a New API is visible and selectable in the filtered single-select prompt.",
      "@assertion the option None is visible and selectable in the filtered single-select prompt.",
      `@assertion the option ${language} is visible and selectable in the filtered single-select prompt.`,
      "Press Enter to confirm the Default folder option.",
    ];
    const optionIndexes = authoredOptions.map((description) =>
      descriptions.indexOf(description),
    );
    assert.equal(
      optionIndexes.every((index) => index >= 0),
      true,
    );
    assert.deepEqual(
      optionIndexes,
      [...optionIndexes].sort((left, right) => left - right),
    );
    const runtimeFlow = [
      "@assertion a visible Visual Studio Code notification contains the literal text provision stage executed successfully. A notification with different text, including an in-progress notification, does not satisfy this assertion.",
      'Click the "Message" input box in the Microsoft 365 Copilot web application.',
      "@assertion the Copilot action-consent Allow button is visible.",
      'Click the "Allow" button in the Microsoft 365 Copilot chat interface to grant the agent access.',
      "@assertion the Copilot action-consent Allow button is no longer visible.",
      '@assertion the current assistant response contains "Oil change".',
    ];
    const runtimeIndexes = runtimeFlow.map((description) =>
      descriptions.indexOf(description),
    );
    assert.equal(
      runtimeIndexes.every((index) => index >= 0),
      true,
      generated.caseId,
    );
    assert.deepEqual(
      runtimeIndexes,
      [...runtimeIndexes].sort((left, right) => left - right),
    );
    assert.equal(
      generated.plan.plan_metadata.tags.includes("gate:manual"),
      true,
    );
  }
});

test("VCB-35: multi-select answers check every option and confirm once", async () => {
  const valid = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) => sourceText,
  );

  assert.equal(valid.ok, true);
  assert.equal(valid.value.length, 4);
  for (const generated of valid.value) {
    const descriptions = generated.plan.steps.map((step) => step.description);
    const tools = generated.plan.steps.map((step) => step.tool);
    const multiSelectFlow = [
      "@assertion the multi-select prompt titled Select Operation(s) Copilot Can Interact with has finished loading and lists at least one selectable option: an option row with a text label beside a square selection control. The selection-count badge reports how many options are selected, not how many options are available.",
      "Move focus from the multi-select input box to the select-all checkbox of the prompt.",
      "Press Space to check every option of the multi-select prompt.",
      "Move focus from the select-all checkbox back to the multi-select input box.",
      "Press Enter to confirm the multi-select prompt.",
    ];
    const flowIndexes = multiSelectFlow.map((description) =>
      descriptions.indexOf(description),
    );
    assert.equal(
      flowIndexes.every((index) => index >= 0),
      true,
    );
    assert.deepEqual(
      flowIndexes,
      [...flowIndexes].sort((left, right) => left - right),
    );
    assert.equal(
      descriptions.filter(
        (description) =>
          description === "Press Enter to confirm the multi-select prompt.",
      ).length,
      1,
    );
    assert.equal(tools.includes("hotkey"), false);
  }

  for (const value of ['["GET /repairs"]', "none", '""']) {
    const invalid = await compileFixture(
      "da-api-plugin-from-existing-api.yml",
      (sourceText) => sourceText.replace("value: all", `value: ${value}`),
    );
    assert.equal(invalid.ok, false);
    assert.equal(
      [
        "VCB_SCAFFOLD_ANSWER_TYPE",
        "VCB_SCAFFOLD_MULTI_SELECT_ALL_REQUIRED",
      ].includes(invalid.diagnostics[0].code),
      true,
    );
  }
});

test("VCB-85: existing API registration credentials are prompted only during provision", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plansByCase = new Map(
    result.value.map((generated) => [generated.caseId, generated.plan]),
  );
  const variants = [
    {
      caseId: "da-api-plugin-from-existing-api-api-key-remote-preview",
      credentialValues: ["${{secret:EXISTING_API_KEY}}"],
      url: "https://raw.githubusercontent.com/SLdragon/example-openapi-spec/refs/heads/main/real-custom-api-key.yaml",
    },
    {
      caseId: "da-api-plugin-from-existing-api-bearer-remote-preview",
      credentialValues: ["${{secret:EXISTING_API_BEARER_TOKEN}}"],
      url: "https://raw.githubusercontent.com/SLdragon/example-openapi-spec/refs/heads/main/real-bearer.yaml",
    },
    {
      caseId: "da-api-plugin-from-existing-api-oauth-remote-preview",
      credentialValues: [
        "${{env:EXISTING_API_OAUTH_CLIENT_ID}}",
        "${{secret:EXISTING_API_OAUTH_CLIENT_SECRET}}",
      ],
      url: "https://raw.githubusercontent.com/SLdragon/example-openapi-spec/refs/heads/main/real-oauth.yaml",
    },
  ];

  for (const { caseId, credentialValues, url } of variants) {
    const plan = plansByCase.get(caseId);
    assert.notEqual(plan, undefined, caseId);
    const typedValues = plan.steps.map((step) => step.parameters.text);
    assert.equal(typedValues.includes(url), true, caseId);
    const targetSelectionIndex = plan.steps.findIndex(
      (step) =>
        step.description ===
        "Press Enter to confirm the highlighted filtered option.",
    );
    assert.equal(targetSelectionIndex >= 0, true, caseId);
    for (const value of credentialValues) {
      const credentialIndices = typedValues.flatMap((typedValue, index) =>
        typedValue === value ? [index] : [],
      );
      assert.deepEqual(credentialIndices.length, 1, caseId);
      assert.equal(credentialIndices[0] < targetSelectionIndex, true, caseId);
    }
    assert.match(
      plan.steps[targetSelectionIndex + 1].step_id,
      /step_browserM365SignIn_assertPage/,
      caseId,
    );
    assert.match(
      plan.steps[targetSelectionIndex + 2].step_id,
      /step_browserM365SignIn_focusAccount/,
      caseId,
    );
    assert.equal(
      plan.steps[targetSelectionIndex + 2].tags.includes("ocr:true"),
      true,
      caseId,
    );
    assert.match(
      plan.steps[targetSelectionIndex + 3].step_id,
      /step_browserM365SignIn_assertAccount/,
      caseId,
    );
  }

  const oauthPlan = plansByCase.get(
    "da-api-plugin-from-existing-api-oauth-remote-preview",
  );
  const oauthDescriptions = oauthPlan.steps.map((step) => step.description);
  const environmentIndex = oauthDescriptions.indexOf(
    "Click the dev option in the active prompt.",
  );
  const clientIdIndex = oauthPlan.steps.findIndex(
    (step) => step.parameters.text === "${{env:EXISTING_API_OAUTH_CLIENT_ID}}",
  );
  const clientSecretIndex = oauthPlan.steps.findIndex(
    (step) =>
      step.parameters.text === "${{secret:EXISTING_API_OAUTH_CLIENT_SECRET}}",
  );
  const confirmationIndex = oauthDescriptions.findIndex((description) =>
    description.includes("uploads the client ID/Secret"),
  );
  const readinessIndex = oauthDescriptions.findIndex((description) =>
    description.includes("shows an agent's chat open"),
  );
  const targetSelectionIndex = oauthDescriptions.findIndex((description) =>
    description.includes("confirm the highlighted filtered option"),
  );
  const signInIndex = oauthDescriptions.indexOf(
    "@assertion a visible browser element has role button and an accessible name that starts with Sign in to.",
  );
  assert.equal(environmentIndex < clientIdIndex, true);
  assert.equal(clientIdIndex < clientSecretIndex, true);
  assert.equal(clientSecretIndex < confirmationIndex, true);
  assert.equal(confirmationIndex < targetSelectionIndex, true);
  assert.equal(readinessIndex >= 0, true);
  assert.equal(readinessIndex < signInIndex, true);
});

test("VCB-86: Copilot browser authentication preserves the launch deep link", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  for (const generated of result.value) {
    assert.equal(
      generated.plan.steps.some((step) => step.parameters.key === "f5"),
      false,
      generated.caseId,
    );
  }
});

test("VCB-87: a Copilot target zooms the viewport out once after the readiness assertion", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  for (const generated of result.value) {
    const steps = generated.plan.steps;
    const readyIndex = steps.findIndex((step) =>
      step.step_id.includes("assertReady_assertReady"),
    );
    assert.equal(readyIndex >= 0, true, generated.caseId);
    assert.match(
      steps[readyIndex + 1].step_id,
      /step_zoomOut_zoomOut/,
      generated.caseId,
    );
    assert.equal(
      steps[readyIndex + 1].tool,
      "keyboard_shortcut",
      generated.caseId,
    );
    assert.equal(
      steps[readyIndex + 1].parameters.keys,
      "ctrl+-",
      generated.caseId,
    );
    assert.equal(
      steps.filter((step) => step.parameters.keys === "ctrl+-").length,
      1,
      generated.caseId,
    );
  }
});

test("VCB-87: a Teams target never zooms the viewport out", async () => {
  const result = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  for (const generated of result.value.filter((candidate) =>
    candidate.caseId.endsWith("-teams"),
  )) {
    assert.equal(
      generated.plan.steps.some((step) => step.parameters.keys === "ctrl+-"),
      false,
      generated.caseId,
    );
  }
});

test("VCB-241: Copilot preview recovery precedes readiness and never resends or skips consent", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch-oauth.yml",
    (text) => text,
  );
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    const { steps } = plan;
    const sends = steps.filter((step) =>
      step.step_id.startsWith("step_sendCopilotMessage_send_"),
    );
    assert.equal(sends.length, 1, caseId);
    const consent = steps.find((step) =>
      step.step_id.startsWith("step_allowCopilotAction_assert_"),
    );
    assert.deepEqual(consent.depends_on, [sends[0].step_id], caseId);
    const preview = steps.findIndex((step) =>
      step.tags.includes("action:add-agent-if-offered"),
    );
    assert.ok(preview >= 0 && preview < steps.indexOf(sends[0]), caseId);
    assert.ok(steps[preview + 1].tags.includes("action:assert-ready"), caseId);
  }
});

test("VCB-89: action consent closes on the Allow button, not on the prompt", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const oauth = result.value.find((candidate) =>
    candidate.caseId.endsWith("-oauth-remote-preview"),
  );
  const dismissed = oauth.plan.steps.find((step) =>
    step.step_id.includes("allowCopilotAction_assertDismissed"),
  );
  const click = oauth.plan.steps.find((step) =>
    step.step_id.includes("allowCopilotAction_click"),
  );

  assert.deepEqual(click.parameters, { button: "left", x: 333, y: 327 });
  assert.equal(click.tags.includes("ocr:true"), true);
  assert.equal(
    dismissed.description,
    "@assertion the Copilot action-consent Allow button is no longer visible.",
  );
  assert.equal(
    dismissed.tags.includes("exit_state:action-consent-dismissed"),
    true,
  );
  assert.equal(
    dismissed.tags.some((tag) =>
      tag.startsWith("exit_state:assistant-response"),
    ),
    false,
  );
});

test("existing API remote previews reach the Copilot action consent", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plansByCase = new Map(
    result.value.map((generated) => [generated.caseId, generated.plan]),
  );
  // Only the no-auth variant reaches a repair service this repository can call,
  // so it is the only one that reads the answer.
  const responseStepsByCase = [
    ["da-api-plugin-from-existing-api-no-auth-remote-preview", 2],
    ["da-api-plugin-from-existing-api-api-key-remote-preview", 0],
    ["da-api-plugin-from-existing-api-bearer-remote-preview", 0],
  ];

  for (const [caseId, responseSteps] of responseStepsByCase) {
    const plan = plansByCase.get(caseId);
    assert.notEqual(plan, undefined, caseId);
    assert.equal(
      plan.steps.filter(
        (step) =>
          step.tool === "type_text" &&
          step.parameters.text ===
            "show repair records assigned to karin blair",
      ).length,
      1,
      caseId,
    );
    assert.equal(
      plan.steps.some((step) =>
        step.description.includes("action-consent Allow button"),
      ),
      true,
      caseId,
    );
    assert.equal(
      plan.steps.filter((step) =>
        step.tags.includes("action:assert-chat-response"),
      ).length,
      responseSteps,
      caseId,
    );
  }
});

test("existing API provision credentials require protected expressions", async () => {
  const invalidApiKey = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) =>
      sourceText.replace(
        'apiKey: "${{secret:EXISTING_API_KEY}}"',
        "apiKey: plaintext-api-key",
      ),
  );
  assert.equal(invalidApiKey.ok, false);
  assert.equal(
    invalidApiKey.diagnostics[0].code,
    "VCB_SECRET_EXPRESSION_REQUIRED",
  );

  const invalidOauth = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) =>
      sourceText.replace(
        'clientSecret: "${{secret:EXISTING_API_OAUTH_CLIENT_SECRET}}"',
        "clientSecret: plaintext-client-secret",
      ),
  );
  assert.equal(invalidOauth.ok, false);
  assert.equal(
    invalidOauth.diagnostics[0].code,
    "VCB_ACCOUNT_EXPRESSION_REQUIRED",
  );
});

test("browser checks require a preceding target", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) =>
      sourceText
        .replace(
          /      - type: chat\r?\n        send: List all repairs with oauth\r?\n        allowAction: true\r?\n/,
          "",
        )
        .replace(
          /        f5-copilot-remote,\r?\n        open-agent,\r?\n        check-oauth-sign-in,/,
          "        check-oauth-sign-in,\n        f5-copilot-remote,\n        open-agent,",
        ),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_BROWSER_ADAPTER_UNKNOWN");
});

test("VCB-126: browser checks can match an accessible-name prefix", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch-oauth.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const browserAssertions = result.value.flatMap((generated) =>
    generated.plan.steps
      .map((step) => step.description)
      .filter((description) =>
        description.startsWith(
          "@assertion a visible browser element has role button",
        ),
      ),
  );
  assert.deepEqual(browserAssertions, [
    "@assertion a visible browser element has role button and an accessible name that starts with Sign in to.",
    "@assertion a visible browser element has role button and an accessible name that starts with Sign in to.",
    "@assertion a visible browser element has role button and an accessible name that starts with Sign in to.",
    "@assertion a visible browser element has role button and an accessible name that starts with Sign in to.",
  ]);
  assert.equal(
    browserAssertions.some((description) =>
      description.includes("Sign in to Repair Service"),
    ),
    false,
  );

  const ambiguous = await compileFixture(
    "da-api-plugin-from-scratch-oauth.yml",
    (sourceText) =>
      sourceText.replace(
        "namePrefix: Sign in to",
        "name: Sign in to Repair Service\n          namePrefix: Sign in to",
      ),
  );
  assert.equal(ambiguous.ok, false);
  assert.equal(ambiguous.diagnostics[0].code, "VCB_CHECK_ASSERTION_INVALID");
});

test("VCB-17 / VCB-242: each managed MCP auth work item has one plan with the correct client ID prompt", async (context) => {
  const plansDirectory = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-generated-"),
  );
  context.after(() => fs.rm(plansDirectory, { force: true, recursive: true }));

  const result = await setupGeneratedPlans({
    onDiff: () => {},
    plansDirectory,
  });
  assert.equal(result.ok, true);

  const mcpPlans = result.value.files.filter((file) =>
    file.startsWith("da-mcp-server--"),
  );
  const plans = await Promise.all(
    mcpPlans.map(async (file) =>
      JSON.parse(await fs.readFile(path.join(plansDirectory, file), "utf8")),
    ),
  );
  const planTitles = [
    {
      absent: "OAuth Client ID",
      caseId: "da-mcp-entra-sso-copilot",
      workItem: "35613646",
      present: "Microsoft Entra Application (Client) ID",
    },
    {
      absent: "Microsoft Entra Application (Client) ID",
      caseId: "da-mcp-static-entra-copilot",
      workItem: "35613058",
      present: "OAuth Client ID",
    },
  ];
  for (const { absent, caseId, workItem, present } of planTitles) {
    const matches = plans.filter((plan) =>
      plan.plan_metadata.description.workitem.split(";").includes(workItem),
    );
    assert.equal(matches.length, 1, caseId);
    const [plan] = matches;
    assert.ok(plan.plan_metadata.tags.includes(`case_id:${caseId}`), caseId);
    const descriptions = plan.steps.map((step) => step.description);
    assert.equal(
      descriptions.some((description) => description.includes(present)),
      true,
      caseId,
    );
    assert.equal(
      descriptions.some((description) => description.includes(absent)),
      false,
      caseId,
    );
  }
});

test("provision confirmation follows the authored provision input", async (context) => {
  const plansDirectory = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-generated-"),
  );
  context.after(() => fs.rm(plansDirectory, { force: true, recursive: true }));

  const result = await setupGeneratedPlans({
    onDiff: () => {},
    plansDirectory,
  });
  assert.equal(result.ok, true);

  const daPlan = JSON.parse(
    await fs.readFile(
      path.join(
        plansDirectory,
        "da-no-action--da-no-action-remote-preview.json",
      ),
      "utf8",
    ),
  );
  const provisionCommandIndex = daPlan.steps.findIndex(
    (step) =>
      step.description ===
        "Press Enter to execute the selected Command Palette command." &&
      step.step_id.includes("executeCommand_execute") &&
      step.step_id.includes("_4_1"),
  );
  const environmentIndex = daPlan.steps.findIndex(
    (step) => step.description === "Click the dev option in the active prompt.",
  );
  const confirmationIndex = daPlan.steps.findIndex((step) =>
    step.description.includes("the dialog Provision is visible"),
  );
  const notificationIndex = daPlan.steps.findIndex(
    (step) =>
      step.description ===
      "@assertion a visible Visual Studio Code notification contains the literal text provision stage executed successfully. A notification with different text, including an in-progress notification, does not satisfy this assertion.",
  );

  assert.equal(provisionCommandIndex >= 0, true);
  assert.equal(provisionCommandIndex < environmentIndex, true);
  assert.equal(confirmationIndex, -1);
  assert.equal(environmentIndex < notificationIndex, true);

  const weatherPlan = JSON.parse(
    await fs.readFile(
      path.join(
        plansDirectory,
        "weather-agent--weather-ts-azure-openai-remote-teams.json",
      ),
      "utf8",
    ),
  );
  assert.equal(
    weatherPlan.steps.some((step) =>
      step.description.includes(
        "Do you want to provision resources in dev environment using listed accounts? is visible",
      ),
    ),
    true,
  );
});

test("Copilot target authenticates the browser before readiness", async (context) => {
  const plansDirectory = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-generated-"),
  );
  context.after(() => fs.rm(plansDirectory, { force: true, recursive: true }));

  const result = await setupGeneratedPlans({
    onDiff: () => {},
    plansDirectory,
  });
  assert.equal(result.ok, true);

  const plan = JSON.parse(
    await fs.readFile(
      path.join(
        plansDirectory,
        "da-no-action--da-no-action-remote-preview.json",
      ),
      "utf8",
    ),
  );
  const profileIndex = plan.steps.findIndex(
    (step) =>
      step.description ===
      "Press Enter to confirm the highlighted filtered option.",
  );
  const accountIndex = plan.steps.findIndex(
    (step, index) =>
      index > profileIndex &&
      step.step_id.includes("browserM365SignIn_enterAccount"),
  );
  const passwordIndex = plan.steps.findIndex(
    (step, index) =>
      index > profileIndex &&
      step.step_id.includes("browserM365SignIn_enterPassword"),
  );
  const readinessIndex = plan.steps.findIndex(
    (step, index) =>
      index > passwordIndex && step.step_id.includes("assertReady"),
  );
  const readinessDescription = plan.steps[readinessIndex]?.description ?? "";

  assert.equal(profileIndex >= 0, true);
  assert.equal(profileIndex < accountIndex, true);
  assert.equal(accountIndex < passwordIndex, true);
  assert.equal(passwordIndex < readinessIndex, true);
  assert.equal(
    readinessDescription,
    "@assertion Microsoft 365 Copilot shows an agent's chat open in the main section with a visible message input.",
  );
  assert.doesNotMatch(readinessDescription, /\$\{\{var:app_name\}\}/);
  assert.doesNotMatch(readinessDescription, /\}\}local/);
  assert.doesNotMatch(readinessDescription, /\}\}dev/);
  assert.doesNotMatch(readinessDescription, /is ready is ready/);
});

test("VCB-164: Chrome target acquires input focus with OCR before account entry", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch-oauth.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true);

  const generated = result.value.find(
    ({ caseId }) =>
      caseId === "da-api-plugin-from-scratch-oauth-ts-local-copilot",
  );
  assert.notEqual(generated, undefined);

  const pageAssertion = generated.plan.steps.find((step) =>
    step.step_id.includes("browserM365SignIn_assertPage"),
  );
  const focusAccount = generated.plan.steps.find((step) =>
    step.step_id.includes("browserM365SignIn_focusAccount"),
  );
  const accountAssertion = generated.plan.steps.find((step) =>
    step.step_id.includes("browserM365SignIn_assertAccount"),
  );
  const selectAccount = generated.plan.steps.find((step) =>
    step.step_id.includes("browserM365SignIn_selectAccount"),
  );
  const accountEntry = generated.plan.steps.find((step) =>
    step.step_id.includes("browserM365SignIn_enterAccount"),
  );
  const enteredAccountAssertion = generated.plan.steps.find((step) =>
    step.step_id.includes("browserM365SignIn_assertEnteredAccount"),
  );
  const accountSubmit = generated.plan.steps.find((step) =>
    step.step_id.includes("browserM365SignIn_submitAccount"),
  );

  assert.notEqual(pageAssertion, undefined);
  assert.notEqual(focusAccount, undefined);
  assert.notEqual(selectAccount, undefined);
  assert.equal(pageAssertion.agent, "assertion");
  assert.doesNotMatch(pageAssertion.description, /focused/);
  assert.equal(focusAccount.tool, "click");
  assert.equal(focusAccount.tags.includes("ocr:true"), true);
  assert.deepEqual(focusAccount.parameters, { button: "left", x: 512, y: 384 });
  assert.deepEqual(focusAccount.preconditions, []);
  assert.deepEqual(focusAccount.depends_on, [pageAssertion.step_id]);
  assert.deepEqual(accountAssertion.depends_on, [focusAccount.step_id]);
  assert.equal(
    accountAssertion.description,
    "@assertion the Microsoft sign-in page is visible in Chrome with an email or username input that is focused.",
  );
  assert.equal(selectAccount.tool, "keyboard_shortcut");
  assert.deepEqual(selectAccount.parameters, { keys: "ctrl+a" });
  assert.deepEqual(selectAccount.depends_on, [accountAssertion.step_id]);
  assert.equal(accountEntry.tool, "type_text");
  assert.deepEqual(accountEntry.depends_on, [selectAccount.step_id]);
  assert.equal(enteredAccountAssertion.agent, "assertion");
  assert.equal(
    enteredAccountAssertion.description,
    "@assertion the Microsoft sign-in page in Chrome shows ${{env:M365_ACCOUNT_NAME}} in the email or username input.",
  );
  assert.deepEqual(enteredAccountAssertion.depends_on, [accountEntry.step_id]);
  assert.equal(accountSubmit.tool, "key_press");
  assert.equal(accountSubmit.parameters.key, "enter");
  assert.deepEqual(accountSubmit.depends_on, [enteredAccountAssertion.step_id]);
  assert.deepEqual(
    generated.plan.steps
      .filter((step) => step.step_id.includes("browserM365SignIn"))
      .slice(0, 7),
    [
      pageAssertion,
      focusAccount,
      accountAssertion,
      selectAccount,
      accountEntry,
      enteredAccountAssertion,
      accountSubmit,
    ],
  );
});

test("VCB-225: the Regular DA recording guards account and password entry without relying on Next coordinates", async () => {
  const plan = JSON.parse(
    await fs.readFile(
      path.join(
        casesDirectory,
        "../plans/Regular_DA_Add_Action_And_Capability_Remote_Debug.json",
      ),
      "utf8",
    ),
  );
  const order = plan.plan_metadata.execution_order;
  const steps = order
    .slice(order.indexOf("step_21e8ad28") + 1, order.indexOf("step_8af34b7b"))
    .map((id) => plan.steps.find((s) => s.step_id === id));
  assert.deepEqual(
    steps.map((s) => [s.agent, s.tool]),
    [
      ["assertion", ""],
      ["interaction", "click"],
      ["assertion", ""],
      ["interaction", "keyboard_shortcut"],
      ["interaction", "type_text"],
      ["assertion", ""],
      ["interaction", "key_press"],
      ["assertion", ""],
      ["interaction", "type_text"],
      ["interaction", "key_press"],
    ],
  );
  const [
    page,
    focus,
    focused,
    selectAccount,
    account,
    entered,
    next,
    passwordForm,
    password,
    submit,
  ] = steps;
  assert.match(page.description, /login\.microsoftonline\.com/);
  assert.ok(focus.tags.includes("ocr:true"));
  assert.deepEqual(focus.preconditions, []);
  assert.match(focused.description, /focused/);
  assert.equal(selectAccount.parameters.keys, "ctrl+a");
  assert.deepEqual(selectAccount.depends_on, [focused.step_id]);
  assert.equal(account.parameters.text, "${{env:M365_ACCOUNT_NAME}}");
  assert.ok(entered.description.includes(account.parameters.text));
  assert.equal(next.parameters.key, "enter");
  assert.deepEqual(next.preconditions, []);
  assert.ok(passwordForm.description.includes(account.parameters.text));
  assert.match(passwordForm.description, /focused/);
  assert.equal(password.parameters.text, "${{secret:M365_ACCOUNT_PASSWORD}}");
  assert.equal(submit.parameters.key, "enter");
  for (const step of steps)
    assert.ok(!(step.tags ?? []).includes("force_run:true"));
});

test("VCB-226: identify the highlighted OAuth command even when the query and result are clipped", async () => {
  const result = await compileFixture(
    "feature-da-no-action-add-action.yml",
    (text) => text,
  );
  assert.equal(result.ok, true);
  const { steps } = result.value.find(
    (p) => p.caseId === "feature-da-no-action-oauth-auth-remote-preview",
  ).plan;
  const title =
    "Microsoft 365 Agents: Add Configurations to Support Actions with Authentication in Declarative Agent";
  const index = steps.findIndex(
    (s) => s.tool === "type_text" && s.parameters.text === title,
  );
  assert.ok(index > 0);
  const [palette, filter, selection, enter, prompt] = steps.slice(
    index - 1,
    index + 4,
  );
  assert.match(palette.description, /> character/);
  assert.deepEqual(filter.depends_on, [palette.step_id]);
  const prefix = "Microsoft 365 Agents: Add Configurations to Support Actions";
  const extension = path.join(casesDirectory, "../../../../vscode-extension");
  const manifest = JSON.parse(
    await fs.readFile(path.join(extension, "package.json"), "utf8"),
  );
  const nls = JSON.parse(
    await fs.readFile(path.join(extension, "package.nls.json"), "utf8"),
  );
  const matchingCommands = manifest.contributes.commands.filter(
    ({ category, title }) =>
      `${category}: ${nls[title.slice(1, -1)] ?? title}`.startsWith(prefix),
  );
  assert.deepEqual(
    matchingCommands.map((c) => c.command),
    ["fx-extension.addAuthAction"],
  );
  assert.ok(selection.description.includes(`has the exact title ${title}.`));
  assert.ok(selection.description.includes(`"${prefix}"`));
  assert.match(selection.description, /ellipsis/);
  assert.deepEqual(enter.depends_on, [selection.step_id]);
  assert.equal(enter.parameters.key, "enter");
  assert.match(prompt.description, /Import Manifest File/);
  for (const { plan } of result.value) {
    for (const [i, step] of plan.steps.entries()) {
      if (!step.step_id.startsWith("step_executeCommand_assertCommand_"))
        continue;
      const command = plan.steps[i - 1].parameters.text;
      assert.equal(
        step.description,
        command === title
          ? selection.description
          : `@assertion the Command Palette input box reads >${command} and the highlighted command listed under it is titled ${command}.`,
        `${plan.plan_metadata.name}: ${command}`,
      );
    }
  }
});

test("VCB-227: Regular DA sends only after identifying the agent chat and verifying its draft", async () => {
  const plan = JSON.parse(
    await fs.readFile(
      path.join(
        casesDirectory,
        "../plans/Regular_DA_Add_Action_And_Capability_Remote_Debug.json",
      ),
      "utf8",
    ),
  );
  const order = plan.plan_metadata.execution_order;
  const tail = order
    .slice(order.indexOf("step_addAgentIfOffered_regularDaRemote"))
    .map((id) => plan.steps.find((s) => s.step_id === id));
  assert.deepEqual(
    tail.map((s) => [s.agent, s.tool]),
    [
      ["script", "python"],
      ["assertion", ""],
      ["interaction", "click"],
      ["assertion", ""],
      ["interaction", "type_text"],
      ["assertion", ""],
      ["interaction", "key_press"],
      ["assertion", ""],
    ],
  );
  const [, ready, focus, focused, type, draft, send, result] = tail;
  for (const step of [ready, focused, draft, result]) {
    assert.ok(step.description.includes("${{var:app_name}}dev"));
    assert.equal(step.continue_on_error, "false");
  }
  assert.ok(focus.tags.includes("ocr:true"));
  assert.match(focused.description, /focused/);
  assert.equal(type.step_id, "step_28c1030c");
  assert.ok(draft.description.includes(type.parameters.text));
  assert.equal(send.step_id, "step_a9ea97c2");
  assert.equal(send.parameters.key, "enter");
  assert.match(result.description, /no errors/i);
  for (const [i, step] of tail.entries()) {
    if (i === 0) continue;
    assert.deepEqual(step.depends_on, [tail[i - 1].step_id]);
    assert.deepEqual(step.preconditions, []);
  }
});

test("VCB-84: target profile selection follows the explicit case declaration", async () => {
  const existingApiResult = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) => sourceText,
  );

  assert.equal(existingApiResult.ok, true);
  const existingApiPlan = existingApiResult.value.find(
    (generated) =>
      generated.caseId ===
      "da-api-plugin-from-existing-api-api-key-remote-preview",
  ).plan;
  const existingApiFilterIndex = existingApiPlan.steps.findIndex(
    (step) =>
      step.tool === "type_text" &&
      step.parameters.text === "Preview in Copilot (Chrome)",
  );
  assert.equal(existingApiFilterIndex >= 0, true);
  const existingApiProfileSteps = existingApiPlan.steps.slice(
    existingApiFilterIndex,
    existingApiFilterIndex + 5,
  );
  assert.deepEqual(
    existingApiProfileSteps.map((step) => step.tool),
    ["type_text", "", "key_press", "", "key_press"],
  );
  assert.equal(existingApiProfileSteps[2].parameters.key, "down");
  assert.match(
    existingApiProfileSteps[3].description,
    /Preview in Copilot \(Chrome\).*highlighted/,
  );
  assert.equal(existingApiProfileSteps[4].parameters.key, "enter");

  const mcpResult = await compileFixture(
    "da-mcp-server.yml",
    (sourceText) => sourceText,
  );
  assert.equal(mcpResult.ok, true);
  const mcpPlan = mcpResult.value[0].plan;
  const mcpFilterIndex = mcpPlan.steps.findIndex(
    (step) =>
      step.tool === "type_text" &&
      step.parameters.text === "Preview in Copilot (Chrome)",
  );
  assert.equal(mcpFilterIndex >= 0, true);
  const mcpProfileSteps = mcpPlan.steps.slice(
    mcpFilterIndex,
    mcpFilterIndex + 3,
  );
  assert.deepEqual(
    mcpProfileSteps.map((step) => step.tool),
    ["type_text", "", "key_press"],
  );
  assert.equal(mcpProfileSteps[2].parameters.key, "enter");

  const missingSelection = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) =>
      sourceText.replace(/\n      profileSelection: (first|second)/, ""),
  );
  assert.equal(missingSelection.ok, false);
  assert.equal(
    missingSelection.diagnostics[0].code,
    "VCB_TARGET_PROFILE_SELECTION_REQUIRED",
  );

  const unsupportedSelection = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) =>
      sourceText.replace("profileSelection: second", "profileSelection: third"),
  );
  assert.equal(unsupportedSelection.ok, false);
  assert.equal(
    unsupportedSelection.diagnostics[0].code,
    "VCB_TARGET_PROFILE_SELECTION_UNKNOWN",
  );
});

test("semantic adapter rejects provision inputs that the template does not prompt for", async () => {
  const result = await compileFixture("da-no-action.yml", (sourceText) =>
    sourceText.replace(
      "  provision:\n    type: provision",
      `  provision:
    type: provision
    with:
      oauth:
        oauth-client-id: "\${{env:CLIENT_ID}}"
        oauth-client-secret: plaintext-secret`,
    ),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_PROVISION_INPUT_REDUNDANT");
});

test("provision environment selection follows the authored environment input", async (context) => {
  const plansDirectory = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-generated-"),
  );
  context.after(() => fs.rm(plansDirectory, { force: true, recursive: true }));

  const result = await setupGeneratedPlans({
    onDiff: () => {},
    plansDirectory,
  });
  assert.equal(result.ok, true);

  const environmentDescription = "Click the dev option in the active prompt.";
  const mcpPlan = JSON.parse(
    await fs.readFile(
      path.join(
        plansDirectory,
        "da-mcp-server--da-mcp-remote-none-preview.json",
      ),
      "utf8",
    ),
  );
  const noActionPlan = JSON.parse(
    await fs.readFile(
      path.join(
        plansDirectory,
        "da-no-action--da-no-action-remote-preview.json",
      ),
      "utf8",
    ),
  );

  assert.equal(
    mcpPlan.steps.some((step) => step.description === environmentDescription),
    false,
  );
  assert.equal(
    noActionPlan.steps.some(
      (step) => step.description === environmentDescription,
    ),
    true,
  );
});

test("semantic adapter rejects an unsupported provision environment input", async () => {
  const result = await compileFixture("da-no-action.yml", (sourceText) =>
    sourceText.replace(
      "  provision:\n    type: provision",
      "  provision:\n    type: provision\n    with:\n      environment: dev",
    ),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_LIFECYCLE_INPUT_UNKNOWN");
});

test("VCB-39: deploy selects the environment under the provision contract", async () => {
  const emitted = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) => sourceText,
  );
  assert.equal(emitted.ok, true);
  const descriptions = emitted.value[0].plan.steps.map(
    (step) => step.description,
  );
  const deployCommandIndex = descriptions.indexOf(
    "@assertion the Command Palette input box reads >Microsoft 365 Agents: Deploy and the highlighted command listed under it is titled Microsoft 365 Agents: Deploy.",
  );
  const deployEnvironmentIndex = descriptions.findIndex(
    (description, index) =>
      index > deployCommandIndex &&
      description === "Click the dev option in the active prompt.",
  );
  const deployConfirmationIndex = descriptions.findIndex(
    (description, index) =>
      index > deployCommandIndex &&
      description.includes(
        "the dialog Do you want to deploy resources in dev environment? is visible",
      ),
  );

  assert.equal(deployCommandIndex >= 0, true);
  assert.equal(deployCommandIndex < deployEnvironmentIndex, true);
  assert.equal(deployEnvironmentIndex < deployConfirmationIndex, true);

  const skipped = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) =>
      sourceText.replace(
        "  deploy:\n    type: deploy\n",
        "  deploy:\n    type: deploy\n    with:\n      environment: none\n",
      ),
  );
  assert.equal(skipped.ok, true);
  assert.equal(
    skipped.value[0].plan.steps.filter(
      (step) =>
        step.description === "Click the dev option in the active prompt.",
    ).length,
    1,
  );
});

test("VCB-39: an unsupported deploy input fails before plan output", async () => {
  const unsupportedEnvironment = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) =>
      sourceText.replace(
        "  deploy:\n    type: deploy\n",
        "  deploy:\n    type: deploy\n    with:\n      environment: dev\n",
      ),
  );
  assert.equal(unsupportedEnvironment.ok, false);
  assert.equal(
    unsupportedEnvironment.diagnostics[0].code,
    "VCB_LIFECYCLE_INPUT_UNKNOWN",
  );

  const unsupportedInput = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) =>
      sourceText.replace(
        "  deploy:\n    type: deploy\n",
        "  deploy:\n    type: deploy\n    with:\n      arm: {}\n",
      ),
  );
  assert.equal(unsupportedInput.ok, false);
  assert.equal(
    unsupportedInput.diagnostics[0].code,
    "VCB_LIFECYCLE_INPUT_UNKNOWN",
  );
});

test("VCB-40: environment selection precedes the operation-owned prompts", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true);
  const descriptions = result.value[0].plan.steps.map(
    (step) => step.description,
  );
  const environmentIndex = descriptions.indexOf(
    "Click the dev option in the active prompt.",
  );
  const resourceGroupIndex = descriptions.indexOf(
    "@assertion the active prompt titled Select a resource group is visible.",
  );

  assert.equal(environmentIndex >= 0, true);
  assert.equal(environmentIndex < resourceGroupIndex, true);
});

test("VCB-51: ARM provision emits no subscription prompt", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true);
  const descriptions = result.value[0].plan.steps.map(
    (step) => step.description,
  );

  // The toolkit asks for a subscription only when the account can see more
  // than one, and the prompt filters on the name, not the ID.
  assert.equal(
    descriptions.some((description) => /subscription/i.test(description)),
    false,
  );

  const authoredSubscription = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) =>
      sourceText.replace(
        '        targetResourceGroupName: "+ New resource group"',
        '        subscriptionId: "${{env:AZURE_SUBSCRIPTION_ID}}"\n        targetResourceGroupName: "+ New resource group"',
      ),
  );
  assert.equal(authoredSubscription.ok, false);
  assert.equal(
    authoredSubscription.diagnostics[0].code,
    "VCB_PROVISION_INPUT_UNKNOWN",
  );
});

test("VCB-59: the notification center opens before the lifecycle command runs", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true);
  const steps = result.value[0].plan.steps;
  const filters = steps.map((step) => step.parameters?.text ?? "");
  const suffixOf = (index) =>
    steps[index].step_id.replace("step_executeCommand_filter_", "");
  const indexOfStep = (stepId) =>
    steps.findIndex((step) => step.step_id === stepId);

  for (const lifecycle of [
    {
      commandTitle: "Microsoft 365 Agents: Provision",
      successText: "provision stage executed successfully",
    },
    {
      commandTitle: "Microsoft 365 Agents: Deploy",
      successText: "actions in deploy stage executed successfully",
    },
  ]) {
    const commandIndex = filters.indexOf(lifecycle.commandTitle);
    const notificationsIndex = filters.lastIndexOf(
      "Notifications: Show Notifications",
      commandIndex,
    );
    const successIndex = steps.findIndex((step) =>
      step.description.includes(lifecycle.successText),
    );

    assert.equal(notificationsIndex >= 0, true);
    assert.equal(commandIndex < successIndex, true);

    // The notification center is opened by the round trip that immediately
    // precedes the operation's own command.
    const notificationsSuffix = suffixOf(notificationsIndex);
    const commandSuffix = suffixOf(commandIndex);
    assert.equal(
      indexOfStep(`step_executeCommand_execute_${notificationsSuffix}`) + 1,
      indexOfStep(`step_executeCommand_open_${commandSuffix}`),
    );

    // VS Code closes the Command Palette when the window loses focus, and a
    // running lifecycle operation opens browser windows of its own, so nothing
    // between the command and its result may reopen the palette.
    const triggerIndex = indexOfStep(
      `step_executeCommand_execute_${commandSuffix}`,
    );
    const running = steps.slice(triggerIndex + 1, successIndex);
    assert.equal(
      running.some((step) => step.step_id.startsWith("step_executeCommand_")),
      false,
    );
  }
});

test("VCB-61: lifecycle confirmations assert the modal dialog message", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true);
  const steps = result.value[0].plan.steps;
  const descriptions = steps.map((step) => step.description);

  // Both consents are showMessage(..., modal) calls, so the operation name
  // appears only on the button and never as a dialog title.
  assert.equal(
    descriptions.includes(
      "@assertion the dialog Costs may apply based on usage. Do you want to provision resources in dev environment using listed accounts? is visible with the primary action Provision.",
    ),
    true,
  );
  assert.equal(
    descriptions.includes(
      "@assertion the dialog Do you want to deploy resources in dev environment? is visible with the primary action Deploy.",
    ),
    true,
  );
  assert.equal(
    steps.some((step) => step.step_id.startsWith("step_confirm_")),
    false,
  );
});

test("semantic adapter rejects a target with missing prerequisites", async () => {
  const result = await compileFixture("weather-agent.yml", (sourceText) =>
    sourceText.replace("        login-m365,\n", ""),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_TARGET_PREREQUISITE");
});

test("VCB-64: local debug targets require no provision or deploy", async () => {
  const result = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plansByCase = new Map(
    result.value.map((generated) => [generated.caseId, generated.plan]),
  );
  for (const caseId of [
    "weather-ts-azure-openai-local-teams",
    "weather-ts-azure-openai-local-copilot",
    "weather-ts-azure-openai-playground",
  ]) {
    const plan = plansByCase.get(caseId);
    assert.notEqual(plan, undefined, caseId);
    const typedValues = plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    assert.equal(
      typedValues.includes("Microsoft 365 Agents: Provision"),
      false,
      caseId,
    );
    assert.equal(
      typedValues.includes("Microsoft 365 Agents: Deploy"),
      false,
      caseId,
    );
  }
});

test("VCB-65: the Agents Playground target signs no account in", async () => {
  const result = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plan = result.value.find(
    (generated) => generated.caseId === "weather-ts-azure-openai-playground",
  ).plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.equal(typedValues.includes("${{env:M365_ACCOUNT_NAME}}"), false);
  assert.equal(
    typedValues.includes("${{secret:M365_ACCOUNT_PASSWORD}}"),
    false,
  );
  assert.equal(
    plan.steps.some((step) =>
      ["step_signInAzure_", "step_signInM365_", "step_browserM365SignIn_"].some(
        (prefix) => step.step_id.startsWith(prefix),
      ),
    ),
    false,
  );
});

test("VCB-66: an Agents Playground chat check uses the Playground composer", async () => {
  const result = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plan = result.value.find(
    (generated) => generated.caseId === "weather-ts-azure-openai-playground",
  ).plan;
  assert.equal(
    plan.steps.some((step) =>
      step.step_id.startsWith("step_sendPlaygroundMessage_"),
    ),
    true,
  );
  assert.equal(
    plan.steps.some(
      (step) =>
        step.step_id.startsWith("step_sendTeamsMessage_") ||
        step.step_id.startsWith("step_sendCopilotMessage_"),
    ),
    false,
  );
});

test("semantic adapter rejects an open kind incompatible with its target profile", async () => {
  const result = await compileFixture("weather-agent.yml", (sourceText) =>
    sourceText.replace("      kind: app", "      kind: agent"),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_OPEN_ADAPTER_UNKNOWN");
});

test("VCB-67: a Python environment operation drives the Venv creation flow", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plan = result.value.find(
    (generated) => generated.caseId === "basic-cea-py-azure-openai-playground",
  ).plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  const commandIndex = typedValues.indexOf("Python: Create Environment...");
  assert.notEqual(commandIndex, -1);
  assert.equal(typedValues[commandIndex + 1], "Venv");
  assert.equal(typedValues[commandIndex + 2], "Python 3.12");
  assert.equal(
    plan.steps.some(
      (step) =>
        step.agent === "assertion" &&
        step.description.includes("Select dependencies to install"),
    ),
    true,
  );
});

test("VCB-159: Python dependency prompts name the exact requirements file", async () => {
  for (const [sourceName, caseId, dependencyLabel] of [
    [
      "basic-custom-engine-agent.yml",
      "basic-cea-py-azure-openai-playground",
      "src/requirements.txt",
    ],
    [
      "general-teams-agent.yml",
      "general-teams-py-azure-openai-playground",
      "src/requirements.txt",
    ],
    [
      "custom-copilot-rag-azure-ai-search.yml",
      "rag-azure-ai-search-py-azure-openai-remote-teams",
      "src/requirements.txt",
    ],
    [
      "custom-copilot-rag-custom-api.yml",
      "rag-custom-api-py-azure-openai-remote-teams",
      "requirements.txt",
    ],
    [
      "custom-copilot-rag-customize.yml",
      "rag-customize-py-azure-openai-playground",
      "src/requirements.txt",
    ],
    ["default-bot.yml", "simple-bot-py-playground", "src/requirements.txt"],
    [
      "default-message-extension.yml",
      "message-extension-py-playground",
      "src/requirements.txt",
    ],
  ]) {
    const result = await compileFixture(sourceName, (sourceText) => sourceText);
    assert.equal(result.ok, true, sourceName);
    const plan = result.value.find(
      (generated) => generated.caseId === caseId,
    ).plan;
    const dependencyAssertions = plan.steps.filter(
      (step) =>
        step.agent === "assertion" &&
        step.description.includes("Select dependencies to install"),
    );

    assert.equal(
      dependencyAssertions.some(
        (step) =>
          step.description ===
          `@assertion the active multi-select prompt titled Select dependencies to install has finished loading and lists the selectable dependency option labeled ${dependencyLabel}.`,
      ),
      true,
      caseId,
    );
    assert.equal(
      dependencyAssertions.some((step) =>
        step.description.includes("square selection control"),
      ),
      false,
      caseId,
    );
  }
});

test("VCB-161: Weather OpenAI Playground redirects use the Playground lifecycle", async () => {
  const result = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  for (const caseId of [
    "weather-ts-openai-playground",
    "weather-js-openai-playground",
  ]) {
    const plan = result.value.find(
      (generated) => generated.caseId === caseId,
    ).plan;
    const environmentStep = plan.steps.find((step) =>
      step.description.includes("Set OPENAI_BASE_URL"),
    );

    assert.equal(environmentStep.agent, "script", caseId);
    assert.equal(environmentStep.parameters.args[0], "playground-env", caseId);
    assert.equal(
      environmentStep.description.includes("m365agents.playground.yml"),
      true,
      caseId,
    );
    assert.equal(
      environmentStep.description.includes(".localConfigs.playground"),
      true,
      caseId,
    );
    assert.equal(
      environmentStep.description.includes("m365agents.local.yml"),
      false,
      caseId,
    );
  }
});

test("VCB-214: basic CEA plain OpenAI redirects use the Playground lifecycle before launch", async (t) => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );
  assert.ok(result.ok, JSON.stringify(result.diagnostics));

  for (const language of ["ts", "js"]) {
    const caseId = `basic-cea-${language}-openai-playground`;
    await t.test(caseId, () => {
      const { plan } = result.value.find((entry) => entry.caseId === caseId);
      const redirects = plan.steps.filter(
        (step) =>
          step.agent === "script" &&
          step.parameters.args?.[2] === "OPENAI_BASE_URL",
      );
      assert.equal(redirects.length, 1);
      const [redirect] = redirects;
      assert.ok(redirect.tags.includes("operation:playground-environment"));
      assert.deepEqual(redirect.parameters, {
        path: "components/workspace/update-workspace-config.py",
        args: [
          "playground-env",
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
          "OPENAI_BASE_URL",
          "${{env:AZURE_OPENAI_ENDPOINT}}/openai/v1",
        ],
        show_script: true,
      });

      const launch = plan.steps.find(
        (step) =>
          step.parameters.text === "Debug in Microsoft 365 Agents Playground",
      );
      const order = plan.plan_metadata.execution_order;
      const redirectIndex = order.indexOf(redirect.step_id);
      assert.ok(
        redirectIndex >= 0 && redirectIndex < order.indexOf(launch.step_id),
      );
    });
  }
});

test("VCB-215: the two Python local OpenAI cases isolate the app endpoint and keep the host v1 redirect", async () => {
  const { parse } = require("yaml");
  const { prepareVscuseConfig } = require("./prepare-vscuse-config.cjs");
  const config = await fs.readFile(
    path.join(__dirname, "..", "config.yaml"),
    "utf8",
  );
  const shared = parse(config);
  for (const [file, caseId, ...otherIsolated] of [
    ["general-teams-agent.yml", "general-teams-py-openai-local-teams"],
    [
      "custom-copilot-rag-azure-ai-search.yml",
      "rag-azure-ai-search-py-openai-local-teams",
      invalidOpenAIKeyCase,
    ],
  ]) {
    const result = await compileFixture(file, (sourceText) => sourceText);
    assert.ok(result.ok, JSON.stringify(result.diagnostics));
    const isolated = result.value.filter(({ plan }) =>
      plan.plan_metadata.tags.includes("app_env:plain_openai"),
    );
    assert.deepEqual(
      new Set(isolated.map((entry) => entry.caseId)),
      new Set([caseId, ...otherIsolated]),
    );
    const { plan } = isolated.find((entry) => entry.caseId === caseId);
    assert.ok(
      plan.steps.some(
        (step) =>
          step.agent === "script" &&
          step.parameters.args?.[0] === "local-env" &&
          step.parameters.args?.[2] === "OPENAI_BASE_URL" &&
          step.parameters.args?.[3] ===
            "${{env:AZURE_OPENAI_ENDPOINT}}/openai/v1",
      ),
    );
    assert.ok(
      plan.steps.some(
        (step) => step.parameters.text === "${{secret:AZURE_OPENAI_API_KEY}}",
      ),
    );
    const prepared = parse(prepareVscuseConfig(config, JSON.stringify(plan)));
    assert.deepEqual(prepared, {
      ...shared,
      docker: {
        ...shared.docker,
        environment: {
          ...shared.docker.environment,
          AZURE_OPENAI_ENDPOINT: "",
        },
      },
    });
    const azure = result.value.find(
      (entry) =>
        entry.caseId === caseId.replace("-py-openai-", "-py-azure-openai-"),
    );
    assert.deepEqual(
      parse(prepareVscuseConfig(config, JSON.stringify(azure.plan))),
      shared,
    );
  }
});

async function assertPlainOpenAIIsolation(file, expectedCaseIds) {
  const { parse } = require("yaml");
  const { prepareVscuseConfig } = require("./prepare-vscuse-config.cjs");
  const config = await fs.readFile(
    path.join(__dirname, "..", "config.yaml"),
    "utf8",
  );
  const shared = parse(config);
  const result = await compileFixture(file, (text) => text);
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  const isolated = result.value.filter(({ plan }) =>
    plan.plan_metadata.tags.includes("app_env:plain_openai"),
  );
  assert.deepEqual(
    new Set(isolated.map(({ caseId }) => caseId)),
    new Set(expectedCaseIds),
  );
  for (const { caseId, plan } of isolated) {
    const prepared = parse(prepareVscuseConfig(config, JSON.stringify(plan)));
    assert.deepEqual(prepared.docker.environment, {
      ...shared.docker.environment,
      AZURE_OPENAI_ENDPOINT: "",
      ...(caseId.endsWith("-copilot") ? { TEAMSFX_CEA_ENABLED: "true" } : {}),
    });
    assert.ok(
      plan.steps.some(
        (step) =>
          step.agent === "script" &&
          step.parameters.args?.[0] === "local-env" &&
          step.parameters.args?.[2] === "OPENAI_BASE_URL" &&
          step.parameters.args?.[3] ===
            "${{env:AZURE_OPENAI_ENDPOINT}}/openai/v1",
      ),
      caseId,
    );
  }
}

test("VCB-218: isolate only RAG Customize Python plain OpenAI local Teams and Copilot", () =>
  assertPlainOpenAIIsolation("custom-copilot-rag-customize.yml", [
    "rag-customize-py-openai-local-teams",
    "rag-customize-py-openai-local-copilot",
  ]));

test("VCB-219: isolate the RAG Custom API Python plain OpenAI local Teams cases with upfront or deferred keys", () =>
  assertPlainOpenAIIsolation("custom-copilot-rag-custom-api.yml", [
    "rag-custom-api-py-openai-local-teams",
    "feature-local-debug-custom-api-without-openai-key",
  ]));

test("VCB-231: deferred AI Search keys reproduce the recorded application-terminal 401", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-azure-ai-search.yml",
    (text) => text,
  );
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  const { plan } = result.value.find(
    ({ caseId }) => caseId === invalidOpenAIKeyCase,
  );

  const { steps } = plan;
  assert.deepEqual(
    steps
      .filter((step) =>
        step.step_id.startsWith("step_deferredTextInput_input_"),
      )
      .map((step) => step.parameters.text),
    ["fake", "${{secret:AZURE_SEARCH_KEY}}"],
  );
  assert.ok(
    steps.some(
      (step) =>
        step.step_id.startsWith("step_emptyTextInput_assertQuestion_") &&
        step.description.includes("OpenAI Key"),
    ),
  );
  const [wait, diagnostic] = steps.slice(-2);
  assert.ok(wait.tags.includes("action:wait-application-request"));
  assert.match(
    wait.description,
    /Existing messages before sending to prompt: 0 messages/,
  );
  assert.deepEqual(diagnostic.depends_on, [wait.step_id]);
  assert.ok(
    diagnostic.description.includes(
      "Error code: 401 - {'error': {'message': 'Incorrect API key provided",
    ),
  );
});

test("VCB-68: a Python environment operation reads its interpreter from the case", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) =>
      sourceText.replace(
        'interpreter: "Python 3.12"',
        'interpreter: "Python 3.13"',
      ),
  );

  assert.equal(result.ok, true);
  const plan = result.value.find(
    (generated) => generated.caseId === "basic-cea-py-azure-openai-playground",
  ).plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.equal(typedValues.includes("Python 3.13"), true);
  assert.equal(typedValues.includes("Python 3.12"), false);
});

test("VCB-68: a Python environment operation without an interpreter is rejected", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) =>
      sourceText.replace('      interpreter: "Python 3.12"\n', ""),
  );

  assert.equal(result.ok, false);
  assert.equal(
    result.diagnostics[0].code,
    "VCB_PYTHON_ENVIRONMENT_INPUT_INVALID",
  );
});

test("VCB-69: a Python environment operation clicks no picker row", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plan = result.value.find(
    (generated) => generated.caseId === "basic-cea-py-azure-openai-playground",
  ).plan;
  const environmentSteps = plan.steps.filter((step) =>
    ["step_filterOption_", "step_multiSelect_"].some((prefix) =>
      step.step_id.startsWith(prefix),
    ),
  );
  assert.notEqual(environmentSteps.length, 0);
  for (const step of environmentSteps) {
    assert.equal(step.tool === "click", false, step.step_id);
    assert.equal(step.parameters.x, undefined, step.step_id);
    assert.equal(step.parameters.y, undefined, step.step_id);
  }
});

test("VCB-70: a Python environment operation opens the notification center before asserting", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plan = result.value.find(
    (generated) => generated.caseId === "basic-cea-py-azure-openai-playground",
  ).plan;
  const assertionIndex = plan.steps.findIndex(
    (step) =>
      step.agent === "assertion" &&
      step.description.includes("The following environment is selected:"),
  );
  assert.notEqual(assertionIndex, -1);
  const notificationIndex = plan.steps.findIndex(
    (step) =>
      step.tool === "type_text" &&
      step.parameters.text === "Notifications: Show Notifications",
  );
  assert.notEqual(notificationIndex, -1);
  assert.equal(notificationIndex < assertionIndex, true);
});

test("VCB-239: Python Search Playground verifies installed dependencies before opening the environment terminal", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-azure-ai-search.yml",
    (text) => text,
  );
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  const { steps } = result.value.find(
    ({ caseId }) => caseId === "rag-azure-ai-search-py-azure-openai-playground",
  ).plan;
  const terminal = steps.findIndex((step) =>
    step.step_id.startsWith("step_setUserEnvironmentVariable_openTerminal_"),
  );
  const [confirm, check] = steps.slice(terminal - 2, terminal);
  assert.match(confirm.step_id, /^step_pythonDependencies_confirm_/);
  assert.equal(
    check.parameters.path,
    "components/checks/verify-python-requirements.py",
  );
  assert.equal(check.parameters.args[1], "src/requirements.txt");
  assert.deepEqual(steps[terminal].depends_on, [check.step_id]);
  assert.equal(
    steps.filter((step) =>
      step.step_id.startsWith("step_setUserEnvironmentVariable_assertUpdated_"),
    ).length,
    3,
  );
});

test("VCB-71: the Python remote Teams target opens the app through the Teams add transition", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plan = result.value.find(
    (generated) =>
      generated.caseId === "basic-cea-py-azure-openai-remote-teams",
  ).plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.equal(typedValues.includes("Launch Remote (Chrome)"), true);
  assert.equal(
    plan.steps.some((step) => step.step_id.startsWith("step_addAndOpenApp_")),
    true,
  );
});

test("VCB-92: the View Remote App target uses the remote Teams adapter", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) =>
      sourceText.replace(
        'profile: "Launch Remote (Chrome)"',
        'profile: "View Remote App in Teams (Chrome)"',
      ),
  );

  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));
  const plan = result.value.find(
    (generated) =>
      generated.caseId === "basic-cea-py-azure-openai-remote-teams",
  ).plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.equal(typedValues.includes("View Remote App in Teams (Chrome)"), true);
  assert.equal(
    plan.steps.some((step) => step.step_id.startsWith("step_addAndOpenApp_")),
    true,
  );
});

test("VCB-90: the Teams open converges on the conversation, not the app details page", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plan = result.value.find(
    (generated) => generated.caseId === "basic-cea-py-azure-openai-local-teams",
  ).plan;
  const target = plan.steps.find((step) =>
    step.step_id.startsWith("step_assertReady_assertReady_"),
  );
  const opened = plan.steps.find((step) =>
    step.step_id.startsWith("step_addAndOpenApp_assertReady_"),
  );

  assert.match(target.description, /app details page/);
  assert.equal(/app details page/.test(opened.description), false);
  assert.match(opened.description, /conversation/);
  assert.match(opened.description, /\$\{\{var:app_name\}\}/);
});

test("VCB-72: the weather bundle authors every LLM, language, and Teams launch combination", async () => {
  const result = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const caseIds = new Set(result.value.map((generated) => generated.caseId));
  for (const llm of ["azure-openai", "openai"]) {
    for (const language of ["ts", "js"]) {
      for (const launch of ["remote-teams", "local-teams"]) {
        assert.equal(
          caseIds.has(`weather-${language}-${llm}-${launch}`),
          true,
          `weather-${language}-${llm}-${launch} is not authored`,
        );
      }
    }
  }
});

test("VCB-93: CEA, Bot, and Message Extension bundles author their supported launch matrices", async () => {
  for (const { fileName, languages, prefix } of [
    {
      fileName: "basic-custom-engine-agent.yml",
      languages: ["ts", "js", "py"],
      prefix: "basic-cea",
    },
    {
      fileName: "default-bot.yml",
      languages: ["ts", "js", "py"],
      prefix: "simple-bot",
    },
    {
      fileName: "default-message-extension.yml",
      languages: ["ts", "py"],
      prefix: "message-extension",
    },
  ]) {
    const result = await compileFixture(fileName, (sourceText) => sourceText);
    assert.equal(result.ok, true, fileName);
    const caseIds = new Set(result.value.map((generated) => generated.caseId));
    for (const language of languages) {
      for (const launch of ["remote-teams", "local-teams", "playground"]) {
        const llm = prefix === "basic-cea" ? "-azure-openai" : "";
        const caseId = `${prefix}-${language}${llm}-${launch}`;
        assert.equal(caseIds.has(caseId), true, caseId);
      }
    }
    assert.equal(
      caseIds.size,
      prefix === "basic-cea" ? 36 : languages.length * 3,
      fileName,
    );
  }
});

test("VCB-132: Basic CEA retained Teams and Copilot plans have semantic replacements", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));

  const source = require("yaml").parse(
    await fs.readFile(
      path.join(casesDirectory, "basic-custom-engine-agent.yml"),
      "utf8",
    ),
  );
  for (const language of ["ts", "js"]) {
    const fileCheck = source.steps[`check-basic-cea-${language}`].with.find(
      (check) => check.path === "m365agents.yml",
    );
    const versionExpectation = fileCheck.expect.contains.find((expected) =>
      expected.startsWith("version: "),
    );
    const template = await fs.readFile(
      path.join(
        nodeModulesDirectory,
        "..",
        "templates",
        "vsc",
        language,
        "basic-custom-engine-agent",
        "m365agents.yml.tpl",
      ),
      "utf8",
    );
    assert.equal(
      template.split(/\r?\n/).includes(versionExpectation),
      true,
      `${language}: YAML version assertion must match the current template`,
    );
    assert.equal(
      source.steps[`check-basic-cea-${language}`].with.some(
        (check) => check.path === `src/agent.${language}`,
      ),
      true,
      `${language}: agent file assertion must match the current template`,
    );
  }

  const expectedCases = [
    ["basic-cea-ts-openai-remote-teams", "36009400"],
    ["basic-cea-ts-openai-local-teams", "36009300"],
    ["basic-cea-ts-openai-remote-copilot", "36010157"],
    ["basic-cea-ts-openai-local-copilot", "36010142"],
    ["basic-cea-js-openai-remote-teams", "36009391"],
    ["basic-cea-js-openai-local-teams", "36002299"],
    ["basic-cea-js-openai-remote-copilot", "36010146"],
    ["basic-cea-js-openai-local-copilot", "36010130"],
    ["basic-cea-ts-azure-openai-remote-copilot", "36206193"],
    ["basic-cea-ts-azure-openai-local-copilot", "33338527"],
    ["basic-cea-js-azure-openai-remote-copilot", "36206141"],
    ["basic-cea-js-azure-openai-local-copilot", "33338523"],
  ];

  for (const [caseId, workItemId] of expectedCases) {
    const generated = result.value.find((entry) => entry.caseId === caseId);
    assert.notEqual(generated, undefined, caseId);
    assert.equal(
      generated.plan.plan_metadata.description.workitem,
      workItemId,
      caseId,
    );

    const typedValues = generated.plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    const targetsCopilot = caseId.endsWith("copilot");
    const isRemote = caseId.includes("-remote-");
    assert.equal(
      typedValues.includes(
        targetsCopilot
          ? isRemote
            ? "(Preview) Launch Remote in Copilot (Chrome)"
            : "(Preview) Debug in Copilot (Chrome)"
          : isRemote
            ? "Launch Remote in Teams (Chrome)"
            : "Debug in Teams (Chrome)",
      ),
      true,
      caseId,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith(
          targetsCopilot
            ? "step_sendCopilotMessage_"
            : "step_sendTeamsMessage_",
        ),
      ),
      true,
      caseId,
    );

    if (!caseId.includes("-azure-openai-")) {
      assert.equal(
        typedValues.includes("${{secret:AZURE_OPENAI_API_KEY}}"),
        true,
        caseId,
      );
    } else {
      assert.equal(
        generated.plan.steps.some((step) =>
          step.step_id.startsWith("step_assertChatNotContains_"),
        ),
        true,
        caseId,
      );
    }
  }
});

test("VCB-94: Basic CEA remote Teams cases use each language template's launch profile", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  for (const { caseId, expectedProfile, unexpectedProfile } of [
    {
      caseId: "basic-cea-ts-azure-openai-remote-teams",
      expectedProfile: "Launch Remote in Teams (Chrome)",
      unexpectedProfile: "Launch Remote (Chrome)",
    },
    {
      caseId: "basic-cea-js-azure-openai-remote-teams",
      expectedProfile: "Launch Remote in Teams (Chrome)",
      unexpectedProfile: "Launch Remote (Chrome)",
    },
    {
      caseId: "basic-cea-py-azure-openai-remote-teams",
      expectedProfile: "Launch Remote (Chrome)",
      unexpectedProfile: "Launch Remote in Teams (Chrome)",
    },
  ]) {
    const plan = result.value.find(
      (generated) => generated.caseId === caseId,
    ).plan;
    const typedValues = plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    assert.equal(typedValues.includes(expectedProfile), true, caseId);
    assert.equal(typedValues.includes(unexpectedProfile), false, caseId);
  }
});

test("VCB-95: the General Teams Agent bundle authors its explicit behavior matrix", async () => {
  const result = await compileFixture(
    "general-teams-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));
  const caseIds = new Set(result.value.map((generated) => generated.caseId));
  const expectedCaseIds = new Set();
  for (const language of ["ts", "js", "py"]) {
    for (const llm of ["azure-openai", "openai"]) {
      for (const launch of ["remote-teams", "local-teams"]) {
        expectedCaseIds.add(`general-teams-${language}-${llm}-${launch}`);
      }
    }
    expectedCaseIds.add(`general-teams-${language}-azure-openai-playground`);
    expectedCaseIds.add(
      `general-teams-${language}-azure-openai-remote-copilot`,
    );
    expectedCaseIds.add(`general-teams-${language}-azure-openai-local-copilot`);
    for (const launch of [
      "local-teams",
      "remote-teams",
      "playground",
      "local-copilot",
      "remote-copilot",
    ]) {
      expectedCaseIds.add(`general-teams-${language}-foundry-${launch}`);
    }
  }

  assert.deepEqual(caseIds, expectedCaseIds);
  const typedValues = result.value[0].plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.equal(typedValues.includes("General Teams Agent"), true);
});

test("VCB-96: General Teams Agent Copilot targets use their remote and local lifecycles", async () => {
  const result = await compileFixture(
    "general-teams-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  for (const { caseId, expectedProfile, expectedLifecycleCommands } of [
    {
      caseId: "general-teams-ts-azure-openai-remote-copilot",
      expectedProfile: "Launch Remote in Copilot (Chrome)",
      expectedLifecycleCommands: [
        "Microsoft 365 Agents: Provision",
        "Microsoft 365 Agents: Deploy",
      ],
    },
    {
      caseId: "general-teams-ts-azure-openai-local-copilot",
      expectedProfile: "Debug in Copilot (Chrome)",
      expectedLifecycleCommands: [],
    },
  ]) {
    const plan = result.value.find(
      (generated) => generated.caseId === caseId,
    ).plan;
    const typedValues = plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    const lifecycleCommands = typedValues.filter((value) =>
      [
        "Microsoft 365 Agents: Provision",
        "Microsoft 365 Agents: Deploy",
      ].includes(value),
    );
    assert.equal(typedValues.includes(expectedProfile), true, caseId);
    assert.deepEqual(lifecycleCommands, expectedLifecycleCommands, caseId);
    assert.equal(
      plan.steps.some((step) =>
        step.description.includes("shows an agent's chat open"),
      ),
      true,
      caseId,
    );
  }

  for (const transform of [
    (sourceText) =>
      sourceText.replace(
        /        deploy,\r?\n        f5-copilot-remote,/,
        "        f5-copilot-remote,",
      ),
    (sourceText) =>
      sourceText.replace(
        /        login-m365,\r?\n        f5-copilot-local,/,
        "        f5-copilot-local,",
      ),
  ]) {
    const missingPrerequisite = await compileFixture(
      "general-teams-agent.yml",
      transform,
    );
    assert.equal(missingPrerequisite.ok, false);
    assert.equal(
      missingPrerequisite.diagnostics[0].code,
      "VCB_TARGET_PREREQUISITE",
    );
  }
});

test("VCB-238: only General Teams Agent on Teams opens the latest question's reply before checking content", async () => {
  for (const file of ["general-teams-agent.yml", "weather-agent.yml"]) {
    const result = await compileFixture(file, (text) => text);
    assert.ok(result.ok, JSON.stringify(result.diagnostics));
    for (const { caseId, plan } of result.value) {
      const opens = plan.steps.filter((step) =>
        step.tags.includes("action:open-reply-thread"),
      );
      if (!caseId.startsWith("general-teams-") || !caseId.endsWith("-teams")) {
        assert.equal(opens.length, 0, caseId);
        continue;
      }
      assert.equal(opens.length, 1, caseId);
      const [open] = opens;
      const index = plan.steps.indexOf(open);
      const [type, send, link] = plan.steps.slice(index - 3, index);
      const [reply, content] = plan.steps.slice(index + 1);
      assert.equal(send.parameters.key, "enter");
      assert.equal(link.agent, "assertion");
      assert.ok(link.description.includes(type.parameters.text), caseId);
      assert.match(link.description, /1 reply/);
      assert.equal(open.tool, "click");
      assert.match(reply.step_id, /^step_assertChatReplied_assert_/);
      assert.match(
        reply.description,
        /open Teams thread.*complete.*non-empty response/,
      );
      assert.deepEqual(link.depends_on, [send.step_id]);
      assert.deepEqual(open.depends_on, [link.step_id]);
      assert.deepEqual(reply.depends_on, [open.step_id]);
      if (!caseId.includes("-azure-openai-")) {
        assert.match(content.step_id, /^step_assertChatNotContains_/);
        assert.deepEqual(content.depends_on, [reply.step_id]);
      }
    }
  }
});

test("VCB-240: Teams reply clicks use the recorded local guards without OCR relocation", async () => {
  const { component } = JSON.parse(
    await fs.readFile(
      path.join(
        componentsDirectory,
        "browser",
        "teams",
        "assert-thread-replied.json.tpl",
      ),
      "utf8",
    ),
  );
  const result = await compileFixture(
    "general-teams-agent.yml",
    (text) => text,
  );
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  for (const { caseId, plan } of result.value) {
    if (!caseId.endsWith("-teams")) continue;
    const open = plan.steps.find((step) =>
      step.tags.includes("action:open-reply-thread"),
    );
    assert.ok(open, caseId);
    assert.ok(!open.tags.includes("ocr:true"), caseId);
    const { x, y } = open.parameters;
    const guards = component.recording.preconditions.filter((hash) =>
      [16, 96].some((size) => hash.startsWith(`dhash:${x}:${y}:${size}:`)),
    );
    assert.equal(guards.length, 2, caseId);
    assert.deepEqual(open.preconditions, guards, caseId);
  }
});

test("VCB-97: General Teams Agent OpenAI cases preserve local and remote chat contracts", async () => {
  const result = await compileFixture(
    "general-teams-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  for (const generated of result.value) {
    if (
      !generated.caseId.includes("-openai-") ||
      generated.caseId.includes("-azure-openai-")
    ) {
      continue;
    }
    const sendsAMessage = generated.plan.steps.some((step) =>
      /^step_sendTeamsMessage_/.test(step.step_id || ""),
    );
    const setsOpenAIBaseUrl = generated.plan.steps.some((step) =>
      /^step_setLocalEnvironmentVariable_/.test(step.step_id || ""),
    );
    assert.equal(sendsAMessage, true, generated.caseId);
    assert.equal(
      setsOpenAIBaseUrl,
      generated.caseId.includes("-local-"),
      generated.caseId,
    );
  }
});

test("VCB-234: scaffold checks match the target's CEA setting", async () => {
  for (const file of [
    "general-teams-agent.yml",
    "custom-copilot-rag-customize.yml",
    "custom-copilot-rag-azure-ai-search.yml",
    "custom-copilot-rag-custom-api.yml",
  ]) {
    const result = await compileFixture(file, (text) => text);
    assert.ok(result.ok, JSON.stringify(result.diagnostics));
    for (const { caseId, plan } of result.value) {
      const copilot = caseId.endsWith("-copilot");
      const checks = readFileAssertions(plan);
      const workflows = checks.filter((item) => item.path === "m365agents.yml");
      const workflow = workflows.length
        ? { contains: workflows.flatMap((item) => item.contains) }
        : undefined;
      if (file === "general-teams-agent.yml") {
        assert.ok(workflow, caseId);
      }
      if (workflow) {
        assert.ok(workflow.contains.includes("provision:"), caseId);
        assert.ok(workflow.contains.includes("deploy:"), caseId);
        assert.equal(
          workflow.contains.includes("teamsApp/extendToM365"),
          copilot,
          caseId,
        );
      }
      const profiles = checks
        .filter((item) => item.path === ".vscode/launch.json")
        .flatMap((item) => item.contains);
      assert.equal(
        profiles.some((name) => name.includes("in Copilot")),
        copilot,
        caseId,
      );
      if (file === "general-teams-agent.yml" && caseId.includes("-azure-")) {
        assert.ok(profiles.includes("Debug in Teams (Chrome)"), caseId);
        assert.ok(
          profiles.includes("Debug in Microsoft 365 Agents Playground"),
          caseId,
        );
      }
    }
  }
});

test("VCB-98: only General Teams Agent Copilot cases inject the launch flag before startup", async () => {
  const result = await compileFixture(
    "general-teams-agent.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  assert.equal(result.value.length, 36);

  for (const entry of result.value) {
    const hasSettingOrReload = entry.plan.steps.some(
      (step) =>
        step.description?.includes(
          "M365AgentsToolkit.enableLaunchAgentForTeamsInCopilot",
        ) || step.parameters?.text === "Developer: Reload Window",
    );
    const hasFeatureFlag = entry.plan.plan_metadata.tags.includes(
      "feature_flag:TEAMSFX_CEA_ENABLED=true",
    );
    const targetsCopilot = entry.caseId.endsWith("-copilot");

    assert.equal(hasSettingOrReload, false, entry.caseId);
    assert.equal(hasFeatureFlag, targetsCopilot, entry.caseId);
  }

  const missingFeatureFlag = await compileFixture(
    "general-teams-agent.yml",
    (sourceText) =>
      sourceText.replace(
        /    featureFlags:\r?\n      - TEAMSFX_CEA_ENABLED=true\r?\n/,
        "",
      ),
  );
  assert.equal(missingFeatureFlag.ok, false);
  assert.equal(
    missingFeatureFlag.diagnostics[0].code,
    "VCB_TARGET_PREREQUISITE",
  );
});

test("VCB-106: the Copilot launch flag prerequisite is template-scoped", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const generated = result.value.find(
    (entry) => entry.caseId === "da-api-plugin-from-scratch-js-local-copilot",
  );
  assert.equal(
    generated.plan.plan_metadata.tags.includes(
      "feature_flag:TEAMSFX_CEA_ENABLED=true",
    ),
    false,
  );
  assert.equal(
    generated.plan.steps.some(
      (step) => step.parameters.text === "Debug in Copilot (Chrome)",
    ),
    true,
  );
});

test("VCB-99: Playground reply checks use visible completion evidence", async () => {
  const result = await compileFixture(
    "general-teams-agent.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);

  const playground = result.value.find(
    (entry) => entry.caseId === "general-teams-py-azure-openai-playground",
  );
  const localTeams = result.value.find(
    (entry) => entry.caseId === "general-teams-py-azure-openai-local-teams",
  );
  assert.notEqual(playground, undefined);
  assert.notEqual(localTeams, undefined);
  assert.equal(
    playground.plan.steps.some(
      (step) =>
        step.description ===
        '@assertion the Agents Playground shows a non-empty assistant response, and the "Type a message..." composer is ready for the next user turn with no response-generation indicator visible.',
    ),
    true,
  );
  assert.equal(
    playground.plan.steps.some((step) =>
      step.description.includes("feedback controls"),
    ),
    false,
  );
  assert.equal(
    localTeams.plan.steps.some((step) =>
      step.description.includes(
        "the current assistant turn is complete and contains a non-empty response",
      ),
    ),
    true,
  );
});

test("VCB-73: OpenAI weather cases preserve their local and remote chat contracts", async () => {
  const result = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  for (const generated of result.value) {
    if (
      !generated.caseId.includes("-openai-") ||
      generated.caseId.includes("-azure-openai-")
    ) {
      continue;
    }
    const sendsAMessage = generated.plan.steps.some((step) =>
      /^step_send(Teams|Copilot|Playground)Message_/.test(step.step_id || ""),
    );
    assert.equal(
      sendsAMessage,
      true,
      `${generated.caseId} sends ${sendsAMessage ? "a" : "no"} chat message`,
    );
  }
});

test("VCB-75: a local environment operation writes the variable into the local lifecycle", async () => {
  const result = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const generated = result.value.find(
    (candidate) => candidate.caseId === "weather-ts-openai-local-teams",
  );
  const step = generated.plan.steps.find((candidate) =>
    candidate.step_id.startsWith("step_setLocalEnvironmentVariable_"),
  );

  assert.equal(step.agent, "script");
  assert.equal(step.tool, "python");
  assert.deepEqual(step.parameters, {
    path: "components/workspace/update-workspace-config.py",
    args: [
      "local-env",
      "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
      "OPENAI_BASE_URL",
      "${{env:AZURE_OPENAI_ENDPOINT}}/openai/v1",
    ],
    show_script: true,
  });
  assert.equal(step.description.includes("m365agents.local.yml"), true);
});

test("VCB-224: verify the project environment on disk instead of reading a terminal screenshot", async (t) => {
  const result = await compileFixture(
    "feature-da-no-action-add-action.yml",
    (source) => source,
  );
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  const plan = result.value.find(
    ({ caseId }) => caseId === "feature-da-no-action-entra-auth-remote-preview",
  ).plan;
  const mutation = plan.steps.filter((s) =>
    s.tags?.includes("operation:project-environment"),
  );
  assert.equal(mutation.length, 1);
  const [step] = mutation;
  assert.equal(step.agent, "script");
  assert.equal(step.tool, "python");
  assert.equal(step.continue_on_error, "false");
  assert.equal(step.parameters.show_script, true);
  assert.deepEqual(step.parameters.args, [
    "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
    "AGENT_SCOPE",
    "personal",
  ]);
  const project = await fs.mkdtemp(
    path.join(os.tmpdir(), "vscuse-project-env-"),
  );
  t.after(() => fs.rm(project, { recursive: true, force: true }));
  const envFile = path.join(project, "env", ".env.dev");
  await fs.mkdir(path.dirname(envFile));
  const run = (value) =>
    require("node:child_process").spawnSync(
      process.platform === "win32" ? "python" : "python3",
      [
        path.join(casesDirectory, "..", step.parameters.path),
        project,
        step.parameters.args[1],
        value,
      ],
      { encoding: "utf8" },
    );
  assert.notEqual(
    run("personal").status,
    0,
    "missing file must not be created",
  );
  const valid = "OTHER=one\nAGENT_SCOPE=shared\n# keep me\n";
  await fs.writeFile(envFile, valid);
  const applied = run(step.parameters.args[2]);
  assert.equal(applied.status, 0, applied.stderr);
  assert.equal(
    await fs.readFile(envFile, "utf8"),
    valid.replace("=shared", "='personal'"),
  );
  for (const [before, value] of [
    ["OTHER=one\n", "personal"],
    [valid + "AGENT_SCOPE=two\n", "personal"],
    [valid, "sensitive-canary\nEXTRA=x"],
  ]) {
    await fs.writeFile(envFile, before);
    const invalid = run(value);
    assert.notEqual(invalid.status, 0);
    assert.doesNotMatch(
      invalid.stdout + invalid.stderr,
      /sensitive-canary|VSCUSE_PROJECT_ENVIRONMENT_UPDATED/,
    );
    assert.equal(await fs.readFile(envFile, "utf8"), before);
  }
});

test("VCB-107: local user environment values update the fixed project file", async () => {
  const sourceText = `version: 1
cases:
  - id: local-user-environment
    scenarioId: VCB-107
    workItemIds: [1001]
    steps: [scaffold, check, set-api-key]
steps:
  scaffold:
    type: scaffold
    with:
      template: da/api-plugin-from-scratch-bearer
      answers:
        - question: apiAuth
          value: api-key
        - question: appName
          type: text
          value: "\${{var:app_name:vscuse_app_#####}}"
  check:
    type: checks
    with:
      - type: file
        path: env/.env.local.user
        expect:
          exists: true
  set-api-key:
    type: localUserEnvironment
    with:
      SECRET_API_KEY: "\${{var:app_name}}-api-key"
`;
  const result = await compileCaseBundle({
    compileStep: createSemanticStepCompiler(),
    sourcePath: "cases/local-user-environment.yml",
    sourceText,
  });

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const mutation = result.value[0].plan.steps.filter((candidate) =>
    candidate.step_id.startsWith("step_setLocalUserEnvironmentVariable_"),
  );
  const command = mutation.find((step) => step.tool === "type_text");
  const encodedScript = command.parameters.text.match(
    /base64\.b64decode\("([^"]+)"\)/,
  )?.[1];
  assert.equal(typeof encodedScript, "string");
  const mutationScript = Buffer.from(encodedScript, "base64").toString("utf8");
  assert.equal(mutationScript.includes('/ "env" / ".env.local.user"'), true);
  assert.equal(mutationScript.includes("if len(matches) != 1:"), true);
  assert.equal(
    mutation.some((step) => step.description.includes("SECRET_API_KEY")),
    true,
  );
  assert.equal(
    mutation.some((step) => step.description.includes("api-key")),
    false,
  );

  const unsafe = await compileCaseBundle({
    compileStep: createSemanticStepCompiler(),
    sourcePath: "cases/local-user-environment.yml",
    sourceText: sourceText.replace(
      'SECRET_API_KEY: "${{var:app_name}}-api-key"',
      'SECRET_API_KEY: "$(id)"',
    ),
  });
  assert.equal(unsafe.ok, false);
  assert.equal(
    unsafe.diagnostics[0].code,
    "VCB_LOCAL_USER_ENVIRONMENT_INPUT_INVALID",
  );
});

test("VCB-127: local user environment uses a verified terminal mutation", async () => {
  const result = await compileFixture(
    "da-api-plugin-from-scratch-bearer.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const generated = result.value.find(
    (candidate) =>
      candidate.caseId ===
      "da-api-plugin-from-scratch-api-key-js-local-copilot",
  );
  const mutation = generated.plan.steps.filter((step) =>
    step.step_id.startsWith("step_setLocalUserEnvironmentVariable_"),
  );
  assert.deepEqual(
    mutation.map((step) => [step.agent, step.tool]),
    [
      ["interaction", "keyboard_shortcut"],
      ["assertion", ""],
      ["interaction", "type_text"],
      ["interaction", "key_press"],
      ["interaction", "type_text"],
      ["interaction", "key_press"],
      ["assertion", ""],
      ["interaction", "keyboard_shortcut"],
      ["assertion", ""],
    ],
  );
  assert.equal(
    mutation.some((step) => step.agent === "code"),
    false,
  );
  const command = mutation.find(
    (step) =>
      step.tool === "type_text" && step.parameters.text.includes("read -rs"),
  );
  assert.equal(command.parameters.text.includes("SECRET_API_KEY"), true);
  assert.equal(command.parameters.text.includes("-api-key"), false);
  assert.equal(
    command.parameters.text.includes(
      "printf '\\nVSCUSE_LOCAL_USER_ENVIRONMENT_%s\\n' UPDATED",
    ),
    true,
  );
  const hiddenValue = mutation.find(
    (step) =>
      step.tool === "type_text" &&
      step.parameters.text === "${{var:app_name}}-api-key",
  );
  assert.equal(hiddenValue.description.includes("api-key"), false);
  assert.equal(
    mutation.some((step) =>
      step.description.includes("VSCUSE_LOCAL_USER_ENVIRONMENT_UPDATED"),
    ),
    true,
  );
  assert.equal(
    mutation.some((step) => step.description.includes("proving")),
    false,
  );
});

test("VCB-203: remote Python Search clears notifications before verifying user environment writes", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-azure-ai-search.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const generated = result.value.find(
    (candidate) =>
      candidate.caseId === "rag-azure-ai-search-py-azure-openai-remote-teams",
  );
  const steps = generated.plan.steps;
  const assertions = steps.filter((step) =>
    step.step_id.startsWith("step_setUserEnvironmentVariable_assertUpdated_"),
  );
  assert.equal(assertions.length, 3);
  for (const assertion of assertions) {
    const index = steps.indexOf(assertion);
    const clearing = steps.slice(index - 5, index);
    assert.equal(
      steps[index - 6].step_id.startsWith(
        "step_setUserEnvironmentVariable_submitValue_",
      ),
      true,
    );
    assert.deepEqual(
      clearing.map((step) => step.tool),
      ["key_press", "", "type_text", "", "key_press"],
    );
    assert.equal(clearing[0].parameters.key, "f1");
    assert.equal(
      clearing[1].description.includes("Command Palette is visible"),
      true,
    );
    assert.equal(
      clearing[2].parameters.text,
      "Notifications: Clear All Notifications",
    );
    assert.equal(clearing[3].description.includes("highlighted command"), true);
    assert.equal(clearing[4].parameters.key, "enter");
    assert.deepEqual(assertion.depends_on, [clearing[4].step_id]);
    assert.equal(
      assertion.description.includes(
        "VSCUSE_USER_ENVIRONMENT_UPDATED on a standalone line",
      ),
      true,
    );
    assert.equal(
      steps[index + 1].step_id.startsWith(
        "step_setUserEnvironmentVariable_closeTerminal_",
      ),
      true,
    );
  }
});

test("VCB-155: user environment targets dev and playground with closed shell-safe inputs", async () => {
  const validBlock = `      target: dev
      variables:
        SECRET_API_KEY: "\${{var:app_name}}-api-key"
        SECOND_SECRET: "alpha-value"
`;
  const sourceText = `version: 1
cases:
  - id: user-environment
    scenarioId: VCB-142
    workItemIds: [142]
    steps: [scaffold, check, set-user-environment]
steps:
  scaffold:
    type: scaffold
    with:
      template: da/api-plugin-from-scratch-bearer
      answers:
        - question: apiAuth
          value: api-key
        - question: appName
          type: text
          value: "\${{var:app_name:vscuse_app_#####}}"
  check:
    type: checks
    with:
      - type: file
        path: env/.env.dev.user
        expect:
          exists: true
  set-user-environment:
    type: userEnvironment
    with:
${validBlock}`;
  const compile = (target) =>
    compileCaseBundle({
      compileStep: createSemanticStepCompiler(),
      sourcePath: "cases/user-environment.yml",
      sourceText: sourceText.replace("target: dev", `target: ${target}`),
    });

  for (const [target, fileName] of [
    ["dev", ".env.dev.user"],
    ["playground", ".env.playground.user"],
  ]) {
    const result = await compile(target);
    assert.equal(
      result.ok,
      true,
      `${target}: ${result.diagnostics?.[0]?.code}`,
    );
    const mutation = result.value[0].plan.steps.filter((step) =>
      step.step_id.startsWith("step_setUserEnvironmentVariable_"),
    );
    assert.notEqual(mutation.length, 0, target);
    const command = mutation.find(
      (step) =>
        step.tool === "type_text" && step.parameters.text.includes("read -rs"),
    );
    assert.equal(
      command.parameters.text.includes(`TARGET_KEY="${target}"`),
      true,
    );
    const encodedScript = command.parameters.text.match(
      /base64\.b64decode\("([^"]+)"\)/,
    )?.[1];
    assert.equal(typeof encodedScript, "string");
    const mutationScript = Buffer.from(encodedScript, "base64").toString(
      "utf8",
    );
    assert.equal(
      mutationScript.includes(
        `"${target}": project_dir / "env" / "${fileName}"`,
      ),
      true,
    );
    assert.equal(mutationScript.includes("touch(exist_ok=True)"), true);
    assert.equal(mutationScript.includes("if written != [expected]:"), true);
    assert.equal(
      mutation.some((step) => step.description.includes("alpha-value")),
      false,
    );
  }

  for (const [label, replacement] of [
    [
      "unknown target",
      `      target: prod
      variables:
        SECRET_API_KEY: "\${{var:app_name}}-api-key"
        SECOND_SECRET: "alpha-value"
`,
    ],
    [
      "extra field",
      `      target: dev
      path: env/.env.dev.user
      variables:
        SECRET_API_KEY: "\${{var:app_name}}-api-key"
        SECOND_SECRET: "alpha-value"
`,
    ],
    [
      "empty variables",
      `      target: dev
      variables: {}
`,
    ],
    [
      "invalid variable name",
      `      target: dev
      variables:
        not_safe: "alpha-value"
`,
    ],
    [
      "unsafe value",
      `      target: dev
      variables:
        SECRET_API_KEY: "$(id)"
`,
    ],
  ]) {
    const invalid = await compileCaseBundle({
      compileStep: createSemanticStepCompiler(),
      sourcePath: "cases/user-environment.yml",
      sourceText: sourceText.replace(validBlock, replacement),
    });
    assert.equal(invalid.ok, false, label);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_USER_ENVIRONMENT_INPUT_INVALID",
      label,
    );
  }
});

test("VCB-237: TypeSpec OAuth writes and checks the escaped registration placeholder", async (t) => {
  const result = await compileFixture("da-typespec-oauth.yml", (text) => text);
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  const project = await fs.mkdtemp(path.join(os.tmpdir(), "vscuse-tsp-"));
  t.after(() => fs.rm(project, { recursive: true, force: true }));
  const main = path.join(project, "src", "agent", "main.tsp");
  await fs.mkdir(path.dirname(main), { recursive: true });
  const reference = '@authReferenceId("\\${{OAUTH2_CONFIGURATION_ID}}")';
  for (const { caseId, plan } of result.value) {
    const command = plan.steps.find((step) =>
      step.step_id.startsWith(
        "step_configureTypeSpecGitHubOAuthAction_typeCommand_",
      ),
    );
    const encoded = command.parameters.text.match(/b64decode\("([^"]+)"\)/)[1];
    const run = require("node:child_process").spawnSync(
      process.platform === "win32" ? "python" : "python3",
      [
        "-c",
        `from unittest.mock import patch
import sys
with patch("urllib.request.urlopen") as source:
    source.return_value.read.return_value = b'// github-agent0507\\nmodel oauth is OAuth2Auth<Params>;'
    exec(sys.stdin.read())`,
      ],
      {
        input: Buffer.from(encoded, "base64"),
        encoding: "utf8",
        env: { ...process.env, PROJECT_DIR: project },
      },
    );
    assert.equal(run.status, 0, run.stderr);
    const source = (await fs.readFile(main, "utf8")).replaceAll("\r\n", "\n");
    const check = readFileAssertions(plan).find(
      (entry) => entry.path === "src/agent/main.tsp" && entry.contains.length,
    );
    if (caseId === "da-typespec-oauth-with-reference-id") {
      assert.ok(source.includes(`${reference}\nmodel oauth is OAuth2Auth<`));
      assert.ok(check.contains.includes(reference));
    } else {
      assert.ok(!source.includes("@authReferenceId"));
      assert.ok(check.notContains.includes("@authReferenceId"));
    }
  }
});

test("VCB-123: TypeSpec GitHub issues action uses a deterministic terminal mutation", async () => {
  const sourceText = `version: 1
cases:
  - id: typespec-github-issues
    scenarioId: VCB-123
    workItemIds: [123]
    steps: [scaffold, check, configure-action]
steps:
  scaffold:
    type: scaffold
    with:
      template: da/typespec
      answers:
        - question: daTemplate
          value: typespec
        - question: appName
          type: text
          value: "\${{var:app_name:vscuse_app_#####}}"
  check:
    type: checks
    with:
      - type: file
        path: src/agent/main.tsp
        expect:
          exists: true
  configure-action:
    type: configureTypeSpecAction
    with:
      action: github-issues
`;
  const result = await compileCaseBundle({
    compileStep: createSemanticStepCompiler(),
    sourcePath: "cases/da-typespec-with-action.yml",
    sourceText,
  });

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const plan = result.value[0].plan;
  assert.equal(
    plan.steps.some((step) =>
      step.description.includes(
        "Start with TypeSpec for Microsoft 365 Copilot",
      ),
    ),
    true,
  );
  const mutation = plan.steps.filter((step) =>
    step.step_id.startsWith("step_configureTypeSpecGitHubIssuesAction_"),
  );
  assert.deepEqual(
    mutation.map((step) => [step.agent, step.tool]),
    [
      ["interaction", "keyboard_shortcut"],
      ["assertion", ""],
      ["interaction", "type_text"],
      ["interaction", "key_press"],
      ["assertion", ""],
      ["interaction", "keyboard_shortcut"],
      ["assertion", ""],
    ],
  );
  assert.equal(
    mutation.some((step) => step.agent === "code"),
    false,
  );
  const command = mutation.find((step) => step.tool === "type_text");
  assert.equal(
    command.parameters.text.includes(
      "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
    ),
    true,
  );
  assert.equal(command.parameters.text.includes("src/agent/main.tsp"), false);
  assert.equal(command.parameters.text.includes("range(16"), false);
  assert.equal(
    command.parameters.text.includes("VSCUSE_TYPESPEC_ACTION_CONFIGURED"),
    false,
  );
  assert.equal(
    command.parameters.text.includes(
      "printf '\\nVSCUSE_TYPESPEC_ACTION_%s\\n' CONFIGURED",
    ),
    true,
  );
  const markerAssertion = mutation.find(
    (step) =>
      step.agent === "assertion" &&
      step.description.includes("VSCUSE_TYPESPEC_ACTION_CONFIGURED"),
  );
  assert.equal(
    markerAssertion.description,
    "@assertion the VS Code integrated terminal visibly displays the complete text VSCUSE_TYPESPEC_ACTION_CONFIGURED.",
  );

  for (const invalidInput of [
    "action: unknown",
    "action: github-issues\n      path: other.tsp",
  ]) {
    const invalid = await compileCaseBundle({
      compileStep: createSemanticStepCompiler(),
      sourcePath: "cases/da-typespec-with-action.yml",
      sourceText: sourceText.replace("action: github-issues", invalidInput),
    });
    assert.equal(invalid.ok, false);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_TYPESPEC_ACTION_INPUT_INVALID",
    );
  }
});

test("VCB-202: both TypeSpec action remote previews require a valid response", async () => {
  const result = await compileFixture(
    "da-typespec-with-action.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const generated of result.value) {
    assert.equal(
      generated.plan.steps.at(-1).description,
      "@assertion agent has valid response.",
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_assertChatNotContains_"),
      ),
      false,
    );
    assert.equal(
      generated.plan.steps.at(-2).step_id.startsWith("step_assertChatReplied_"),
      true,
    );
  }
});

test("VCB-202: valid-response-only checks imply completion and reject non-true values", async () => {
  const result = await compileFixture(
    "da-typespec-with-action.yml",
    (sourceText) =>
      sourceText.replace(
        "replied: true\n          validResponse: true",
        "validResponse: true",
      ),
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  assert.equal(
    result.value[0].plan.steps
      .at(-2)
      .step_id.startsWith("step_assertChatReplied_"),
    true,
  );
  for (const value of ["false", '"true"', "1", "null", "[]", "{}"]) {
    const invalid = await compileFixture(
      "da-typespec-with-action.yml",
      (sourceText) =>
        sourceText.replace("validResponse: true", `validResponse: ${value}`),
    );
    assert.equal(invalid.ok, false, value);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_CHECK_ASSERTION_INVALID",
      value,
    );
  }
});

test("VCB-124: TypeSpec single environment skips the provision picker", async () => {
  const result = await compileFixture(
    "da-typespec-with-action.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const descriptions = result.value[0].plan.steps.map(
    (step) => step.description,
  );
  assert.equal(
    descriptions.includes(
      "@assertion the active prompt titled Select an environment is visible and the option dev is selectable.",
    ),
    false,
  );
  assert.equal(
    descriptions.includes("Click the dev option in the active prompt."),
    false,
  );
  assert.equal(
    descriptions.includes(
      "@assertion a visible Visual Studio Code notification contains the literal text provision stage executed successfully. A notification with different text, including an in-progress notification, does not satisfy this assertion.",
    ),
    true,
  );
});

test("VCB-129: TypeSpec action configuration clears notifications before opening its terminal", async () => {
  const result = await compileFixture(
    "da-typespec-with-action.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const steps = result.value[0].plan.steps;
  const terminalIndex = steps.findIndex((step) =>
    step.step_id.startsWith(
      "step_configureTypeSpecGitHubIssuesAction_openTerminal_",
    ),
  );
  assert.notEqual(terminalIndex, -1);
  assert.deepEqual(
    steps
      .slice(terminalIndex - 5, terminalIndex)
      .map((step) => [step.agent, step.tool]),
    [
      ["interaction", "key_press"],
      ["assertion", ""],
      ["interaction", "type_text"],
      ["assertion", ""],
      ["interaction", "key_press"],
    ],
  );
  assert.equal(
    steps[terminalIndex - 3].parameters.text,
    "Notifications: Clear All Notifications",
  );
  assert.deepEqual(steps[terminalIndex].depends_on, [
    steps[terminalIndex - 1].step_id,
  ]);
});

test("VCB-88: a local environment step names its variable and verifies its own write", async () => {
  const result = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const generated = result.value.find(
    (candidate) => candidate.caseId === "weather-ts-openai-local-teams",
  );
  const step = generated.plan.steps.find((candidate) =>
    candidate.step_id.startsWith("step_setLocalEnvironmentVariable_"),
  );

  assert.equal(step.description.includes("OPENAI_BASE_URL"), true);
  const helperSource = await fs.readFile(
    path.join(componentsDirectory, "..", step.parameters.path),
    "utf8",
  );
  assert.equal(
    helperSource.includes(
      'if not value:\n        raise AssertionError("The variable value resolved to nothing")',
    ),
    true,
  );
  assert.equal(
    helperSource.includes('if written != [indent + name + ": " + value]:'),
    true,
  );
});

test("VCB-76: a shell-unsafe local environment value fails the compilation", async () => {
  const result = await compileFixture("weather-agent.yml", (sourceText) =>
    sourceText.replace(
      'OPENAI_BASE_URL: "${{env:AZURE_OPENAI_ENDPOINT}}/openai/v1"',
      'OPENAI_BASE_URL: "$(id)"',
    ),
  );

  assert.equal(result.ok, false);
  assert.equal(
    result.diagnostics[0].code,
    "VCB_LOCAL_ENVIRONMENT_INPUT_INVALID",
  );
});

test("VCB-77: an Azure lifecycle waits longer for its notification than a local operation", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plan = result.value.find(
    (generated) =>
      generated.caseId === "basic-cea-py-azure-openai-remote-teams",
  ).plan;
  const timeoutOf = (text) => {
    const step = plan.steps.find(
      (candidate) =>
        candidate.tags.includes("component:notifications") &&
        candidate.description.includes(text),
    );
    assert.notEqual(step, undefined);
    return step.tags.find((tag) => tag.startsWith("step_retry_timeout: "));
  };
  assert.equal(
    timeoutOf("provision stage executed successfully"),
    "step_retry_timeout: 900",
  );
  assert.equal(
    timeoutOf("actions in deploy stage executed successfully"),
    "step_retry_timeout: 900",
  );
  assert.equal(
    timeoutOf("The following environment is selected:"),
    "step_retry_timeout: 300",
  );
});

test("VCB-253: Deploy waits for its current operation before remote preview, not a provision success", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const language of ["ts", "js", "py"]) {
    for (const provider of ["foundry", "azure-openai"]) {
      const caseId = `basic-cea-${language}-${provider}-remote-teams`;
      const generated = result.value.find((entry) => entry.caseId === caseId);
      assert.notEqual(generated, undefined, caseId);
      const steps = generated.plan.steps;
      const completionIndex = steps.findIndex(
        (step) =>
          step.tags.includes("assertion:lifecycle-completed") &&
          step.description.includes(
            "actions in deploy stage executed successfully",
          ),
      );
      assert.notEqual(completionIndex, -1, caseId);
      const completion = steps[completionIndex];
      assert.ok(completion.description.includes("no active Deploy progress"));
      assert.ok(completion.description.includes("no failure or cancellation"));
      assert.ok(completion.description.includes("older success"));
      assert.ok(completion.tags.includes("step_retry_timeout: 900"));
      assert.equal(completion.continue_on_error, "false");
      const previewIndex = steps.findIndex(
        (step) => step.parameters?.text === "Debug: Select and Start Debugging",
      );
      assert.ok(previewIndex > completionIndex, caseId);
      assert.equal(
        steps.some(
          (step) =>
            step.step_id.startsWith("step_assertNotificationContains_") &&
            step.description.includes(
              "actions in deploy stage executed successfully",
            ),
        ),
        false,
        caseId,
      );
    }
  }
});

test("VCB-255: Deploy requires fresh log completion before visual success and preview", async () => {
  const result = await compileFixture(
    "non-sso-tab.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const steps = result.value.find(
    ({ caseId }) => caseId === "tab-ts-remote-teams",
  ).plan.steps;
  const capture = steps.findIndex((step) =>
    step.tags.includes("action:checkpoint-deploy-log"),
  );
  const command = steps.findIndex(
    (step) => step.parameters?.text === "Microsoft 365 Agents: Deploy",
  );
  const wait = steps.findIndex((step) =>
    step.tags.includes("action:verify-deploy-log"),
  );
  const visual = steps.findIndex(
    (step) =>
      step.tags.includes("assertion:lifecycle-completed") &&
      step.description.includes(
        "actions in deploy stage executed successfully",
      ),
  );
  assert.ok(capture >= 0 && capture < command);
  assert.ok(command < wait && wait < visual);
  for (const [index, phase] of [
    [capture, "capture"],
    [wait, "wait"],
  ]) {
    assert.equal(steps[index].agent, "script");
    assert.equal(steps[index].tool, "python");
    assert.equal(
      steps[index].parameters.path,
      "components/notifications/verify-deploy-completion.py",
    );
    assert.deepEqual(steps[index].parameters.args, [
      "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
      phase,
    ]);
    assert.equal(steps[index].continue_on_error, "false");
    assert.equal(steps[index].retry_count, 0);
    assert.ok(steps[index].tags.includes("step_retry_timeout:0"));
  }
  assert.ok(steps[wait].timeout >= 900);
});

test("VCB-255: the log helper rejects stale and incomplete results and accepts only fresh Deploy success", () => {
  const helper = path.join(
    componentsDirectory,
    "notifications",
    "verify-deploy-completion.py",
  );
  const program = `
import importlib.util, pathlib, tempfile
spec = importlib.util.spec_from_file_location("deploy_completion", ${JSON.stringify(helper)})
module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(module)
with tempfile.TemporaryDirectory() as directory:
    root = pathlib.Path(directory)
    module.LOG_ROOT = root / "logs"
    module.STATE_ROOT = root / "state"
    log = module.LOG_ROOT / "vscode-userdata-project/logs/run/window1/exthost/output_logging_run/1-Microsoft 365 Agents Toolkit.log"
    log.parent.mkdir(parents=True)
    success = "Executing deploy\\nExecution summary:\\nSummary:\\n(v) Lifecycle stage deploy was executed successfully.\\n"
    cases = [
        ("stale", success, "7/7 actions in provision stage executed successfully.\\n", TimeoutError),
        ("running", "", "Executing deploy\\nDeploy: [2/3] Run command\\n", TimeoutError),
        ("not-summary", "", "Executing deploy\\nLifecycle stage deploy was executed successfully.\\n", TimeoutError),
        ("failed", "", "Executing deploy\\nExecution summary:\\n(x) Lifecycle stage deploy failed.\\n", RuntimeError),
        ("fresh", "", success, None),
    ]
    for name, old, new, expected in cases:
        log.write_text(old, encoding="utf-8")
        module.capture_checkpoint(str(root))
        with log.open("a", encoding="utf-8") as stream:
            stream.write(new)
        try:
            module.wait_for_completion(str(root), timeout=0)
        except (TimeoutError, RuntimeError) as error:
            assert expected is not None and isinstance(error, expected), (name, error)
        else:
            assert expected is None, name
    other = module.LOG_ROOT / "vscode-userdata-project/logs/run/window2/exthost/output_logging_run/1-Microsoft 365 Agents Toolkit.log"
    other.parent.mkdir(parents=True)
    log.write_text("", encoding="utf-8")
    other.write_text("", encoding="utf-8")
    module.capture_checkpoint(str(root))
    log.write_text("Executing deploy\\n", encoding="utf-8")
    other.write_text("Execution summary:\\n(v) Lifecycle stage deploy was executed successfully.\\n", encoding="utf-8")
    try:
        module.wait_for_completion(str(root), timeout=0)
    except TimeoutError:
        pass
    else:
        raise AssertionError("Start and success must belong to the same log")
    log.write_text(success, encoding="utf-8")
    module.capture_checkpoint(str(root))
    log.write_text("", encoding="utf-8")
    try:
        module.wait_for_completion(str(root), timeout=0)
    except RuntimeError:
        pass
    else:
        raise AssertionError("A truncated log must fail, not replay old success")
    module.capture_checkpoint(str(root))
    with log.open("a", encoding="utf-8") as stream:
        stream.write("Executing deploy\\n")
    ticks = iter([0.0, 899.0, 900.0])
    slept = []
    module.time.monotonic = lambda: next(ticks)
    module.time.sleep = lambda seconds: slept.append(seconds)
    try:
        module.wait_for_completion(str(root))
    except TimeoutError:
        assert slept == [1], slept
    else:
        raise AssertionError("The default deadline must expire at 900 seconds")
`;
  const result = require("node:child_process").spawnSync(
    process.platform === "win32" ? "python" : "python3",
    ["-B", "-c", program],
    { encoding: "utf8", timeout: 20000 },
  );
  assert.equal(result.status, 0, `${result.stdout}\n${result.stderr}`);
});

test("VCB-78: a Chrome target signs the launched browser in before asserting readiness", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  for (const caseId of [
    "basic-cea-py-azure-openai-local-teams",
    "basic-cea-py-azure-openai-remote-teams",
  ]) {
    const plan = result.value.find(
      (generated) => generated.caseId === caseId,
    ).plan;
    const launchIndex = plan.steps.findIndex(
      (step) =>
        step.tool === "key_press" &&
        step.step_id.startsWith("step_filterOption_confirm_"),
    );
    const passwordIndex = plan.steps.findIndex((step) =>
      step.step_id.startsWith("step_browserM365PasswordSignIn_enterPassword_"),
    );
    const readyIndex = plan.steps.findIndex((step) =>
      step.step_id.startsWith("step_assertReady_assertReady_"),
    );
    assert.notEqual(passwordIndex, -1, caseId);
    assert.equal(launchIndex < passwordIndex, true, caseId);
    assert.equal(passwordIndex < readyIndex, true, caseId);
  }
});

test("VCB-79: the password prompt is focused before the password is typed", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plan = result.value.find(
    (generated) => generated.caseId === "basic-cea-py-azure-openai-local-teams",
  ).plan;
  const focusIndex = plan.steps.findIndex((step) =>
    step.step_id.startsWith("step_browserM365PasswordSignIn_focusPassword_"),
  );
  const passwordIndex = plan.steps.findIndex((step) =>
    step.step_id.startsWith("step_browserM365PasswordSignIn_enterPassword_"),
  );

  assert.notEqual(focusIndex, -1);
  assert.equal(plan.steps[focusIndex].tool, "click");
  assert.equal(focusIndex < passwordIndex, true);
});

test("VCB-80: a lifecycle operation clears the notification center before it starts", async () => {
  const result = await compileFixture(
    "basic-custom-engine-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const plan = result.value.find(
    (generated) =>
      generated.caseId === "basic-cea-py-azure-openai-remote-teams",
  ).plan;
  const commands = plan.steps
    .filter((step) => step.step_id.startsWith("step_executeCommand_filter_"))
    .map((step) => step.parameters.text);

  for (const title of [
    "Microsoft 365 Agents: Provision",
    "Microsoft 365 Agents: Deploy",
  ]) {
    const index = commands.indexOf(title);
    assert.notEqual(index, -1, title);
    assert.deepEqual(commands.slice(index - 2, index), [
      "Notifications: Clear All Notifications",
      "Notifications: Show Notifications",
    ]);
  }
});

test("VCB-74: the remote Copilot target requires provision and deploy", async () => {
  const result = await compileFixture("weather-agent.yml", (sourceText) =>
    sourceText.replace(
      "        deploy,\n        f5-copilot-remote,",
      "        f5-copilot-remote,",
    ),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_TARGET_PREREQUISITE");
});

test("VCB-26: an already-ready Copilot target makes its open emit no step", async () => {
  const result = await compileFixture(
    "da-no-action.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  assert.equal(
    result.value[0].plan.steps.filter(
      (step) =>
        step.description ===
        "@assertion Microsoft 365 Copilot shows an agent's chat open in the main section with a visible message input.",
    ).length,
    1,
  );
});

test("semantic adapter requires an immediate post-scaffold file check", async () => {
  const result = await compileFixture("da-no-action.yml", (sourceText) =>
    sourceText.replace("        check-da-no-action,\n", ""),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_OPERATION_ORDER");
});

test("VCB-141: file checks preserve compiler-owned script semantics", async () => {
  const result = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const fileChecks = result.value[0].plan.steps.filter((step) =>
    step.tags.includes("assertion:file"),
  );
  assert.notEqual(fileChecks.length, 0);
  for (const step of fileChecks) {
    assert.equal(step.agent, "script");
    assert.equal(step.tool, "python");
    assert.equal(
      step.parameters.path,
      "components/checks/verify-workspace-files.py",
    );
    assert.equal(
      step.parameters.args[0],
      "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
    );
    assert.equal(step.parameters.args[1], "--path");
    assert.equal(
      step.parameters.args[3] === "--exists" ||
        step.parameters.args[3] === "--absent",
      true,
    );
    assert.deepEqual(step.parameters.args.slice(-2), ["--wait-seconds", "120"]);
    assert.equal(step.parameters.show_script, true);
    assert.equal(
      step.description,
      "Verify project-relative workspace file assertions in the generated project without logging file contents.",
    );
  }
});

test("VCB-43: Copilot readiness requires an open agent chat", async () => {
  const readySubject = (result) =>
    result.value[0].plan.steps
      .map((step) => step.description)
      .find((description) => description.includes("agent's chat open"));
  const suffixed = await compileFixture(
    "da-no-action.yml",
    (sourceText) => sourceText,
  );
  const unsuffixed = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) => sourceText,
  );

  assert.equal(suffixed.ok, true);
  assert.equal(unsuffixed.ok, true);
  assert.equal(
    readySubject(suffixed),
    "@assertion Microsoft 365 Copilot shows an agent's chat open in the main section with a visible message input.",
  );
  assert.equal(readySubject(unsuffixed), readySubject(suffixed));
  assert.doesNotMatch(readySubject(suffixed), /\$\{\{var:app_name\}\}/);
});

test("VCB-143: Copilot readiness does not require an Agents list selection", async () => {
  const result = await compileFixture(
    "da-no-action.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const readiness = result.value[0].plan.steps.find(
    (step) =>
      step.tags.includes("component:browser") &&
      step.tags.includes("action:assert-ready"),
  );
  assert.equal(
    readiness?.description,
    "@assertion Microsoft 365 Copilot shows an agent's chat open in the main section with a visible message input.",
  );
  assert.doesNotMatch(readiness?.description ?? "", /Agents list|selected/);
});

test("VCB-44: the Copilot message input is read independently of its placeholder", async () => {
  const result = await compileFixture(
    "da-no-action.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const descriptions = result.value[0].plan.steps.map(
    (step) => step.description,
  );
  // Copilot ships the previewed agent page in placeholder variants, so reading
  // either name through the placeholder names a control that is sometimes
  // absent.
  assert.equal(
    descriptions.includes(
      "@assertion the Microsoft 365 Copilot message input is visible in the open agent chat.",
    ),
    true,
  );
  assert.equal(
    descriptions.includes(
      'Click the "Message" input box in the Microsoft 365 Copilot web application.',
    ),
    true,
  );
  assert.equal(
    descriptions.some((description) =>
      description.includes("Message ${{var:app_name}}"),
    ),
    false,
  );
  assert.equal(
    descriptions.some((description) => description.includes("Message Copilot")),
    false,
  );
});

test("VCB-125: Copilot assertions do not normalize or compare the app name", async () => {
  const result = await compileFixture(
    "da-no-action.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const descriptions = result.value[0].plan.steps.map(
    (step) => step.description,
  );
  assert.equal(
    descriptions.includes(
      "@assertion Microsoft 365 Copilot shows an agent's chat open in the main section with a visible message input.",
    ),
    true,
  );
  assert.equal(
    descriptions.includes(
      "@assertion the Microsoft 365 Copilot message input is visible in the open agent chat.",
    ),
    true,
  );
  assert.equal(
    descriptions.some((description) =>
      description.includes("${{var:app_name}}"),
    ),
    false,
  );
});

test("VCB-45: scaffolding ends by waiting for the reopened project window", async () => {
  const result = await compileFixture(
    "da-no-action.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const steps = result.value[0].plan.steps;
  const descriptions = steps.map((step) => step.description);
  const readyIndex = descriptions.indexOf(
    "@assertion the Preview README.md editor tab is open in Visual Studio Code.",
  );
  const lastScaffoldAnswerIndex = descriptions.lastIndexOf(
    "Press Enter to submit the accepted text input.",
  );
  const firstToolkitUiIndex = descriptions.indexOf(
    "@assertion the Command Palette input box reads >View: Show Microsoft 365 Agents Toolkit and the highlighted command listed under it is titled View: Show Microsoft 365 Agents Toolkit.",
  );

  // The reopened window has to activate the toolkit again before any later
  // operation can address a command or view the toolkit contributes.
  assert.equal(readyIndex > lastScaffoldAnswerIndex, true);
  assert.equal(readyIndex < firstToolkitUiIndex, true);
});

test("VCB-46: a login after another login signs in from the account picker", async () => {
  const withBothAccounts = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );
  const withOneAccount = await compileFixture(
    "da-no-action.yml",
    (sourceText) => sourceText,
  );

  assert.equal(withBothAccounts.ok, true);
  assert.equal(withOneAccount.ok, true);
  const pickerStepId = /^step_signInM365FromPicker_useAnotherAccount_/;
  const signInStepId = /^step_signIn(M365|Azure)_assertOption_/;

  // Azure signs in first from a signed-out browser, so only the Microsoft 365
  // sign-in that follows it meets the account picker.
  const bothSteps = withBothAccounts.value[0].plan.steps;
  assert.equal(
    bothSteps.filter((step) => signInStepId.test(step.step_id)).length,
    1,
  );
  assert.equal(
    bothSteps.filter((step) => pickerStepId.test(step.step_id)).length,
    1,
  );

  // A case with a single login starts from the signed-out browser the profile
  // guarantees, so it keeps the account-input recording.
  const oneSteps = withOneAccount.value[0].plan.steps;
  assert.equal(
    oneSteps.filter((step) => signInStepId.test(step.step_id)).length,
    1,
  );
  assert.equal(
    oneSteps.some((step) => pickerStepId.test(step.step_id)),
    false,
  );
});

test("VCB-46: an account with no account-picker recording fails to compile", async () => {
  const result = await compileFixture("weather-agent.yml", (sourceText) =>
    sourceText
      .replace(
        "        login-azure,\n        login-m365,",
        "        login-m365,\n        login-azure,",
      )
      .replace(
        "        login-azure,\n        login-m365,",
        "        login-m365,\n        login-azure,",
      ),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_ACCOUNT_PICKER_UNSUPPORTED");
});

test("VCB-165: M365 login clicks resolve live targets and guard credential entry", async () => {
  for (const [fileName, component, clicks] of [
    [
      "da-no-action.yml",
      "signInM365",
      [["focusAccount", { button: "left", x: 369, y: 350 }]],
    ],
    [
      "weather-agent.yml",
      "signInM365FromPicker",
      [["useAnotherAccount", { button: "left", x: 447, y: 487 }]],
    ],
  ]) {
    const result = await compileFixture(fileName, (sourceText) => sourceText);
    assert.equal(result.ok, true);
    const steps = result.value[0].plan.steps;
    for (const [action, recordedParameters] of clicks) {
      const clickIndex = steps.findIndex((step) =>
        step.step_id.startsWith(`step_${component}_${action}_`),
      );
      assert.equal(clickIndex >= 0, true, `${component}: ${action}`);
      const click = steps[clickIndex];
      const guard = steps[clickIndex - 1];
      assert.equal(click.tool, "click");
      assert.deepEqual(click.parameters, recordedParameters);
      assert.equal(click.tags.includes("ocr:true"), true, click.step_id);
      assert.deepEqual(click.preconditions, []);
      assert.equal(guard.agent, "assertion");
      assert.match(guard.description, /Microsoft.*(Sign in|Pick an account)/);
      assert.deepEqual(click.depends_on, [guard.step_id]);
    }
    const nextIndex = steps.findIndex((step) =>
      step.step_id.startsWith(`step_${component}_next_`),
    );
    assert.equal(nextIndex >= 0, true, `${component}: next`);
    const next = steps[nextIndex];
    const enteredGuard = steps[nextIndex - 1];
    assert.equal(next.agent, "script");
    assert.equal(next.tool, "python");
    assert.deepEqual(next.parameters.args, ["${{env:M365_ACCOUNT_NAME}}"]);
    assert.deepEqual(next.preconditions, []);
    assert.equal(next.tags.includes("ocr:true"), false, next.step_id);
    assert.equal(enteredGuard.agent, "assertion");
    assert.deepEqual(next.depends_on, [enteredGuard.step_id]);

    for (const action of ["typeAccount", "typePassword"]) {
      const entryIndex = steps.findIndex((step) =>
        step.step_id.startsWith(`step_${component}_${action}_`),
      );
      assert.equal(entryIndex >= 0, true, `${component}: ${action}`);
      const entry = steps[entryIndex];
      assert.equal(entry.tool, "type_text");
      assert.deepEqual(entry.preconditions, []);
      if (action === "typeAccount") {
        const select = steps[entryIndex - 1];
        const guard = steps[entryIndex - 2];
        assert.equal(select.tool, "keyboard_shortcut");
        assert.deepEqual(select.parameters, { keys: "ctrl+a" });
        assert.equal(guard.agent, "assertion");
        assert.match(guard.description, /input.*focused/);
        assert.deepEqual(select.depends_on, [guard.step_id]);
        assert.deepEqual(entry.depends_on, [select.step_id]);
      } else {
        const guard = steps[entryIndex - 1];
        assert.equal(guard.agent, "assertion");
        assert.match(guard.description, /input.*focused/);
        assert.deepEqual(entry.depends_on, [guard.step_id]);
      }
    }
  }
});

test("VCB-254: returning M365 login dismisses passkey autocomplete before submitting the verified account", async () => {
  const result = await compileFixture(
    "non-sso-tab.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const steps = result.value.find(
    ({ caseId }) => caseId === "tab-ts-remote-teams",
  ).plan.steps;
  const typeIndex = steps.findIndex((step) =>
    step.step_id.startsWith("step_signInM365FromPicker_typeAccount_"),
  );
  assert.notEqual(typeIndex, -1);
  const [type, dismiss, guard, next, password] = steps.slice(
    typeIndex,
    typeIndex + 5,
  );
  assert.match(dismiss.step_id, /^step_signInM365FromPicker_dismissPasskey_/);
  assert.equal(dismiss.tool, "key_press");
  assert.deepEqual(dismiss.parameters, { key: "esc" });
  assert.deepEqual(dismiss.depends_on, [type.step_id]);
  assert.equal(dismiss.continue_on_error, "false");
  assert.match(guard.description, /account input and a Next button/);
  assert.match(
    guard.description,
    /Use passkey from another device.*not visible/,
  );
  assert.deepEqual(guard.depends_on, [dismiss.step_id]);
  assert.equal(next.agent, "script");
  assert.equal(next.tool, "python");
  assert.deepEqual(next.parameters.args, ["${{env:M365_ACCOUNT_NAME}}"]);
  assert.deepEqual(next.depends_on, [guard.step_id]);
  assert.match(password.description, /password input.*visible and focused/);
  assert.deepEqual(password.depends_on, [next.step_id]);
  const standalone = result.value.find(
    ({ caseId }) => caseId === "tab-ts-local-teams",
  ).plan.steps;
  assert.equal(
    standalone.some((step) =>
      step.step_id.startsWith("step_signInM365FromPicker_dismissPasskey_"),
    ),
    false,
  );
});

test("VCB-256: promotion dismissal does not replace current-turn Copilot reply checks", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-customize.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const steps = result.value.find(
    ({ caseId }) => caseId === "rag-customize-ts-foundry-remote-copilot",
  ).plan.steps;
  const hover = steps.findIndex((step) =>
    step.tags.includes("action:clear-chat-hover"),
  );
  const reply = steps.findIndex((step) =>
    step.tags.includes("action:assert-current-turn-reply"),
  );
  assert.ok(hover >= 0 && reply > hover);
  assert.match(steps[hover].description, /Get the Copilot mobile app/);
  assert.equal(steps[hover].continue_on_error, "false");
  assert.equal(
    steps[hover].parameters.path,
    "components/browser/copilot/add-if-offered.py",
  );
  assert.ok(
    steps.some((step) => step.description.includes("Foundry access failed")),
  );
});

test("VCB-257: both M365 entry states use the scoped password-method helper", async () => {
  const result = await compileFixture(
    "non-sso-tab.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  for (const caseId of ["tab-ts-local-teams", "tab-ts-remote-teams"]) {
    const steps = result.value.find((entry) => entry.caseId === caseId).plan
      .steps;
    const nextIndex = steps.findIndex((step) =>
      /^step_signInM365(?:FromPicker)?_next_/.test(step.step_id),
    );
    assert.notEqual(nextIndex, -1, caseId);
    const next = steps[nextIndex];
    assert.equal(next.agent, "script");
    assert.equal(next.tool, "python");
    assert.equal(
      next.parameters.path,
      "components/authentication/m365/ensure-password-signin.py",
    );
    assert.deepEqual(next.parameters.args, ["${{env:M365_ACCOUNT_NAME}}"]);
    assert.equal(next.parameters.show_script, true);
    assert.equal(next.continue_on_error, "false");
    assert.ok(next.tags.includes("step_retry_timeout:0"));
    assert.deepEqual(next.depends_on, [steps[nextIndex - 1].step_id]);
    assert.match(steps[nextIndex + 1].description, /password input.*focused/);
  }
});

test("VCB-258: legacy Copilot templates retain required current-turn checks", async () => {
  const result = await compileFixture("weather-agent.yml", (source) => source);
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  const plan = result.value.find(
    (entry) => entry.caseId === "weather-ts-foundry-remote-copilot",
  ).plan;
  assert.ok(
    plan.steps.some((step) => step.tags.includes("action:clear-chat-hover")),
  );
  assert.ok(
    plan.steps.some((step) =>
      step.tags.includes("action:assert-current-turn-reply"),
    ),
  );
  assert.ok(
    plan.steps.some((step) =>
      step.description.includes("Foundry access failed"),
    ),
  );
});

test("VCB-47: every sign-in verifies the account in the ACCOUNTS section", async () => {
  const result = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true);
  const steps = result.value[0].plan.steps;
  const readySteps = steps.filter((step) =>
    /^step_signIn[A-Za-z0-9]*_assertReady_/.test(step.step_id),
  );

  // Azure and Microsoft 365 both converge on the same sidebar assertion.
  assert.equal(readySteps.length, 2);
  for (const step of readySteps) {
    assert.match(step.description, /the "ACCOUNTS" section lists/);
    assert.match(step.description, /trailing ellipsis\.$/);
    assert.equal(
      steps.some(
        (other) =>
          other.depends_on.includes(step.step_id) &&
          other.step_id.startsWith("step_signIn"),
      ),
      false,
    );
  }

  // No sign-in adapter reopens the account menu after the browser closes.
  assert.equal(
    steps.some((step) =>
      /^step_signIn[A-Za-z0-9]*_(reopenAccounts|filterAccounts|openAccounts|closeAccounts)_/.test(
        step.step_id,
      ),
    ),
    false,
  );
});

test("semantic adapter requires chat-ready state before a chat check", async () => {
  const result = await compileFixture("weather-agent.yml", (sourceText) =>
    sourceText.replace("        open-app,\n", ""),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_CHAT_ADAPTER_UNKNOWN");
});

test("semantic adapter rejects unknown nested assertion fields", async () => {
  const result = await compileFixture("weather-agent.yml", (sourceText) =>
    sourceText.replace("contains: [Seattle]", "contain: [Seattle]"),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_CHECK_FIELD_UNKNOWN");
});

test("VCB-38: a chat check without an expectation sends without asserting the reply", async () => {
  const result = await compileFixture("weather-agent.yml", (sourceText) =>
    sourceText.replace(
      "        expect:\n          replied: true\n          contains: [Seattle]\n",
      "",
    ),
  );

  assert.equal(result.ok, true);
  const descriptions = result.value[0].plan.steps.map(
    (step) => step.description,
  );
  assert.equal(
    descriptions.includes(
      "@assertion the current assistant turn is complete and contains a non-empty response.",
    ),
    false,
  );
  assert.equal(
    descriptions.filter((description) =>
      description.includes("What is the weather in Seattle?"),
    ).length > 0,
    true,
  );
});

test("VCB-38: an empty chat expectation still fails", async () => {
  const result = await compileFixture("weather-agent.yml", (sourceText) =>
    sourceText.replace(
      "        expect:\n          replied: true\n          contains: [Seattle]\n",
      "        expect: {}\n",
    ),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_CHECK_ASSERTION_INVALID");
});

test("semantic adapter requires Azure login before prompted ARM provision", async () => {
  const result = await compileFixture("weather-agent.yml", (sourceText) =>
    sourceText.replace(
      "        login-azure,\n        login-m365,\n        provision-arm,",
      "        provision-arm,\n        login-azure,\n        login-m365,",
    ),
  );

  assert.equal(result.ok, false);
  assert.equal(result.diagnostics[0].code, "VCB_PROVISION_PREREQUISITE");
});

const teamsAgentWithDataBundles = [
  ["custom-copilot-rag-customize.yml", "Customize"],
  ["custom-copilot-rag-azure-ai-search.yml", "Azure AI Search"],
  ["custom-copilot-rag-custom-api.yml", "Custom API"],
];

test("VCB-108: Teams Agent with Data cases resolve the full data source selector path", async () => {
  for (const [fileName, sourceLabel] of teamsAgentWithDataBundles) {
    const result = await compileFixture(fileName, (sourceText) => sourceText);
    assert.equal(result.ok, true, result.diagnostics?.[0]?.code);

    for (const generated of result.value) {
      const typed = generated.plan.steps
        .map((step) => step.parameters?.text)
        .filter((text) => typeof text === "string");

      assert.equal(
        typed.includes("Teams Agents and Apps"),
        true,
        generated.caseId,
      );
      assert.equal(
        typed.includes("Teams Agent with Data"),
        true,
        generated.caseId,
      );
      assert.equal(typed.includes(sourceLabel), true, generated.caseId);
      assert.equal(
        generated.plan.steps.some((step) =>
          step.description?.includes(
            "Teams Agent or App Using Microsoft Teams SDK",
          ),
        ),
        true,
        generated.caseId,
      );
      assert.equal(
        generated.plan.steps.filter((step) =>
          step.description?.includes("Teams Agent with Data"),
        ).length > 0,
        true,
        generated.caseId,
      );
    }
  }
});

test("VCB-109: the Teams Agent with Data OpenAPI document answer picks the URL item before typing it", async () => {
  const specUrl =
    "https://raw.githubusercontent.com/SLdragon/example-openapi-spec/main/real-no-auth.yaml";
  const result = await compileFixture(
    "custom-copilot-rag-custom-api.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);

  for (const generated of result.value) {
    const typed = generated.plan.steps
      .map((step) => step.parameters?.text)
      .filter((text) => typeof text === "string");
    const pickIndex = typed.indexOf("Enter OpenAPI Document URL");
    const urlIndex = typed.indexOf(specUrl);

    assert.notEqual(pickIndex, -1, generated.caseId);
    assert.notEqual(urlIndex, -1, generated.caseId);
    assert.equal(pickIndex < urlIndex, true, generated.caseId);
    assert.equal(
      generated.plan.steps.filter(
        (step) =>
          step.description ===
          "@assertion the active prompt titled OpenAPI Document is visible.",
      ).length,
      2,
      generated.caseId,
    );
  }

  const declarativeAgent = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) => sourceText,
  );
  assert.equal(
    declarativeAgent.ok,
    true,
    declarativeAgent.diagnostics?.[0]?.code,
  );
  for (const generated of declarativeAgent.value) {
    // The declarative agent answers the spec type first, so the item that opens
    // the input box belongs to that earlier prompt and the OpenAPI document
    // prompt itself stays a single input box.
    assert.equal(
      generated.plan.steps.filter(
        (step) =>
          step.description ===
          "@assertion the active prompt titled OpenAPI Document is visible.",
      ).length,
      1,
      generated.caseId,
    );
  }
});

test("VCB-110: the operation prompt names the surface the answered flow reaches", async () => {
  const teamsAgent = await compileFixture(
    "custom-copilot-rag-custom-api.yml",
    (sourceText) => sourceText,
  );
  assert.equal(teamsAgent.ok, true, teamsAgent.diagnostics?.[0]?.code);
  for (const generated of teamsAgent.value) {
    const descriptions = generated.plan.steps.map(
      (step) => step.description || "",
    );
    assert.equal(
      descriptions.some((description) =>
        description.includes("Select Operation(s) Teams Can Interact with"),
      ),
      true,
      generated.caseId,
    );
    assert.equal(
      descriptions.some((description) =>
        description.includes("Select Operation(s) Copilot Can Interact with"),
      ),
      false,
      generated.caseId,
    );
  }

  const declarativeAgent = await compileFixture(
    "da-api-plugin-from-existing-api.yml",
    (sourceText) => sourceText,
  );
  assert.equal(
    declarativeAgent.ok,
    true,
    declarativeAgent.diagnostics?.[0]?.code,
  );
  for (const generated of declarativeAgent.value) {
    const descriptions = generated.plan.steps.map(
      (step) => step.description || "",
    );
    assert.equal(
      descriptions.some((description) =>
        description.includes("Select Operation(s) Copilot Can Interact with"),
      ),
      true,
      generated.caseId,
    );
  }
});

test("VCB-111: the Teams Agent with Data bundles cover their launch matrix and supply unprompted credentials", async () => {
  const customize = await compileFixture(
    "custom-copilot-rag-customize.yml",
    (sourceText) => sourceText,
  );
  assert.equal(customize.ok, true, customize.diagnostics?.[0]?.code);
  assert.deepEqual(
    customize.value
      .filter((entry) => !entry.caseId.includes("-foundry-"))
      .map((entry) => entry.caseId)
      .sort(),
    [
      "rag-customize-js-azure-openai-local-copilot",
      "rag-customize-js-azure-openai-local-teams",
      "rag-customize-js-azure-openai-playground",
      "rag-customize-js-azure-openai-remote-copilot",
      "rag-customize-js-azure-openai-remote-teams",
      "rag-customize-js-openai-local-copilot",
      "rag-customize-js-openai-local-teams",
      "rag-customize-js-openai-remote-copilot",
      "rag-customize-js-openai-remote-teams",
      "rag-customize-py-azure-openai-local-copilot",
      "rag-customize-py-azure-openai-local-teams",
      "rag-customize-py-azure-openai-playground",
      "rag-customize-py-azure-openai-remote-copilot",
      "rag-customize-py-azure-openai-remote-teams",
      "rag-customize-py-openai-local-copilot",
      "rag-customize-py-openai-local-teams",
      "rag-customize-py-openai-remote-copilot",
      "rag-customize-py-openai-remote-teams",
      "rag-customize-ts-azure-openai-local-copilot",
      "rag-customize-ts-azure-openai-local-teams",
      "rag-customize-ts-azure-openai-playground",
      "rag-customize-ts-azure-openai-remote-copilot",
      "rag-customize-ts-azure-openai-remote-teams",
      "rag-customize-ts-openai-local-copilot",
      "rag-customize-ts-openai-local-teams",
      "rag-customize-ts-openai-remote-copilot",
      "rag-customize-ts-openai-remote-teams",
    ],
  );
  for (const generated of customize.value) {
    assert.equal(
      generated.plan.plan_metadata.tags.includes(
        "feature_flag:TEAMSFX_CEA_ENABLED=true",
      ),
      generated.caseId.endsWith("-copilot"),
      generated.caseId,
    );
  }

  const search = await compileFixture(
    "custom-copilot-rag-azure-ai-search.yml",
    (sourceText) => sourceText,
  );
  assert.equal(search.ok, true, search.diagnostics?.[0]?.code);
  assert.deepEqual(
    search.value
      .filter((entry) => !entry.caseId.includes("-foundry-"))
      .map((entry) => entry.caseId)
      .sort(),
    [
      "rag-azure-ai-search-js-azure-openai-local-teams",
      "rag-azure-ai-search-js-azure-openai-playground",
      "rag-azure-ai-search-js-azure-openai-remote-teams",
      "rag-azure-ai-search-js-openai-local-teams",
      "rag-azure-ai-search-js-openai-remote-teams",
      "rag-azure-ai-search-py-azure-openai-local-teams",
      "rag-azure-ai-search-py-azure-openai-playground",
      "rag-azure-ai-search-py-azure-openai-remote-teams",
      "rag-azure-ai-search-py-openai-local-teams",
      "rag-azure-ai-search-py-openai-remote-teams",
      "rag-azure-ai-search-ts-azure-openai-local-teams",
      "rag-azure-ai-search-ts-azure-openai-playground",
      "rag-azure-ai-search-ts-azure-openai-remote-teams",
      "rag-azure-ai-search-ts-openai-local-teams",
      "rag-azure-ai-search-ts-openai-remote-teams",
    ],
  );
  for (const generated of search.value) {
    const usesLocalEnvironment = generated.caseId.includes("-local-teams");
    const credentialNames = generated.plan.steps.flatMap((step) => {
      if (
        usesLocalEnvironment &&
        step.step_id?.startsWith("step_setLocalEnvironmentVariable_")
      ) {
        return step.parameters.args?.[2] ?? "";
      }
      if (
        !usesLocalEnvironment &&
        step.step_id?.includes("step_setUserEnvironmentVariable_typeCommand_")
      ) {
        return step.parameters.text.match(/VARIABLE_NAME="([^"]+)"/)?.[1] ?? "";
      }
      return [];
    });

    assert.equal(
      credentialNames.includes(
        usesLocalEnvironment ? "AZURE_SEARCH_KEY" : "SECRET_AZURE_SEARCH_KEY",
      ),
      true,
      generated.caseId,
    );
    assert.equal(
      credentialNames.includes("AZURE_SEARCH_ENDPOINT"),
      true,
      generated.caseId,
    );

    const usesAzureOpenAI = generated.caseId.includes("-azure-openai-");
    const embeddingName = generated.caseId.startsWith("rag-azure-ai-search-py-")
      ? "AZURE_OPENAI_EMBEDDING_DEPLOYMENT"
      : "AZURE_OPENAI_EMBEDDING_DEPLOYMENT_NAME";
    assert.equal(
      credentialNames.includes(embeddingName),
      usesAzureOpenAI,
      generated.caseId,
    );
  }

  const customApi = await compileFixture(
    "custom-copilot-rag-custom-api.yml",
    (sourceText) => sourceText,
  );
  assert.equal(customApi.ok, true, customApi.diagnostics?.[0]?.code);
  assert.deepEqual(
    customApi.value
      .filter((entry) => !entry.caseId.includes("-foundry-"))
      .map((entry) => entry.caseId)
      .sort(),
    [
      "rag-custom-api-js-azure-openai-local-teams",
      "rag-custom-api-js-azure-openai-playground",
      "rag-custom-api-js-azure-openai-remote-teams",
      "rag-custom-api-js-openai-local-teams",
      "rag-custom-api-js-openai-remote-teams",
      "rag-custom-api-py-azure-openai-local-teams",
      "rag-custom-api-py-azure-openai-playground",
      "rag-custom-api-py-azure-openai-remote-teams",
      "rag-custom-api-py-openai-local-teams",
      "rag-custom-api-py-openai-remote-teams",
      "rag-custom-api-ts-azure-openai-local-teams",
      "rag-custom-api-ts-azure-openai-playground",
      "rag-custom-api-ts-azure-openai-remote-teams",
      "rag-custom-api-ts-openai-local-teams",
      "rag-custom-api-ts-openai-remote-teams",
    ],
  );
});

test("VCB-133: retained RAG Customize local Copilot plans have semantic replacements", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-customize.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));

  for (const [caseId, workItemId] of [
    ["rag-customize-ts-openai-local-copilot", "36031897"],
    ["rag-customize-js-openai-local-copilot", "36031895"],
    ["rag-customize-ts-azure-openai-local-copilot", "36048259"],
    ["rag-customize-js-azure-openai-local-copilot", "36048248"],
    ["rag-customize-py-azure-openai-local-copilot", "36048572"],
  ]) {
    const generated = result.value.find((entry) => entry.caseId === caseId);
    assert.notEqual(generated, undefined, caseId);
    assert.equal(
      generated.plan.plan_metadata.description.workitem,
      workItemId,
      caseId,
    );
    assert.equal(
      generated.plan.plan_metadata.tags.includes(
        "feature_flag:TEAMSFX_CEA_ENABLED=true",
      ),
      true,
      caseId,
    );

    const typedValues = generated.plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    assert.equal(
      typedValues.includes("Debug in Copilot (Chrome)"),
      true,
      caseId,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_sendCopilotMessage_"),
      ),
      true,
      caseId,
    );

    const usesAzureOpenAI = caseId.includes("-azure-openai-");
    assert.equal(
      typedValues.includes(
        usesAzureOpenAI
          ? "Tell me the history of Contoso Electronics, format in a table."
          : "How to develop agent for Teams?",
      ),
      true,
      caseId,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_assertChatNotContains_"),
      ),
      true,
      caseId,
    );
    assert.equal(
      generated.plan.steps.some(
        (step) =>
          step.agent === "script" &&
          step.parameters.args?.[2] === "OPENAI_BASE_URL",
      ),
      !usesAzureOpenAI,
      caseId,
    );
  }
});

test("VCB-134: retained RAG Customize remote Copilot plans have semantic replacements", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-customize.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));

  for (const [caseId, workItemId] of [
    ["rag-customize-ts-openai-remote-copilot", "36031917"],
    ["rag-customize-js-openai-remote-copilot", "36031915"],
    ["rag-customize-py-openai-remote-copilot", "36031923"],
    ["rag-customize-ts-azure-openai-remote-copilot", "36048528"],
    ["rag-customize-js-azure-openai-remote-copilot", "36048277"],
    ["rag-customize-py-azure-openai-remote-copilot", "36048992"],
  ]) {
    const generated = result.value.find((entry) => entry.caseId === caseId);
    assert.notEqual(generated, undefined, caseId);
    assert.equal(
      generated.plan.plan_metadata.description.workitem,
      workItemId,
      caseId,
    );
    assert.equal(
      generated.plan.plan_metadata.tags.includes(
        "feature_flag:TEAMSFX_CEA_ENABLED=true",
      ),
      true,
      caseId,
    );

    const typedValues = generated.plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    for (const value of [
      "Microsoft 365 Agents: Provision",
      "Microsoft 365 Agents: Deploy",
      "Launch Remote in Copilot (Chrome)",
    ]) {
      assert.equal(typedValues.includes(value), true, `${caseId}: ${value}`);
    }
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_sendCopilotMessage_"),
      ),
      true,
      caseId,
    );

    const usesAzureOpenAI = caseId.includes("-azure-openai-");
    assert.equal(
      typedValues.includes(
        usesAzureOpenAI
          ? "Tell me the history of Contoso Electronics, format in a table."
          : "How to develop agent for Teams?",
      ),
      true,
      caseId,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_assertChatNotContains_"),
      ),
      true,
      caseId,
    );
    assert.equal(
      typedValues.includes("${{secret:AZURE_OPENAI_API_KEY}}"),
      true,
      caseId,
    );
  }
});

test("VCB-135: retained Custom API Azure OpenAI remote Teams plans have semantic replacements", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-custom-api.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));

  for (const [caseId, workItemId, prompt] of [
    [
      "rag-custom-api-ts-azure-openai-remote-teams",
      "28891618",
      "get repairs assign karin",
    ],
    [
      "rag-custom-api-js-azure-openai-remote-teams",
      "28891605",
      "get repairs assign karin",
    ],
    [
      "rag-custom-api-py-azure-openai-remote-teams",
      "29165758",
      "list all repairs without auth",
    ],
  ]) {
    const generated = result.value.find((entry) => entry.caseId === caseId);
    assert.notEqual(generated, undefined, caseId);
    assert.equal(
      generated.plan.plan_metadata.description.workitem,
      workItemId,
      caseId,
    );

    const typedValues = generated.plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    const remoteProfile = caseId.includes("-py-")
      ? "Launch Remote (Chrome)"
      : "Launch Remote in Teams (Chrome)";
    for (const value of [
      "Microsoft 365 Agents: Provision",
      "Microsoft 365 Agents: Deploy",
      remoteProfile,
      prompt,
    ]) {
      assert.equal(typedValues.includes(value), true, `${caseId}: ${value}`);
    }
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_assertChatNotContains_"),
      ),
      true,
      caseId,
    );
    assert.equal(
      typedValues.includes("Python: Create Environment..."),
      caseId.includes("-py-"),
      caseId,
    );
  }
});

test("VCB-136: retained Custom API OpenAI remote Teams plans have semantic replacements", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-custom-api.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));

  for (const [caseId, workItemId] of [
    ["rag-custom-api-ts-openai-remote-teams", "28939523"],
    ["rag-custom-api-js-openai-remote-teams", "28939529"],
  ]) {
    const generated = result.value.find((entry) => entry.caseId === caseId);
    assert.notEqual(generated, undefined, caseId);
    assert.equal(
      generated.plan.plan_metadata.description.workitem,
      workItemId,
      caseId,
    );

    const typedValues = generated.plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    for (const value of [
      "${{secret:AZURE_OPENAI_API_KEY}}",
      "Microsoft 365 Agents: Provision",
      "Microsoft 365 Agents: Deploy",
      "Launch Remote in Teams (Chrome)",
      "List all repairs without auth",
    ]) {
      assert.equal(typedValues.includes(value), true, `${caseId}: ${value}`);
    }
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_assertChatReplied_"),
      ),
      true,
      caseId,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_assertChatNotContains_"),
      ),
      true,
      caseId,
    );
  }
});

test("VCB-137: retained RAG Customize Azure OpenAI Playground plans have semantic replacements", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-customize.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));

  for (const [caseId, workItemId] of [
    ["rag-customize-ts-azure-openai-playground", "36230313"],
    ["rag-customize-js-azure-openai-playground", "36229473"],
    ["rag-customize-py-azure-openai-playground", "36231322"],
  ]) {
    const generated = result.value.find((entry) => entry.caseId === caseId);
    assert.notEqual(generated, undefined, caseId);
    assert.equal(
      generated.plan.plan_metadata.description.workitem,
      workItemId,
      caseId,
    );

    const typedValues = generated.plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    for (const value of [
      "Debug in Microsoft 365 Agents Playground",
      "hi",
      "List Contoso history in table",
    ]) {
      assert.equal(typedValues.includes(value), true, `${caseId}: ${value}`);
    }
    assert.equal(
      typedValues.filter((value) =>
        ["hi", "List Contoso history in table"].includes(value),
      ).length,
      2,
      caseId,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_sendPlaygroundMessage_"),
      ),
      true,
      caseId,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_assertChatReplied_"),
      ),
      true,
      caseId,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        ["step_signInAzure_", "step_signInM365_"].some((prefix) =>
          step.step_id.startsWith(prefix),
        ),
      ),
      false,
      caseId,
    );
    assert.equal(
      typedValues.includes("Python: Create Environment..."),
      caseId.includes("-py-"),
      caseId,
    );
  }
});

test("VCB-138: retained Custom API Azure OpenAI Python Playground plan has a semantic replacement", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-custom-api.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));

  const generated = result.value.find(
    (entry) => entry.caseId === "rag-custom-api-py-azure-openai-playground",
  );
  assert.notEqual(generated, undefined);
  assert.equal(generated.plan.plan_metadata.description.workitem, "36231823");

  const typedValues = generated.plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  for (const value of [
    "Python: Create Environment...",
    "Debug in Microsoft 365 Agents Playground",
    "get repairs assign Karin",
  ]) {
    assert.equal(typedValues.includes(value), true, value);
  }
  assert.equal(
    generated.plan.steps.some((step) =>
      step.step_id.startsWith("step_assertChatReplied_"),
    ),
    true,
  );
  assert.equal(
    generated.plan.steps.some((step) =>
      ["step_signInAzure_", "step_signInM365_"].some((prefix) =>
        step.step_id.startsWith(prefix),
      ),
    ),
    false,
  );
});

test("VCB-139: retained RAG Customize remote Teams plans have semantic replacements", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-customize.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));

  for (const [caseId, workItemId, prompt] of [
    [
      "rag-customize-ts-openai-remote-teams",
      "36020780",
      "Compare Contoso Electronics plan",
    ],
    [
      "rag-customize-js-openai-remote-teams",
      "36022420",
      "Compare Contoso Electronics plan",
    ],
    [
      "rag-customize-ts-azure-openai-remote-teams",
      "27569142",
      "Compare Contoso Electronics plan",
    ],
    [
      "rag-customize-js-azure-openai-remote-teams",
      "27569147",
      "Compare Contoso Electronics plan",
    ],
    [
      "rag-customize-py-azure-openai-remote-teams",
      "27178092",
      "List Contoso history in table",
    ],
  ]) {
    const generated = result.value.find((entry) => entry.caseId === caseId);
    assert.notEqual(generated, undefined, caseId);
    assert.equal(
      generated.plan.plan_metadata.description.workitem,
      workItemId,
      caseId,
    );

    const typedValues = generated.plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    const remoteProfile = caseId.includes("-py-")
      ? "Launch Remote (Chrome)"
      : "Launch Remote in Teams (Chrome)";
    for (const value of [
      "Microsoft 365 Agents: Provision",
      "Microsoft 365 Agents: Deploy",
      remoteProfile,
      prompt,
    ]) {
      assert.equal(typedValues.includes(value), true, `${caseId}: ${value}`);
    }

    const usesAzureOpenAI = caseId.includes("-azure-openai-");
    const usesPython = caseId.includes("-py-");
    assert.equal(
      typedValues.includes("${{secret:AZURE_OPENAI_API_KEY}}"),
      true,
      caseId,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_assertChatNotContains_"),
      ),
      !usesPython,
      caseId,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_assertChatContains_"),
      ),
      usesPython,
      caseId,
    );
    assert.equal(
      typedValues.includes("Python: Create Environment..."),
      false,
      caseId,
    );
  }
});

test("VCB-140: OpenAI remote Teams replacements use Azure-compatible completions", async () => {
  const weather = await compileFixture(
    "weather-agent.yml",
    (sourceText) => sourceText,
  );
  assert.equal(weather.ok, true, JSON.stringify(weather.diagnostics?.[0]));

  for (const [caseId, workItemId] of [
    ["weather-ts-openai-remote-teams", "34648339"],
    ["weather-js-openai-remote-teams", "34648304"],
  ]) {
    const generated = weather.value.find((entry) => entry.caseId === caseId);
    assert.notEqual(generated, undefined, caseId);
    assert.equal(
      generated.plan.plan_metadata.description.workitem,
      workItemId,
      caseId,
    );
    const typedValues = generated.plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    for (const value of [
      "${{secret:AZURE_OPENAI_API_KEY}}",
      "Microsoft 365 Agents: Provision",
      "Microsoft 365 Agents: Deploy",
      "Launch Remote in Teams (Chrome)",
      "What is the weather in Seattle?",
    ]) {
      assert.equal(typedValues.includes(value), true, `${caseId}: ${value}`);
    }
    assert.equal(
      generated.plan.steps.some(
        (step) =>
          step.step_id.startsWith("step_assertChatContains_") &&
          step.description.includes("Seattle"),
      ),
      true,
      caseId,
    );
  }

  const general = await compileFixture(
    "general-teams-agent.yml",
    (sourceText) => sourceText,
  );
  assert.equal(general.ok, true, JSON.stringify(general.diagnostics?.[0]));

  for (const [caseId, workItemId] of [
    ["general-teams-ts-openai-remote-teams", "27042831"],
    ["general-teams-js-openai-remote-teams", "27042829"],
    ["general-teams-py-openai-remote-teams", "27551403"],
  ]) {
    const generated = general.value.find((entry) => entry.caseId === caseId);
    assert.notEqual(generated, undefined, caseId);
    assert.equal(
      generated.plan.plan_metadata.description.workitem,
      workItemId,
      caseId,
    );
    const typedValues = generated.plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    for (const value of [
      "${{secret:AZURE_OPENAI_API_KEY}}",
      "Microsoft 365 Agents: Provision",
      "Microsoft 365 Agents: Deploy",
      caseId.includes("-py-")
        ? "Launch Remote (Chrome)"
        : "Launch Remote in Teams (Chrome)",
      "How to develop agent for Teams?",
    ]) {
      assert.equal(typedValues.includes(value), true, `${caseId}: ${value}`);
    }
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_assertChatNotContains_"),
      ),
      true,
      caseId,
    );
  }
});

test("VCB-156: retained Azure AI Search remote and Playground plans have exact semantic replacements", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-azure-ai-search.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));

  const expectedCases = [
    {
      caseId: "rag-azure-ai-search-ts-azure-openai-remote-teams",
      workItemId: "27569083",
      target: "dev",
      profile: "Launch Remote in Teams (Chrome)",
      usesAzureOpenAI: true,
      usesPython: false,
    },
    {
      caseId: "rag-azure-ai-search-js-azure-openai-remote-teams",
      workItemId: "27569119",
      target: "dev",
      profile: "Launch Remote in Teams (Chrome)",
      usesAzureOpenAI: true,
      usesPython: false,
    },
    {
      caseId: "rag-azure-ai-search-py-azure-openai-remote-teams",
      workItemId: "27454388",
      target: "dev",
      profile: "Launch Remote (Chrome)",
      usesAzureOpenAI: true,
      usesPython: true,
    },
    {
      caseId: "rag-azure-ai-search-ts-azure-openai-playground",
      workItemId: "36534502",
      target: "playground",
      profile: "Debug in Microsoft 365 Agents Playground",
      usesAzureOpenAI: true,
      usesPython: false,
    },
    {
      caseId: "rag-azure-ai-search-js-azure-openai-playground",
      workItemId: "27569090",
      target: "playground",
      profile: "Debug in Microsoft 365 Agents Playground",
      usesAzureOpenAI: true,
      usesPython: false,
    },
    {
      caseId: "rag-azure-ai-search-py-azure-openai-playground",
      workItemId: "36534522",
      target: "playground",
      profile: "Debug in Microsoft 365 Agents Playground",
      usesAzureOpenAI: true,
      usesPython: true,
    },
    {
      caseId: "rag-azure-ai-search-ts-openai-remote-teams",
      workItemId: "28970327",
      target: "dev",
      profile: "Launch Remote in Teams (Chrome)",
      usesAzureOpenAI: false,
      usesPython: false,
    },
    {
      caseId: "rag-azure-ai-search-js-openai-remote-teams",
      workItemId: "28970337",
      target: "dev",
      profile: "Launch Remote in Teams (Chrome)",
      usesAzureOpenAI: false,
      usesPython: false,
    },
    {
      caseId: "rag-azure-ai-search-py-openai-remote-teams",
      workItemId: "27454412",
      target: "dev",
      profile: "Launch Remote (Chrome)",
      usesAzureOpenAI: false,
      usesPython: true,
    },
  ];
  const migrated = result.value
    .filter(
      (entry) =>
        !entry.caseId.includes("-local-teams") &&
        !entry.caseId.includes("-foundry-"),
    )
    .sort((left, right) => left.caseId.localeCompare(right.caseId));
  assert.deepEqual(
    migrated.map(({ caseId, fileName }) => [caseId, fileName]),
    expectedCases
      .map(({ caseId }) => [
        caseId,
        `custom-copilot-rag-azure-ai-search--${caseId}.json`,
      ])
      .sort(([left], [right]) => left.localeCompare(right)),
  );

  for (const expected of expectedCases) {
    const generated = migrated.find(
      (candidate) => candidate.caseId === expected.caseId,
    );
    assert.notEqual(generated, undefined, expected.caseId);
    assert.equal(
      generated.plan.plan_metadata.description.workitem,
      expected.workItemId,
      expected.caseId,
    );

    const openAIKeyPrompt = generated.plan.steps.find(
      (step) =>
        step.description ===
        "@assertion the active prompt titled OpenAI Key is visible.",
    );
    if (expected.usesAzureOpenAI) {
      assert.equal(openAIKeyPrompt, undefined, expected.caseId);
    } else {
      assert.notEqual(openAIKeyPrompt, undefined, expected.caseId);
      const scaffoldOpenAIKey = generated.plan.steps.find(
        (step) =>
          step.tool === "type_text" &&
          step.depends_on.includes(openAIKeyPrompt.step_id),
      );
      assert.notEqual(scaffoldOpenAIKey, undefined, expected.caseId);
      assert.equal(
        scaffoldOpenAIKey.parameters.text,
        "${{secret:AZURE_OPENAI_API_KEY}}",
        expected.caseId,
      );
    }

    const typedValues = generated.plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    const userEnvironmentSteps = generated.plan.steps.filter((step) =>
      step.step_id.startsWith("step_setUserEnvironmentVariable_"),
    );
    assert.notEqual(userEnvironmentSteps.length, 0, expected.caseId);
    assert.equal(
      userEnvironmentSteps.every((step) =>
        step.tags.includes("operation:user-environment"),
      ),
      true,
      expected.caseId,
    );
    const userEnvironment = userEnvironmentSteps
      .filter((step) => step.step_id.includes("_typeCommand_"))
      .map((command) => {
        const suffix = command.step_id.split("_typeCommand_")[1];
        const value = userEnvironmentSteps.find(
          (step) =>
            step.step_id ===
            `step_setUserEnvironmentVariable_typeValue_${suffix}`,
        );
        return [
          command.parameters.text.match(/TARGET_KEY="([^"]+)"/)?.[1],
          command.parameters.text.match(/VARIABLE_NAME="([^"]+)"/)?.[1],
          value?.parameters.text,
        ];
      })
      .sort((left, right) => left[1].localeCompare(right[1]));
    const expectedVariables = [
      [
        expected.target,
        "AZURE_SEARCH_ENDPOINT",
        "${{env:AZURE_SEARCH_ENDPOINT}}",
      ],
      [
        expected.target,
        "SECRET_AZURE_SEARCH_KEY",
        "${{secret:AZURE_SEARCH_KEY}}",
      ],
    ];
    if (expected.usesAzureOpenAI) {
      expectedVariables.push([
        expected.target,
        expected.usesPython
          ? "AZURE_OPENAI_EMBEDDING_DEPLOYMENT"
          : "AZURE_OPENAI_EMBEDDING_DEPLOYMENT_NAME",
        "${{env:AZURE_OPENAI_EMBEDDING_DEPLOYMENT_NAME}}",
      ]);
    } else {
      expectedVariables.push([
        expected.target,
        "SECRET_OPENAI_API_KEY",
        "${{secret:AZURE_OPENAI_API_KEY}}",
      ]);
    }
    expectedVariables.sort((left, right) => left[1].localeCompare(right[1]));
    assert.deepEqual(userEnvironment, expectedVariables, expected.caseId);

    const isRemote = expected.target === "dev";
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_signInAzure_"),
      ),
      isRemote,
      `${expected.caseId}: Azure login`,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        ["step_signInM365_", "step_signInM365FromPicker_"].some((prefix) =>
          step.step_id.startsWith(prefix),
        ),
      ),
      isRemote,
      `${expected.caseId}: Microsoft 365 login`,
    );
    for (const command of [
      "Microsoft 365 Agents: Provision",
      "Microsoft 365 Agents: Deploy",
    ]) {
      assert.equal(
        typedValues.includes(command),
        isRemote,
        `${expected.caseId}: ${command}`,
      );
    }
    assert.equal(
      typedValues.includes("Python: Create Environment..."),
      expected.usesPython,
      expected.caseId,
    );
    const selectedProfiles = typedValues.filter((value) =>
      [
        "Launch Remote in Teams (Chrome)",
        "Launch Remote (Chrome)",
        "Debug in Microsoft 365 Agents Playground",
      ].includes(value),
    );
    assert.deepEqual(selectedProfiles, [expected.profile], expected.caseId);

    const expectedPrompts =
      expected.target === "playground"
        ? ["hi", "List Contoso history in table"]
        : ["What is the Contoso Electronics PerksPlus program?"];
    assert.deepEqual(
      typedValues.filter((value) => expectedPrompts.includes(value)),
      expectedPrompts,
      expected.caseId,
    );
    assert.equal(
      generated.plan.steps.some(
        (step) =>
          step.step_id.startsWith("step_assertChatNotContains_") &&
          step.description.includes("error"),
      ),
      isRemote,
      expected.caseId,
    );
    assert.equal(
      generated.plan.steps.some(
        (step) =>
          step.step_id.startsWith("step_assertChatContains_") &&
          step.description.includes("encountered an error"),
      ),
      false,
      expected.caseId,
    );
  }
});

test("VCB-112: a local environment step accepts either runtime environment file", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-azure-ai-search.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);

  const generated = result.value.find(
    (candidate) =>
      candidate.caseId === "rag-azure-ai-search-py-azure-openai-local-teams",
  );
  const step = generated.plan.steps.find((candidate) =>
    candidate.step_id.startsWith("step_setLocalEnvironmentVariable_"),
  );

  const helperSource = await fs.readFile(
    path.join(componentsDirectory, "..", step.parameters.path),
    "utf8",
  );
  assert.equal(
    helperSource.includes('("target: ./.localConfigs", "target: ./.env")'),
    true,
  );
  assert.equal(step.description.includes(".localConfigs"), false);
});

test("VCB-113: local Teams Agent with Data cases assert error-free replies", async () => {
  for (const [fileName] of teamsAgentWithDataBundles) {
    const result = await compileFixture(fileName, (sourceText) => sourceText);
    assert.equal(result.ok, true, result.diagnostics?.[0]?.code);

    for (const generated of result.value) {
      if (!generated.caseId.includes("-local-teams")) {
        continue;
      }
      const hasStep = (prefix) =>
        generated.plan.steps.some((candidate) =>
          candidate.step_id.startsWith(prefix),
        );
      assert.equal(
        hasStep(
          generated.caseId.includes("-foundry-")
            ? "step_assertCurrentTurnReply_"
            : "step_assertChatReplied_",
        ),
        true,
        generated.caseId,
      );
      assert.equal(
        hasStep("step_assertChatNotContains_"),
        true,
        generated.caseId,
      );
    }
  }
});

test("VCB-114: Azure AI Search OpenAI cases use the compatible endpoint and model", async () => {
  const result = await compileFixture(
    "custom-copilot-rag-azure-ai-search.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);

  const openAICases = [
    "rag-azure-ai-search-ts-openai-local-teams",
    "rag-azure-ai-search-js-openai-local-teams",
    "rag-azure-ai-search-py-openai-local-teams",
    "rag-azure-ai-search-ts-openai-remote-teams",
    "rag-azure-ai-search-js-openai-remote-teams",
    "rag-azure-ai-search-py-openai-remote-teams",
  ];
  for (const generated of result.value) {
    const onOpenAI = openAICases.includes(generated.caseId);

    assert.equal(
      JSON.stringify(generated.plan).includes("faked_openapi_key"),
      false,
      generated.caseId,
    );
    assert.equal(
      generated.plan.steps.some(
        (step) =>
          [
            "step_setLocalEnvironmentVariable_",
            "step_setRemoteEnvironmentVariable_",
          ].some((prefix) => step.step_id.startsWith(prefix)) &&
          step.description.includes("OPENAI_BASE_URL"),
      ),
      onOpenAI,
      generated.caseId,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_setOpenAIModel_"),
      ),
      onOpenAI,
      generated.caseId,
    );
  }
});

test("VCB-115: the Tab selector path resolves without a language question", async () => {
  const result = await compileFixture(
    "non-sso-tab.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const plan = result.value.find(
    (generated) => generated.caseId === "tab-ts-local-teams",
  ).plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);

  assert.equal(typedValues.includes("Other Teams Capabilities"), true);
  assert.equal(typedValues.includes("Tab"), true);
  assert.equal(typedValues.includes("TypeScript"), false);
});

test("VCB-116: a target profile registers one activation adapter per destination", async () => {
  const tabResult = await compileFixture(
    "non-sso-tab.yml",
    (sourceText) => sourceText,
  );
  const botResult = await compileFixture(
    "default-bot.yml",
    (sourceText) => sourceText,
  );

  assert.equal(tabResult.ok, true, tabResult.diagnostics?.[0]?.code);
  assert.equal(botResult.ok, true, botResult.diagnostics?.[0]?.code);
  for (const [result, caseId] of [
    [tabResult, "tab-ts-local-teams"],
    [botResult, "simple-bot-ts-local-teams"],
  ]) {
    const plan = result.value.find(
      (generated) => generated.caseId === caseId,
    ).plan;
    const typedValues = plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    assert.equal(typedValues.includes("Debug in Teams (Chrome)"), true, caseId);
    assert.equal(
      plan.steps.some((step) => step.step_id.startsWith("step_addAndOpenApp_")),
      true,
      caseId,
    );
  }

  const unregistered = await compileFixture("non-sso-tab.yml", (sourceText) =>
    sourceText.replace(
      'profile: "Debug in Teams (Chrome)"',
      'profile: "Debug in Microsoft 365 Agents Playground"',
    ),
  );

  assert.equal(unregistered.ok, false);
  assert.equal(unregistered.diagnostics[0].code, "VCB_OPEN_ADAPTER_UNKNOWN");
});

test("VCB-117: the Teams open closes on the subject its adapter supplies", async () => {
  const tabResult = await compileFixture(
    "non-sso-tab.yml",
    (sourceText) => sourceText,
  );
  const botResult = await compileFixture(
    "default-bot.yml",
    (sourceText) => sourceText,
  );

  assert.equal(tabResult.ok, true, tabResult.diagnostics?.[0]?.code);
  assert.equal(botResult.ok, true, botResult.diagnostics?.[0]?.code);
  const findConverged = (result, caseId) =>
    result.value
      .find((generated) => generated.caseId === caseId)
      .plan.steps.find((step) =>
        step.step_id.startsWith("step_addAndOpenApp_assertReady_"),
      );
  const tabConverged = findConverged(tabResult, "tab-ts-local-teams");
  const botConverged = findConverged(botResult, "simple-bot-ts-local-teams");

  assert.match(tabConverged.description, /tab page/);
  assert.equal(/conversation/.test(tabConverged.description), false);
  assert.equal(tabConverged.tags.includes("readiness:page-ready"), true);
  assert.match(botConverged.description, /conversation/);
  assert.equal(botConverged.tags.includes("readiness:chat-ready"), true);
  for (const converged of [tabConverged, botConverged]) {
    assert.equal(/app details page/.test(converged.description), false);
  }
});

test("VCB-118: local tab open trusts the certificate before opening and allows local access afterward", async () => {
  const result = await compileFixture(
    "non-sso-tab.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const local = result.value.find(
    (generated) => generated.caseId === "tab-ts-local-teams",
  ).plan;
  const remote = result.value.find(
    (generated) => generated.caseId === "tab-ts-remote-teams",
  ).plan;
  const indexOfComponent = (plan, componentId) =>
    plan.steps.findIndex((step) =>
      step.step_id.startsWith(`step_${componentId}_`),
    );

  const trustIndex = indexOfComponent(local, "trustLocalTabCertificate");
  const addIndex = indexOfComponent(local, "addAndOpenApp");
  const allowIndex = indexOfComponent(local, "allowLocalDeviceAccess");
  const pageCheckIndex = indexOfComponent(local, "assertPageContains");
  assert.notEqual(trustIndex, -1);
  assert.ok(trustIndex < addIndex);
  assert.ok(addIndex < allowIndex);
  assert.ok(allowIndex < pageCheckIndex);
  const allowStep = local.steps.find((step) =>
    step.step_id.startsWith("step_allowLocalDeviceAccess_allow_"),
  );
  assert.deepEqual(allowStep.parameters, {
    button: "left",
    x: 389,
    y: 241,
  });
  assert.equal(allowStep.tags.includes("ocr:true"), true);
  assert.equal(
    local.steps.some(
      (step) => step.parameters?.text === "https://localhost:3978/tabs/home",
    ),
    true,
  );
  assert.equal(indexOfComponent(remote, "trustLocalTabCertificate"), -1);
  assert.equal(indexOfComponent(remote, "allowLocalDeviceAccess"), -1);
});

test("VCB-119: a page check requires page-ready and asserts each authored substring", async () => {
  const result = await compileFixture(
    "non-sso-tab.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const pageAssertions = result.value
    .find((generated) => generated.caseId === "tab-ts-local-teams")
    .plan.steps.filter((step) =>
      step.step_id.startsWith("step_assertPageContains_"),
    );

  assert.equal(pageAssertions.length, 1);
  assert.match(
    pageAssertions[0].description,
    /Your app is running in TeamsModern/,
  );

  const withoutPageReady = await compileFixture(
    "non-sso-tab.yml",
    (sourceText) =>
      sourceText.replace("destination: page", "destination: chat"),
  );

  assert.equal(withoutPageReady.ok, false);
  assert.equal(
    withoutPageReady.diagnostics[0].code,
    "VCB_PAGE_ADAPTER_UNKNOWN",
  );
});

test("VCB-120: removeWorkspaceFile deletes one project-relative file", async () => {
  const result = await compileFixture(
    "non-sso-tab.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const removals = result.value
    .find(
      (generated) => generated.caseId === "tab-ts-local-teams-env-recreated",
    )
    .plan.steps.filter((step) =>
      step.step_id.startsWith("step_removeWorkspaceFile_"),
    );

  assert.equal(removals.length, 1);
  assert.equal(removals[0].agent, "script");
  assert.equal(removals[0].tool, "python");
  assert.match(removals[0].description, /env\/\.env\.local/);
  assert.deepEqual(removals[0].parameters, {
    path: "components/workspace/update-workspace-config.py",
    args: [
      "remove-file",
      "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
      "env/.env.local",
    ],
    show_script: true,
  });

  const escaping = await compileFixture("non-sso-tab.yml", (sourceText) =>
    sourceText.replace(
      "\n      path: env/.env.local",
      "\n      path: ../escape.txt",
    ),
  );

  assert.equal(escaping.ok, false);
  assert.equal(
    escaping.diagnostics[0].code,
    "VCB_REMOVE_WORKSPACE_FILE_INPUT_INVALID",
  );
});

test("VCB-121 / VCB-243: both Collaborator hosts confirm Azure OpenAI before key entry and skip language selection", async () => {
  const result = await compileFixture(
    "teams-collaborator-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));
  for (const { caseId, plan } of result.value.filter(
    ({ caseId }) => !caseId.includes("-foundry-"),
  )) {
    const typedValues = plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    const start = typedValues.indexOf("Teams Agents and Apps");
    assert.deepEqual(
      typedValues.slice(start, start + 6),
      [
        "Teams Agents and Apps",
        "Teams Collaborator Agent",
        "Azure OpenAI",
        "${{secret:AZURE_OPENAI_API_KEY}}",
        "${{env:AZURE_OPENAI_ENDPOINT}}",
        "${{env:AZURE_OPENAI_MODEL}}",
      ],
      caseId,
    );
    assert.equal(typedValues.includes("TypeScript"), false, caseId);

    const key = plan.steps.findIndex((step) =>
      step.description.includes("active prompt titled Azure OpenAI Key"),
    );
    assert.ok(key > 0, caseId);
    assert.match(
      plan.steps[key - 1].step_id,
      /^step_singleSelect_confirm_/,
      caseId,
    );
    assert.ok(
      plan.steps
        .slice(0, key)
        .some((step) =>
          step.description.includes("Service for Large Language Model (LLM)"),
        ),
      caseId,
    );
    const descriptions = plan.steps.map((step) => step.description).join("\n");
    for (const title of [
      "Azure OpenAI Endpoint",
      "Azure OpenAI Deployment Name",
      "Workspace Folder",
      "Application Name",
    ]) {
      assert.ok(descriptions.includes(title), `${caseId}: ${title}`);
    }
    assert.doesNotMatch(descriptions, /Programming Language/, caseId);
  }
});

test("VCB-122: the Teams Collaborator Agent bundle chats locally", async () => {
  const result = await compileFixture(
    "teams-collaborator-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));
  assert.deepEqual(
    result.value.map((generated) => generated.caseId),
    [
      "collaborator-ts-azure-openai-local-teams",
      "collaborator-ts-azure-openai-playground",
      "collaborator-ts-foundry-local-teams",
      "collaborator-ts-foundry-playground",
    ],
  );

  const generated = result.value.find(
    (entry) => entry.caseId === "collaborator-ts-azure-openai-local-teams",
  );
  assert.notEqual(generated, undefined);
  const typedValues = generated.plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);

  assert.equal(typedValues.includes("Debug in Teams (Chrome)"), true);
  assert.equal(
    generated.plan.steps.some((step) =>
      step.step_id.startsWith("step_addAndOpenApp_"),
    ),
    true,
  );
  assert.equal(
    generated.plan.steps.some((step) =>
      step.step_id.startsWith("step_sendTeamsMessage_"),
    ),
    true,
  );
  assert.equal(
    typedValues.includes("Create a task to review the proposal by Friday"),
    true,
  );
});

test("VCB-130: the Teams Collaborator Agent Playground case preserves its recorded chat path", async () => {
  const result = await compileFixture(
    "teams-collaborator-agent.yml",
    (sourceText) => sourceText,
  );

  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));
  const generated = result.value.find(
    (entry) => entry.caseId === "collaborator-ts-azure-openai-playground",
  );
  assert.notEqual(generated, undefined);

  const typedValues = generated.plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.equal(
    typedValues.includes("Debug in Microsoft 365 Agents Playground"),
    true,
  );
  assert.equal(
    typedValues.includes(
      "@Collaborator create a task to review the proposal by Friday",
    ),
    true,
  );
  assert.equal(
    generated.plan.steps.some(
      (step) =>
        step.description ===
        '@assertion the Agents Playground shows a non-empty assistant response, and the "Type a message..." composer is ready for the next user turn with no response-generation indicator visible.',
    ),
    true,
  );
  assert.equal(
    generated.plan.steps.some(
      (step) =>
        step.description.includes("Sign in") ||
        step.description.includes("Log in"),
    ),
    false,
  );
});

test("VCB-131: capability-free Copilot crossings replace their retained legacy plans", async () => {
  for (const { fileName, expectedCases } of [
    {
      fileName: "weather-agent.yml",
      expectedCases: [
        ["weather-js-azure-openai-remote-copilot", "33338497"],
        ["weather-js-azure-openai-local-copilot", "33338500"],
      ],
    },
    {
      fileName: "general-teams-agent.yml",
      expectedCases: [
        ["general-teams-js-azure-openai-remote-copilot", "36033116"],
        ["general-teams-js-azure-openai-local-copilot", "36031468"],
        ["general-teams-py-azure-openai-remote-copilot", "36033322"],
        ["general-teams-py-azure-openai-local-copilot", "36033211"],
      ],
    },
  ]) {
    const result = await compileFixture(fileName, (sourceText) => sourceText);
    assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));

    for (const [caseId, workItemId] of expectedCases) {
      const generated = result.value.find((entry) => entry.caseId === caseId);
      assert.notEqual(generated, undefined, caseId);
      assert.equal(
        generated.plan.plan_metadata.description.workitem,
        workItemId,
        caseId,
      );

      const typedValues = generated.plan.steps
        .filter((step) => step.tool === "type_text")
        .map((step) => step.parameters.text);
      assert.equal(
        typedValues.includes(
          caseId.endsWith("remote-copilot")
            ? caseId.startsWith("weather-")
              ? "(Preview) Launch Remote in Copilot (Chrome)"
              : "Launch Remote in Copilot (Chrome)"
            : caseId.startsWith("weather-")
              ? "(Preview) Debug in Copilot (Chrome)"
              : "Debug in Copilot (Chrome)",
        ),
        true,
        caseId,
      );
      assert.equal(
        generated.plan.steps.some((step) =>
          step.step_id.startsWith("step_sendCopilotMessage_"),
        ),
        true,
        caseId,
      );
    }
  }
});

test("VCB-144: all Message Extension launches preserve their recorded invocation contracts", async () => {
  const result = await compileFixture(
    "default-message-extension.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));

  const expectedCases = [
    ["message-extension-ts-remote-teams", "teams", "typescript", "dev"],
    ["message-extension-ts-local-teams", "teams", "typescript", "local"],
    ["message-extension-ts-playground", "playground", "typescript"],
    ["message-extension-py-remote-teams", "teams", "python", "dev"],
    ["message-extension-py-local-teams", "teams", "python", "local"],
    ["message-extension-py-playground", "playground", "python"],
  ];
  assert.deepEqual(
    result.value.map(({ caseId }) => caseId),
    expectedCases.map(([caseId]) => caseId),
  );

  const recordedTeamsClicks = {
    typescript: [
      [877, 724, "dhash:877:724:16:5:0404200404010000"],
      [780, 386, "dhash:780:386:16:5:ec315b4a5a32cc92"],
      [972, 511, "dhash:972:511:96:5:0101050d05050101"],
      [862, 511, "dhash:862:511:16:5:aa6aaa9b6a800000"],
      [926, 717, "dhash:926:717:16:5:ccf37c0f030f7cf2"],
    ],
    python: [
      [877, 724, "dhash:877:724:16:5:0404200404010000"],
      [780, 386, "dhash:780:386:16:5:ec315b4a5a32cc92"],
      [972, 511, "dhash:972:511:96:5:0101050d05050101"],
      [862, 511, "dhash:862:511:16:5:aa6aaa9b6a800000"],
      [926, 717, "dhash:926:717:16:5:ccf37c0f030f7cf2"],
    ],
  };

  for (const [caseId, host, language, appNameSuffix] of expectedCases) {
    const generated = result.value.find((entry) => entry.caseId === caseId);
    assert.notEqual(generated, undefined, caseId);
    const invocationSteps = generated.plan.steps.filter((step) =>
      step.tags.includes("check:message-extension"),
    );
    assert.notEqual(invocationSteps.length, 0, caseId);
    assert.equal(
      invocationSteps.every(
        (step) =>
          step.tags.includes(`host_surface:${host}`) &&
          step.tags.includes(`recording_language:${language}`),
      ),
      true,
      caseId,
    );
    assert.equal(
      invocationSteps
        .filter((step) => step.tool === "click")
        .every(
          (step) =>
            Number.isInteger(step.parameters.x) &&
            Number.isInteger(step.parameters.y) &&
            step.preconditions.length > 0 &&
            step.preconditions.every((value) => value.startsWith("dhash:")),
        ),
      true,
      caseId,
    );

    const typedValues = invocationSteps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    const descriptions = invocationSteps.map((step) => step.description);
    if (host === "teams") {
      for (const value of ["${{var:app_name}}", "test"]) {
        assert.equal(typedValues.includes(value), true, `${caseId}: ${value}`);
      }
      for (const text of [
        "Actions and apps",
        "This is the first item and this is your search query: test",
      ]) {
        assert.equal(
          descriptions.some((description) => description.includes(text)),
          true,
          `${caseId}: ${text}`,
        );
      }
      assert.equal(typedValues.includes("searchQuery"), false, caseId);
      assert.equal(typedValues.includes("createCard"), false, caseId);
      assert.equal(
        descriptions.some((description) =>
          description.includes(`\${{var:app_name}}${appNameSuffix}`),
        ),
        true,
        `${caseId}: exact app suffix`,
      );
      assert.equal(
        descriptions.some((description) =>
          description.includes(
            `\${{var:app_name}}${appNameSuffix === "dev" ? "local" : "dev"}`,
          ),
        ),
        false,
        `${caseId}: opposite app suffix`,
      );
      const clickSteps = invocationSteps.filter(
        (step) => step.tool === "click",
      );
      assert.deepEqual(
        clickSteps.map((step) => [
          step.parameters.x,
          step.parameters.y,
          recordedTeamsClicks[language].find(
            ([x, y]) => x === step.parameters.x && y === step.parameters.y,
          )?.[2],
        ]),
        recordedTeamsClicks[language],
        `${caseId}: recorded click coordinates`,
      );
      for (const [x, y, precondition] of recordedTeamsClicks[language]) {
        const clickStep = clickSteps.find(
          (step) => step.parameters.x === x && step.parameters.y === y,
        );
        assert.notEqual(clickStep, undefined, `${caseId}: click ${x},${y}`);
        assert.equal(
          clickStep.preconditions.includes(precondition),
          true,
          `${caseId}: ${precondition}`,
        );
      }
    } else {
      for (const value of [
        "searchQuery",
        "test",
        "createCard",
        "1",
        "2",
        "3",
        "https://botframework.com",
      ]) {
        assert.equal(typedValues.includes(value), true, `${caseId}: ${value}`);
      }
      for (const text of [
        "Search Command",
        "Action Command",
        "Link Unfurling",
        "Unfurled Link",
      ]) {
        assert.equal(
          descriptions.some((description) => description.includes(text)),
          true,
          `${caseId}: ${text}`,
        );
      }
      const sendToConversationStep = invocationSteps.find((step) =>
        step.description.includes("Send to Conversation"),
      );
      const unfurledLinkAssertionStep = invocationSteps.find((step) =>
        step.description.includes('"Unfurled Link"'),
      );
      assert.notEqual(
        sendToConversationStep,
        undefined,
        `${caseId}: Send to Conversation`,
      );
      assert.notEqual(
        unfurledLinkAssertionStep,
        undefined,
        `${caseId}: Unfurled Link assertion`,
      );
      const sendToConversationIndex = invocationSteps.indexOf(
        sendToConversationStep,
      );
      const unfurledLinkAssertionIndex = invocationSteps.indexOf(
        unfurledLinkAssertionStep,
      );
      assert.equal(
        sendToConversationIndex < unfurledLinkAssertionIndex,
        true,
        `${caseId}: Send to Conversation occurs before Unfurled Link assertion`,
      );
      assert.equal(
        unfurledLinkAssertionStep.depends_on.includes(
          sendToConversationStep.step_id,
        ),
        true,
        `${caseId}: Unfurled Link assertion depends on Send to Conversation`,
      );
      assert.equal(typedValues.includes("${{var:app_name}}"), false, caseId);
    }
  }
});

test("VCB-145: exactly eight retained template plans use stable semantic post-launch checks", async () => {
  const bundleDefinitions = [
    ["weather-agent.yml", 26],
    ["basic-custom-engine-agent.yml", 36],
    ["custom-copilot-rag-customize.yml", 42],
    ["custom-copilot-rag-custom-api.yml", 26],
  ];
  const bundles = new Map();
  for (const [fileName, expectedCaseCount] of bundleDefinitions) {
    const result = await compileFixture(fileName, (sourceText) => sourceText);
    assert.equal(
      result.ok,
      true,
      `${fileName}: ${result.diagnostics?.[0]?.code}`,
    );
    assert.equal(result.value.length, expectedCaseCount, fileName);
    bundles.set(fileName, result.value);
  }

  const expectedCases = [
    {
      fileName: "weather-agent.yml",
      caseId: "weather-ts-openai-playground",
      workItemId: "33338503",
      language: "TypeScript",
      provider: "OpenAI",
      profile: "Debug in Microsoft 365 Agents Playground",
      prompt: "What is the weather in Seattle?",
      assertion: "replied",
      isRemote: false,
      usesPython: false,
    },
    {
      fileName: "weather-agent.yml",
      caseId: "weather-js-openai-playground",
      workItemId: "33338498",
      language: "JavaScript",
      provider: "OpenAI",
      profile: "Debug in Microsoft 365 Agents Playground",
      prompt: "What is the weather in Seattle?",
      assertion: "replied",
      isRemote: false,
      usesPython: false,
    },
    {
      fileName: "basic-custom-engine-agent.yml",
      caseId: "basic-cea-ts-openai-playground",
      workItemId: "33338526",
      language: "TypeScript",
      provider: "OpenAI",
      profile: "Debug in Microsoft 365 Agents Playground",
      prompt: "How to develop agent for Teams?",
      assertion: "replied",
      isRemote: false,
      usesPython: false,
    },
    {
      fileName: "basic-custom-engine-agent.yml",
      caseId: "basic-cea-js-openai-playground",
      workItemId: "33338522",
      language: "JavaScript",
      provider: "OpenAI",
      profile: "Debug in Microsoft 365 Agents Playground",
      prompt: "How to develop agent for Teams?",
      assertion: "replied",
      isRemote: false,
      usesPython: false,
    },
    {
      fileName: "custom-copilot-rag-customize.yml",
      caseId: "rag-customize-py-openai-remote-teams",
      workItemId: "27178104",
      language: "Python",
      provider: "OpenAI",
      profile: "Launch Remote (Chrome)",
      prompt: "Compare Contoso Electronics plan",
      assertion: "replied",
      isRemote: true,
      usesPython: true,
    },
    {
      fileName: "custom-copilot-rag-custom-api.yml",
      caseId: "rag-custom-api-py-openai-remote-teams",
      workItemId: "29165762",
      language: "Python",
      provider: "OpenAI",
      profile: "Launch Remote (Chrome)",
      prompt: "List all repairs without auth",
      assertion: "replied",
      isRemote: true,
      usesPython: true,
    },
    {
      fileName: "custom-copilot-rag-custom-api.yml",
      caseId: "rag-custom-api-ts-azure-openai-playground",
      workItemId: "36230747",
      language: "TypeScript",
      provider: "Azure OpenAI",
      profile: "Debug in Microsoft 365 Agents Playground",
      prompt: "get repairs assign Karin",
      assertion: "replied",
      isRemote: false,
      usesPython: false,
    },
    {
      fileName: "custom-copilot-rag-custom-api.yml",
      caseId: "rag-custom-api-js-azure-openai-playground",
      workItemId: "36230103",
      language: "JavaScript",
      provider: "Azure OpenAI",
      profile: "Debug in Microsoft 365 Agents Playground",
      prompt: "get repairs assign Karin",
      assertion: "replied",
      isRemote: false,
      usesPython: false,
    },
  ];

  assert.deepEqual(
    bundles
      .get("weather-agent.yml")
      .filter(
        ({ caseId }) =>
          caseId.endsWith("-openai-playground") &&
          !caseId.includes("-azure-openai-"),
      )
      .map(({ caseId }) => caseId),
    ["weather-ts-openai-playground", "weather-js-openai-playground"],
  );
  assert.deepEqual(
    bundles
      .get("basic-custom-engine-agent.yml")
      .filter(
        ({ caseId }) =>
          caseId.endsWith("-openai-playground") &&
          !caseId.includes("-azure-openai-"),
      )
      .map(({ caseId }) => caseId),
    ["basic-cea-ts-openai-playground", "basic-cea-js-openai-playground"],
  );
  assert.deepEqual(
    bundles
      .get("custom-copilot-rag-customize.yml")
      .filter(({ caseId }) => caseId.includes("-py-openai-remote-teams"))
      .map(({ caseId }) => caseId),
    ["rag-customize-py-openai-remote-teams"],
  );
  assert.deepEqual(
    bundles
      .get("custom-copilot-rag-custom-api.yml")
      .filter(
        ({ caseId }) =>
          caseId.includes("-py-openai-remote-teams") ||
          (caseId.includes("-azure-openai-playground") &&
            !caseId.includes("-py-")),
      )
      .map(({ caseId }) => caseId),
    [
      "rag-custom-api-py-openai-remote-teams",
      "rag-custom-api-ts-azure-openai-playground",
      "rag-custom-api-js-azure-openai-playground",
    ],
  );

  for (const expected of expectedCases) {
    const generated = bundles
      .get(expected.fileName)
      .find(({ caseId }) => caseId === expected.caseId);
    assert.notEqual(generated, undefined, expected.caseId);
    assert.equal(
      generated.fileName,
      `${expected.fileName.slice(0, -4)}--${expected.caseId}.json`,
      expected.caseId,
    );
    assert.equal(
      generated.plan.plan_metadata.description.workitem,
      expected.workItemId,
      expected.caseId,
    );

    const typedValues = generated.plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    for (const value of [
      expected.language,
      expected.provider,
      expected.profile,
      expected.prompt,
    ]) {
      assert.equal(
        typedValues.includes(value),
        true,
        `${expected.caseId}: ${value}`,
      );
    }
    assert.equal(
      typedValues.includes("${{secret:AZURE_OPENAI_API_KEY}}"),
      true,
      `${expected.caseId}: provider credential`,
    );
    for (const command of [
      "Microsoft 365 Agents: Provision",
      "Microsoft 365 Agents: Deploy",
    ]) {
      assert.equal(
        typedValues.includes(command),
        expected.isRemote,
        `${expected.caseId}: ${command}`,
      );
    }
    assert.equal(
      typedValues.includes("Python: Create Environment..."),
      expected.usesPython,
      `${expected.caseId}: Python environment`,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith("step_signInAzure_"),
      ),
      expected.isRemote,
      `${expected.caseId}: Azure login`,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        ["step_signInM365_", "step_signInM365FromPicker_"].some((prefix) =>
          step.step_id.startsWith(prefix),
        ),
      ),
      expected.isRemote,
      `${expected.caseId}: Microsoft 365 login`,
    );
    assert.equal(
      generated.plan.steps.some((step) =>
        step.step_id.startsWith(
          expected.isRemote
            ? "step_sendTeamsMessage_"
            : "step_sendPlaygroundMessage_",
        ),
      ),
      true,
      `${expected.caseId}: post-launch chat`,
    );
    assert.equal(
      generated.plan.steps.some(
        (step) =>
          step.step_id.startsWith(
            expected.assertion === "replied"
              ? "step_assertChatReplied_"
              : "step_assertChatContains_",
          ) &&
          (expected.assertion === "replied" ||
            step.description.includes(expected.assertion)),
      ),
      true,
      `${expected.caseId}: stable assertion`,
    );
  }
});

test("VCB-146: exactly ten retained DA template success plans have semantic replacements", async () => {
  const bundleDefinitions = [
    ["da-api-plugin-from-scratch.yml", 4],
    ["da-api-plugin-from-scratch-bearer.yml", 4],
    ["da-api-plugin-from-scratch-oauth.yml", 8],
    ["da-no-action.yml", 2],
    ["da-typespec-no-action.yml", 1],
  ];
  const expectedCases = [
    {
      fileName: "da-api-plugin-from-scratch.yml",
      caseId: "da-api-plugin-from-scratch-ts-local-copilot",
      workItemId: "35692262",
      selector: "None",
      language: "TypeScript",
      profile: "Debug in Copilot (Chrome)",
      filePaths: ["appPackage/ai-plugin.json", "src/functions/repairs.ts"],
      prompt: "show repair records assigned to karin blair",
      assertion: "Oil change",
      remoteLifecycle: false,
      provision: false,
    },
    {
      fileName: "da-api-plugin-from-scratch-bearer.yml",
      caseId: "da-api-plugin-from-scratch-api-key-ts-remote-copilot",
      workItemId: "28941598",
      selector: "API Key",
      language: "TypeScript",
      profile: "Preview in Copilot (Chrome)",
      filePaths: ["appPackage/ai-plugin.json", "src/functions/repairs.ts"],
      prompt: "show repair records assigned to karin blair",
      assertion: "Oil change",
      remoteLifecycle: true,
      provision: true,
      userEnvironment: ["dev", "SECRET_API_KEY", "${{var:app_name}}-api-key"],
    },
    {
      fileName: "da-api-plugin-from-scratch-bearer.yml",
      caseId: "da-api-plugin-from-scratch-api-key-js-remote-copilot",
      workItemId: "34628865",
      selector: "API Key",
      language: "JavaScript",
      profile: "Preview in Copilot (Chrome)",
      filePaths: ["appPackage/ai-plugin.json", "src/functions/repair.js"],
      prompt: "show repair records assigned to karin blair",
      assertion: "Oil change",
      remoteLifecycle: true,
      provision: true,
      userEnvironment: ["dev", "SECRET_API_KEY", "${{var:app_name}}-api-key"],
    },
    {
      fileName: "da-api-plugin-from-scratch-oauth.yml",
      caseId: "da-api-plugin-from-scratch-entra-js-local-copilot",
      workItemId: "34628872",
      selector: "Microsoft Entra",
      language: "JavaScript",
      profile: "Debug in Copilot (Chrome)",
      filePaths: ["appPackage/ai-plugin.json", "src/functions/repairs.js"],
      prompt: "show repair records assigned to karin blair",
      assertion: "Oil change",
      remoteLifecycle: false,
      provision: false,
    },
    {
      fileName: "da-api-plugin-from-scratch-oauth.yml",
      caseId: "da-api-plugin-from-scratch-entra-ts-remote-copilot",
      workItemId: "29417723",
      selector: "Microsoft Entra",
      language: "TypeScript",
      profile: "Preview in Copilot (Chrome)",
      filePaths: ["appPackage/ai-plugin.json", "src/functions/repairs.ts"],
      prompt: "show repair records assigned to karin blair",
      assertion: "Oil change",
      remoteLifecycle: true,
      provision: true,
    },
    {
      fileName: "da-api-plugin-from-scratch-oauth.yml",
      caseId: "da-api-plugin-from-scratch-entra-js-remote-copilot",
      workItemId: "34628887",
      selector: "Microsoft Entra",
      language: "JavaScript",
      profile: "Preview in Copilot (Chrome)",
      filePaths: ["appPackage/ai-plugin.json", "src/functions/repairs.js"],
      prompt: "show repair records assigned to karin blair",
      assertion: "Oil change",
      remoteLifecycle: true,
      provision: true,
    },
    {
      fileName: "da-api-plugin-from-scratch-oauth.yml",
      caseId: "da-api-plugin-from-scratch-oauth-ts-remote-copilot",
      workItemId: "28941947",
      selector: "OAuth",
      language: "TypeScript",
      profile: "Preview in Copilot (Chrome)",
      filePaths: ["appPackage/ai-plugin.json", "src/functions/repairs.ts"],
      prompt: "show repair records assigned to karin blair",
      assertion: "oauth-sign-in",
      remoteLifecycle: true,
      provision: true,
    },
    {
      fileName: "da-api-plugin-from-scratch-oauth.yml",
      caseId: "da-api-plugin-from-scratch-oauth-js-remote-copilot",
      workItemId: "34628911",
      selector: "OAuth",
      language: "JavaScript",
      profile: "Preview in Copilot (Chrome)",
      filePaths: ["appPackage/ai-plugin.json", "src/functions/repairs.js"],
      prompt: "show repair records assigned to karin blair",
      assertion: "oauth-sign-in",
      remoteLifecycle: true,
      provision: true,
    },
    {
      fileName: "da-no-action.yml",
      caseId: "da-no-action-local-copilot",
      workItemId: "35719162",
      selector: "No Action",
      profile: "Preview Local in Copilot (Chrome)",
      filePaths: ["appPackage/declarativeAgent.json"],
      prompt: "how can you assistant me?",
      assertion: "replied",
      remoteLifecycle: false,
      provision: false,
    },
    {
      fileName: "da-typespec-no-action.yml",
      caseId: "da-typespec-no-action-remote-preview",
      workItemId: "32237977",
      selector: "Start with TypeSpec for Microsoft 365 Copilot",
      profile: "Preview in Copilot (Chrome)",
      filePaths: ["src/agent/main.tsp", "src/agent/actions/github.tsp"],
      prompt: "how can you assistant me?",
      assertion: "replied",
      remoteLifecycle: false,
      provision: true,
    },
  ];
  const bundles = new Map();
  for (const [fileName, expectedCaseCount] of bundleDefinitions) {
    const result = await compileFixture(fileName, (sourceText) => sourceText);
    assert.equal(
      result.ok,
      true,
      `${fileName}: ${result.diagnostics?.[0]?.code}`,
    );
    assert.equal(result.value.length, expectedCaseCount, fileName);
    bundles.set(fileName, result.value);
  }

  const generatedCases = expectedCases.map((expected) => {
    const generated = bundles
      .get(expected.fileName)
      .find(({ caseId }) => caseId === expected.caseId);
    assert.notEqual(generated, undefined, expected.caseId);
    return [expected, generated];
  });
  assert.deepEqual(
    generatedCases.map(([expected, generated]) => [
      expected.caseId,
      generated.fileName,
    ]),
    expectedCases.map(({ caseId, fileName, selector }) => [
      caseId,
      `${selector
        .replace("Start with TypeSpec for Microsoft 365 Copilot", "da/typespec")
        .replace("No Action", "da/no-action")
        .replace(/^(None)$/, "da/api-plugin-from-scratch")
        .replace("API Key", "da/api-plugin-from-scratch-bearer")
        .replace(
          /^(Microsoft Entra|OAuth)$/,
          "da/api-plugin-from-scratch-oauth",
        )
        .replace(/[^a-z0-9]+/gi, "-")
        .replace(/^-|-$/g, "")
        .toLowerCase()}--${caseId}.json`,
    ]),
  );

  for (const [expected, generated] of generatedCases) {
    const { plan } = generated;
    assert.equal(
      plan.plan_metadata.description.workitem,
      expected.workItemId,
      expected.caseId,
    );
    assert.deepEqual(
      plan.plan_metadata.tags.filter((tag) => tag.startsWith("feature_flag:")),
      [],
      `${expected.caseId}: feature flags`,
    );
    const typedValues = plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    for (const value of [
      expected.selector,
      expected.language,
      expected.profile,
      expected.prompt,
    ].filter((value) => value !== undefined)) {
      assert.equal(
        typedValues.includes(value),
        true,
        `${expected.caseId}: ${value}`,
      );
    }

    const fileAssertions = readFileAssertions(plan);
    for (const filePath of expected.filePaths) {
      assert.equal(
        fileAssertions.some((assertion) => assertion.path === filePath),
        true,
        `${expected.caseId}: ${filePath}`,
      );
    }

    const hasStep = (prefix) =>
      plan.steps.some((step) => step.step_id.startsWith(prefix));
    assert.equal(
      hasStep("step_signInAzure_"),
      expected.remoteLifecycle,
      `${expected.caseId}: Azure login`,
    );
    assert.equal(
      ["step_signInM365_", "step_signInM365FromPicker_"].some(hasStep),
      true,
      `${expected.caseId}: Microsoft 365 login`,
    );
    assert.equal(
      typedValues.includes("Microsoft 365 Agents: Provision"),
      expected.provision,
      `${expected.caseId}: provision`,
    );
    assert.equal(
      typedValues.includes("Microsoft 365 Agents: Deploy"),
      expected.remoteLifecycle,
      `${expected.caseId}: deploy`,
    );
    assert.equal(
      hasStep("step_sendCopilotMessage_"),
      true,
      `${expected.caseId}: chat prompt`,
    );

    if (expected.assertion === "oauth-sign-in") {
      assert.equal(
        plan.steps.some((step) =>
          step.description.includes(
            "accessible name that starts with Sign in to",
          ),
        ),
        true,
        `${expected.caseId}: OAuth sign-in`,
      );
      assert.equal(
        plan.steps.some((step) =>
          step.description.includes("action-consent Allow button is visible"),
        ),
        true,
        `${expected.caseId}: action consent`,
      );
    } else if (expected.assertion === "replied") {
      assert.equal(
        hasStep("step_assertChatReplied_"),
        true,
        `${expected.caseId}: reply`,
      );
    } else {
      assert.equal(
        plan.steps.some(
          (step) =>
            step.step_id.startsWith("step_assertChatContains_") &&
            step.description.includes(expected.assertion),
        ),
        true,
        `${expected.caseId}: repair result`,
      );
      assert.equal(
        plan.steps.some((step) =>
          step.description.includes("action-consent Allow button is visible"),
        ),
        true,
        `${expected.caseId}: action consent`,
      );
    }

    const userEnvironmentSteps = plan.steps.filter((step) =>
      step.step_id.startsWith("step_setUserEnvironmentVariable_"),
    );
    const userEnvironment = userEnvironmentSteps
      .filter((step) => step.step_id.includes("_typeCommand_"))
      .map((command) => {
        const suffix = command.step_id.split("_typeCommand_")[1];
        const value = userEnvironmentSteps.find(
          (step) =>
            step.step_id ===
            `step_setUserEnvironmentVariable_typeValue_${suffix}`,
        );
        return [
          command.parameters.text.match(/TARGET_KEY="([^"]+)"/)?.[1],
          command.parameters.text.match(/VARIABLE_NAME="([^"]+)"/)?.[1],
          value?.parameters.text,
        ];
      });
    assert.deepEqual(
      userEnvironment,
      expected.userEnvironment === undefined ? [] : [expected.userEnvironment],
      `${expected.caseId}: user environment`,
    );
    assert.equal(
      plan.steps.some((step) =>
        step.step_id.startsWith("step_setLocalUserEnvironmentVariable_"),
      ),
      false,
      `${expected.caseId}: local user environment`,
    );
    if (expected.userEnvironment !== undefined) {
      assert.equal(
        userEnvironmentSteps.every((step) =>
          step.tags.includes("operation:user-environment"),
        ),
        true,
        `${expected.caseId}: user environment tags`,
      );
      assert.equal(
        plan.steps.some((step) =>
          step.description.includes(expected.userEnvironment[2]),
        ),
        false,
        `${expected.caseId}: credential description`,
      );
    }
  }
});

test("VCB-147: Preview Local in Copilot reaches chat readiness with only M365 login", async () => {
  const result = await compileFixture("da-no-action.yml", (sourceText) =>
    sourceText
      .replace("        provision,\n", "")
      .replace(
        'profile: "Preview in Copilot (Chrome)"',
        'profile: "Preview Local in Copilot (Chrome)"',
      )
      .replace("profileSelection: second", "profileSelection: first"),
  );
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const generated = result.value.find(
    ({ caseId }) => caseId === "da-no-action-remote-preview",
  );
  const typedValues = generated.plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.equal(typedValues.includes("Preview Local in Copilot (Chrome)"), true);
  assert.equal(
    generated.plan.steps.some((step) =>
      step.step_id.startsWith("step_browserM365SignIn_"),
    ),
    true,
  );
  assert.equal(
    generated.plan.steps.some((step) =>
      step.description.includes(
        "Microsoft 365 Copilot shows an agent's chat open in the main section with a visible message input",
      ),
    ),
    true,
  );
  assert.equal(
    typedValues.some((value) =>
      [
        "Microsoft 365 Agents: Provision",
        "Microsoft 365 Agents: Deploy",
      ].includes(value),
    ),
    false,
  );
  assert.equal(
    generated.plan.steps.some((step) =>
      step.step_id.startsWith("step_signInAzure_"),
    ),
    false,
  );
});

function compileInlineSource(sourceText, sourceName) {
  return compileCaseBundle({
    compileStep: createSemanticStepCompiler(),
    sourcePath: `cases/${sourceName}`,
    sourceText,
  });
}

function readFileAssertions(plan) {
  return plan.steps.flatMap((step) => {
    if (!step.tags?.includes("assertion:file")) {
      return [];
    }
    const args = step.parameters.args ?? [];
    const assertion = {
      path: undefined,
      exists: undefined,
      contains: [],
      notContains: [],
    };
    for (let index = 1; index < args.length; index += 1) {
      const flag = args[index];
      if (flag === "--path") {
        assertion.path = args[index + 1];
        index += 1;
      } else if (flag === "--exists") {
        assertion.exists = true;
      } else if (flag === "--absent") {
        assertion.exists = false;
      } else if (flag === "--contains") {
        assertion.contains.push(args[index + 1]);
        index += 1;
      } else if (flag === "--not-contains") {
        assertion.notContains.push(args[index + 1]);
        index += 1;
      } else if (flag === "--wait-seconds") {
        index += 1;
      }
    }
    return [assertion];
  });
}

function assertRecordedClick(plan, x, y, preconditions) {
  const click = plan.steps.find(
    (step) =>
      step.tool === "click" &&
      step.parameters.x === x &&
      step.parameters.y === y,
  );
  assert.notEqual(click, undefined, `missing recorded click at (${x}, ${y})`);
  assert.deepEqual(click.preconditions, preconditions);
}

test("VCB-148: rejected scaffold text attempts preserve both recorded app-name failures", () => {
  const sourceText = `version: 1
cases:
  - id: tab-name-rejections
    scenarioId: VCB-148
    workItemIds: [148]
    steps: [scaffold, check]
steps:
  scaffold:
    type: scaffold
    with:
      template: non-sso-tab
      answers:
        - question: workspaceFolder
          value: default
        - type: rejectedScaffoldTextAttempt
          with:
            question: appName
            reason: invalidCharacters
        - type: rejectedScaffoldTextAttempt
          with:
            question: appName
            reason: overlength
        - question: appName
          type: text
          value: "\${{var:app_name:vscuse_app_#####}}"
  check:
    type: checks
    with:
      - type: file
        path: m365agents.yml
        expect: { exists: true }
`;
  const result = compileInlineSource(sourceText, "vscuse-vcb-148.yml");
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const plan = result.value[0].plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  const invalidIndex = typedValues.indexOf("g#ed!-k?/h");
  const overlengthIndex = typedValues.indexOf(
    "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa",
  );
  const acceptedIndex = typedValues.indexOf(
    "${{var:app_name:vscuse_app_#####}}",
  );
  assert.equal(invalidIndex >= 0, true);
  assert.equal(invalidIndex < overlengthIndex, true);
  assert.equal(overlengthIndex < acceptedIndex, true);
  assert.equal(
    plan.steps.some((step) =>
      step.description.includes(
        "App name needs to begin with letters, include minimum two letters or digits, and exclude certain special characters.",
      ),
    ),
    true,
  );
  assert.equal(
    plan.steps.some((step) =>
      step.description.includes("App name is longer than the 30 characters."),
    ),
    true,
  );
  assertRecordedClick(plan, 228, 15, [
    "dhash:228:15:16:5:aac01865ca94b8d7",
    "dhash:228:15:96:5:3070703335b41230",
    "dhash:228:15:0:10:e0b89494b2717075",
  ]);
  assertRecordedClick(plan, 368, 75, [
    "dhash:368:75:16:5:60156a655559999b",
    "dhash:368:75:96:5:94222286a2460e00",
    "dhash:368:75:0:10:f0b09494b2717075",
  ]);
  assertRecordedClick(plan, 225, 21, [
    "dhash:225:21:16:5:9332656ca5928ae5",
    "dhash:225:21:96:5:b47272b0301919b4",
    "dhash:225:21:0:10:e0b89494b2717075",
  ]);
  assertRecordedClick(plan, 322, 72, [
    "dhash:322:72:16:5:00014033cb8ab6a6",
    "dhash:322:72:96:5:44a2b249ca120860",
    "dhash:322:72:0:10:f0b09494b2717075",
  ]);

  for (const [label, invalidSource] of [
    [
      "unknown reason",
      sourceText.replace("reason: invalidCharacters", "reason: unsupported"),
    ],
    [
      "missing question",
      sourceText.replace("            question: appName\n", ""),
    ],
    [
      "extra field",
      sourceText.replace(
        "            reason: invalidCharacters",
        "            reason: invalidCharacters\n            text: forbidden",
      ),
    ],
    [
      "reordered attempts",
      sourceText
        .replace("reason: invalidCharacters", "reason: placeholder")
        .replace("reason: overlength", "reason: invalidCharacters")
        .replace("reason: placeholder", "reason: overlength"),
    ],
    [
      "unsupported template",
      sourceText.replace("template: non-sso-tab", "template: default-bot"),
    ],
  ]) {
    const invalid = compileInlineSource(
      invalidSource,
      `vscuse-vcb-148-${label}.yml`,
    );
    assert.equal(invalid.ok, false, label);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_REJECTED_SCAFFOLD_TEXT_ATTEMPT_INPUT_INVALID",
      label,
    );
  }
});

test("VCB-157: the overlength return assertion describes only the visible folder prompt", async () => {
  const result = await compileFixture(
    "feature-basic-tab-local-debug.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const folderAssertion = result.value[0].plan.steps.find((step) =>
    step.step_id.startsWith("step_rejectedOverlengthAppName_assertFolder_"),
  );
  assert.notEqual(folderAssertion, undefined);
  assert.equal(
    folderAssertion.description,
    "@assertion the Workspace Folder prompt is visible and Default folder is selectable.",
  );
});

test("VCB-163: the overlength entry assertion describes only the visible app-name prompt", async () => {
  const result = await compileFixture(
    "feature-basic-tab-local-debug.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const promptAssertion = result.value[0].plan.steps.find((step) =>
    step.step_id.startsWith("step_rejectedOverlengthAppName_assertPrompt_"),
  );
  assert.notEqual(promptAssertion, undefined);
  assert.equal(
    promptAssertion.description,
    "@assertion the Application Name prompt is visible and ready for text input.",
  );
});

test("VCB-166: Web Search capabilities compile guarded URL and all-web flows", async () => {
  const yaml = require("yaml");
  for (const input of [
    { capability: "webSearch", searchType: "url", url: "https://example.com" },
    { capability: "webSearch", searchType: "all" },
  ]) {
    const result = await compileFixture("da-no-action.yml", (sourceText) => {
      const source = yaml.parse(sourceText);
      source.cases = [
        {
          ...source.cases[0],
          steps: ["scaffold-da-no-action", "check-da-no-action", "web-search"],
        },
      ];
      source.steps["web-search"] = { type: "addDaCapability", with: input };
      return yaml.stringify(source);
    });
    assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
    const steps = result.value[0].plan.steps;
    const commandIndex = steps.findIndex(
      (step) => step.parameters.text === "Microsoft 365 Agents: Add Capability",
    );
    assert.ok(commandIndex >= 0);
    assert.equal(
      steps
        .slice(commandIndex)
        .some((step) => step.parameters.text === "Web Search"),
      true,
    );
    assert.equal(
      steps
        .slice(commandIndex)
        .some((step) => step.parameters.text === "https://example.com"),
      input.searchType === "url",
    );
    assert.equal(
      steps.slice(commandIndex).some((step) => step.parameters.keys === "f5"),
      false,
    );
  }
});

test("VCB-166: Web Search rejects ambiguous or unsafe capability inputs", async () => {
  const yaml = require("yaml");
  for (const input of [
    { capability: "webSearch", searchType: "url" },
    { capability: "webSearch", searchType: "url", url: "http://example.com" },
    {
      capability: "webSearch",
      searchType: "url",
      url: "https://example.com\ncommand",
    },
    { capability: "webSearch", searchType: "all", url: "https://example.com" },
    { capability: "webSearch", searchType: "unknown" },
    { capability: "webSearch", searchType: "all", extra: true },
  ]) {
    const result = await compileFixture("da-no-action.yml", (sourceText) => {
      const source = yaml.parse(sourceText);
      source.cases = [
        {
          ...source.cases[0],
          steps: ["scaffold-da-no-action", "check-da-no-action", "web-search"],
        },
      ];
      source.steps["web-search"] = { type: "addDaCapability", with: input };
      return yaml.stringify(source);
    });
    assert.equal(result.ok, false);
    assert.equal(
      result.diagnostics[0].code,
      "VCB_ADD_DA_CAPABILITY_INPUT_INVALID",
    );
  }
});

test("VCB-166: Web Search case sources independently cover URL and all-web replacement", async () => {
  const result = await compileFixture(
    "feature-da-web-search.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  assert.deepEqual(
    result.value.map((generated) => generated.caseId),
    ["feature-da-web-search-url", "feature-da-web-search-replace-all"],
  );
  for (const generated of result.value) {
    assert.equal(generated.plan.plan_metadata.description.workitem, "31662789");
    assert.equal(
      generated.plan.plan_metadata.execution_order.some((step) =>
        step.startsWith("plan_r_"),
      ),
      false,
    );
    assert.equal(
      generated.plan.steps.filter(
        (step) =>
          step.parameters.text === "Microsoft 365 Agents: Create New Agent/App",
      ).length,
      1,
    );
  }
  assert.equal(
    result.value[0].plan.steps.filter((step) =>
      step.step_id.includes("clickPrimaryAction_assertDialog"),
    ).length,
    1,
  );
  assert.equal(
    result.value[1].plan.steps.filter((step) =>
      step.step_id.includes("clickPrimaryAction_assertDialog"),
    ).length,
    3,
  );
  assert.equal(
    result.value[1].plan.steps.some(
      (step) => step.parameters.text === "Search all content on the web",
    ),
    true,
  );
});

test("VCB-207: destructive resource-group reprovision recordings are retired with shared L1 coverage retained", async () => {
  const mapping = await fs.readFile(
    path.join(casesDirectory, "legacy-case-mapping.md"),
    "utf8",
  );
  for (const [fileName, workItem] of [
    ["Feature_Del_Resource_Group_And_Reprovision_For_Bot.json", 10744682],
    ["Feature_Del_Resource_Group_And_Reprovision_For_Tab.json", 10744678],
  ]) {
    assert.equal(
      fsSync.existsSync(path.join(casesDirectory, "..", "plans", fileName)),
      false,
      fileName,
    );
    assert.match(
      mapping,
      new RegExp(
        `\`${fileName.replaceAll(".", "\\.")}\`[^\\n]*Retired[^\\n]*${workItem}`,
      ),
      fileName,
    );
  }
  assert.ok(mapping.includes("ResourceGroupNotFound"));
  assert.ok(mapping.includes("ResourceGroupNotExistError"));
  assert.ok(mapping.includes("tests/component/driver/arm/utils.test.ts"));
  for (const [source, caseId] of [
    ["default-bot.yml", "simple-bot-ts-remote-teams"],
    ["non-sso-tab.yml", "tab-ts-remote-teams"],
  ]) {
    const result = await compileFixture(source, (sourceText) => sourceText);
    assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
    const remoteCase = result.value.find((entry) => entry.caseId === caseId);
    assert.ok(remoteCase, caseId);
    for (const operation of ["Provision", "Deploy"]) {
      assert.ok(
        remoteCase.plan.steps.some(
          (step) =>
            step.parameters.text === `Microsoft 365 Agents: ${operation}`,
        ),
        `${caseId}: ${operation}`,
      );
    }
  }
});

test("VCB-167: standalone README checks are retired while project readiness remains", async () => {
  for (const relativePath of [
    "cases/feature-readme-da.yml",
    "cases/feature-readme-basic-cea.yml",
    "cases/feature-readme-tab.yml",
    "components/initialization/assert-readme-rendered.json.tpl",
    "plans/feature-readme-da-no-action.json",
    "plans/feature-readme-basic-cea-ts.json",
    "plans/feature-readme-tab-ts.json",
    "plans/Template_And_Sample_Readme_Verification.json",
  ]) {
    assert.equal(
      fsSync.existsSync(path.join(casesDirectory, "..", relativePath)),
      false,
      relativePath,
    );
  }
  const mapping = await fs.readFile(
    path.join(casesDirectory, "legacy-case-mapping.md"),
    "utf8",
  );
  assert.match(
    mapping,
    /\| `Template_And_Sample_Readme_Verification\.json`\s+\| Retired\s+\|[^\n]*scope decision/,
  );
  const result = await compileFixture("da-no-action.yml", (sourceText) => {
    const yaml = require("yaml");
    const source = yaml.parse(sourceText);
    source.cases = [
      {
        ...source.cases[0],
        steps: ["scaffold-da-no-action", "check-da-no-action"],
      },
    ];
    return yaml.stringify(source);
  });
  assert.equal(result.ok, true, JSON.stringify(result.diagnostics));
  assert.equal(
    result.value[0].plan.steps.find((step) =>
      step.step_id.includes("assertProjectWindowReady"),
    ).description,
    "@assertion the Preview README.md editor tab is open in Visual Studio Code.",
  );
  const unsupported = await compileFixture("da-no-action.yml", (sourceText) => {
    const yaml = require("yaml");
    const source = yaml.parse(sourceText);
    source.cases = [
      {
        ...source.cases[0],
        steps: ["scaffold-da-no-action", "check-da-no-action", "readme"],
      },
    ];
    source.steps.readme = { type: "checks", with: [{ type: "readme" }] };
    return yaml.stringify(source);
  });
  assert.equal(unsupported.ok, false);
  assert.equal(unsupported.diagnostics[0].code, "VCB_CHECK_ADAPTER_UNKNOWN");
});

test("VCB-149: addDaCapability adds the recorded Copilot connector and rejects unsafe input", () => {
  const sourceText = `version: 1
cases:
  - id: add-connector
    scenarioId: VCB-149
    workItemIds: [149]
    steps: [scaffold, check, add-connector, verify]
steps:
  scaffold:
    type: scaffold
    with:
      template: da/no-action
      answers:
        - question: appName
          type: text
          value: "\${{var:app_name:vscuse_app_#####}}"
  check:
    type: checks
    with:
      - type: file
        path: appPackage/declarativeAgent.json
        expect: { exists: true }
  add-connector:
    type: addDaCapability
    with:
      capability: copilotConnector
      connectionId: testconnector
  verify:
    type: checks
    with:
      - type: file
        path: appPackage/declarativeAgent.json
        expect: { contains: [testconnector] }
`;
  const result = compileInlineSource(sourceText, "vscuse-vcb-149.yml");
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const plan = result.value[0].plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  for (const value of [
    "Microsoft 365 Agents: Add Capability",
    "Copilot connector",
    "Enter a Copilot connector Connection ID",
    "testconnector",
  ]) {
    assert.equal(typedValues.includes(value), true, value);
  }
  assertRecordedClick(plan, 367, 75, [
    "dhash:367:75:16:5:00649b6452d25256",
    "dhash:367:75:96:5:0000902029c80000",
    "dhash:367:75:0:10:d0202223a62c2c2d",
  ]);
  assertRecordedClick(plan, 495, 116, [
    "dhash:495:116:16:5:c6d6b626b7de208c",
    "dhash:495:116:96:5:0008609818640800",
    "dhash:495:116:0:10:52322e6363636c2d",
  ]);

  for (const [label, invalidSource] of [
    [
      "unsupported capability",
      sourceText.replace("copilotConnector", "webSearch"),
    ],
    [
      "unsafe connection ID",
      sourceText.replace("testconnector", "test/connector"),
    ],
    [
      "missing connection ID",
      sourceText.replace("\n      connectionId: testconnector", ""),
    ],
    [
      "extra field",
      sourceText.replace(
        "      connectionId: testconnector",
        "      connectionId: testconnector\n      manifest: custom.json",
      ),
    ],
    [
      "unsupported template",
      sourceText.replace("template: da/no-action", "template: default-bot"),
    ],
  ]) {
    const invalid = compileInlineSource(
      invalidSource,
      `vscuse-vcb-149-${label}.yml`,
    );
    assert.equal(invalid.ok, false, label);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_ADD_DA_CAPABILITY_INPUT_INVALID",
      label,
    );
  }
});

test("VCB-150: addDaAction adds the recorded OpenAPI action without tenant-policy provisioning", () => {
  const sourceText = `version: 1
cases:
  - id: add-action
    scenarioId: VCB-150
    workItemIds: [150]
    steps: [scaffold, check, add-action, verify]
steps:
  scaffold:
    type: scaffold
    with:
      template: da/no-action
      answers:
        - question: appName
          type: text
          value: "\${{var:app_name:vscuse_app_#####}}"
  check:
    type: checks
    with:
      - type: file
        path: appPackage/declarativeAgent.json
        expect: { exists: true }
  add-action:
    type: addDaAction
    with:
      source: openapi
      url: https://raw.githubusercontent.com/huimiu/api-spec-example/main/repair-service.yml
      operations: all
  verify:
    type: checks
    with:
      - type: file
        path: appPackage/ai-plugin.json
        expect: { exists: true }
      - type: file
        path: appPackage/apiSpecificationFile/openapi.yaml
        expect: { exists: true }
      - type: file
        path: appPackage/declarativeAgent.json
        expect: { contains: ['"id": "action_1"'] }
`;
  const result = compileInlineSource(sourceText, "vscuse-vcb-150.yml");
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const plan = result.value[0].plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.equal(typedValues.includes("Microsoft 365 Agents: Add Action"), true);
  assert.equal(
    typedValues.includes(
      "https://raw.githubusercontent.com/huimiu/api-spec-example/main/repair-service.yml",
    ),
    true,
  );
  assert.equal(
    plan.steps.some(
      (step) =>
        step.description ===
        "@assertion the active prompt titled Enter OpenAPI Document URL is visible.",
    ),
    true,
  );
  assert.equal(typedValues.includes("Microsoft 365 Agents: Provision"), false);
  assert.equal(
    plan.steps.some((step) =>
      step.description.includes("Advanced declarative agent can't be deployed"),
    ),
    false,
  );
  assertRecordedClick(plan, 229, 53, [
    "dhash:229:53:16:5:84840404040c4946",
    "dhash:229:53:96:5:74746c7ebd5654ed",
    "dhash:229:53:0:10:444c226363626421",
  ]);
  assertRecordedClick(plan, 782, 56, [
    "dhash:782:56:16:5:ccd4d7c0d2c8e864",
    "dhash:782:56:96:5:142498991872301c",
    "dhash:782:56:0:10:444c2263666c6c2d",
  ]);
  assertRecordedClick(plan, 442, 81, [
    "dhash:442:81:16:5:636a0aaafb600aa1",
    "dhash:442:81:96:5:00012ed251080000",
    "dhash:442:81:0:10:d0282263666c6c2d",
  ]);
  assertRecordedClick(plan, 481, 112, [
    "dhash:481:112:16:5:12c034305256cac9",
    "dhash:481:112:96:5:0000304604300200",
    "dhash:481:112:0:10:72322e6363636421",
  ]);
  const assertionByPath = new Map(
    readFileAssertions(plan).map((assertion) => [assertion.path, assertion]),
  );
  assert.equal(assertionByPath.has("appPackage/ai-plugin.json"), true);
  assert.equal(
    assertionByPath.has("appPackage/apiSpecificationFile/openapi.yaml"),
    true,
  );
  assert.deepEqual(
    assertionByPath.get("appPackage/declarativeAgent.json").contains,
    ['"id": "action_1"'],
  );

  for (const [label, invalidSource] of [
    [
      "unsupported source",
      sourceText.replace("source: openapi", "source: mcp"),
    ],
    ["non-HTTPS URL", sourceText.replace("https://raw.", "http://raw.")],
    [
      "missing URL",
      sourceText.replace(
        "\n      url: https://raw.githubusercontent.com/huimiu/api-spec-example/main/repair-service.yml",
        "",
      ),
    ],
    [
      "unsupported operations",
      sourceText.replace("operations: all", "operations: one"),
    ],
    [
      "extra field",
      sourceText.replace(
        "      operations: all",
        "      operations: all\n      manifest: custom.json",
      ),
    ],
    [
      "unsupported template",
      sourceText.replace("template: da/no-action", "template: default-bot"),
    ],
  ]) {
    const invalid = compileInlineSource(
      invalidSource,
      `vscuse-vcb-150-${label}.yml`,
    );
    assert.equal(invalid.ok, false, label);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_ADD_DA_ACTION_INPUT_INVALID",
      label,
    );
  }
});

test("VCB-151: regenerateDaAction selects a supported operation without pointer coordinates", () => {
  const sourceText = `version: 1
cases:
  - id: regenerate-action
    scenarioId: VCB-151
    workItemIds: [151]
    steps: [scaffold, check, regenerate, verify]
steps:
  scaffold:
    type: scaffold
    with:
      template: da/api-plugin-from-existing-api
      answers:
        - question: apiSpecLocation
          type: text
          value: https://raw.githubusercontent.com/SLdragon/example-openapi-spec/675fd5e0bf33ac3c4cb77a4eb51fc80461caff1d/real-no-auth.yaml
        - question: apiOperations
          type: multiSelect
          value: all
        - question: appName
          type: text
          value: "\${{var:app_name:vscuse_app_#####}}"
  check:
    type: checks
    with:
      - type: file
        path: appPackage/ai-plugin.json
        expect: { exists: true }
  regenerate:
    type: regenerateDaAction
    with:
      operationId: listRepairs
  verify:
    type: checks
    with:
      - type: file
        path: appPackage/ai-plugin.json
        expect: { contains: [listRepairs] }
`;
  const result = compileInlineSource(sourceText, "vscuse-vcb-151.yml");
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const plan = result.value[0].plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.equal(
    typedValues.includes("Microsoft 365 Agents: Regenerate Action"),
    true,
  );
  assertRecordedClick(plan, 322, 77, [
    "dhash:322:77:16:5:00c0202020201060",
    "dhash:322:77:96:5:0000ba40c4b86060",
    "dhash:322:77:0:10:5024226363636421",
  ]);
  assert.equal(
    plan.steps.some(
      (step) =>
        step.description ===
        "@assertion the active multi-select prompt titled Select operation(s) Copilot can interact with. is visible.",
    ),
    true,
  );
  const operationPromptIndex = plan.steps.findIndex(
    (step) =>
      step.description ===
      "@assertion the active multi-select prompt titled Select operation(s) Copilot can interact with. is visible.",
  );
  const confirmationIndex = plan.steps.findIndex((step) =>
    step.step_id.startsWith("step_regenerateDaActionConfirm_assert_"),
  );
  assert.notEqual(operationPromptIndex, -1);
  assert.notEqual(confirmationIndex, -1);
  assert.equal(
    plan.steps
      .slice(operationPromptIndex, confirmationIndex)
      .some((step) => step.tool === "click"),
    false,
  );
  assert.equal(
    plan.steps.some(
      (step) =>
        step.tool === "key_press" &&
        step.parameters.key === "space" &&
        step.description ===
          "Press Space to check every option of the multi-select prompt.",
    ),
    true,
  );
  assert.equal(
    plan.steps.some(
      (step) =>
        step.tool === "click" &&
        step.parameters.x === 235 &&
        step.parameters.y === 258,
    ),
    false,
  );
  assertRecordedClick(plan, 494, 118, [
    "dhash:494:118:16:5:88953db1cd224900",
    "dhash:494:118:96:5:0028c0a323c40200",
    "dhash:494:118:0:10:72322e6363636421",
  ]);
  assert.equal(
    readFileAssertions(plan).some(
      (assertion) =>
        assertion.path === "appPackage/ai-plugin.json" &&
        assertion.contains.includes("listRepairs"),
    ),
    true,
  );

  for (const [label, invalidSource] of [
    ["unsupported operation", sourceText.replace("listRepairs", "getPetById")],
    [
      "missing operation",
      sourceText.replace("\n      operationId: listRepairs", ""),
    ],
    [
      "extra field",
      sourceText.replace(
        "      operationId: listRepairs",
        "      operationId: listRepairs\n      file: custom.json",
      ),
    ],
    [
      "unsupported template",
      sourceText.replace(
        "template: da/api-plugin-from-existing-api",
        "template: da/no-action",
      ),
    ],
  ]) {
    const invalid = compileInlineSource(
      invalidSource,
      `vscuse-vcb-151-${label}.yml`,
    );
    assert.equal(invalid.ok, false, label);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_REGENERATE_DA_ACTION_INPUT_INVALID",
      label,
    );
  }
});

test("VCB-158: regeneration selects a pinned supported no-auth operation", async () => {
  const result = await compileFixture(
    "feature-da-regenerate-action.yml",
    (sourceText) => sourceText,
  );
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const plan = result.value[0].plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.equal(
    typedValues.includes(
      "https://raw.githubusercontent.com/SLdragon/example-openapi-spec/675fd5e0bf33ac3c4cb77a4eb51fc80461caff1d/real-no-auth.yaml",
    ),
    true,
  );
  assert.equal(
    plan.steps.some(
      (step) =>
        step.description ===
        "@assertion the active multi-select prompt titled Select operation(s) Copilot can interact with. is visible.",
    ),
    true,
  );
  assert.equal(
    plan.steps.some((step) =>
      step.step_id.startsWith("step_regenerateDaActionSelectFindByStatus_"),
    ),
    false,
  );
  assert.equal(
    readFileAssertions(plan).some(
      (assertion) =>
        assertion.path === "appPackage/ai-plugin.json" &&
        assertion.contains.includes("listRepairs"),
    ),
    true,
  );
  for (const [label, mutate] of [
    [
      "mismatched source",
      (sourceText) =>
        sourceText.replace(
          "https://raw.githubusercontent.com/SLdragon/example-openapi-spec/675fd5e0bf33ac3c4cb77a4eb51fc80461caff1d/real-no-auth.yaml",
          "https://raw.githubusercontent.com/SLdragon/example-openapi-spec/refs/heads/main/petstore-official.yaml",
        ),
    ],
    [
      "missing select-all answer",
      (sourceText) =>
        sourceText.replace(
          `        - question: apiOperations
          type: multiSelect
          value: all
`,
          "",
        ),
    ],
  ]) {
    const invalid = await compileFixture(
      "feature-da-regenerate-action.yml",
      mutate,
    );
    assert.equal(invalid.ok, false, label);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_REGENERATE_DA_ACTION_INPUT_INVALID",
      label,
    );
  }
  assert.equal(
    plan.steps.some(
      (step) =>
        step.description ===
        '@assertion a visible Visual Studio Code notification contains the literal text Action "action_1" updated successfully.. A notification with different text, including an in-progress notification, does not satisfy this assertion.',
    ),
    true,
  );
  const actionGroundingIndex = plan.steps.findIndex((step) =>
    readFileAssertions({ steps: [step] }).some(
      (assertion) =>
        assertion.path === "appPackage/declarativeAgent.json" &&
        assertion.contains.includes('"id": "action_1"'),
    ),
  );
  const confirmationIndex = plan.steps.findIndex((step) =>
    step.step_id.startsWith("step_regenerateDaActionConfirm_click_"),
  );
  const successIndex = plan.steps.findIndex((step) =>
    step.step_id.startsWith("step_assertNotificationContains_assert_"),
  );
  const finalCheckIndex = plan.steps.findIndex((step) =>
    readFileAssertions({ steps: [step] }).some(
      (assertion) =>
        assertion.path === "appPackage/ai-plugin.json" &&
        assertion.contains.includes("listRepairs"),
    ),
  );
  assert.equal(
    actionGroundingIndex < confirmationIndex &&
      confirmationIndex < successIndex &&
      successIndex < finalCheckIndex,
    true,
  );
});

function createPackageSource({
  includePackage = true,
  includePublish = false,
} = {}) {
  const caseSteps = [
    "scaffold",
    "check",
    "login-m365",
    "target-local",
    "open-app",
    ...(includePackage ? ["package-app"] : []),
    ...(includePublish ? ["publish"] : []),
  ];
  return `version: 1
cases:
  - id: package-and-publish
    scenarioId: VCB-152
    workItemIds: [152]
    steps: [${caseSteps.join(", ")}]
steps:
  scaffold:
    type: scaffold
    with:
      template: default-bot
      answers:
        - question: appName
          type: text
          value: "\${{var:app_name:vscuse_app_#####}}"
  check:
    type: checks
    with:
      - type: file
        path: appPackage/manifest.json
        expect: { exists: true }
  login-m365:
    type: login
    with:
      type: m365
      account: "\${{env:M365_ACCOUNT_NAME}}"
      password: "\${{secret:M365_ACCOUNT_PASSWORD}}"
  target-local:
    type: target
    with:
      profile: "Debug in Teams (Chrome)"
      profileSelection: first
  open-app:
    type: open
    with: { kind: app, destination: chat }
  package-app:
    type: packageApp
    with:
      environment: local
  publish:
    type: publishDeveloperPortal
${includePublish ? "" : ""}
`;
}

test("VCB-152: packageApp preserves the recorded local package flow and rejects invalid state", () => {
  const sourceText = createPackageSource();
  const result = compileInlineSource(sourceText, "vscuse-vcb-152.yml");
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const plan = result.value[0].plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.equal(
    typedValues.includes("Microsoft 365 Agents: Zip App Package"),
    true,
  );
  assert.equal(typedValues.includes("local"), true);
  assert.equal(
    plan.steps.some((step) =>
      step.description.includes("App package successfully built at"),
    ),
    true,
  );
  assertRecordedClick(plan, 1002, 16, [
    "dhash:1002:16:16:5:2a14629919474709",
    "dhash:1002:16:96:5:d2233323c228c6e6",
    "dhash:1002:16:0:10:38bcb08e8eb681a1",
  ]);
  assertRecordedClick(plan, 394, 76, [
    "dhash:394:76:16:5:21a65953529ab34e",
    "dhash:394:76:96:5:0005804505010000",
    "dhash:394:76:0:10:d0832723b2292168",
  ]);

  for (const [label, invalidSource] of [
    [
      "unsupported environment",
      sourceText.replace("environment: local", "environment: dev"),
    ],
    [
      "missing environment",
      sourceText.replace("\n      environment: local", ""),
    ],
    [
      "extra field",
      sourceText.replace(
        "      environment: local",
        "      environment: local\n      manifest: custom.json",
      ),
    ],
    [
      "unsupported template",
      sourceText.replace("template: default-bot", "template: weather-agent"),
    ],
    [
      "missing chat-ready",
      sourceText.replace("open-app, package-app", "package-app"),
    ],
  ]) {
    const invalid = compileInlineSource(
      invalidSource,
      `vscuse-vcb-152-${label}.yml`,
    );
    assert.equal(invalid.ok, false, label);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_PACKAGE_APP_INPUT_INVALID",
      label,
    );
  }
});

test("VCB-252: Developer Portal waits for publish readiness after redirect without reloading", () => {
  const result = compileInlineSource(
    createPackageSource({ includePublish: true }),
    "vscuse-vcb-252.yml",
  );
  assert.ok(result.ok, JSON.stringify(result.diagnostics));
  const { steps } = result.value[0].plan;
  const redirect = steps.findIndex((step) =>
    step.step_id.startsWith("step_publishDeveloperPortal_assertRedirected_"),
  );
  assert.ok(redirect >= 0);
  const [url, ready, publish, submitted] = steps.slice(redirect, redirect + 4);
  assert.match(url.description, /\/distributions\/app-catalog/);
  assert.equal(ready.agent, "assertion");
  assert.match(ready.description, /Publish your app/);
  assert.deepEqual(ready.depends_on, [url.step_id]);
  assert.equal(publish.tool, "click");
  assert.deepEqual(publish.depends_on, [ready.step_id]);
  assert.match(submitted.description, /Status Submitted/);
  assert.deepEqual(submitted.depends_on, [publish.step_id]);
});

test("VCB-153: publishDeveloperPortal preserves every remaining recorded pointer precondition", () => {
  const sourceText = createPackageSource({ includePublish: true });
  const result = compileInlineSource(sourceText, "vscuse-vcb-153.yml");
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const plan = result.value[0].plan;
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  assert.equal(
    typedValues.includes(
      "Microsoft 365 Agents: Publish to Store in Developer Portal",
    ),
    true,
  );
  assert.equal(typedValues.includes("${{secret:M365_ACCOUNT_PASSWORD}}"), true);
  const signIn = plan.steps.filter((step) =>
    step.step_id.startsWith("step_developerPortalSignIn_"),
  );
  assert.deepEqual(
    signIn.map((step) =>
      step.tool === "key_press" ? step.parameters.key : step.tool,
    ),
    ["", "type_text", "enter", "", "enter"],
  );
  assert.match(signIn[3].description, /Yes button focused/);
  for (const [x, y, preconditions] of [
    [
      457,
      72,
      [
        "dhash:457:72:16:5:0000000000000000",
        "dhash:457:72:96:5:2954160010000000",
        "dhash:457:72:0:10:d063676332696128",
      ],
    ],
    [
      393,
      80,
      [
        "dhash:393:80:16:5:9c5a543434b1cd48",
        "dhash:393:80:96:5:2494104a6a900000",
        "dhash:393:80:0:10:d063676332696128",
      ],
    ],
    [
      731,
      105,
      [
        "dhash:731:105:16:5:0008004a1966ab8a",
        "dhash:731:105:96:5:000000909c1d8104",
        "dhash:731:105:0:10:9c68636232696128",
      ],
    ],
    [
      767,
      672,
      [
        "dhash:767:672:16:5:4929699449000000",
        "dhash:767:672:96:5:a048a4e448800000",
        "dhash:767:672:0:10:1b1c9087acab93b3",
      ],
    ],
    [
      1007,
      20,
      [
        "dhash:1007:20:16:5:13ec4c39394cec13",
        "dhash:1007:20:96:5:926363639200c6c4",
        "dhash:1007:20:0:10:1b1c9087aeac98b0",
      ],
    ],
    [
      672,
      191,
      [
        "dhash:672:191:16:5:8de6723b4b79229d",
        "dhash:672:191:96:5:4012276969170041",
        "dhash:672:191:0:10:79616087292d1131",
      ],
    ],
  ]) {
    assertRecordedClick(plan, x, y, preconditions);
  }

  for (const [label, invalidSource] of [
    [
      "authored input",
      sourceText.replace(
        "    type: publishDeveloperPortal",
        "    type: publishDeveloperPortal\n    with: { package: local }",
      ),
    ],
    [
      "missing package",
      createPackageSource({ includePackage: false, includePublish: true }),
    ],
  ]) {
    const invalid = compileInlineSource(
      invalidSource,
      `vscuse-vcb-153-${label}.yml`,
    );
    assert.equal(invalid.ok, false, label);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_PUBLISH_DEVELOPER_PORTAL_INPUT_INVALID",
      label,
    );
  }
});

test("VCB-160: publishDeveloperPortal submits the local package through the native chooser location", () => {
  const sourceText = createPackageSource({ includePublish: true });
  const result = compileInlineSource(sourceText, "vscuse-vcb-160.yml");
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const plan = result.value[0].plan;
  const chooser = plan.steps.filter((step) =>
    step.step_id.startsWith("step_developerPortalPackageChooser_"),
  );

  assert.deepEqual(
    chooser.map((step) => [step.agent, step.tool]),
    [
      ["assertion", ""],
      ["interaction", "keyboard_shortcut"],
      ["interaction", "type_text"],
      ["assertion", ""],
      ["interaction", "keyboard_shortcut"],
    ],
  );
  assert.equal(chooser[1].parameters.keys, "ctrl+l");
  assert.equal(
    chooser[2].parameters.text,
    "/home/vscode/AgentsToolkitProjects/${{var:app_name}}/appPackage/build/appPackage.local.zip",
  );
  assert.equal(
    chooser[3].description,
    "@assertion the native package file chooser Location field visibly contains exactly /home/vscode/AgentsToolkitProjects/${{var:app_name}}/appPackage/build/appPackage.local.zip and is ready to submit that path.",
  );
  assert.equal(chooser[4].parameters.keys, "alt+o");
  assert.equal(
    chooser.some((step) => step.tool === "click"),
    false,
  );
  assert.deepEqual(
    chooser.map((step) => step.preconditions),
    chooser.map(() => []),
  );
  for (let index = 1; index < chooser.length; index += 1) {
    assert.deepEqual(chooser[index].depends_on, [chooser[index - 1].step_id]);
  }

  const chooserEndIndex = plan.steps.indexOf(chooser[chooser.length - 1]);
  const confirmation = plan.steps[chooserEndIndex + 1];
  assert.match(confirmation.step_id, /^step_clickOption_assertPrompt_/);
  assert.equal(
    confirmation.description.includes("Select Your App Package") &&
      confirmation.description.includes("appPackage.local.zip"),
    true,
  );
});

test("VCB-162: legacy workflow Share error uses a verified mutation and coordinate-free prompts", () => {
  const sourceText = `version: 1
cases:
  - id: da-legacy-share-error
    scenarioId: VCB-162
    workItemIds: [36266720]
    gate: manual
    steps: [scaffold, check, login, workflow-version, share]
steps:
  scaffold:
    type: scaffold
    with:
      template: da/no-action
      answers:
        - question: projectType
          value: copilot-agent-type
        - question: daTemplate
          value: no-action
        - question: workspaceFolder
          value: default
        - question: appName
          type: text
          value: "\${{var:app_name:vscuse_app_#####}}"
  check:
    type: checks
    with:
      - type: file
        path: m365agents.yml
        expect: { contains: ["version: v1.12", "copilotAgent/publish"] }
  login:
    type: login
    with:
      type: m365
      account: "\${{env:M365_ACCOUNT_NAME}}"
      password: "\${{secret:M365_ACCOUNT_PASSWORD}}"
  workflow-version:
    type: workflowVersion
    with:
      version: v1.9
  share:
    type: share
    with:
      scope: users
      email: "\${{env:M365_ACCOUNT_NAME}}"
      expectError: unsupportedWorkflowVersion
`;
  const result = compileInlineSource(sourceText, "vscuse-vcb-162.yml");
  assert.equal(result.ok, true, result.diagnostics?.[0]?.code);
  const plan = result.value[0].plan;
  assert.equal(plan.plan_metadata.tags.includes("gate:manual"), true);

  const descriptions = plan.steps.map((step) => step.description);
  assert.equal(
    descriptions.some((description) =>
      description.includes(
        "replace the top-level version in m365agents.yml with v1.9 and verify the written workflow",
      ),
    ),
    true,
  );
  const typedValues = plan.steps
    .filter((step) => step.tool === "type_text")
    .map((step) => step.parameters.text);
  const scaffoldFlow = [
    "Declarative Agent",
    "No Action",
    "${{var:app_name:vscuse_app_#####}}",
  ];
  let previousScaffoldIndex = -1;
  const scaffoldIndexes = scaffoldFlow.map((value) => {
    previousScaffoldIndex = typedValues.indexOf(
      value,
      previousScaffoldIndex + 1,
    );
    return previousScaffoldIndex;
  });
  assert.equal(
    scaffoldIndexes.every((index) => index >= 0),
    true,
  );
  const scaffoldPromptTitles = [
    "New Project",
    "Create Declarative Agent",
    "Workspace Folder",
    "Application Name",
  ];
  let previousPromptIndex = -1;
  const scaffoldPromptIndexes = scaffoldPromptTitles.map((title) => {
    previousPromptIndex = descriptions.findIndex(
      (description, index) =>
        index > previousPromptIndex &&
        description.includes(`active prompt titled ${title}`),
    );
    return previousPromptIndex;
  });
  assert.equal(
    scaffoldPromptIndexes.every((index) => index >= 0),
    true,
  );
  const shareFlow = [
    "Microsoft 365 Agents: Share",
    "Share access",
    "Share to specified users(s) or user group",
    "${{env:M365_ACCOUNT_NAME}}",
  ];
  let previousShareIndex = -1;
  const shareIndexes = shareFlow.map((value) => {
    previousShareIndex = typedValues.indexOf(value, previousShareIndex + 1);
    return previousShareIndex;
  });
  assert.equal(
    shareIndexes.every((index) => index >= 0),
    true,
  );
  assert.deepEqual(
    shareIndexes,
    [...shareIndexes].sort((left, right) => left - right),
  );
  assert.equal(typedValues.includes("Microsoft 365 Agents: Provision"), false);

  const shareCommandIndex = plan.steps.findIndex(
    (step) =>
      step.tool === "type_text" && step.parameters.text === shareFlow[0],
  );
  const errorText =
    "Share feature only supports m365agents.yml version v1.10 or above, follow [the guide](https://github.com/OfficeDev/microsoft-365-agents-toolkit/wiki/Share-Declarative-Agents-with-Others#About-YAML-schema) to upgrade and proceed.";
  const errorIndex = plan.steps.findIndex((step) =>
    step.description.includes(errorText),
  );
  assert.equal(shareCommandIndex >= 0 && errorIndex > shareCommandIndex, true);
  assert.equal(
    plan.steps
      .slice(shareCommandIndex, errorIndex + 1)
      .some((step) => step.tool === "click"),
    false,
  );

  for (const [label, invalidSource] of [
    [
      "unsupported version",
      sourceText.replace("version: v1.9", "version: v1.10"),
    ],
    [
      "extra version field",
      sourceText.replace(
        "      version: v1.9",
        "      version: v1.9\n      path: custom.yml",
      ),
    ],
    [
      "unsupported template",
      sourceText.replace("template: da/no-action", "template: default-bot"),
    ],
  ]) {
    const invalid = compileInlineSource(
      invalidSource,
      `vscuse-vcb-162-workflow-${label}.yml`,
    );
    assert.equal(invalid.ok, false, label);
    assert.equal(
      invalid.diagnostics[0].code,
      "VCB_WORKFLOW_VERSION_INPUT_INVALID",
      label,
    );
  }

  for (const [label, invalidSource, diagnostic] of [
    [
      "missing login",
      sourceText.replace(
        "check, login, workflow-version",
        "check, workflow-version",
      ),
      "VCB_SHARE_PREREQUISITE",
    ],
    [
      "unsupported scope",
      sourceText.replace("scope: users", "scope: tenant"),
      "VCB_SHARE_INPUT_INVALID",
    ],
    [
      "missing scope",
      sourceText.replace("      scope: users\n", ""),
      "VCB_SHARE_INPUT_INVALID",
    ],
    [
      "extra field",
      sourceText.replace(
        "      scope: users",
        "      scope: users\n      environment: local",
      ),
      "VCB_SHARE_INPUT_INVALID",
    ],
    [
      "literal email",
      sourceText.replace(
        'email: "${{env:M365_ACCOUNT_NAME}}"',
        "email: user@example.com",
      ),
      "VCB_SHARE_INPUT_INVALID",
    ],
    [
      "unsupported expectation",
      sourceText.replace(
        "expectError: unsupportedWorkflowVersion",
        "expectError: serviceFailure",
      ),
      "VCB_SHARE_INPUT_INVALID",
    ],
  ]) {
    const invalid = compileInlineSource(
      invalidSource,
      `vscuse-vcb-162-share-${label}.yml`,
    );
    assert.equal(invalid.ok, false, label);
    assert.equal(invalid.diagnostics[0].code, diagnostic, label);
  }
});

test("VCB-154: seven legacy plans are replaced, two are retired, and five remain", async () => {
  const migrations = [
    {
      source: "feature-basic-tab-local-debug.yml",
      caseId: "tab-ts-local-name-validation",
      generated: "non-sso-tab--tab-ts-local-name-validation.json",
      legacy: "Basic_Tab_Local_Debug.json",
    },
    {
      source: "non-sso-tab.yml",
      caseId: "tab-ts-local-teams-env-recreated",
      generated: "non-sso-tab--tab-ts-local-teams-env-recreated.json",
      legacy: "Tab_Local_Debug_Env_Local_Creation.json",
    },
    {
      source: "feature-da-add-capability-copilot-connector.yml",
      caseId: "da-add-copilot-connector",
      generated: "da-no-action--da-add-copilot-connector.json",
      legacy: "DA_AddCapability_CopilotConnector.json",
    },
    {
      source: "feature-da-no-action-add-action.yml",
      caseId: "da-no-action-add-openapi-action",
      generated: "da-no-action--da-no-action-add-openapi-action.json",
      legacy: "DA_No_Action_Add_Action.json",
    },
    {
      source: "feature-da-regenerate-action.yml",
      caseId: "da-regenerate-list-repairs",
      generated:
        "da-api-plugin-from-existing-api--da-regenerate-list-repairs.json",
      legacy: "DA_Regenrate_Action.json",
    },
    {
      source: "feature-open-developer-portal-publish.yml",
      caseId: "simple-bot-ts-publish-developer-portal",
      generated: "default-bot--simple-bot-ts-publish-developer-portal.json",
      legacy: "Featrue_Open_DeveloperPortal_Publish.json",
    },
    {
      source: "feature-da-legacy-share-error.yml",
      caseId: "da-legacy-share-error",
      generated: "da-no-action--da-legacy-share-error.json",
      legacy: "DA_Error_Message_of_Legacy_Projects.json",
    },
  ];
  const plansDirectory = path.join(casesDirectory, "..", "plans");
  for (const migration of migrations) {
    assert.equal(
      fsSync.existsSync(path.join(casesDirectory, migration.source)),
      true,
      migration.source,
    );
    const compiled = await compileFixture(
      migration.source,
      (sourceText) => sourceText,
    );
    assert.equal(compiled.ok, true, migration.source);
    assert.notEqual(
      compiled.value.find(({ caseId }) => caseId === migration.caseId),
      undefined,
      migration.caseId,
    );
    assert.equal(
      fsSync.existsSync(path.join(plansDirectory, migration.generated)),
      true,
      migration.generated,
    );
    assert.equal(
      fsSync.existsSync(path.join(plansDirectory, migration.legacy)),
      false,
      migration.legacy,
    );
  }

  const envRecreated = await compileFixture(
    "non-sso-tab.yml",
    (sourceText) => sourceText,
  );
  const envPlan = envRecreated.value.find(
    ({ caseId }) => caseId === "tab-ts-local-teams-env-recreated",
  ).plan;
  assert.equal(
    envPlan.steps.some((step) =>
      step.description.includes(
        "remove env/.env.local from the generated project",
      ),
    ),
    true,
  );
  assert.equal(
    readFileAssertions(envPlan).some(
      (assertion) =>
        assertion.path === "env/.env.local" && assertion.exists === true,
    ),
    true,
  );

  const partial = [
    "Basic_Tab_Remote_Debug.json",
    "legacy provision-before-login flow is not covered",
  ];
  const notMapped = [
    ["DA_No_Action_Web_Search.json", "ambiguous second branch omits its URL"],
    [
      "DA_With_EK_Happy_Path.json",
      "Document.docx fixture is neither vendored nor pinned",
    ],
    [
      "DA_Typespec_Oauth_With_Reference_Id.json",
      "mutable blob/main source is not pinned",
    ],
    [
      "DA_Typespec_Oauth_Without_Reference_Id.json",
      "mutable blob/main source is not pinned",
    ],
  ];
  const retired = [
    [
      "DA_No_Action_Add_Knowledge_Onedrive.json",
      "mislabeled and contains no OneDrive steps",
    ],
    [
      "DA_Add_Action_Import_Existing_API.json",
      "four authentication variants provide the retained coverage",
    ],
  ];
  const mapping = await fs.readFile(
    path.join(casesDirectory, "legacy-case-mapping.md"),
    "utf8",
  );
  const index = await fs.readFile(
    path.join(casesDirectory, "..", "..", "Index.md"),
    "utf8",
  );
  for (const [status, expectedCount] of [
    ["Partial", 1],
    ["Not Mapped", 4],
    ["Retired", 2],
  ]) {
    assert.equal(
      mapping.match(new RegExp(`^\\|[^\\n]*\\|\\s*${status}\\s*\\|`, "gmu"))
        ?.length ?? 0,
      expectedCount,
      `${status} row count`,
    );
  }
  assert.equal(fsSync.existsSync(path.join(plansDirectory, partial[0])), true);
  assert.match(
    mapping,
    new RegExp(
      `\\| \\\`${partial[0].replaceAll(".", "\\.")}\\\`[^\\n]*\\| Partial\\s+\\|[^\\n]*${partial[1]}`,
      "i",
    ),
    partial[0],
  );
  assert.doesNotMatch(
    mapping,
    new RegExp(
      `\\| \\\`${partial[0].replaceAll(".", "\\.")}\\\`\\s+\\| Not Mapped\\s+\\|`,
      "i",
    ),
    `${partial[0]} has one status`,
  );
  for (const [legacy, blocker] of notMapped) {
    assert.equal(fsSync.existsSync(path.join(plansDirectory, legacy)), true);
    assert.match(
      mapping,
      new RegExp(
        `\\| \\\`${legacy.replaceAll(".", "\\.")}\\\`\\s+\\| Not Mapped\\s+\\|[^\\n]*${blocker}`,
        "i",
      ),
      legacy,
    );
  }
  for (const [legacy, reason] of retired) {
    assert.equal(fsSync.existsSync(path.join(plansDirectory, legacy)), false);
    assert.equal(
      index.includes(`\`${path.parse(legacy).name}\``),
      false,
      `${legacy} is not indexed`,
    );
    assert.match(
      mapping,
      new RegExp(
        `\\| \\\`${legacy.replaceAll(".", "\\.")}\\\`\\s+\\| Retired\\s+\\|[^\\n]*${reason}`,
        "i",
      ),
      legacy,
    );
  }
  for (const { legacy } of migrations) {
    assert.match(
      mapping,
      new RegExp(
        `\\\`${legacy.replaceAll(".", "\\.")}\\\`[^\\n]*\\| Full\\s+\\|`,
      ),
      legacy,
    );
  }
});

test("VCB-142: OpenAI success cases reuse Azure OpenAI without fake-key error contracts", async () => {
  const generatedOpenAICases = [];
  for (const fileName of [
    "basic-custom-engine-agent.yml",
    "custom-copilot-rag-azure-ai-search.yml",
    "custom-copilot-rag-custom-api.yml",
    "custom-copilot-rag-customize.yml",
    "general-teams-agent.yml",
    "weather-agent.yml",
  ]) {
    const result = await compileFixture(fileName, (sourceText) => sourceText);
    assert.equal(result.ok, true, JSON.stringify(result.diagnostics?.[0]));
    generatedOpenAICases.push(
      ...result.value.filter(
        ({ caseId }) =>
          caseId.includes("-openai-") &&
          !caseId.includes("-azure-openai-") &&
          caseId !== invalidOpenAIKeyCase,
      ),
    );
  }

  assert.equal(generatedOpenAICases.length, 47);
  for (const { caseId, plan } of generatedOpenAICases) {
    const typedValues = plan.steps
      .filter((step) => step.tool === "type_text")
      .map((step) => step.parameters.text);
    const descriptions = plan.steps.map((step) => step.description);
    const scriptSteps = plan.steps.filter((step) => step.agent === "script");

    assert.equal(
      typedValues.includes("${{secret:AZURE_OPENAI_API_KEY}}"),
      true,
      caseId,
    );
    assert.ok(!typedValues.includes("fake"), caseId);
    assert.equal(
      JSON.stringify(plan).includes("FAKE_OPENAI_API_KEY") ||
        JSON.stringify(plan).includes("faked_openapi_key"),
      false,
      caseId,
    );
    assert.equal(
      descriptions.some((description) =>
        description.toLowerCase().includes("encountered an error"),
      ),
      false,
      caseId,
    );

    const isRemote = caseId.includes("-remote-");
    const endpointStep = scriptSteps.find((step) =>
      isRemote
        ? step.step_id.startsWith("step_setRemoteEnvironmentVariable_")
        : /step_set(?:Local|Playground)EnvironmentVariable_/.test(step.step_id),
    );
    assert.notEqual(endpointStep, undefined, caseId);
    assert.equal(
      scriptSteps.some(
        (step) =>
          step.description.includes("OPENAI_BASE_URL") &&
          step.parameters.args?.[3] ===
            "${{env:AZURE_OPENAI_ENDPOINT}}/openai/v1",
      ),
      true,
      caseId,
    );
    assert.equal(
      endpointStep.parameters.path,
      "components/workspace/update-workspace-config.py",
      caseId,
    );
    assert.equal(
      endpointStep.parameters.args[1],
      "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
      caseId,
    );

    assert.equal(
      scriptSteps.some((step) =>
        step.step_id.startsWith("step_setOpenAIModel_"),
      ),
      !caseId.startsWith("weather-"),
      caseId,
    );
    if (!caseId.startsWith("weather-")) {
      const modelStep = scriptSteps.find((step) =>
        step.step_id.startsWith("step_setOpenAIModel_"),
      );
      assert.equal(modelStep.parameters.args[0], "openai-model", caseId);
      assert.equal(modelStep.parameters.args[3], "gpt-3.5-turbo", caseId);
      assert.equal(modelStep.description.includes("gpt-4o-mini"), true, caseId);
    }
  }
});
