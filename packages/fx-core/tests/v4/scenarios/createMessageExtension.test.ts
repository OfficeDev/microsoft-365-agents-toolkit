// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { UserError } from "@microsoft/teamsfx-api";
import { assert } from "vitest";
import { REQUIRE_EMPTY_TARGET } from "../../../src/v4/pipeline/runScaffoldPipeline";
import { createInMemoryRuntime } from "../../../src/v4/runtime/inMemoryRuntime";
import { scaffold } from "../../../src/v4/runtime/scaffold";
import {
  loadV4Package,
  readJsonObject,
  recordArrayProperty,
  recordProperty,
  runV4Package,
} from "./helpers/scenarioHarness";

/**
 * T3 scenario tier: the `default-message-extension` create package scaffolded under
 * `InMemoryRuntime`.
 *
 * Spec: docs/03-specs/scenarios/teams/create-message-extension.md
 * (SCN-CREATE-MESSAGE-EXTENSION-01..06)
 */

const templatePackage = loadV4Package("create", "default-message-extension");
const appName = "My Message Extension";

async function run(language: "typescript" | "python" = "typescript") {
  return runV4Package(templatePackage, { callerFloor: { appName, language } });
}

describe("SCN-TEAMS-CREATE-MESSAGE-EXTENSION (v4, T3 InMemoryRuntime)", () => {
  it("SCN-CREATE-MESSAGE-EXTENSION-01: TypeScript scaffold writes the message extension file set", async () => {
    const { outcome } = await run("typescript");
    assert.include(outcome.written, "package.json");
    assert.include(outcome.written, "src/index.ts");
    assert.include(outcome.written, "src/card.ts");
    assert.include(outcome.written, "appPackage/manifest.json");
    assert.include(outcome.written, "infra/azure.bicep");
    assert.include(outcome.written, "m365agents.yml");
  });

  it("SCN-CREATE-MESSAGE-EXTENSION-02: package and manifest render appName-derived values", async () => {
    const { files } = await run("typescript");
    const pkg = readJsonObject(files, "package.json");
    assert.strictEqual(pkg.name, "mymessageextension");

    const manifest = readJsonObject(files, "appPackage/manifest.json");
    const name = recordProperty(manifest, "name");
    assert.strictEqual(name.short, "My Message Extension${{APP_NAME_SUFFIX}}");
  });

  it("SCN-CREATE-MESSAGE-EXTENSION-03: Python scaffold selects the Python subtree", async () => {
    const { outcome } = await run("python");
    assert.include(outcome.written, "src/app.py");
    assert.include(outcome.written, "src/card_generators.py");
    assert.include(outcome.written, "src/requirements.txt");
    assert.notInclude(outcome.written, "package.json");
  });

  it("SCN-CREATE-MESSAGE-EXTENSION-04: only require-empty-target runs", async () => {
    const { outcome } = await run("typescript");
    assert.deepStrictEqual(outcome.stepsRun, ["require-empty-target"]);
  });

  it("SCN-CREATE-MESSAGE-EXTENSION-05: a non-empty target fails require-empty-target first", async () => {
    const runtime = createInMemoryRuntime();
    const result = await scaffold(
      {
        descriptor: templatePackage.descriptor,
        pipeline: templatePackage.pipeline,
        content: templatePackage.content,
        answers: {},
        callerFloor: { appName, language: "typescript" },
        targetDir: { path: "/out", existing: ["README.md"] },
      },
      runtime
    );
    assert.isTrue(result.isErr());
    const error = result._unsafeUnwrapErr();
    assert.instanceOf(error, UserError);
    assert.strictEqual(error.name, REQUIRE_EMPTY_TARGET);
    assert.strictEqual(runtime.files.size, 0);
  });

  it("SCN-CREATE-MESSAGE-EXTENSION-06: keep the bot and link preview domains without *.com", async () => {
    for (const language of ["typescript", "python"] as const) {
      const { files } = await run(language);
      const manifest = readJsonObject(files, "appPackage/manifest.json");
      const [extension] = recordArrayProperty(manifest, "composeExtensions");
      const [handler] = recordArrayProperty(extension, "messageHandlers");
      const { domains } = recordProperty(handler, "value");
      if (!Array.isArray(domains) || !Array.isArray(manifest.validDomains)) {
        assert.fail(`${language}: expected link preview domains and validDomains arrays`);
      }
      assert.isNotEmpty(domains, language);
      assert.includeMembers(manifest.validDomains, ["${{BOT_DOMAIN}}", ...domains], language);
      assert.notInclude(manifest.validDomains, "*.com", language);
    }
  });
});
