// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { describe, expect, it } from "vitest";
import { createDefaultCreateInputValidators } from "../../src/v4/validators/createInputValidators";

describe("Foundry native creation validation", () => {
  it("FP-CREATE-03: endpoint validator allows deferral and rejects resource or untrusted endpoints", async () => {
    const validate = createDefaultCreateInputValidators()["foundry.projectEndpoint"];
    expect(validate).toBeTypeOf("function");
    expect(await validate("", {})).toBeUndefined();
    expect(
      await validate("https://example.services.ai.azure.com/api/projects/test-project", {})
    ).toBeUndefined();
    for (const invalid of [
      "https://example.services.ai.azure.com/openai/v1",
      "https://example.services.ai.azure.com/api/projects/test-project?secret=value",
      "https://example.attacker.example/api/projects/test-project",
      "http://example.services.ai.azure.com/api/projects/test-project",
    ]) {
      expect(await validate(invalid, {})).toBeTypeOf("string");
    }
  });

  it("FP-CREATE-03: deployment validator allows deferral but rejects unsafe environment-file values", async () => {
    const validate = createDefaultCreateInputValidators()["foundry.deploymentName"];
    expect(validate).toBeTypeOf("function");
    expect(await validate("", {})).toBeUndefined();
    expect(await validate("chat-model-1", {})).toBeUndefined();
    for (const invalid of [" ", "chat\nOTHER=value", "chat/other", 'chat"']) {
      expect(await validate(invalid, {})).toBeTypeOf("string");
    }
  });
});
