// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { afterEach, describe, expect, it, vi } from "vitest";
import { getCreateCommand } from "../../../src/commands/models/create";
import { helper } from "../../../src/commands/helper";

afterEach(() => vi.unstubAllEnvs());

describe("Foundry creation feature flag", () => {
  it("FP-CREATE-07: flag-off CLI retains legacy configuration without exposing modern model options", () => {
    vi.stubEnv("TEAMSFX_FOUNDRY_PROJECT_ENABLED", "false");
    const command = getCreateCommand();
    const names = command.options?.map((option) => option.name) ?? [];
    expect(names).toContain("azure-openai-key");
    expect(names).toContain("llm-service");
    expect(names).not.toContain("foundry-project-endpoint");
    expect(helper.formatHelp(command)).not.toContain("--foundry-project-endpoint");
  });

  it("FP-CREATE-07: enabled CLI exposes project/model options instead of legacy model-key arguments", () => {
    vi.stubEnv("TEAMSFX_FOUNDRY_PROJECT_ENABLED", "true");
    vi.stubEnv("TEAMSFX_CLI_DOTNET", "false");
    const command = getCreateCommand();
    const names = command.options?.map((option) => option.name) ?? [];
    expect(names).toContain("foundry-project-endpoint");
    expect(names).toContain("foundry-model-deployment-name");
    expect(names).toContain("foundry-embedding-deployment-name");
    expect(names).not.toContain("azure-openai-key");
    expect(names).not.toContain("openai-key");
    expect(names).not.toContain("llm-service");
  });

  it("FP-CREATE-07: opt-in CLI .NET mode preserves its original model options", () => {
    vi.stubEnv("TEAMSFX_FOUNDRY_PROJECT_ENABLED", "true");
    vi.stubEnv("TEAMSFX_CLI_DOTNET", "true");
    const names = getCreateCommand().options?.map((option) => option.name) ?? [];
    expect(names).toContain("azure-openai-key");
    expect(names).toContain("llm-service");
    expect(names).not.toContain("foundry-project-endpoint");
  });
});
