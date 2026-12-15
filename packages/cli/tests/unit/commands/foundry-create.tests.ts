// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { afterEach, describe, expect, it, vi } from "vitest";
import { getCreateCommand } from "../../../src/commands/models/create";
import { helper } from "../../../src/commands/helper";

afterEach(() => vi.unstubAllEnvs());

describe("Additive Foundry connection", () => {
  it("FP-CHOICE-04: CLI exposes both existing and Foundry configuration arguments without a flag", () => {
    const command = getCreateCommand();
    const names = command.options?.map((option) => option.name) ?? [];
    expect(names).toContain("azure-openai-key");
    expect(names).toContain("llm-service");
    expect(names).toContain("foundry-project-endpoint");
    expect(helper.formatHelp(command)).toContain("--foundry-project-endpoint");
  });

  it("FP-CHOICE-04: Foundry is a third provider and does not replace existing keys or the default", () => {
    vi.stubEnv("TEAMSFX_CLI_DOTNET", "false");
    const command = getCreateCommand();
    const names = command.options?.map((option) => option.name) ?? [];
    expect(names).toContain("foundry-project-endpoint");
    expect(names).toContain("foundry-model-deployment-name");
    expect(names).toContain("foundry-embedding-deployment-name");
    expect(names).toContain("azure-openai-key");
    expect(names).toContain("openai-key");
    const provider = command.options?.find((option) => option.name === "llm-service");
    expect(provider?.default).toBe("llm-service-azure-openai");
    if (provider?.type !== "string") throw new Error("Missing model provider option.");
    expect(provider.choices).toEqual([
      "llm-service-azure-openai",
      "llm-service-openai",
      "llm-service-foundry",
    ]);
  });

  it("FP-CREATE-07: opt-in CLI .NET mode preserves its original model options", () => {
    vi.stubEnv("TEAMSFX_CLI_DOTNET", "true");
    const names = getCreateCommand().options?.map((option) => option.name) ?? [];
    expect(names).toContain("azure-openai-key");
    expect(names).toContain("llm-service");
    expect(names).not.toContain("foundry-project-endpoint");
    const provider = getCreateCommand().options?.find((option) => option.name === "llm-service");
    if (provider?.type !== "string") throw new Error("Missing model provider option.");
    expect(provider.choices).not.toContain("llm-service-foundry");
  });
});
