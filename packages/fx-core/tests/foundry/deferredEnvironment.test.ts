// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { err, ok, Platform } from "@microsoft/teamsfx-api";
import { afterEach, describe, expect, it, vi } from "vitest";
import { CreateOrUpdateEnvironmentFileDriver } from "../../src/component/driver/file/createOrUpdateEnvironmentFile";
import { DriverContext } from "../../src/component/driver/interface/commonArgs";
import { UserCancelError } from "../../src/error/common";
import {
  MockedAzureAccountProvider,
  MockedM365Provider,
  MockLogProvider,
  MockUserInteraction,
} from "../core/utils";

function context(interactive: boolean): DriverContext {
  return {
    azureAccountProvider: new MockedAzureAccountProvider(),
    m365TokenProvider: new MockedM365Provider(),
    logProvider: new MockLogProvider(),
    ui: interactive ? new MockUserInteraction() : undefined,
    progressBar: undefined,
    projectPath: process.cwd(),
    platform: Platform.VSCode,
    nonInteractive: !interactive,
  };
}

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
});

describe("Deferred Foundry environment configuration", () => {
  it("FP-DEBUG-01: modern prompts resolve project/model values without asking for secrets", async () => {
    vi.stubEnv("TEAMSFX_FOUNDRY_PROJECT_ENABLED", "false");
    const ctx = context(true);
    const input = vi
      .spyOn(ctx.ui!, "inputText")
      .mockResolvedValueOnce(
        ok({
          type: "success",
          result: "https://example.services.ai.azure.com/api/projects/test-project",
        })
      )
      .mockResolvedValueOnce(ok({ type: "success", result: "chat" }));
    const output = new Map<string, string>();
    const args = {
      foundryProject: true,
      target: ".localConfigs",
      envs: {
        FOUNDRY_PROJECT_ENDPOINT: "${{FOUNDRY_PROJECT_ENDPOINT}}",
        FOUNDRY_MODEL_DEPLOYMENT_NAME: "${{FOUNDRY_MODEL_DEPLOYMENT_NAME}}",
      },
    };
    const result = await new CreateOrUpdateEnvironmentFileDriver().askForOpenAIEnvironmentVariables(
      ctx,
      args,
      output
    );
    expect(result.isOk()).toBe(true);
    expect(output.get("FOUNDRY_MODEL_DEPLOYMENT_NAME")).toBe("chat");
    expect(args.envs.FOUNDRY_PROJECT_ENDPOINT).toContain("/api/projects/test-project");
    expect(input.mock.calls[0][0].title).toBe("Foundry project endpoint (New Foundry)");
    expect(input.mock.calls[1][0].title).toBe("Model deployment name");
    expect(input.mock.calls.every(([question]) => question.password !== true)).toBe(true);
  });

  it("FP-DEBUG-02: unresolved modern settings in non-interactive mode fail before startup", async () => {
    const result = await new CreateOrUpdateEnvironmentFileDriver().askForOpenAIEnvironmentVariables(
      context(false),
      {
        foundryProject: true,
        target: ".localConfigs",
        envs: { FOUNDRY_PROJECT_ENDPOINT: "${{FOUNDRY_PROJECT_ENDPOINT}}" },
      },
      new Map()
    );
    expect(result.isErr()).toBe(true);
    expect(result._unsafeUnwrapErr().name).toBe("FoundryConfigurationMissing");
  });

  it("FP-DEBUG-02: cancelled modern input preserves cancellation instead of emitting empty values", async () => {
    const ctx = context(true);
    const cancelled = new UserCancelError();
    vi.spyOn(ctx.ui!, "inputText").mockResolvedValue(err(cancelled));
    const result = await new CreateOrUpdateEnvironmentFileDriver().askForOpenAIEnvironmentVariables(
      ctx,
      {
        foundryProject: true,
        target: ".localConfigs",
        envs: { FOUNDRY_PROJECT_ENDPOINT: "${{FOUNDRY_PROJECT_ENDPOINT}}" },
      },
      new Map()
    );
    expect(result._unsafeUnwrapErr()).toBe(cancelled);
  });

  it("FP-DEBUG-04: legacy unresolved variables retain their existing non-interactive behavior", async () => {
    vi.stubEnv("TEAMSFX_FOUNDRY_PROJECT_ENABLED", "true");
    const result = await new CreateOrUpdateEnvironmentFileDriver().askForOpenAIEnvironmentVariables(
      context(false),
      {
        target: ".localConfigs",
        envs: { OPENAI_API_KEY: "${{SECRET_OPENAI_API_KEY}}" },
      },
      new Map()
    );
    expect(result.isOk()).toBe(true);
  });

  it("FP-DEBUG-04: older Foundry integration projects do not opt into new validation by variable name alone", async () => {
    vi.stubEnv("TEAMSFX_FOUNDRY_PROJECT_ENABLED", "true");
    const result = await new CreateOrUpdateEnvironmentFileDriver().askForOpenAIEnvironmentVariables(
      context(false),
      {
        target: ".localConfigs",
        envs: { FOUNDRY_PROJECT_ENDPOINT: "${{FOUNDRY_PROJECT_ENDPOINT}}" },
      },
      new Map()
    );
    expect(result.isOk()).toBe(true);
  });
});
