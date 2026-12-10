// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { Platform } from "@microsoft/teamsfx-api";
import { afterEach, describe, expect, it, vi } from "vitest";
import { getTemplateReplaceMap } from "../../src/component/generator/templates/templateReplaceMap";
import { azureOpenAINode, llmServiceNode } from "../../src/question/scaffold/commonNodes";
import { QuestionNames } from "../../src/question/questionNames";
import { createInMemoryRuntime } from "../../src/v4/runtime/inMemoryRuntime";
import { scaffold } from "../../src/v4/runtime/scaffold";
import { loadV4Package, text } from "../v4/scenarios/helpers/scenarioHarness";

const endpoint = "https://example.services.ai.azure.com/api/projects/test-project";
const templateNames = [
  "basic-custom-engine-agent",
  "weather-agent",
  "custom-copilot-basic",
  "custom-copilot-rag-customize",
  "custom-copilot-rag-azure-ai-search",
  "custom-copilot-rag-custom-api",
  "teams-collaborator-agent",
];

afterEach(() => vi.unstubAllEnvs());

describe("Foundry creation and lifecycle configuration", () => {
  it("FP-CREATE-02: legacy rendering selects modern variables only for enabled supported creations", () => {
    vi.stubEnv("TEAMSFX_FOUNDRY_PROJECT_ENABLED", "true");
    for (const name of templateNames) {
      const variables = getTemplateReplaceMap({
        platform: Platform.VSCode,
        [QuestionNames.AppName]: "FoundryAgent",
        [QuestionNames.TemplateName]: name,
        [QuestionNames.ProgrammingLanguage]: "typescript",
        "foundry-project-endpoint": endpoint,
        "foundry-model-deployment-name": "chat",
      });
      expect(variables.useFoundryProject, name).toBe("true");
      expect(variables.useAzureOpenAI, name).toBe("");
      expect(variables.useOpenAI, name).toBe("");
      expect(variables.foundryProjectEndpoint, name).toBe(endpoint);
      expect(variables.foundryModelDeploymentName, name).toBe("chat");
    }
  });

  it("FP-CREATE-04: CSharp and unrelated creations retain legacy render variables", () => {
    vi.stubEnv("TEAMSFX_FOUNDRY_PROJECT_ENABLED", "true");
    for (const excluded of [
      { platform: Platform.VS, language: "csharp", template: "custom-copilot-basic" },
      { platform: Platform.CLI, language: "csharp", template: "weather-agent" },
      { platform: Platform.VSCode, language: "typescript", template: "default-bot" },
    ]) {
      const variables = getTemplateReplaceMap({
        platform: excluded.platform,
        [QuestionNames.AppName]: "LegacyAgent",
        [QuestionNames.TemplateName]: excluded.template,
        [QuestionNames.ProgrammingLanguage]: excluded.language,
      });
      expect(variables.useFoundryProject ?? "").toBe("");
      expect(variables.useAzureOpenAI).toBe("true");
    }
  });

  it("FP-CREATE-03: legacy model picker carries a gated project question branch", () => {
    const llm = JSON.stringify(llmServiceNode(), (_key, value) =>
      typeof value === "function" ? undefined : value
    );
    const collaborator = JSON.stringify(azureOpenAINode(), (_key, value) =>
      typeof value === "function" ? undefined : value
    );
    expect(llm).toContain("foundry-project-endpoint");
    expect(llm).toContain("foundry-model-deployment-name");
    expect(collaborator).toContain("foundry-project-endpoint");
  });

  it("FP-CREATE-06: v4 output persists its Foundry lifecycle without a runtime creation-flag check", async () => {
    const pkg = loadV4Package("create", "basic-custom-engine-agent");
    const runtime = createInMemoryRuntime((name) => name === "TEAMSFX_FOUNDRY_PROJECT_ENABLED");
    const result = await scaffold(
      {
        descriptor: pkg.descriptor,
        pipeline: pkg.pipeline,
        content: pkg.content,
        answers: {
          foundryProjectEndpoint: endpoint,
          foundryModelDeploymentName: "chat",
        },
        callerFloor: { appName: "FoundryAgent", language: "typescript" },
        targetDir: { path: "/out", existing: [] },
      },
      runtime
    );
    expect(result.isOk()).toBe(true);
    const lifecycle = text(runtime.files, "m365agents.local.yml");
    expect(lifecycle).toContain("foundry/prepare");
    expect(lifecycle).toContain("FOUNDRY_PROJECT_ENDPOINT");
    expect(lifecycle).not.toContain("TEAMSFX_FOUNDRY_PROJECT_ENABLED");
    expect(lifecycle).not.toContain("SECRET_AZURE_OPENAI_API_KEY");
    expect(text(runtime.files, "infra/azure.bicep")).toContain("FOUNDRY_PROJECT_ENDPOINT");
  });
});
