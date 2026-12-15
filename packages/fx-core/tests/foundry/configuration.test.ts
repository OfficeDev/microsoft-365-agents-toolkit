// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { Inputs, IQTreeNode, ok, Platform } from "@microsoft/teamsfx-api";
import { afterEach, describe, expect, it, vi } from "vitest";
import { getTemplateReplaceMap } from "../../src/component/generator/templates/templateReplaceMap";
import { azureOpenAINode, llmServiceNode } from "../../src/question/scaffold/commonNodes";
import { QuestionNames } from "../../src/question/questionNames";
import { traverse } from "../../src/ui/visitor";
import { createInMemoryRuntime } from "../../src/v4/runtime/inMemoryRuntime";
import { scaffold } from "../../src/v4/runtime/scaffold";
import { MockUserInteraction } from "../core/utils";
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

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
});

describe("Foundry creation and lifecycle configuration", () => {
  it("FP-CHOICE-03: legacy rendering selects modern output only for an explicit Foundry connection", () => {
    for (const name of templateNames) {
      const variables = getTemplateReplaceMap({
        platform: Platform.VSCode,
        [QuestionNames.AppName]: "FoundryAgent",
        [QuestionNames.TemplateName]: name,
        [QuestionNames.ProgrammingLanguage]: "typescript",
        [QuestionNames.LLMService]: "llm-service-foundry",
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

  it("FP-CHOICE-02: omitted and legacy providers retain their original rendering defaults", () => {
    vi.stubEnv("TEAMSFX_FOUNDRY_PROJECT_ENABLED", "true");
    for (const name of templateNames) {
      for (const provider of [undefined, "llm-service-azure-openai", "llm-service-openai"]) {
        const variables = getTemplateReplaceMap({
          platform: Platform.VSCode,
          [QuestionNames.AppName]: "LegacyAgent",
          [QuestionNames.TemplateName]: name,
          [QuestionNames.ProgrammingLanguage]: "typescript",
          [QuestionNames.LLMService]: provider,
        });
        expect(variables.useFoundryProject, `${name}:${provider}`).toBe("");
        expect(variables.useAzureOpenAI).toBe(provider === "llm-service-openai" ? "" : "true");
        expect(variables.useOpenAI).toBe(provider === "llm-service-openai" ? "true" : "");
      }
    }
  });

  it("FP-CREATE-04: CSharp and unrelated creations retain legacy render variables", () => {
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

  it("FP-CHOICE-01: legacy model picker retains its default and adds an explicit Foundry option", () => {
    const node = llmServiceNode();
    expect(node.data.type).toBe("singleSelect");
    if (node.data.type !== "singleSelect") throw new Error("Missing model provider picker.");
    expect(node.data.default).toBe("llm-service-azure-openai");
    expect(node.data.staticOptions).toContainEqual(
      expect.objectContaining({ id: "llm-service-foundry" })
    );
    const llm = JSON.stringify(llmServiceNode(), (_key, value) =>
      typeof value === "function" ? undefined : value
    );
    const collaborator = JSON.stringify(azureOpenAINode(), (_key, value) =>
      typeof value === "function" ? undefined : value
    );
    expect(llm).toContain("foundry-project-endpoint");
    expect(llm).toContain("foundry-model-deployment-name");
    expect(collaborator).toContain("foundry-project-endpoint");
    expect(collaborator).toContain("llm-service-foundry");
    expect(collaborator).not.toContain('"id":"llm-service-openai"');
  });

  it("FP-CHOICE-01/04: legacy picker offers Foundry only for supported code-based surfaces", async () => {
    const node = llmServiceNode();
    if (node.data.type !== "singleSelect") throw new Error("Missing model provider picker.");
    const supported = await node.data.dynamicOptions?.({
      platform: Platform.VSCode,
      [QuestionNames.TemplateName]: "custom-copilot-basic",
    });
    expect(supported).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ id: "llm-service-azure-openai" }),
        expect.objectContaining({ id: "llm-service-openai" }),
        expect.objectContaining({ id: "llm-service-foundry" }),
      ])
    );
    const vs = await node.data.dynamicOptions?.({
      platform: Platform.VS,
      [QuestionNames.TemplateName]: "custom-copilot-basic",
      [QuestionNames.ProgrammingLanguage]: "csharp",
    });
    expect(vs).not.toEqual(
      expect.arrayContaining([expect.objectContaining({ id: "llm-service-foundry" })])
    );
  });

  it.each([
    ["custom-copilot-basic", "llm-service-azure-openai"],
    ["custom-copilot-basic", "llm-service-openai"],
    ["custom-copilot-basic", "llm-service-foundry"],
    ["custom-copilot-rag-azure-ai-search", "llm-service-foundry"],
    ["teams-collaborator-agent", "llm-service-azure-openai"],
    ["teams-collaborator-agent", "llm-service-foundry"],
  ])("FP-CHOICE-01/04: legacy wizard collects only %s/%s settings", async (family, provider) => {
    const ui = new MockUserInteraction();
    const answers: Record<string, string> = {
      [QuestionNames.TemplateName]: family,
      [QuestionNames.AzureOpenAIKey]: "test-key",
      [QuestionNames.AzureOpenAIEndpoint]: "https://example.openai.azure.com",
      [QuestionNames.AzureOpenAIDeploymentName]: "chat",
      [QuestionNames.OpenAIKey]: "test-key",
      [QuestionNames.FoundryProjectEndpoint]: endpoint,
      [QuestionNames.FoundryModelDeploymentName]: "chat",
      [QuestionNames.FoundryEmbeddingDeploymentName]: "embedding",
    };
    const asked: string[] = [];
    vi.spyOn(ui, "selectOption").mockImplementation(async (question) => {
      expect(question.name).toBe(QuestionNames.LLMService);
      const options =
        typeof question.options === "function" ? await question.options() : question.options;
      expect(options).toContainEqual(expect.objectContaining({ id: provider }));
      asked.push(question.name);
      return ok({ type: "success", result: provider });
    });
    vi.spyOn(ui, "inputText").mockImplementation(async (question) => {
      expect(answers[question.name], `Unexpected prompt: ${question.name}`).toBeDefined();
      expect(await question.validation?.(answers[question.name])).toBeUndefined();
      asked.push(question.name);
      return ok({ type: "success", result: answers[question.name] });
    });
    const root: IQTreeNode = {
      data: { type: "text", name: QuestionNames.TemplateName, title: "Template" },
      children: [family === "teams-collaborator-agent" ? azureOpenAINode() : llmServiceNode()],
    };
    const inputs: Inputs = { platform: Platform.VSCode };
    const result = await traverse(root, inputs, ui);
    expect(result.isOk()).toBe(true);
    const expected =
      provider === "llm-service-foundry"
        ? [
            QuestionNames.FoundryProjectEndpoint,
            QuestionNames.FoundryModelDeploymentName,
            ...(family === "custom-copilot-rag-azure-ai-search"
              ? [QuestionNames.FoundryEmbeddingDeploymentName]
              : []),
          ]
        : provider === "llm-service-openai"
          ? [QuestionNames.OpenAIKey]
          : [
              QuestionNames.AzureOpenAIKey,
              QuestionNames.AzureOpenAIEndpoint,
              QuestionNames.AzureOpenAIDeploymentName,
            ];
    expect(asked).toEqual([QuestionNames.TemplateName, QuestionNames.LLMService, ...expected]);
    for (const name of expected) expect(inputs[name]).toBe(answers[name]);
  });

  it("FP-CREATE-06: v4 output persists its Foundry lifecycle without a runtime creation-flag check", async () => {
    const pkg = loadV4Package("create", "basic-custom-engine-agent");
    const runtime = createInMemoryRuntime();
    const result = await scaffold(
      {
        descriptor: pkg.descriptor,
        pipeline: pkg.pipeline,
        content: pkg.content,
        answers: {
          llmService: "llm-service-foundry",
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
