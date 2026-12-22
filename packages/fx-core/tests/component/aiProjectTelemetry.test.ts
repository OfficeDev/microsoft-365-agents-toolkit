// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { Platform } from "@microsoft/teamsfx-api";
import fs from "fs";
import path from "path";
import { assert, describe, it } from "vitest";
import { getAIProjectTelemetryProperties } from "../../src/component/telemetry";
import { renderMustache } from "../../src/v4/runtime/renderMustache";

const matrix = [
  { templateId: "basic-custom-engine-agent", languages: ["typescript", "javascript", "python"] },
  { templateId: "weather-agent", languages: ["typescript", "javascript"] },
  { templateId: "custom-copilot-basic", languages: ["typescript", "javascript", "python"] },
  { templateId: "custom-copilot-rag-customize", languages: ["typescript", "javascript", "python"] },
  {
    templateId: "custom-copilot-rag-azure-ai-search",
    languages: ["typescript", "javascript", "python"],
  },
  {
    templateId: "custom-copilot-rag-custom-api",
    languages: ["typescript", "javascript", "python"],
  },
  { templateId: "teams-collaborator-agent", languages: ["typescript"] },
];
const providers = ["llm-service-azure-openai", "llm-service-openai", "llm-service-foundry"];
const variants = matrix.flatMap(({ templateId, languages }) =>
  languages.flatMap((language) => providers.map((provider) => ({ templateId, language, provider })))
);
const repo = path.resolve(__dirname, "../../../..");

function renderedDependencies(templateId: string, language: string, provider: string): string {
  const legacyLanguage =
    language === "typescript" ? "ts" : language === "javascript" ? "js" : "python";
  const legacyTemplate =
    language === "python" && templateId === "custom-copilot-rag-custom-api"
      ? "teams-agent-with-data-custom-api-v2"
      : templateId;
  const directory = path.join(repo, "templates", "vsc", legacyLanguage, legacyTemplate);
  const file =
    language === "python"
      ? templateId === "custom-copilot-rag-custom-api"
        ? "requirements.txt.tpl"
        : "src/requirements.txt.tpl"
      : "package.json.tpl";
  return renderMustache(fs.readFileSync(path.join(directory, file), "utf8"), {
    SafeProjectNameLowerCase: "telemetry-test",
    useFoundryProject: provider === "llm-service-foundry" ? "true" : "",
    useAzureOpenAI: provider === "llm-service-azure-openai" ? "true" : "",
    useOpenAI: provider === "llm-service-openai" ? "true" : "",
  })._unsafeUnwrap();
}

describe("coordinator AI project telemetry properties", () => {
  it.each(variants)(
    "TELE-16: reports generated SDK/auth facts matching real manifests for $templateId/$language/$provider",
    ({ templateId, language, provider }) => {
      const properties = getAIProjectTelemetryProperties({
        templateId,
        language,
        provider,
        platform: Platform.CLI,
      });
      const foundry = provider === "llm-service-foundry";
      const agents = ["basic-custom-engine-agent", "weather-agent"].includes(templateId);
      const modelSDK = foundry
        ? "azure-ai-projects"
        : templateId === "basic-custom-engine-agent"
          ? "openai"
          : templateId === "weather-agent"
            ? "langchain-openai"
            : "teams-openai";
      assert.deepEqual(properties, {
        "template-id": templateId,
        "template-language": language,
        platform: Platform.CLI,
        "llm-service": provider,
        "channel-sdk": agents ? "m365-agents-sdk" : "teams-sdk",
        "model-sdk": modelSDK,
        "model-auth-local": foundry ? "azure-cli" : "api-key",
        "model-auth-cloud": foundry ? "managed-identity" : "api-key",
      });
      const dependencies = renderedDependencies(templateId, language, provider);
      const python = language === "python";
      assert.include(
        dependencies,
        agents
          ? python
            ? "microsoft-agents-hosting"
            : "@microsoft/agents-hosting"
          : python
            ? "microsoft-teams-apps"
            : "@microsoft/teams.apps"
      );
      const packageName =
        modelSDK === "azure-ai-projects"
          ? python
            ? "azure-ai-projects"
            : "@azure/ai-projects"
          : modelSDK === "teams-openai"
            ? python
              ? "microsoft.teams.openai"
              : "@microsoft/teams.openai"
            : modelSDK === "langchain-openai"
              ? "@langchain/openai"
              : '"openai"';
      assert.include(dependencies, python && modelSDK === "openai" ? "openai" : packageName);
    }
  );

  it("TELE-18: omits additional properties for unrelated templates, unsupported variants and unknown providers", () => {
    for (const facts of [
      { templateId: "non-sso-tab", language: "typescript" },
      { templateId: "weather-agent", language: "python" },
      { templateId: "teams-collaborator-agent", language: "javascript" },
      { templateId: "basic-custom-engine-agent", language: "csharp" },
      { templateId: "private-project-name", language: "typescript" },
      {
        templateId: "basic-custom-engine-agent",
        language: "typescript",
        provider: "private-model",
      },
    ]) {
      assert.isUndefined(getAIProjectTelemetryProperties({ ...facts, platform: Platform.CLI }));
    }
    assert.isUndefined(
      getAIProjectTelemetryProperties({
        templateId: "basic-custom-engine-agent",
        language: "typescript",
        platform: Platform.VS,
      })
    );
  });

  it("TELE-19: defaults the provider without copying configuration or rebuilding existing event properties", () => {
    const facts = {
      templateId: "basic-custom-engine-agent",
      language: "typescript",
      platform: Platform.VSCode,
      apiKey: "private-api-key",
      endpoint: "https://private.services.ai.azure.com/api/projects/private",
      projectId: "private-input-id",
      component: "private-input-component",
    };
    const properties = getAIProjectTelemetryProperties(facts);
    assert.deepEqual(properties, {
      "template-id": facts.templateId,
      "template-language": facts.language,
      platform: facts.platform,
      "llm-service": "llm-service-azure-openai",
      "channel-sdk": "m365-agents-sdk",
      "model-sdk": "openai",
      "model-auth-local": "api-key",
      "model-auth-cloud": "api-key",
    });
  });
});
