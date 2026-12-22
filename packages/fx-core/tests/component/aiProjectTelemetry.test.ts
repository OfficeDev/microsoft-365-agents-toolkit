// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { Platform } from "@microsoft/teamsfx-api";
import fs from "fs";
import path from "path";
import { assert, describe, it, vi } from "vitest";
import { Correlator } from "../../src/common/correlator";
import { sendAIProjectCreatedEvent } from "../../src/component/telemetry";
import { renderMustache } from "../../src/v4/runtime/renderMustache";
import { MockTelemetryReporter } from "../core/utils";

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

function renderedDependencies(
  templateId: string,
  language: string,
  provider: string,
  engine: "v3" | "v4"
): string {
  const legacyLanguage =
    language === "typescript" ? "ts" : language === "javascript" ? "js" : "python";
  const legacyTemplate =
    language === "python" && templateId === "custom-copilot-rag-custom-api"
      ? "teams-agent-with-data-custom-api-v2"
      : templateId;
  const directory =
    engine === "v3"
      ? path.join(repo, "templates", "vsc", legacyLanguage, legacyTemplate)
      : path.join(repo, "templates", "v4", "create", templateId, "content", language);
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

describe("successful AI project creation telemetry", () => {
  it.each(variants)(
    "TELE-16: reports generated SDK/auth facts matching real manifests for $templateId/$language/$provider",
    ({ templateId, language, provider }) => {
      for (const engine of ["v3", "v4"] satisfies Array<"v3" | "v4">) {
        const reporter = new MockTelemetryReporter();
        const send = vi.spyOn(reporter, "sendTelemetryEvent");
        Correlator.runWithId("creation-correlation", () =>
          sendAIProjectCreatedEvent(reporter, {
            templateId,
            language,
            provider,
            engine,
            platform: Platform.CLI,
            projectId: "existing-tracking-id",
          })
        );
        assert.equal(send.mock.calls.length, 1);
        const [event, properties] = send.mock.calls[0];
        const foundry = provider === "llm-service-foundry";
        const agents = ["basic-custom-engine-agent", "weather-agent"].includes(templateId);
        const modelSDK = foundry
          ? "azure-ai-projects"
          : templateId === "basic-custom-engine-agent"
            ? "openai"
            : templateId === "weather-agent"
              ? "langchain-openai"
              : "teams-openai";
        assert.equal(event, "create-ai-project");
        assert.deepEqual(properties, {
          component: "core",
          success: "yes",
          "template-id": templateId,
          "template-language": language,
          platform: Platform.CLI,
          "scaffold-engine": engine,
          "llm-service": provider,
          "channel-sdk": agents ? "m365-agents-sdk" : "teams-sdk",
          "model-sdk": modelSDK,
          "model-auth-local": foundry ? "azure-cli" : "api-key",
          "model-auth-cloud": foundry ? "managed-identity" : "api-key",
          "correlation-id": "creation-correlation",
          "project-id": "existing-tracking-id",
        });
        const dependencies = renderedDependencies(templateId, language, provider, engine);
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
    }
  );

  it("TELE-18: ignores samples' unrelated templates, unsupported variants and unknown providers", () => {
    const reporter = new MockTelemetryReporter();
    const send = vi.spyOn(reporter, "sendTelemetryEvent");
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
      sendAIProjectCreatedEvent(reporter, { ...facts, platform: Platform.CLI, engine: "v3" });
    }
    sendAIProjectCreatedEvent(reporter, {
      templateId: "basic-custom-engine-agent",
      language: "typescript",
      platform: Platform.VS,
      engine: "v3",
    });
    assert.equal(send.mock.calls.length, 0);
  });

  it("TELE-19: defaults the provider without exposing configuration and tolerates missing or failing reporters", () => {
    const facts = {
      templateId: "basic-custom-engine-agent",
      language: "typescript",
      platform: Platform.VSCode,
      engine: "v3",
    } satisfies Parameters<typeof sendAIProjectCreatedEvent>[1];
    assert.doesNotThrow(() => sendAIProjectCreatedEvent(undefined, facts));
    const reporter = new MockTelemetryReporter();
    const send = vi.spyOn(reporter, "sendTelemetryEvent");
    sendAIProjectCreatedEvent(reporter, facts);
    assert.equal(send.mock.calls[0][1]?.["llm-service"], "llm-service-azure-openai");
    assert.notProperty(send.mock.calls[0][1], "project-id");
    send.mockImplementation(() => {
      throw new Error("Telemetry transport unavailable");
    });
    assert.doesNotThrow(() => sendAIProjectCreatedEvent(reporter, facts));
  });
});
