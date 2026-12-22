// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { FxError, Platform, TelemetryReporter } from "@microsoft/teamsfx-api";
import { Correlator } from "../common/correlator";
import { TOOLS, globalVars } from "../common/globalVars";
import {
  TelemetryEvent,
  TelemetryProperty,
  TelemetrySuccess,
  telemetryUtils,
} from "../common/telemetry";
import { TemplateNames } from "./generator/templates/templateNames";
import { TeamsFxTelemetryReporter } from "./utils/teamsFxTelemetryReporter";

type TelemetryProps = { [key: string]: string };
function getCommonProperties(): TelemetryProps {
  const props = {
    [TelemetryProperty.AppId]: globalVars.teamsAppId,
    [TelemetryProperty.TenantId]: globalVars.m365TenantId,
  };
  return props;
}

export function sendStartEvent(
  eventName: string,
  properties?: TelemetryProps,
  measurements?: { [key: string]: number }
): void {
  const props = {
    ...getCommonProperties(),
    ...properties,
  };
  TOOLS.telemetryReporter?.sendTelemetryEvent(eventName + "-start", props, measurements ?? {});
}

export function sendSuccessEvent(
  eventName: string,
  properties?: TelemetryProps,
  measurements?: { [key: string]: number }
): void {
  const props = {
    ...getCommonProperties(),
    ...properties,
    [TelemetryProperty.Success]: TelemetrySuccess.Yes,
  };
  TOOLS.telemetryReporter?.sendTelemetryEvent(eventName, props, measurements ?? {});
}

export function sendErrorEvent(
  eventName: string,
  error: FxError,
  properties?: TelemetryProps,
  measurements?: { [key: string]: number }
): void {
  const props = {
    ...getCommonProperties(),
    ...properties,
  };
  telemetryUtils.fillInErrorProperties(props, error);
  TOOLS.telemetryReporter?.sendTelemetryErrorEvent(eventName, props, measurements ?? {}, [
    TelemetryProperty.ErrorMessage,
  ]);
}

const allAILanguages = ["typescript", "javascript", "python"];
const teamsSDK = { channel: "teams-sdk", model: "teams-openai", languages: allAILanguages };
const aiTemplateSDKs: ReadonlyMap<
  string,
  { channel: string; model: string; languages: readonly string[] }
> = new Map([
  [
    TemplateNames.BasicCustomEngineAgent,
    { channel: "m365-agents-sdk", model: "openai", languages: allAILanguages },
  ],
  [
    TemplateNames.WeatherAgent,
    {
      channel: "m365-agents-sdk",
      model: "langchain-openai",
      languages: ["typescript", "javascript"],
    },
  ],
  [TemplateNames.CustomCopilotBasic, teamsSDK],
  [TemplateNames.CustomCopilotRagCustomize, teamsSDK],
  [TemplateNames.CustomCopilotRagAzureAISearch, teamsSDK],
  [TemplateNames.CustomCopilotRagCustomApi, teamsSDK],
  [TemplateNames.TeamsCollaboratorAgent, { ...teamsSDK, languages: ["typescript"] }],
]);

export function sendAIProjectCreatedEvent(
  reporter: TelemetryReporter | undefined,
  facts: {
    templateId: unknown;
    language: unknown;
    provider?: unknown;
    platform: Platform;
    engine: "v3" | "v4";
    projectId?: string;
  }
): void {
  if (!reporter || (facts.platform !== Platform.VSCode && facts.platform !== Platform.CLI)) return;
  const sdk =
    typeof facts.templateId === "string" ? aiTemplateSDKs.get(facts.templateId) : undefined;
  const provider = facts.provider ?? "llm-service-azure-openai";
  if (
    !sdk ||
    typeof facts.templateId !== "string" ||
    typeof facts.language !== "string" ||
    !sdk.languages.includes(facts.language) ||
    (provider !== "llm-service-azure-openai" &&
      provider !== "llm-service-openai" &&
      provider !== "llm-service-foundry")
  ) {
    return;
  }
  const foundry = provider === "llm-service-foundry";
  const properties: TelemetryProps = {
    [TelemetryProperty.TemplateId]: facts.templateId,
    [TelemetryProperty.TemplateLanguage]: facts.language,
    platform: facts.platform,
    [TelemetryProperty.ScaffoldEngine]: facts.engine,
    [TelemetryProperty.LlmService]: provider,
    [TelemetryProperty.ChannelSDK]: sdk.channel,
    [TelemetryProperty.ModelSDK]: foundry ? "azure-ai-projects" : sdk.model,
    [TelemetryProperty.ModelAuthLocal]: foundry ? "azure-cli" : "api-key",
    [TelemetryProperty.ModelAuthCloud]: foundry ? "managed-identity" : "api-key",
    [TelemetryProperty.CorrelationId]: Correlator.getId(),
  };
  if (facts.projectId) {
    properties[TelemetryProperty.ProjectId] = facts.projectId;
  }
  new TeamsFxTelemetryReporter(reporter, { componentName: "core" }).sendEndEvent({
    eventName: TelemetryEvent.CreateAIProject,
    properties,
  });
}
