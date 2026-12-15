// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { Inputs, Platform } from "@microsoft/teamsfx-api";

const templates = new Set([
  "basic-custom-engine-agent",
  "weather-agent",
  "custom-copilot-basic",
  "custom-copilot-rag-customize",
  "custom-copilot-rag-azure-ai-search",
  "custom-copilot-rag-custom-api",
  "teams-collaborator-agent",
]);

export function isFoundryProjectCreation(inputs: Inputs): boolean {
  return (
    supportsFoundryProjectConnection(inputs) && inputs["llm-service"] === "llm-service-foundry"
  );
}

export function supportsFoundryProjectConnection(inputs: Inputs): boolean {
  return (
    inputs.platform !== Platform.VS &&
    inputs["programming-language"] !== "csharp" &&
    typeof inputs["template-name"] === "string" &&
    templates.has(inputs["template-name"])
  );
}

export function isFoundryProjectEndpoint(value: string): boolean {
  try {
    const url = new URL(value);
    return (
      url.protocol === "https:" &&
      /^[a-z0-9][a-z0-9-]*\.services\.ai\.azure\.com$/i.test(url.hostname) &&
      /^\/api\/projects\/[a-z0-9][a-z0-9._-]*\/?$/i.test(url.pathname) &&
      !url.username &&
      !url.password &&
      !url.port &&
      !url.search &&
      !url.hash
    );
  } catch (error) {
    if (error instanceof TypeError) return false;
    throw error;
  }
}

export function isFoundryProjectResourceId(value: string): boolean {
  return /^\/subscriptions\/[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}\/resourceGroups\/[^/?#%\\]+\/providers\/Microsoft\.CognitiveServices\/accounts\/[a-z0-9][a-z0-9-]*\/projects\/[a-z0-9][a-z0-9._-]*$/i.test(
    value
  );
}

export function isFoundryDeploymentName(value: string): boolean {
  return /^[a-z0-9][a-z0-9._-]*$/i.test(value);
}

export function foundryRoleAssignmentScope(
  projectResourceId: string,
  embeddingDeploymentName?: string
): string {
  return embeddingDeploymentName
    ? projectResourceId.slice(0, projectResourceId.toLowerCase().lastIndexOf("/projects/"))
    : projectResourceId;
}

export const foundryEnvironmentVariables = new Set([
  "FOUNDRY_PROJECT_ENDPOINT",
  "FOUNDRY_MODEL_DEPLOYMENT_NAME",
  "FOUNDRY_EMBEDDING_DEPLOYMENT_NAME",
  "FOUNDRY_PROJECT_RESOURCE_ID",
  "FOUNDRY_RBAC_MODE",
]);
