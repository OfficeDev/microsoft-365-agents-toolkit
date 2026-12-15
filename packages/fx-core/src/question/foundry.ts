// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { CLICommandOption, SystemError, TextInputQuestion } from "@microsoft/teamsfx-api";
import {
  isFoundryDeploymentName,
  isFoundryProjectEndpoint,
  isFoundryProjectResourceId,
} from "../common/foundry";
import { getLocalizedString } from "../common/localizeUtils";
import { QuestionNames } from "./questionNames";

const definitions: Record<string, { name: string; title: string }> = {
  FOUNDRY_PROJECT_ENDPOINT: {
    name: QuestionNames.FoundryProjectEndpoint,
    title: "driver.foundry.projectEndpoint.title",
  },
  FOUNDRY_MODEL_DEPLOYMENT_NAME: {
    name: QuestionNames.FoundryModelDeploymentName,
    title: "driver.foundry.modelDeployment.title",
  },
  FOUNDRY_EMBEDDING_DEPLOYMENT_NAME: {
    name: QuestionNames.FoundryEmbeddingDeploymentName,
    title: "driver.foundry.embeddingDeployment.title",
  },
  FOUNDRY_PROJECT_RESOURCE_ID: {
    name: "foundry-project-resource-id",
    title: "driver.foundry.projectResourceId.title",
  },
  FOUNDRY_RBAC_MODE: {
    name: "foundry-rbac-mode",
    title: "driver.foundry.rbacMode.title",
  },
};

export function validateFoundryEnvironmentValue(
  envKey: string,
  value: string,
  allowEmpty = false
): string | undefined {
  if (!value) {
    return allowEmpty
      ? undefined
      : getLocalizedString("driver.foundry.configurationMissing", envKey);
  }
  const valid =
    !!value.trim() &&
    (envKey !== "FOUNDRY_PROJECT_ENDPOINT" || isFoundryProjectEndpoint(value)) &&
    (envKey !== "FOUNDRY_PROJECT_RESOURCE_ID" || isFoundryProjectResourceId(value)) &&
    ((envKey !== "FOUNDRY_MODEL_DEPLOYMENT_NAME" &&
      envKey !== "FOUNDRY_EMBEDDING_DEPLOYMENT_NAME") ||
      isFoundryDeploymentName(value)) &&
    (envKey !== "FOUNDRY_RBAC_MODE" || value === "automatic" || value === "administrator-managed");
  return valid ? undefined : getLocalizedString("driver.foundry.configurationInvalid");
}

export function foundryEnvironmentQuestion(envKey: string): TextInputQuestion & { title: string } {
  const definition = definitions[envKey];
  if (!definition) {
    throw new SystemError({
      source: "FoundryQuestions",
      name: "UnknownFoundryConfiguration",
      message: getLocalizedString("driver.foundry.configurationInvalid"),
    });
  }

  return {
    type: "text",
    name: definition.name,
    title: getLocalizedString(definition.title),
    placeholder: getLocalizedString(
      envKey === "FOUNDRY_PROJECT_ENDPOINT"
        ? "driver.foundry.projectEndpoint.placeholder"
        : "driver.foundry.defer"
    ),
    required: false,
    validation: {
      validFunc: (value: string) => validateFoundryEnvironmentValue(envKey, value, true),
    },
  };
}

export function getFoundryProjectCreateOptions(): CLICommandOption[] {
  return [
    "FOUNDRY_PROJECT_ENDPOINT",
    "FOUNDRY_MODEL_DEPLOYMENT_NAME",
    "FOUNDRY_EMBEDDING_DEPLOYMENT_NAME",
  ].map<CLICommandOption>((envKey) => {
    const question = foundryEnvironmentQuestion(envKey);
    return { name: question.name, type: "string", description: question.title };
  });
}
