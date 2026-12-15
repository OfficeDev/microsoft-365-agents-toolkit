// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import {
  ConditionFunc,
  Inputs,
  IQTreeNode,
  OptionItem,
  StringArrayValidation,
  StringValidation,
} from "@microsoft/teamsfx-api";
import { featureFlagManager, FeatureFlags } from "../../common/featureFlags";
import { supportsFoundryProjectConnection } from "../../common/foundry";
import { getLocalizedString } from "../../common/localizeUtils";
import {
  apiOperationQuestion,
  apiSpecFileQuestion,
  apiSpecLocationQuestion,
  apiSpecTypeSelectQuestion,
  apiSpecUrlQuestion,
  foundryAgentIdQuestion,
  foundryEndpointQuestion,
  searchOpenAPISpecQueryQuestion,
  selectOpenApiSpecQuestion,
} from "../create";
import { QuestionNames } from "../questionNames";
import { foundryEnvironmentQuestion } from "../foundry";

function legacyAzureOpenAINode(
  condition?: StringValidation | StringArrayValidation | ConditionFunc
): IQTreeNode {
  return {
    condition: condition,
    data: {
      type: "text",
      password: true,
      name: QuestionNames.AzureOpenAIKey,
      title: getLocalizedString("core.createProjectQuestion.llmService.azureOpenAIKey.title"),
      placeholder: getLocalizedString(
        "core.createProjectQuestion.llmService.azureOpenAIKey.placeholder"
      ),
    },
    children: [
      {
        condition: (inputs: Inputs) => {
          return inputs[QuestionNames.AzureOpenAIKey]?.length > 0;
        },
        data: {
          type: "text",
          name: QuestionNames.AzureOpenAIEndpoint,
          title: getLocalizedString(
            "core.createProjectQuestion.llmService.azureOpenAIEndpoint.title"
          ),
          placeholder: getLocalizedString(
            "core.createProjectQuestion.llmService.azureOpenAIEndpoint.placeholder"
          ),
        },
        children: [
          {
            condition: (inputs: Inputs) => {
              return inputs[QuestionNames.AzureOpenAIEndpoint]?.length > 0;
            },
            data: {
              type: "text",
              name: QuestionNames.AzureOpenAIDeploymentName,
              title: getLocalizedString(
                "core.createProjectQuestion.llmService.azureOpenAIDeploymentName.title"
              ),
              placeholder: getLocalizedString(
                "core.createProjectQuestion.llmService.azureOpenAIDeploymentName.placeholder"
              ),
            },
          },
        ],
      },
    ],
  };
}

function foundryProjectNode(): IQTreeNode {
  return {
    condition: { equals: "llm-service-foundry" },
    data: { type: "group" },
    children: [
      { data: foundryEnvironmentQuestion("FOUNDRY_PROJECT_ENDPOINT") },
      { data: foundryEnvironmentQuestion("FOUNDRY_MODEL_DEPLOYMENT_NAME") },
      {
        condition: (inputs: Inputs) =>
          inputs[QuestionNames.TemplateName] === "custom-copilot-rag-azure-ai-search",
        data: foundryEnvironmentQuestion("FOUNDRY_EMBEDDING_DEPLOYMENT_NAME"),
      },
    ],
  };
}

export function azureOpenAINode(
  condition?: StringValidation | StringArrayValidation | ConditionFunc
): IQTreeNode {
  return {
    condition,
    data: { type: "group" },
    children: [
      {
        ...legacyAzureOpenAINode(),
        condition: (inputs: Inputs) => !supportsFoundryProjectConnection(inputs),
      },
      {
        ...modelConnectionNode(false),
        condition: supportsFoundryProjectConnection,
      },
    ],
  };
}

function modelConnectionNode(includeOpenAI: boolean): IQTreeNode {
  const azure: OptionItem = {
    id: "llm-service-azure-openai",
    label: getLocalizedString("core.createProjectQuestion.llmServiceAzureOpenAIOption.label"),
    detail: getLocalizedString("core.createProjectQuestion.llmServiceAzureOpenAIOption.detail"),
  };
  const openai: OptionItem = {
    id: "llm-service-openai",
    label: getLocalizedString("core.createProjectQuestion.llmServiceOpenAIOption.label"),
    detail: getLocalizedString("core.createProjectQuestion.llmServiceOpenAIOption.detail"),
  };
  const foundry: OptionItem = {
    id: "llm-service-foundry",
    label: getLocalizedString("driver.foundry.connection.label"),
    detail: getLocalizedString("driver.foundry.connection.detail"),
  };
  const legacyOptions = includeOpenAI ? [azure, openai] : [azure];
  return {
    data: {
      type: "singleSelect",
      name: QuestionNames.LLMService,
      title: getLocalizedString("core.createProjectQuestion.llmService.title"),
      placeholder: getLocalizedString("core.createProjectQuestion.llmService.placeholder"),
      staticOptions: [...legacyOptions, foundry],
      dynamicOptions: (inputs: Inputs) =>
        supportsFoundryProjectConnection(inputs) ? [...legacyOptions, foundry] : legacyOptions,
      skipSingleOption: true,
      default: "llm-service-azure-openai",
    },
    children: [
      legacyAzureOpenAINode({ equals: "llm-service-azure-openai" }),
      {
        condition: (inputs: Inputs) =>
          includeOpenAI && inputs[QuestionNames.LLMService] === "llm-service-openai",
        data: {
          type: "text",
          password: true,
          name: QuestionNames.OpenAIKey,
          title: getLocalizedString("core.createProjectQuestion.llmService.openAIKey.title"),
          placeholder: getLocalizedString(
            "core.createProjectQuestion.llmService.openAIKey.placeholder"
          ),
        },
      },
      foundryProjectNode(),
    ],
  };
}

export function llmServiceNode(
  condition?: StringValidation | StringArrayValidation | ConditionFunc
): IQTreeNode {
  return { ...modelConnectionNode(true), condition };
}

export function apiSpecNode(condition: StringValidation | ConditionFunc): IQTreeNode {
  return {
    condition: condition,
    data: { type: "group", name: QuestionNames.FromExistingApi },
    children: [
      {
        data: apiSpecLocationQuestion(),
      },
      {
        condition: (inputs: Inputs) => {
          return !inputs[QuestionNames.ActionManifestPath];
        },
        data: apiOperationQuestion(),
      },
    ],
  };
}

export function apiSpecWithSearchNode(): IQTreeNode {
  return {
    data: { type: "group", name: QuestionNames.FromExistingApi },
    condition: { equals: "api-spec" },
    children: [inputOrSearchAPISpecNode()],
  };
}

export function inputOrSearchAPISpecNode(): IQTreeNode {
  return {
    data: apiSpecTypeSelectQuestion(),
    condition: (inputs: Inputs) => {
      return featureFlagManager.getBooleanValue(FeatureFlags.KiotaNPMIntegration);
    },
    children: [
      {
        condition: { equals: "enter-url" },
        data: apiSpecUrlQuestion(),
        children: [
          {
            condition: (inputs: Inputs) => {
              return !inputs[QuestionNames.ActionManifestPath];
            },
            data: apiOperationQuestion(true, true),
          },
        ],
      },
      {
        condition: { equals: "open-file" },
        data: apiSpecFileQuestion(),
        children: [
          {
            condition: (inputs: Inputs) => {
              return !inputs[QuestionNames.ActionManifestPath];
            },
            data: apiOperationQuestion(true, true),
          },
        ],
      },
      {
        condition: { equals: "search-api" },
        data: searchOpenAPISpecQueryQuestion(),
        children: [
          {
            data: selectOpenApiSpecQuestion(),
          },
          {
            condition: (inputs: Inputs) => {
              return !!inputs[QuestionNames.SelectOpenApiSpec];
            },
            data: apiOperationQuestion(true, true),
          },
        ],
      },
    ],
  };
}

export function foundryNode(
  condition?: StringValidation | StringArrayValidation | ConditionFunc
): IQTreeNode {
  return {
    condition: condition,
    data: foundryEndpointQuestion(),
    children: [
      {
        condition: (inputs: Inputs) => {
          return inputs[QuestionNames.FoundryEndpoint]?.length > 0;
        },
        data: foundryAgentIdQuestion(),
      },
      // Future: add foundryAgentNameQuestion() here as an alternative to agentId
    ],
  };
}
