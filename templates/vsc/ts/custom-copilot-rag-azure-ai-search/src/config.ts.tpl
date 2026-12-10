{{^useFoundryProject}}const config = {
  MicrosoftAppId: process.env.CLIENT_ID,
  MicrosoftAppType: process.env.BOT_TYPE,
  MicrosoftAppTenantId: process.env.TENANT_ID,
  MicrosoftAppPassword: process.env.CLIENT_SECRET,
  {{#useOpenAI}}
  openAIKey: process.env.OPENAI_API_KEY,
  openAIModelName: "gpt-3.5-turbo",
  openAIEmbeddingModelName: "text-embedding-ada-002",
  {{/useOpenAI}}
  {{#useAzureOpenAI}}
  azureOpenAIKey: process.env.AZURE_OPENAI_API_KEY,
  azureOpenAIEndpoint: process.env.AZURE_OPENAI_ENDPOINT,
  azureOpenAIDeploymentName: process.env.AZURE_OPENAI_DEPLOYMENT_NAME,
  azureOpenAIEmbeddingDeploymentName: process.env.AZURE_OPENAI_EMBEDDING_DEPLOYMENT_NAME,
  {{/useAzureOpenAI}}
  azureSearchKey: process.env.AZURE_SEARCH_KEY,
  azureSearchEndpoint: process.env.AZURE_SEARCH_ENDPOINT,
};

export default config;
{{/useFoundryProject}}{{#useFoundryProject}}// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { AIProjectClient } from "@azure/ai-projects";
import { AzureCliCredential, ManagedIdentityCredential } from "@azure/identity";
import type { Responses } from "openai/resources/responses";

type FunctionTool = Responses.FunctionTool;
export type ResponseInputItem = Responses.ResponseInputItem;

export interface FoundryTool {
  definition: FunctionTool;
  execute: (arguments_: Record<string, unknown>) => Promise<unknown>;
}

export function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}

function required(name: string): string {
  const value = process.env[name]?.trim();
  if (!value) {
    throw new Error(
      `Missing ${name}. Configure the existing Foundry project before starting the agent.`,
    );
  }
  return value;
}

export const foundryCredential =
  process.env.RUNNING_ON_AZURE === "1"
    ? new ManagedIdentityCredential({ clientId: required("FOUNDRY_MANAGED_IDENTITY_CLIENT_ID") })
    : new AzureCliCredential();

const project = new AIProjectClient(required("FOUNDRY_PROJECT_ENDPOINT"), foundryCredential);
const responses = project.getOpenAIClient().responses;
const deployment = required("FOUNDRY_MODEL_DEPLOYMENT_NAME");

export function foundryError(): string {
  return process.env.RUNNING_ON_AZURE === "1"
    ? "Foundry access failed for the deployed managed identity. For permission issues, ask your administrator to assign the \"Foundry User\" RBAC role (formerly \"Azure AI User\") to this managed identity on the Foundry resource. Check FOUNDRY_MANAGED_IDENTITY_CLIENT_ID, the project endpoint and model deployment. New role assignments can take a few minutes to propagate."
    : "Foundry access failed for the Azure CLI user. For permission issues, ask your administrator to assign the \"Foundry User\" RBAC role (formerly \"Azure AI User\") to your account on the Foundry resource. Run az login --tenant <your-tenant>, then restart local debug and retry your message. Also check the project endpoint and model deployment. New role assignments can take a few minutes to propagate. No other identity or model API key will be used.";
}

function inputItems(output: Responses.ResponseOutputItem[]): ResponseInputItem[] {
  const items: ResponseInputItem[] = [];
  for (const item of output) {
    if (item.type === "message" || item.type === "function_call" || item.type === "reasoning") {
      items.push(item);
    }
  }
  return items;
}

export async function generateResponse(
  instructions: string,
  input: ResponseInputItem[],
  tools: FoundryTool[] = [],
): Promise<{ text: string; messages: ResponseInputItem[] }> {
  const messages = [...input];
  for (let turn = 0; turn < 12; turn++) {
    const response = await responses.create({
      model: deployment,
      instructions,
      input: messages,
      tools: tools.map((tool) => tool.definition),
    });
    messages.push(...inputItems(response.output));
    const calls = response.output.filter((item) => item.type === "function_call");
    if (calls.length === 0) {
      return { text: response.output_text, messages };
    }
    for (const call of calls) {
      const tool = tools.find((candidate) => candidate.definition.name === call.name);
      if (!tool) {
        throw new Error("The model requested an unavailable local tool.");
      }
      const arguments_: unknown = JSON.parse(call.arguments);
      if (!isRecord(arguments_)) {
        throw new Error("Local tool arguments must be a JSON object.");
      }
      const result = await tool.execute(arguments_);
      messages.push({
        type: "function_call_output",
        call_id: call.call_id,
        output: typeof result === "string" ? result : JSON.stringify(result ?? null),
      });
    }
  }
  throw new Error("The local tool-call limit was reached.");
}

export async function streamResponse(
  instructions: string,
  input: ResponseInputItem[],
  onDelta: (delta: string) => void,
): Promise<ResponseInputItem[]> {
  const stream = await responses.create({ model: deployment, instructions, input, stream: true });
  for await (const event of stream) {
    if (event.type === "response.output_text.delta") {
      onDelta(event.delta);
    } else if (event.type === "response.completed") {
      return [...input, ...inputItems(event.response.output)];
    } else if (event.type === "error" || event.type === "response.failed") {
      throw new Error(foundryError());
    }
  }
  throw new Error("The Foundry response stream ended before completion.");
}
import { getBearerTokenProvider } from "@azure/identity";
import OpenAI from "openai";

export async function getEmbeddingVector(input: string): Promise<number[]> {
  // Embeddings are not routed by the project API; use the same account's resource endpoint.
  const endpoint = new URL(required("FOUNDRY_PROJECT_ENDPOINT"));
  const account = /^([a-z0-9-]+)\.services\.ai\.(azure\.(?:com|us|cn))$/i.exec(endpoint.hostname);
  if (!account || endpoint.protocol !== "https:" || endpoint.username || endpoint.password) {
    throw new Error("Embeddings require a valid same-account Foundry project endpoint.");
  }
  const client = new OpenAI({
    baseURL: `https://${account[1]}.openai.${account[2]}/openai/v1/`,
    apiKey: getBearerTokenProvider(foundryCredential, "https://ai.azure.com/.default"),
  });
  const result = await client.embeddings.create({
    model: required("FOUNDRY_EMBEDDING_DEPLOYMENT_NAME"),
    input,
    encoding_format: "float",
  });
  const vector = result.data[0]?.embedding;
  if (!vector?.length) {
    throw new Error("Foundry returned no embedding vector.");
  }
  return vector;
}

const config = {
  MicrosoftAppId: process.env.CLIENT_ID,
  MicrosoftAppType: process.env.BOT_TYPE,
  MicrosoftAppTenantId: process.env.TENANT_ID,
  MicrosoftAppPassword: process.env.CLIENT_SECRET,
  foundryProjectEndpoint: process.env.FOUNDRY_PROJECT_ENDPOINT,
  foundryModelDeploymentName: process.env.FOUNDRY_MODEL_DEPLOYMENT_NAME,
  foundryEmbeddingDeploymentName: process.env.FOUNDRY_EMBEDDING_DEPLOYMENT_NAME,
  azureSearchKey: process.env.AZURE_SEARCH_KEY,
  azureSearchEndpoint: process.env.AZURE_SEARCH_ENDPOINT,
};
export default config;
{{/useFoundryProject}}