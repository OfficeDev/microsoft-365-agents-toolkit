{{^useFoundryProject}}import { ILogger } from "@microsoft/teams.common";

// Configuration for AI models used by different capabilities
export interface ModelConfig {
  model: string;
  apiKey: string;
  endpoint: string;
  apiVersion: string;
}

// Database configuration
export interface DatabaseConfig {
  type: "sqlite" | "mssql";
  connectionString?: string;
  server?: string;
  database?: string;
  username?: string;
  password?: string;
  sqlitePath?: string;
}

// Database configuration
export const DATABASE_CONFIG: DatabaseConfig = {
  type: process.env.RUNNING_ON_AZURE === "1" ? "mssql" : "sqlite",
  connectionString: process.env.SQL_CONNECTION_STRING,
  server: process.env.SQL_SERVER,
  database: process.env.SQL_DATABASE,
  username: process.env.SQL_USERNAME,
  password: process.env.SQL_PASSWORD,
  sqlitePath: process.env.CONVERSATIONS_DB_PATH,
};

// Model configurations for different capabilities
export const AI_MODELS = {
  // Manager Capability - Uses lighter, faster model for routing decisions
  MANAGER: {
    model: "gpt-4o-mini",
    apiKey: process.env.AOAI_API_KEY!,
    endpoint: process.env.AOAI_ENDPOINT!,
    apiVersion: "2025-04-01-preview",
  } as ModelConfig,

  // Summarizer Capability - Uses more capable model for complex analysis
  SUMMARIZER: {
    model: process.env.AOAI_MODEL || "gpt-4o",
    apiKey: process.env.AOAI_API_KEY!,
    endpoint: process.env.AOAI_ENDPOINT!,
    apiVersion: "2025-04-01-preview",
  } as ModelConfig,

  // Action Items Capability - Uses capable model for analysis and task management
  ACTION_ITEMS: {
    model: process.env.AOAI_MODEL || "gpt-4o",
    apiKey: process.env.AOAI_API_KEY!,
    endpoint: process.env.AOAI_ENDPOINT!,
    apiVersion: "2025-04-01-preview",
  } as ModelConfig,

  // Search Capability - Uses capable model for semantic search and deep linking
  SEARCH: {
    model: process.env.AOAI_MODEL || "gpt-4o",
    apiKey: process.env.AOAI_API_KEY!,
    endpoint: process.env.AOAI_ENDPOINT!,
    apiVersion: "2025-04-01-preview",
  } as ModelConfig,

  // Default model configuration (fallback)
  DEFAULT: {
    model: process.env.AOAI_MODEL || "gpt-4o",
    apiKey: process.env.AOAI_API_KEY!,
    endpoint: process.env.AOAI_ENDPOINT!,
    apiVersion: "2025-04-01-preview",
  } as ModelConfig,
};

// Helper function to get model config for a specific capability
export function getModelConfig(capabilityType: string): ModelConfig {
  switch (capabilityType.toLowerCase()) {
    case "manager":
      return AI_MODELS.MANAGER;
    case "summarizer":
      return AI_MODELS.SUMMARIZER;
    case "actionitems":
      return AI_MODELS.ACTION_ITEMS;
    case "search":
      return AI_MODELS.SEARCH;
    default:
      return AI_MODELS.DEFAULT;
  }
}

// Environment validation
export function validateEnvironment(logger: ILogger): void {
  const requiredEnvVars = ["AOAI_API_KEY", "AOAI_ENDPOINT"];
  const missing = requiredEnvVars.filter((envVar) => !process.env[envVar]);

  if (missing.length > 0) {
    throw new Error(`Missing required environment variables: ${missing.join(", ")}`);
  }

  // Validate database configuration
  if (DATABASE_CONFIG.type === "mssql") {
    const sqlRequiredVars = ["SQL_CONNECTION_STRING"];
    const sqlMissing = sqlRequiredVars.filter((envVar) => !process.env[envVar]);
    if (sqlMissing.length > 0) {
      logger.warn(
        `SQL Server configuration incomplete. Missing: ${sqlMissing.join(
          ", "
        )}. Falling back to SQLite.`
      );
      DATABASE_CONFIG.type = "sqlite";
    } else {
      logger.debug("✅ SQL Server configuration validated");
    }
  }

  logger.debug(`📦 Using database: ${DATABASE_CONFIG.type}`);
  logger.debug("✅ Environment validation passed");
}

// Model configuration logging
export function logModelConfigs(logger: ILogger): void {
  logger.debug("🔧 AI Model Configuration:");
  logger.debug(`  Manager Capability: ${AI_MODELS.MANAGER.model}`);
  logger.debug(`  Summarizer Capability: ${AI_MODELS.SUMMARIZER.model}`);
  logger.debug(`  Action Items Capability: ${AI_MODELS.ACTION_ITEMS.model}`);
  logger.debug(`  Search Capability: ${AI_MODELS.SEARCH.model}`);
  logger.debug(`  Default Model: ${AI_MODELS.DEFAULT.model}`);
}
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

import type { ILogger } from "@microsoft/teams.common";
// Database configuration
export interface DatabaseConfig {
  type: "sqlite" | "mssql";
  connectionString?: string;
  server?: string;
  database?: string;
  username?: string;
  password?: string;
  sqlitePath?: string;
}

// Database configuration
export const DATABASE_CONFIG: DatabaseConfig = {
  type: process.env.RUNNING_ON_AZURE === "1" ? "mssql" : "sqlite",
  connectionString: process.env.SQL_CONNECTION_STRING,
  server: process.env.SQL_SERVER,
  database: process.env.SQL_DATABASE,
  username: process.env.SQL_USERNAME,
  password: process.env.SQL_PASSWORD,
  sqlitePath: process.env.CONVERSATIONS_DB_PATH,
};

export function validateEnvironment(logger: ILogger): void {
  required("FOUNDRY_PROJECT_ENDPOINT");
  required("FOUNDRY_MODEL_DEPLOYMENT_NAME");
  if (DATABASE_CONFIG.type === "mssql" && !DATABASE_CONFIG.connectionString) {
    logger.warn("SQL Server configuration is incomplete. Falling back to SQLite.");
    DATABASE_CONFIG.type = "sqlite";
  }
}
export function logModelConfigs(logger: ILogger): void {
  logger.debug("Foundry model deployment: " + required("FOUNDRY_MODEL_DEPLOYMENT_NAME"));
}
{{/useFoundryProject}}