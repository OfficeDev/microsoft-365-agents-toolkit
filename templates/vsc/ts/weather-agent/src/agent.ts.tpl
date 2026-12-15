{{^useFoundryProject}}import { HumanMessage, SystemMessage } from "@langchain/core/messages";
import { MemorySaver } from "@langchain/langgraph";
import { createReactAgent } from "@langchain/langgraph/prebuilt";
import { AzureChatOpenAI, ChatOpenAI } from "@langchain/openai";
import { ActivityTypes } from "@microsoft/agents-activity";
import {
  AgentApplicationBuilder,
  MessageFactory,
  TurnContext,
} from "@microsoft/agents-hosting";
import * as fs from "fs";
import * as path from "path";
import { dateTool } from "./tools/dateTimeTool";
import { getWeatherTool } from "./tools/getWeatherTool";

function isSupportsFilesEnabled(): boolean {
  const candidates = [
    path.resolve(process.cwd(), "appPackage/manifest.json"),
    path.resolve(__dirname, "../appPackage/manifest.json"),
    path.resolve(__dirname, "../../appPackage/manifest.json"),
  ];
  for (const manifestPath of candidates) {
    if (fs.existsSync(manifestPath)) {
      try {
        const manifest = JSON.parse(fs.readFileSync(manifestPath, "utf-8"));
        const bots = manifest.bots;
        if (Array.isArray(bots)) {
          return bots.some((bot: any) => bot.supportsFiles === true);
        }
      } catch {
        // Ignore parse errors and try next candidate
      }
    }
  }
  return false;
}

export const weatherAgent = new AgentApplicationBuilder().build();

const supportsFilesWarning = isSupportsFilesEnabled()
  ? `⚠️ Notice: The "supportsFiles" option is currently enabled in the app manifest, ` +
    `but file attachment handling is not a supported feature for Custom Engine Agents at this time. ` +
    `Please refer to the known issues documentation for more details: ` +
    `https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/known-issues#custom-engine-agents`
  : "";
let supportsFilesWarned = false;

weatherAgent.onConversationUpdate(
  "membersAdded",
  async (context: TurnContext) => {
    await context.sendActivity(
      `Hello and Welcome! I'm here to help with all your weather forecast needs!`
    );
    if (supportsFilesWarning && !supportsFilesWarned) {
      supportsFilesWarned = true;
      await context.sendActivity(supportsFilesWarning);
    }
  }
);

type WeatherForecastAgentResponse =
  | { contentType: "Text"; content: string }
  | { contentType: "AdaptiveCard"; content: string | Record<string, unknown> };

{{#useOpenAI}}
const agentModel = new ChatOpenAI({
  apiKey: process.env.OPENAI_API_KEY,
  model: "gpt-4o-mini",
  temperature: 0,
});
{{/useOpenAI}}
{{#useAzureOpenAI}}
const agentModel = new AzureChatOpenAI({
  azureOpenAIApiVersion: "2024-12-01-preview",
  azureOpenAIApiKey: process.env.AZURE_OPENAI_API_KEY,
  azureOpenAIEndpoint: process.env.AZURE_OPENAI_ENDPOINT,
  azureOpenAIApiDeploymentName: process.env.AZURE_OPENAI_DEPLOYMENT_NAME,
  model: process.env.AZURE_OPENAI_DEPLOYMENT_NAME,
  temperature: 0,
});
{{/useAzureOpenAI}}

const agentTools = [getWeatherTool, dateTool];
const agentCheckpointer = new MemorySaver();
const agent = createReactAgent({
  llm: agentModel,
  tools: agentTools,
  checkpointSaver: agentCheckpointer,
});

const sysMessage = new SystemMessage(`
You are a friendly assistant that helps people find a weather forecast for a given time and place.
You may ask follow up questions until you have enough informatioon to answer the customers question,
but once you have a forecast forecast, make sure to format it nicely using an adaptive card.

Respond in JSON format with the following JSON schema, and do not use markdown in the response:

{
    "contentType": "'Text' or 'AdaptiveCard' only",
    "content": "{The content of the response, may be plain text, or JSON based adaptive card}"
}

For Text responses, content must be a string.
For AdaptiveCard responses, content must be a JSON object, not a JSON-encoded string.`);

weatherAgent.onActivity(ActivityTypes.Message, async (context, state) => {
  if (supportsFilesWarning && !supportsFilesWarned) {
    supportsFilesWarned = true;
    await context.sendActivity(supportsFilesWarning);
  }
  const llmResponse = await agent.invoke(
    {
      messages: [sysMessage, new HumanMessage(context.activity.text!)],
    },
    {
      configurable: { thread_id: context.activity.conversation!.id },
    }
  );

  const llmResponseContent: WeatherForecastAgentResponse = JSON.parse(
    llmResponse.messages[llmResponse.messages.length - 1].content as string
  );

  if (llmResponseContent.contentType === "Text") {
    await context.sendActivity(llmResponseContent.content);
  } else if (llmResponseContent.contentType === "AdaptiveCard") {
    const adaptiveCardContent =
      typeof llmResponseContent.content === "string"
        ? JSON.parse(llmResponseContent.content)
        : llmResponseContent.content;
    const response = MessageFactory.attachment({
      contentType: "application/vnd.microsoft.card.adaptive",
      content: adaptiveCardContent,
    });
    await context.sendActivity(response);
  }
});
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
import * as fs from "fs";
import * as path from "path";
function isSupportsFilesEnabled(): boolean {
  const candidates = [
    path.resolve(process.cwd(), "appPackage/manifest.json"),
    path.resolve(__dirname, "../appPackage/manifest.json"),
    path.resolve(__dirname, "../../appPackage/manifest.json"),
  ];
  for (const manifestPath of candidates) {
    if (fs.existsSync(manifestPath)) {
      try {
        const manifest = JSON.parse(fs.readFileSync(manifestPath, "utf-8"));
        const bots = manifest.bots;
        if (Array.isArray(bots)) {
          return bots.some((bot: any) => bot.supportsFiles === true);
        }
      } catch {
        // Ignore parse errors and try next candidate
      }
    }
  }
  return false;
}
const supportsFilesWarning = isSupportsFilesEnabled()
  ? `⚠️ Notice: The "supportsFiles" option is currently enabled in the app manifest, ` +
    `but file attachment handling is not a supported feature for Custom Engine Agents at this time. ` +
    `Please refer to the known issues documentation for more details: ` +
    `https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/known-issues#custom-engine-agents`
  : "";
let supportsFilesWarned = false;
async function warnSupportsFiles(context: { sendActivity: (text: string) => Promise<unknown> }) {
  if (supportsFilesWarning && !supportsFilesWarned) {
    supportsFilesWarned = true;
    await context.sendActivity(supportsFilesWarning);
  }
}
import { ActivityTypes } from "@microsoft/agents-activity";
import { AgentApplicationBuilder, MessageFactory } from "@microsoft/agents-hosting";
import { dateTool } from "./tools/dateTimeTool";
import { getWeatherTool } from "./tools/getWeatherTool";

export const weatherAgent = new AgentApplicationBuilder().build();
const history = new Map<string, ResponseInputItem[]>();
const instructions = `You are a friendly assistant that helps people find a weather forecast for a given time and place.
Ask follow-up questions until you have enough information. Call Date for today's date and GetWeather for the forecast.
Respond only with JSON: {"contentType":"Text" or "AdaptiveCard","content":<plain text or Adaptive Card JSON object>}.
For Text responses, content must be a string. For AdaptiveCard responses, content must be a JSON object, not a JSON-encoded string.`;

weatherAgent.onConversationUpdate("membersAdded", async (context) => {
  await context.sendActivity(
    "Hello and Welcome! I'm here to help with all your weather forecast needs!",
  );
  await warnSupportsFiles(context);
});

weatherAgent.onActivity(ActivityTypes.Message, async (context) => {
  await warnSupportsFiles(context);
  const key = `${context.activity.conversation?.id}/${context.activity.from?.id}`;
  const input: ResponseInputItem[] = [
    ...(history.get(key) ?? []),
    { role: "user", content: context.activity.text ?? "" },
  ];
  try {
    const result = await generateResponse(instructions, input, [getWeatherTool, dateTool]);
    const content: unknown = JSON.parse(result.text);
    if (!isRecord(content)) {
      throw new Error("The weather response must be an object.");
    }
    if (content.contentType === "Text" && typeof content.content === "string") {
      await context.sendActivity(content.content);
    } else if (content.contentType === "AdaptiveCard") {
      const card: unknown =
        typeof content.content === "string" ? JSON.parse(content.content) : content.content;
      if (!isRecord(card)) {
        throw new Error("The weather card must be an object.");
      }
      await context.sendActivity(
        MessageFactory.attachment({
          contentType: "application/vnd.microsoft.card.adaptive",
          content: card,
        }),
      );
    } else {
      throw new Error("The weather response has an unsupported content type.");
    }
    history.set(key, result.messages);
  } catch {
    await context.sendActivity(foundryError());
  }
});
{{/useFoundryProject}}