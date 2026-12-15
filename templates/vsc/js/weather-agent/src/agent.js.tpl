{{^useFoundryProject}}const { HumanMessage, SystemMessage } = require("@langchain/core/messages");
const { MemorySaver } = require("@langchain/langgraph");
const { createReactAgent } = require("@langchain/langgraph/prebuilt");
const { AzureChatOpenAI, ChatOpenAI } = require("@langchain/openai");
const { ActivityTypes } = require("@microsoft/agents-activity");
const { AgentApplicationBuilder, MessageFactory } = require("@microsoft/agents-hosting");
const fs = require("fs");
const path = require("path");
const { dateTool } = require("./tools/dateTimeTool");
const { getWeatherTool } = require("./tools/getWeatherTool");

function isSupportsFilesEnabled() {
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
          return bots.some((bot) => bot.supportsFiles === true);
        }
      } catch {
        // Ignore parse errors and try next candidate
      }
    }
  }
  return false;
}

const weatherAgent = new AgentApplicationBuilder().build();

const supportsFilesWarning = isSupportsFilesEnabled()
  ? `⚠️ Notice: The "supportsFiles" option is currently enabled in the app manifest, ` +
    `but file attachment handling is not a supported feature for Custom Engine Agents at this time. ` +
    `Please refer to the known issues documentation for more details: ` +
    `https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/known-issues#custom-engine-agents`
  : "";
let supportsFilesWarned = false;

weatherAgent.onConversationUpdate(
  "membersAdded",
  async (context) => {
    await context.sendActivity(
      `Hello and Welcome! I'm here to help with all your weather forecast needs!`
    );
    if (supportsFilesWarning && !supportsFilesWarned) {
      supportsFilesWarned = true;
      await context.sendActivity(supportsFilesWarning);
    }
  }
);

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
      messages: [sysMessage, new HumanMessage(context.activity.text)],
    },
    {
      configurable: { thread_id: context.activity.conversation.id },
    }
  );

  const llmResponseContent = JSON.parse(
    llmResponse.messages[llmResponse.messages.length - 1].content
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

module.exports = {
  weatherAgent,
};
{{/useFoundryProject}}{{#useFoundryProject}}"use strict";
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.
Object.defineProperty(exports, "__esModule", { value: true });
exports.weatherAgent = exports.foundryCredential = void 0;
exports.isRecord = isRecord;
exports.foundryError = foundryError;
exports.generateResponse = generateResponse;
exports.streamResponse = streamResponse;
const ai_projects_1 = require("@azure/ai-projects");
const identity_1 = require("@azure/identity");
function isRecord(value) {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}
function required(name) {
  const value = process.env[name]?.trim();
  if (!value) {
    throw new Error(
      `Missing ${name}. Configure the existing Foundry project before starting the agent.`,
    );
  }
  return value;
}
exports.foundryCredential =
  process.env.RUNNING_ON_AZURE === "1"
    ? new identity_1.ManagedIdentityCredential({
        clientId: required("FOUNDRY_MANAGED_IDENTITY_CLIENT_ID"),
      })
    : new identity_1.AzureCliCredential();
const project = new ai_projects_1.AIProjectClient(
  required("FOUNDRY_PROJECT_ENDPOINT"),
  exports.foundryCredential,
);
const responses = project.getOpenAIClient().responses;
const deployment = required("FOUNDRY_MODEL_DEPLOYMENT_NAME");
function foundryError() {
  return process.env.RUNNING_ON_AZURE === "1"
    ? "Foundry access failed for the deployed managed identity. For permission issues, ask your administrator to assign the \"Foundry User\" RBAC role (formerly \"Azure AI User\") to this managed identity on the Foundry resource. Check FOUNDRY_MANAGED_IDENTITY_CLIENT_ID, the project endpoint and model deployment. New role assignments can take a few minutes to propagate."
    : "Foundry access failed for the Azure CLI user. For permission issues, ask your administrator to assign the \"Foundry User\" RBAC role (formerly \"Azure AI User\") to your account on the Foundry resource. Run az login --tenant <your-tenant>, then restart local debug and retry your message. Also check the project endpoint and model deployment. New role assignments can take a few minutes to propagate. No other identity or model API key will be used.";
}
function inputItems(output) {
  const items = [];
  for (const item of output) {
    if (item.type === "message" || item.type === "function_call" || item.type === "reasoning") {
      items.push(item);
    }
  }
  return items;
}
async function generateResponse(instructions, input, tools = []) {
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
      const arguments_ = JSON.parse(call.arguments);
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
async function streamResponse(instructions, input, onDelta) {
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
const fs = require("fs");
const path = require("path");
function isSupportsFilesEnabled() {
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
          return bots.some((bot) => bot.supportsFiles === true);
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
async function warnSupportsFiles(context) {
  if (supportsFilesWarning && !supportsFilesWarned) {
    supportsFilesWarned = true;
    await context.sendActivity(supportsFilesWarning);
  }
}
const agents_activity_1 = require("@microsoft/agents-activity");
const agents_hosting_1 = require("@microsoft/agents-hosting");
const dateTimeTool_1 = require("./tools/dateTimeTool");
const getWeatherTool_1 = require("./tools/getWeatherTool");
exports.weatherAgent = new agents_hosting_1.AgentApplicationBuilder().build();
const history = new Map();
const instructions = `You are a friendly assistant that helps people find a weather forecast for a given time and place.
Ask follow-up questions until you have enough information. Call Date for today's date and GetWeather for the forecast.
Respond only with JSON: {"contentType":"Text" or "AdaptiveCard","content":<plain text or Adaptive Card JSON object>}.
For Text responses, content must be a string. For AdaptiveCard responses, content must be a JSON object, not a JSON-encoded string.`;
exports.weatherAgent.onConversationUpdate("membersAdded", async (context) => {
  await context.sendActivity(
    "Hello and Welcome! I'm here to help with all your weather forecast needs!",
  );
  await warnSupportsFiles(context);
});
exports.weatherAgent.onActivity(agents_activity_1.ActivityTypes.Message, async (context) => {
  await warnSupportsFiles(context);
  const key = `${context.activity.conversation?.id}/${context.activity.from?.id}`;
  const input = [
    ...(history.get(key) ?? []),
    { role: "user", content: context.activity.text ?? "" },
  ];
  try {
    const result = await generateResponse(instructions, input, [
      getWeatherTool_1.getWeatherTool,
      dateTimeTool_1.dateTool,
    ]);
    const content = JSON.parse(result.text);
    if (!isRecord(content)) {
      throw new Error("The weather response must be an object.");
    }
    if (content.contentType === "Text" && typeof content.content === "string") {
      await context.sendActivity(content.content);
    } else if (content.contentType === "AdaptiveCard") {
      const card =
        typeof content.content === "string" ? JSON.parse(content.content) : content.content;
      if (!isRecord(card)) {
        throw new Error("The weather card must be an object.");
      }
      await context.sendActivity(
        agents_hosting_1.MessageFactory.attachment({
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