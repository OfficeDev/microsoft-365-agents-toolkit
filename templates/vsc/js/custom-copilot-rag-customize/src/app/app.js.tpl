{{^useFoundryProject}}const { ManagedIdentityCredential } = require("@azure/identity");
const { App } = require("@microsoft/teams.apps");
const { ChatPrompt } = require("@microsoft/teams.ai");
const { LocalStorage } = require("@microsoft/teams.common");
const { OpenAIChatModel } = require("@microsoft/teams.openai");
const { MessageActivity } = require('@microsoft/teams.api');
const fs = require('fs');
const path = require('path');
const config = require("../config");
const { MyDataSource } = require("./myDataSource");

// Create storage for conversation history
const storage = new LocalStorage();

// Initialize the standalone data source
const dataSource = new MyDataSource("company-knowledge");
dataSource.init();

// Load instructions from file on initialization
function loadInstructions() {
  const instructionPath = path.join(__dirname, 'instructions.txt');
  return fs.readFileSync(instructionPath, 'utf-8').trim();
}

// Load instructions once at startup
const instructions = loadInstructions();

const createTokenFactory = () => {
  return async (scope, tenantId) => {
    const managedIdentityCredential = new ManagedIdentityCredential({
        clientId: process.env.CLIENT_ID
      });
    const scopes = Array.isArray(scope) ? scope : [scope];
    const tokenResponse = await managedIdentityCredential.getToken(scopes, {
      tenantId: tenantId
    });
   
    return tokenResponse.token;
  };
};

// Configure authentication using TokenCredentials
const tokenCredentials = {
  clientId: process.env.CLIENT_ID || '',
  token: createTokenFactory()
};

const credentialOptions = config.MicrosoftAppType === "UserAssignedMsi" ? { ...tokenCredentials } : undefined;

// Create the app with storage
const app = new App({
  ...credentialOptions,
  storage,
  skipAuth: !process.env.CLIENT_ID,
});

// Handle incoming messages
app.on('message', async ({ send, activity }) => {
  //Get conversation history
  const conversationKey = `${activity.conversation.id}/${activity.from.id}`;
  const messages = storage.get(conversationKey) || [];

  try {
    // Get relevant context from the data source
    const contextData = dataSource.renderContext(activity.text);
    
    // Build enhanced instructions that include context if available
    let enhancedInstructions = instructions;
    if (contextData.content) {
      enhancedInstructions += `\n\nAdditional Context (Sources: ${contextData.sources.join(', ')}):\n${contextData.content}`;
    }

    const prompt = new ChatPrompt({
      messages,
      instructions: enhancedInstructions,
      {{#useOpenAI}}
      model: new OpenAIChatModel({
        model: config.openAIModelName,
        apiKey: config.openAIKey
      })
      {{/useOpenAI}}
      {{#useAzureOpenAI}}
      model: new OpenAIChatModel({
        model: config.azureOpenAIDeploymentName,
        apiKey: config.azureOpenAIKey,
        endpoint: config.azureOpenAIEndpoint,
        apiVersion: "2024-10-21"
      })
      {{/useAzureOpenAI}}
    });

    const response = await prompt.send(activity.text);
    
    // Create response with AI generated indicator and add citations if we used context
    let result = null;
    
    try {
      result = JSON.parse(response.content);
    } catch (error) {
      console.error(`Response is not valid json, using raw text. error: ${error}`);
      await send(response.content);
      return;
    }

    // Process citations if they exist in the parsed response
    const citations = [];
    let position = 1;
    let content = "";

    if (result && result.results && result.results.length > 0) {
      result.results.forEach((contentItem) => {
        if (contentItem.citationTitle ) {
          const citation = {
            name: contentItem.citationTitle || `Document #${position}`,
            abstract: contentItem.citationContent ?? `Information from ${contentItem.citationTitle}`,
          };
          
         content += `${contentItem.answer}[${position}]<br>`;
          
          position++;
          citations.push(citation);
        } else {
          // Add content without citation
          content += `${contentItem.answer}<br>`;
        }
      });
    }
    
    const responseActivity = new MessageActivity(content).addAiGenerated();
    
    // Add citations from parsed response or fallback to context sources
    if (citations.length > 0) {
      citations.forEach((citation, index) => {
        responseActivity.addCitation(index + 1, {
          name: citation.name,
          abstract: `${citation.abstract}`
        });
      });
    } 
    
    await send(responseActivity);
    storage.set(conversationKey, messages);

  } catch (error) {
    console.error('Error processing message:', error);
    await send('Sorry, I encountered an error while processing your message.');
  }
});

module.exports = app;{{/useFoundryProject}}{{#useFoundryProject}}"use strict";
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.
Object.defineProperty(exports, "__esModule", { value: true });
const teams_apps_1 = require("@microsoft/teams.apps");
const teams_common_1 = require("@microsoft/teams.common");
const teams_api_1 = require("@microsoft/teams.api");
const identity_1 = require("@azure/identity");
const fs = require("fs");
const path = require("path");
const config_1 = require("../config");
const myDataSource_1 = require("./myDataSource");
const storage = new teams_common_1.LocalStorage();
const instructions = fs.readFileSync(path.join(__dirname, "instructions.txt"), "utf8").trim();
const dataSource = new myDataSource_1.MyDataSource("company-knowledge");
dataSource.init();
const credentialOptions =
  config_1.default.MicrosoftAppType === "UserAssignedMsi"
    ? {
        clientId: process.env.CLIENT_ID || "",
        token: async (scope, tenantId) => {
          const token = await new identity_1.ManagedIdentityCredential({
            clientId: process.env.CLIENT_ID,
          }).getToken(Array.isArray(scope) ? scope : [scope], { tenantId });
          return token.token;
        },
      }
    : undefined;
const app = new teams_apps_1.App({
  ...credentialOptions,
  storage,
  skipAuth: !process.env.CLIENT_ID,
});
app.on("message", async ({ send, stream, activity }) => {
  const key = `${activity.conversation.id}/${activity.from.id}`;
  const input = [...(storage.get(key) ?? []), { role: "user", content: activity.text ?? "" }];
  try {
    const context = dataSource.renderContext(activity.text ?? "");
    const enhancedInstructions =
      instructions +
      (context.content
        ? `\n\nAdditional Context (Sources: ${context.sources.join(", ")}):\n${context.content}`
        : "");
    const result = await (0, config_1.generateResponse)(enhancedInstructions, input);
    storage.set(key, result.messages);
    let parsed;
    try {
      parsed = JSON.parse(result.text);
    } catch {
      await send(result.text);
      return;
    }
    const citations = [];
    let content = "";
    if ((0, config_1.isRecord)(parsed) && Array.isArray(parsed.results)) {
      for (const item of parsed.results) {
        if (!(0, config_1.isRecord)(item) || typeof item.answer !== "string") {
          continue;
        }
        if (typeof item.citationTitle === "string" && item.citationTitle) {
          citations.push({
            name: item.citationTitle.slice(0, 80),
            abstract: (
              typeof item.citationContent === "string"
                ? item.citationContent
                : `Information from ${item.citationTitle}`
            ).slice(0, 160),
          });
          content += `${item.answer}[${citations.length}]<br>`;
        } else {
          content += `${item.answer}<br>`;
        }
      }
    }
    const response = new teams_api_1.MessageActivity(content).addAiGenerated();
    citations.forEach((citation, index) => response.addCitation(index + 1, citation));
    await send(response);
  } catch {
    await send((0, config_1.foundryError)());
  }
});
module.exports = app;
{{/useFoundryProject}}