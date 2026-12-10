{{^useFoundryProject}}const { App } = require('@microsoft/teams.apps');
const { ChatPrompt } = require('@microsoft/teams.ai');
const { OpenAIChatModel } = require('@microsoft/teams.openai');
const { MessageActivity, TokenCredentials } = require('@microsoft/teams.api');
const path = require("path");
const config = require("../config");
const { ManagedIdentityCredential } = require('@azure/identity');
const fs = require("fs-extra");
const functionHandlers = require("./handlers");

// Load function definitions from JSON file
const loadFunctionDefinitions = () => {
  const functionsPath = path.join(__dirname, 'functions.json');
  return JSON.parse(fs.readFileSync(functionsPath, 'utf8'));
};

// Function to read AI instructions from file
const getAIInstructions = () => {
  const instructionsPath = path.join(__dirname, 'instructions.txt');
  return fs.readFileSync(instructionsPath, 'utf8');
};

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

// Create the main App instance
const app = new App({...credentialOptions, skipAuth: !process.env.CLIENT_ID});

const instructions = getAIInstructions();
const functionDefs = loadFunctionDefinitions();

app.on('message', async ({ send, activity }) => {
  await send({ type: 'typing' });

  try {
    const conversationPrompt = new ChatPrompt(
      {
        instructions: instructions,
        {{#useOpenAI}}
        model: new OpenAIChatModel({
          model:  "gpt-3.5-turbo",
          apiKey: config.openAIKey
        })
        {{/useOpenAI}}
        {{#useAzureOpenAI}}
        model: new OpenAIChatModel({
          model: config.azureOpenAIDeployment,
          apiKey: config.azureOpenAIKey,
          endpoint: config.azureOpenAIEndpoint,
          apiVersion: "2024-10-21"
        })
        {{/useAzureOpenAI}}
      }
    )
    // Replace with function definition code


    // Send message to AI
    const response = await conversationPrompt.send(activity.text);

    const responseActivity = new MessageActivity(response.content).addAiGenerated().addFeedback();
    await send(responseActivity);
  } catch (error) {
    console.error('Error processing message:', error);
    await send('Sorry, I encountered an error processing your request.');
  }
});

app.on("conversationUpdate", async ({ send, activity }) => {
  const welcomeText = "How can I help you today?";
  if (activity.membersAdded && activity.membersAdded.length > 0) {
    for (const member of activity.membersAdded) {
      if (member.id !== activity.recipient?.id) {
        await send(welcomeText);
      }
    }
  }
})

app.on('message.submit.feedback', async ({ activity }) => {
  //add custom feedback process logic here
  console.log("Your feedback is " + JSON.stringify(activity.value));
})

module.exports = app;{{/useFoundryProject}}{{#useFoundryProject}}"use strict";
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.
Object.defineProperty(exports, "__esModule", { value: true });
const teams_apps_1 = require("@microsoft/teams.apps");
const teams_api_1 = require("@microsoft/teams.api");
const identity_1 = require("@azure/identity");
const fs = require("fs");
const path = require("path");
const config_1 = require("../config");
const functionHandlers = require("./handlers");
const instructions = fs.readFileSync(path.join(__dirname, "instructions.txt"), "utf8");
const definitions = JSON.parse(fs.readFileSync(path.join(__dirname, "functions.json"), "utf8"));
const history = new Map();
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
const app = new teams_apps_1.App({ ...credentialOptions, skipAuth: !process.env.CLIENT_ID });
app.on("message", async ({ send, activity }) => {
  await send({ type: "typing" });
  const key = `${activity.conversation.id}/${activity.from.id}`;
  try {
    // Handler exports are generated from the selected OpenAPI operations.
    const handlers = functionHandlers;
    const tools = [];
    for (const [operationId, definition] of Object.entries(
      (0, config_1.isRecord)(definitions) ? definitions : {},
    )) {
      if (
        !(0, config_1.isRecord)(definition) ||
        typeof definition.name !== "string" ||
        !(0, config_1.isRecord)(definition.parameters)
      ) {
        throw new Error("The generated custom API definition is invalid.");
      }
      const handler = handlers[`${operationId}Handler`];
      if (typeof handler !== "function") {
        throw new Error("The selected custom API handler is unavailable.");
      }
      tools.push({
        definition: {
          type: "function",
          name: definition.name,
          description: typeof definition.description === "string" ? definition.description : "",
          parameters: definition.parameters,
          strict: false,
        },
        execute: async (arguments_) => {
          const result = await handler(arguments_);
          if (!result) {
            return "no result";
          }
          if ((0, config_1.isRecord)(result) && result.type === "AdaptiveCard") {
            await send({
              type: "message",
              attachments: [
                {
                  contentType: "application/vnd.microsoft.card.adaptive",
                  content: result,
                },
              ],
            });
          } else {
            await send(result);
          }
          return "result showed";
        },
      });
    }
    const input = [...(history.get(key) ?? []), { role: "user", content: activity.text ?? "" }];
    const result = await (0, config_1.generateResponse)(instructions, input, tools);
    await send(new teams_api_1.MessageActivity(result.text).addAiGenerated().addFeedback());
    history.set(key, result.messages);
  } catch {
    await send((0, config_1.foundryError)());
  }
});
app.on("conversationUpdate", async ({ send, activity }) => {
  for (const member of activity.membersAdded ?? []) {
    if (member.id !== activity.recipient?.id) {
      await send("How can I help you today?");
    }
  }
});
app.on("message.submit.feedback", async () => {
  console.info("Feedback received.");
});
exports.default = app;
{{/useFoundryProject}}