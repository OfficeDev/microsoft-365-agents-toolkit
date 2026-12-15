{{^useFoundryProject}}import { App } from '@microsoft/teams.apps';
import { ChatPrompt } from '@microsoft/teams.ai';
import { OpenAIChatModel} from '@microsoft/teams.openai';
import { MessageActivity, TokenCredentials } from '@microsoft/teams.api';
import * as path from "path";
import config from "../config";
import { ManagedIdentityCredential } from '@azure/identity';
import * as fs from "fs-extra";
import * as functionHandlers from "./handlers";

// Load function definitions from JSON file
const loadFunctionDefinitions = () => {
  const functionsPath = path.join(__dirname, 'functions.json');
  return JSON.parse(fs.readFileSync(functionsPath, 'utf8'));
};

// Function to read AI instructions from file
const getAIInstructions = (): string => {
  const instructionsPath = path.join(__dirname, 'instructions.txt');
  return fs.readFileSync(instructionsPath, 'utf8');
};

const createTokenFactory = () => {
  return async (scope: string | string[], tenantId?: string): Promise<string> => {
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
const tokenCredentials: TokenCredentials = {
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

export default app;
{{/useFoundryProject}}{{#useFoundryProject}}// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { App } from "@microsoft/teams.apps";
import { MessageActivity } from "@microsoft/teams.api";
import { ManagedIdentityCredential } from "@azure/identity";
import * as fs from "fs";
import * as path from "path";
import config, {
  foundryError,
  generateResponse,
  isRecord,
  FoundryTool,
  ResponseInputItem,
} from "../config";
import * as functionHandlers from "./handlers";

const instructions = fs.readFileSync(path.join(__dirname, "instructions.txt"), "utf8");
const definitions: unknown = JSON.parse(
  fs.readFileSync(path.join(__dirname, "functions.json"), "utf8"),
);
const history = new Map<string, ResponseInputItem[]>();
const credentialOptions =
  config.MicrosoftAppType === "UserAssignedMsi"
    ? {
        clientId: process.env.CLIENT_ID || "",
        token: async (scope: string | string[], tenantId?: string) => {
          const token = await new ManagedIdentityCredential({
            clientId: process.env.CLIENT_ID,
          }).getToken(Array.isArray(scope) ? scope : [scope], { tenantId });
          return token.token;
        },
      }
    : undefined;
const app = new App({ ...credentialOptions, skipAuth: !process.env.CLIENT_ID });

app.on("message", async ({ send, activity }) => {
  await send({ type: "typing" });
  const key = `${activity.conversation.id}/${activity.from.id}`;
  try {
    // Handler exports are generated from the selected OpenAPI operations.
    const handlers: Record<string, (arguments_: Record<string, unknown>) => Promise<any>> =
      functionHandlers;
    const tools: FoundryTool[] = [];
    for (const [operationId, definition] of Object.entries(
      isRecord(definitions) ? definitions : {},
    )) {
      if (
        !isRecord(definition) ||
        typeof definition.name !== "string" ||
        !isRecord(definition.parameters)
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
          if (isRecord(result) && result.type === "AdaptiveCard") {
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
    const input: ResponseInputItem[] = [
      ...(history.get(key) ?? []),
      { role: "user", content: activity.text ?? "" },
    ];
    const result = await generateResponse(instructions, input, tools);
    await send(new MessageActivity(result.text).addAiGenerated().addFeedback());
    history.set(key, result.messages);
  } catch {
    await send(foundryError());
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
export default app;
{{/useFoundryProject}}