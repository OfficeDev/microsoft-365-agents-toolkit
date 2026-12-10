{{^useFoundryProject}}import { App } from "@microsoft/teams.apps";
import { ChatPrompt } from "@microsoft/teams.ai";
import { LocalStorage } from "@microsoft/teams.common";
import { OpenAIChatModel } from "@microsoft/teams.openai";
import { MessageActivity, TokenCredentials } from '@microsoft/teams.api';
import { ManagedIdentityCredential } from '@azure/identity';
import * as fs from 'fs';
import * as path from 'path';
import config from "../config";

// Create storage for conversation history
const storage = new LocalStorage();

// Load instructions from file on initialization
function loadInstructions(): string {
  const instructionsFilePath = path.join(__dirname, "instructions.txt");
  return fs.readFileSync(instructionsFilePath, 'utf-8').trim();
}

// Load instructions once at startup
const instructions = loadInstructions();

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

// Create the app with storage
const app = new App({
  ...credentialOptions,
  storage,
  skipAuth: !process.env.CLIENT_ID,
});

// Handle incoming messages
app.on('message', async ({ send, stream, activity }) => {
  //Get conversation history
  const conversationKey = `${activity.conversation.id}/${activity.from.id}`;
  const messages = storage.get(conversationKey) || [];

  try {
    const prompt = new ChatPrompt({
      messages,
      instructions,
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
    })

    if (activity.conversation.isGroup) {
      // If the conversation is a group chat, we need to send the final response
      // back to the group chat
      const response = await prompt.send(activity.text);
      const responseActivity = new MessageActivity(response.content).addAiGenerated().addFeedback();
      await send(responseActivity);
    } else {
        await prompt.send(activity.text, {
          onChunk: (chunk) => {
            stream.emit(chunk);
          },
        });
      // We wrap the final response with an AI Generated indicator
      stream.emit(new MessageActivity().addAiGenerated().addFeedback());
    }
    storage.set(conversationKey, messages);
  } catch (error) {
    console.error(error);
    await send("The agent encountered an error or bug.");
    await send("To continue to run this agent, please fix the agent source code.");
  }
});

app.on('message.submit.feedback', async ({ activity }) => {
  //add custom feedback process logic here
  console.log("Your feedback is " + JSON.stringify(activity.value));
})

export default app;{{/useFoundryProject}}{{#useFoundryProject}}// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { App } from "@microsoft/teams.apps";
import { LocalStorage } from "@microsoft/teams.common";
import { MessageActivity } from "@microsoft/teams.api";
import { ManagedIdentityCredential } from "@azure/identity";
import * as fs from "fs";
import * as path from "path";
import config, {
  foundryError,
  generateResponse,
  streamResponse,
  isRecord,
  ResponseInputItem,
} from "../config";

const storage = new LocalStorage<ResponseInputItem[]>();
const instructions = fs.readFileSync(path.join(__dirname, "instructions.txt"), "utf8").trim();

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
const app = new App({ ...credentialOptions, storage, skipAuth: !process.env.CLIENT_ID });

app.on("message", async ({ send, stream, activity }) => {
  const key = `${activity.conversation.id}/${activity.from.id}`;
  const input: ResponseInputItem[] = [
    ...(storage.get(key) ?? []),
    { role: "user", content: activity.text ?? "" },
  ];
  try {
    if (activity.conversation.isGroup) {
      const result = await generateResponse(instructions, input);
      await send(new MessageActivity(result.text).addAiGenerated().addFeedback());
      storage.set(key, result.messages);
    } else {
      const messages = await streamResponse(instructions, input, (delta) => {
        stream.emit(delta);
      });
      stream.emit(new MessageActivity().addAiGenerated().addFeedback());
      storage.set(key, messages);
    }
  } catch {
    await send(foundryError());
  }
});

app.on("message.submit.feedback", async () => {
  console.info("Feedback received.");
});
export default app;
{{/useFoundryProject}}