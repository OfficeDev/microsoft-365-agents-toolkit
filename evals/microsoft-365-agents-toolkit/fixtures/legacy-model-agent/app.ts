// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { App } from "@microsoft/teams.apps";
import { ChatPrompt } from "@microsoft/teams.ai";
import { OpenAIChatModel } from "@microsoft/teams.openai";

const app = new App();
app.on("message", async ({ activity, send }) => {
  const prompt = new ChatPrompt({
    model: new OpenAIChatModel({
      endpoint: process.env.AZURE_OPENAI_ENDPOINT,
      apiKey: process.env.AZURE_OPENAI_API_KEY,
      model: process.env.AZURE_OPENAI_DEPLOYMENT_NAME!,
      apiVersion: "2024-10-21",
    }),
  });
  const response = await prompt.send(activity.text);
  await send(response.content);
});
