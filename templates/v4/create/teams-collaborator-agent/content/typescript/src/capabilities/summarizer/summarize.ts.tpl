{{^useFoundryProject}}import { ChatPrompt } from "@microsoft/teams.ai";
import { ILogger } from "@microsoft/teams.common";
import { OpenAIChatModel } from "@microsoft/teams.openai";
import { MessageContext } from "../../utils/messageContext";
import { BaseCapability, CapabilityDefinition } from "../capability";
import { SUMMARY_PROMPT } from "./prompt";

export class SummarizerCapability extends BaseCapability {
  readonly name = "summarizer";

  createPrompt(context: MessageContext): ChatPrompt {
    const summarizerModelConfig = this.getModelConfig("summarizer");

    const prompt = new ChatPrompt({
      instructions: SUMMARY_PROMPT,
      model: new OpenAIChatModel({
        model: summarizerModelConfig.model,
        apiKey: summarizerModelConfig.apiKey,
        endpoint: summarizerModelConfig.endpoint,
        apiVersion: summarizerModelConfig.apiVersion,
      }),
    }).function("summarize_conversation", "Summarize the conversation history", async () => {
      const allMessages = await context.memory.getMessagesByTimeRange(
        context.startTime,
        context.endTime
      );
      return JSON.stringify({
        messages: allMessages.map((msg: any) => ({
          timestamp: msg.timestamp,
          name: msg.name,
          content: msg.content,
        })),
      });
    });

    this.logger.debug("Initialized Summarizer Capability!");
    return prompt;
  }
}

// Capability definition for manager registration
export const SUMMARIZER_CAPABILITY_DEFINITION: CapabilityDefinition = {
  name: "summarizer",
  manager_desc: `**Summarizer**: Use for keywords like:
- "summarize", "overview", "recap", "conversation history"
- "what did we discuss", "catch me up", "who said what", "recent messages"`,
  handler: async (context: MessageContext, logger: ILogger) => {
    const summarizerCapability = new SummarizerCapability(logger);
    const result = await summarizerCapability.processRequest(context);
    if (result.error) {
      logger.error(`Error in Summarizer Capability: ${result.error}`);
      return `Error in Summarizer Capability: ${result.error}`;
    }
    return result.response || "No response from Summarizer Capability";
  },
};
{{/useFoundryProject}}{{#useFoundryProject}}// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import type { ILogger } from "@microsoft/teams.common";
import { foundryError, generateResponse } from "../../utils/config";
import { MessageContext } from "../../utils/messageContext";
import { BaseCapability, CapabilityDefinition, CapabilityResult } from "../capability";
import { SUMMARY_PROMPT } from "./prompt";

export class SummarizerCapability extends BaseCapability {
  readonly name = "summarizer";
  async processRequest(context: MessageContext): Promise<CapabilityResult> {
    try {
      const result = await generateResponse(
        SUMMARY_PROMPT,
        [{ role: "user", content: context.text }],
        [
          {
            definition: {
              type: "function",
              name: "summarize_conversation",
              description: "Read messages in the selected conversation and time range.",
              parameters: { type: "object", properties: {} },
              strict: false,
            },
            execute: async () => {
              const messages = await context.memory.getMessagesByTimeRange(
                context.startTime,
                context.endTime,
              );
              return JSON.stringify({
                messages: messages.map(({ timestamp, name, content }) => ({
                  timestamp,
                  name,
                  content,
                })),
              });
            },
          },
        ],
      );
      return { response: result.text };
    } catch {
      return { response: "", error: foundryError() };
    }
  }
}
export const SUMMARIZER_CAPABILITY_DEFINITION: CapabilityDefinition = {
  name: "summarizer",
  manager_desc: "**Summarizer**: Summarize, recap or review the recent conversation.",
  handler: async (context: MessageContext, logger: ILogger) => {
    const result = await new SummarizerCapability(logger).processRequest(context);
    return result.error || result.response || "No response from Summarizer Capability";
  },
};
{{/useFoundryProject}}