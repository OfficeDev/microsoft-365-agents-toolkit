{{^useFoundryProject}}import { ChatPrompt } from "@microsoft/teams.ai";
import { ILogger } from "@microsoft/teams.common";
import { OpenAIChatModel } from "@microsoft/teams.openai";
import { MessageContext } from "../../utils/messageContext";
import { BaseCapability, CapabilityDefinition } from "../capability";
import { ACTION_ITEMS_PROMPT } from "./prompt";

export class ActionItemsCapability extends BaseCapability {
  readonly name = "action_items";

  createPrompt(context: MessageContext): ChatPrompt {
    const actionItemsModelConfig = this.getModelConfig("actionItems");

    const prompt = new ChatPrompt({
      instructions: ACTION_ITEMS_PROMPT,
      model: new OpenAIChatModel({
        model: actionItemsModelConfig.model,
        apiKey: actionItemsModelConfig.apiKey,
        endpoint: actionItemsModelConfig.endpoint,
        apiVersion: actionItemsModelConfig.apiVersion,
      }),
    }).function(
      "generate_action_items",
      "Generate a list of action items based on the conversation",
      async () => {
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
      }
    );

    this.logger.debug(
      `Initialized Action Items Capability using ${context.members.length} members from context`
    );
    return prompt;
  }
}

// Capability definition for manager registration
export const ACTION_ITEMS_CAPABILITY_DEFINITION: CapabilityDefinition = {
  name: "action_items",
  manager_desc: `**Action Items**: Use for requests like:
- "next steps", "to-do", "assign task", "my tasks", "what needs to be done"`,
  handler: async (context: MessageContext, logger: ILogger) => {
    const actionItemsCapability = new ActionItemsCapability(logger);
    const result = await actionItemsCapability.processRequest(context);
    if (result.error) {
      logger.error(`Error in Action Items Capability: ${result.error}`);
      return `Error in Action Items Capability: ${result.error}`;
    }
    return result.response || "No response from Action Items Capability";
  },
};
{{/useFoundryProject}}{{#useFoundryProject}}// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import type { ILogger } from "@microsoft/teams.common";
import { foundryError, generateResponse } from "../../utils/config";
import { MessageContext } from "../../utils/messageContext";
import { BaseCapability, CapabilityDefinition, CapabilityResult } from "../capability";
import { ACTION_ITEMS_PROMPT } from "./prompt";

export class ActionItemsCapability extends BaseCapability {
  readonly name = "action_items";
  async processRequest(context: MessageContext): Promise<CapabilityResult> {
    try {
      const result = await generateResponse(
        ACTION_ITEMS_PROMPT,
        [{ role: "user", content: context.text }],
        [
          {
            definition: {
              type: "function",
              name: "generate_action_items",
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
export const ACTION_ITEMS_CAPABILITY_DEFINITION: CapabilityDefinition = {
  name: "action_items",
  manager_desc:
    "**Action Items**: Extract next steps, tasks, to-do items and assignments from the conversation.",
  handler: async (context: MessageContext, logger: ILogger) => {
    const result = await new ActionItemsCapability(logger).processRequest(context);
    return result.error || result.response || "No response from ActionItems Capability";
  },
};
{{/useFoundryProject}}