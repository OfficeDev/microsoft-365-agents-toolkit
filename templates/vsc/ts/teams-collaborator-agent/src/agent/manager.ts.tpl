{{^useFoundryProject}}import { ChatPrompt } from "@microsoft/teams.ai";
import { ILogger } from "@microsoft/teams.common";
import { OpenAIChatModel } from "@microsoft/teams.openai";
import { CAPABILITY_DEFINITIONS } from "../capabilities/registry";
import { getModelConfig } from "../utils/config";
import { MessageContext } from "../utils/messageContext";
import { extractTimeRange } from "../utils/utils";
import { generateManagerPrompt } from "./prompt";

export interface ManagerResult {
  response: string;
}

// Manager prompt that coordinates all sub-tasks
// ChatPrompt with a couple of utility functions and delegation functions for each capability
export class ManagerPrompt {
  private prompt: ChatPrompt;

  private isInitialized = false;

  constructor(
    private context: MessageContext,
    private logger: ILogger
  ) {}

  private async createManagerPrompt(): Promise<ChatPrompt> {
    const managerModelConfig = getModelConfig("manager");
    const prompt = new ChatPrompt({
      instructions: generateManagerPrompt(CAPABILITY_DEFINITIONS),
      model: new OpenAIChatModel({
        model: managerModelConfig.model,
        apiKey: managerModelConfig.apiKey,
        endpoint: managerModelConfig.endpoint,
        apiVersion: managerModelConfig.apiVersion,
      }),
      messages: await this.context.memory.values(),
    })
      .function(
        "calculate_time_range",
        "Parse natural language time expressions and calculate exact start/end times for time-based queries",
        {
          type: "object",
          properties: {
            time_phrase: {
              type: "string",
              description:
                'Natural language time expression extracted from the user request (e.g., "yesterday", "last week", "2 days ago", "past 3 hours")',
            },
          },
          required: ["time_phrase"],
        },
        async (time_phrase: string) => {
          this.logger.debug(`🕒 FUNCTION CALL: calculate_time_range - parsing "${time_phrase}"`);

          const timeRange = extractTimeRange(time_phrase);

          this.context.startTime = timeRange ? timeRange?.from.toISOString() : this.context.endTime;
          this.context.endTime = timeRange ? timeRange?.to.toISOString() : this.context.endTime;

          this.logger.debug(this.context.startTime);
          this.logger.debug(this.context.endTime);
        }
      )
      .function(
        "clear_conversation_history",
        "Clear conversation history in the database for the current conversation",
        async () => {
          await this.context.memory.clear();
          this.logger.debug("The conversation history has been cleared!");
        }
      );

    return prompt;
  }

  private addCapabilities() {
    for (const capability of CAPABILITY_DEFINITIONS) {
      this.prompt.function(
        `delegate_to_${capability.name}`,
        `Delegate to ${capability.name} capability`,
        async () => {
          return capability.handler(this.context, this.logger.child(capability.name));
        }
      );
    }
  }

  private async initialize(): Promise<void> {
    if (!this.isInitialized) {
      this.prompt = await this.createManagerPrompt();
      this.addCapabilities();
      this.isInitialized = true;
    }
  }

  async processRequest(): Promise<ManagerResult> {
    try {
      await this.initialize();
      const response = await this.prompt.send(this.context.text);
      return {
        response: response.content || "No response generated",
      };
    } catch (error) {
      this.logger.error("❌ Error in Manager:", error);
      return {
        response: `Sorry, I encountered an error processing your request: ${
          error instanceof Error ? error.message : "Unknown error"
        }`,
      };
    }
  }
}
{{/useFoundryProject}}{{#useFoundryProject}}// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import type { ILogger } from "@microsoft/teams.common";
import { CAPABILITY_DEFINITIONS } from "../capabilities/registry";
import { foundryError, generateResponse, FoundryTool, ResponseInputItem } from "../utils/config";
import { MessageContext } from "../utils/messageContext";
import { extractTimeRange } from "../utils/utils";
import { generateManagerPrompt } from "./prompt";

export interface ManagerResult {
  response: string;
}

export class ManagerPrompt {
  constructor(
    private context: MessageContext,
    private logger: ILogger,
  ) {}

  async processRequest(): Promise<ManagerResult> {
    try {
      const tools: FoundryTool[] = [
        {
          definition: {
            type: "function",
            name: "calculate_time_range",
            description: "Calculate start/end times for a natural-language time expression.",
            parameters: {
              type: "object",
              properties: { time_phrase: { type: "string" } },
              required: ["time_phrase"],
            },
            strict: false,
          },
          execute: async ({ time_phrase }) => {
            if (typeof time_phrase !== "string") {
              throw new Error("A time phrase is required.");
            }
            const range = extractTimeRange(time_phrase);
            this.context.startTime = range?.from.toISOString() ?? this.context.endTime;
            this.context.endTime = range?.to.toISOString() ?? this.context.endTime;
            return { startTime: this.context.startTime, endTime: this.context.endTime };
          },
        },
        {
          definition: {
            type: "function",
            name: "clear_conversation_history",
            description: "Clear stored history for this conversation.",
            parameters: { type: "object", properties: {} },
            strict: false,
          },
          execute: async () => {
            await this.context.memory.clear();
            return "The conversation history has been cleared.";
          },
        },
        ...CAPABILITY_DEFINITIONS.map((capability): FoundryTool => ({
          definition: {
            type: "function",
            name: `delegate_to_${capability.name}`,
            description: `Delegate to the ${capability.name} capability.`,
            parameters: { type: "object", properties: {} },
            strict: false,
          },
          execute: async () => capability.handler(this.context, this.logger.child(capability.name)),
        })),
      ];
      const messages: ResponseInputItem[] = (await this.context.memory.values()).map((message) => ({
        role: message.role === "model" || message.role === "assistant" ? "assistant" : "user",
        content: message.content,
      }));
      messages.push({ role: "user", content: this.context.text });
      const result = await generateResponse(
        generateManagerPrompt(CAPABILITY_DEFINITIONS),
        messages,
        tools,
      );
      return { response: result.text || "No response generated" };
    } catch {
      return { response: foundryError() };
    }
  }
}
{{/useFoundryProject}}