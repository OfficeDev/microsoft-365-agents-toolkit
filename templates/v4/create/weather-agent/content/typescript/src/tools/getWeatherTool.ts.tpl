{{^useFoundryProject}}import { tool } from "@langchain/core/tools";
import { z } from "zod";

export const getWeatherTool = tool(
  async ({ date, location }) => {
    console.log("************Getting random weather for", date, location);
    const min = -22;
    const max = 55;
    return {
      Date: date,
      TemperatureC: Math.floor(Math.random() * (max - min + 1)) + min,
    };
  },
  {
    name: "GetWeather",
    description:
      "Retrieve the weather forecast for a specific date. This is a placeholder for a real implementation and currently only returns a random temperature. This would typically call a weather service API.",
    schema: z.object({
      date: z.string(),
      location: z.string(),
    }),
  }
);
{{/useFoundryProject}}{{#useFoundryProject}}// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import type { FoundryTool } from "../agent";
export const getWeatherTool: FoundryTool = {
  definition: {
    type: "function",
    name: "GetWeather",
    description:
      "Retrieve the weather for a date and location. This sample returns a random temperature; replace it with a real weather service.",
    parameters: {
      type: "object",
      properties: { date: { type: "string" }, location: { type: "string" } },
      required: ["date", "location"],
      additionalProperties: false,
    },
    strict: false,
  },
  execute: async ({ date, location }: Record<string, unknown>) => {
    if (typeof date !== "string" || typeof location !== "string") {
      throw new Error("The forecast requires a date and location.");
    }
    return { Date: date, TemperatureC: Math.floor(Math.random() * 78) - 22 };
  },
};
{{/useFoundryProject}}