{{^useFoundryProject}}import { tool } from "@langchain/core/tools";

export const dateTool = tool(
  async () => {
    const d = new Date();
    console.log("************Getting the date", d);
    return `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`;
  },
  {
    name: "Date",
    description: "Get the current date",
  }
);

export const todayTool = tool(
  async () => {
    return new Date().toDateString();
  },
  {
    name: "Today",
    description: "Get the current date",
  }
);

export const nowTool = tool(
  async () => {
    return new Date().toLocaleDateString() + " " + new Date().toLocaleTimeString();
  },
  {
    name: "Now",
    description: "Get the current date and time in the local time zone",
  }
);
{{/useFoundryProject}}{{#useFoundryProject}}// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import type { FoundryTool } from "../agent";
export const dateTool: FoundryTool = {
  definition: {
    type: "function",
    name: "Date",
    description: "Get the current date.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    strict: false,
  },
  execute: async () => {
    const date = new Date();
    return `${date.getMonth() + 1}/${date.getDate()}/${date.getFullYear()}`;
  },
};

export const todayTool = {
  ...dateTool,
  definition: { ...dateTool.definition, name: "Today" },
  execute: async () => new Date().toDateString(),
};
export const nowTool = {
  ...dateTool,
  definition: { ...dateTool.definition, name: "Now" },
  execute: async () => new Date().toLocaleDateString() + " " + new Date().toLocaleTimeString(),
};
{{/useFoundryProject}}