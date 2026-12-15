{{^useFoundryProject}}const { tool } = require("@langchain/core/tools");

const dateTool = tool(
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

const todayTool = tool(
  async () => {
    return new Date().toDateString();
  },
  {
    name: "Today",
    description: "Get the current date",
  }
);

const nowTool = tool(
  async () => {
    return new Date().toLocaleDateString() + " " + new Date().toLocaleTimeString();
  },
  {
    name: "Now",
    description: "Get the current date and time in the local time zone",
  }
);

module.exports = {
  dateTool,
  todayTool,
  nowTool,
};
{{/useFoundryProject}}{{#useFoundryProject}}"use strict";
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.
Object.defineProperty(exports, "__esModule", { value: true });
exports.nowTool = exports.todayTool = exports.dateTool = void 0;
exports.dateTool = {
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
exports.todayTool = {
  ...exports.dateTool,
  definition: { ...exports.dateTool.definition, name: "Today" },
  execute: async () => new Date().toDateString(),
};
exports.nowTool = {
  ...exports.dateTool,
  definition: { ...exports.dateTool.definition, name: "Now" },
  execute: async () => new Date().toLocaleDateString() + " " + new Date().toLocaleTimeString(),
};
{{/useFoundryProject}}