// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { describe, expect, it } from "vitest";
import { createInMemoryRuntime } from "../../src/v4/runtime/inMemoryRuntime";
import { scaffold } from "../../src/v4/runtime/scaffold";
import { loadV4Package } from "../v4/scenarios/helpers/scenarioHarness";
import baseline from "./fixtures/nodeLegacyDigests.json";
import { digests, renderNode, variants } from "./fixtures/nodeTemplateFiles";

const cases: Record<string, Record<string, string>> = baseline.cases;

describe("Native connection selection preserves original application output", () => {
  for (const provider of [undefined, "llm-service-azure-openai", "llm-service-openai"]) {
    it.each(
      variants.filter(
        (variant) =>
          variant.channel === "v4" &&
          !(variant.family === "teams-collaborator-agent" && provider === "llm-service-openai")
      )
    )(
      `FP-CHOICE-02: provider=${provider} renders immutable legacy runtime $key`,
      async (variant) => {
        const pkg = loadV4Package("create", variant.family);
        const runtime = createInMemoryRuntime();
        const result = await scaffold(
          {
            descriptor: pkg.descriptor,
            pipeline: {
              ...pkg.pipeline,
              steps: [{ step: "require-empty-target" }],
            },
            content: pkg.content,
            answers: provider ? { llmService: provider } : {},
            callerFloor: {
              appName: "Foundry Runtime",
              ProjectName: "Foundry Runtime",
              language: variant.language,
            },
            targetDir: { path: "/out", existing: [] },
          },
          runtime
        );
        expect(result.isOk()).toBe(true);
        const oldProvider = provider === "llm-service-openai" ? "openai" : "azure";
        const expectedFiles = renderNode(variant, false, oldProvider);
        const actualFiles = new Map<string, string>();
        for (const name of expectedFiles.keys()) {
          const bytes = runtime.files.get(name.replace(/\\/g, "/"));
          expect(bytes, `${variant.key}:${name}`).toBeDefined();
          actualFiles.set(name, bytes!.toString("utf8").replace(/\r\n/g, "\n"));
        }
        expect(digests(actualFiles)).toEqual(cases[`${variant.key}:${oldProvider}`]);
        expect(runtime.files.has("infra/foundry-access.bicep")).toBe(false);
      }
    );
  }
});
