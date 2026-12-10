// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import fs from "fs";
import path from "path";
import { ok } from "neverthrow";
import { describe, expect, it } from "vitest";
import { collectInputs, QuestionSpec } from "../../src/v4/collectInputs/collectInputs";
import { resolveQuestions } from "../../src/v4/distribution/questionFragments";
import { evaluateExpression } from "../../src/v4/expression/evaluateExpression";
import { createExpressionPort } from "../../src/v4/runtime/whitelist";
import { createDefaultCreateInputValidators } from "../../src/v4/validators/createInputValidators";

const root = path.resolve(__dirname, "../../../../templates/v4");
const families = [
  "basic-custom-engine-agent",
  "weather-agent",
  "custom-copilot-basic",
  "custom-copilot-rag-customize",
  "custom-copilot-rag-azure-ai-search",
  "custom-copilot-rag-custom-api",
  "teams-collaborator-agent",
];
const modelNames = new Set([
  "llmService",
  "openAIKey",
  "azureOpenAIKey",
  "azureOpenAIEndpoint",
  "azureOpenAIDeploymentName",
  "foundryProjectEndpoint",
  "foundryModelDeploymentName",
  "foundryEmbeddingDeploymentName",
]);

describe("Native Foundry model question walk", () => {
  for (const enabled of [false, true]) {
    it.each(families)(
      `FP-CREATE-03/07: flag=${enabled} selects exactly the model configuration for %s`,
      async (family) => {
        const file = path.join(root, "create", family, "questions.json");
        const raw: unknown = JSON.parse(fs.readFileSync(file, "utf8"));
        const resolved = resolveQuestions(raw, file, (name) =>
          ok(
            JSON.parse(
              fs.readFileSync(path.join(root, "_shared", "questions", `${name}.json`), "utf8")
            )
          )
        )._unsafeUnwrap();
        const questions: QuestionSpec[] = resolved.filter((question) =>
          modelNames.has(question.name)
        );
        const properties = Object.fromEntries([...modelNames].map((name) => [name, {}]));
        const asked: string[] = [];
        const validators = createDefaultCreateInputValidators();
        const expr = createExpressionPort(
          (name) => name === "TEAMSFX_FOUNDRY_PROJECT_ENABLED" && enabled
        );
        const result = await collectInputs(
          questions,
          { properties },
          {},
          {
            evaluate: (node, scope) => evaluateExpression(node, scope, expr),
            optionsProvider: () => undefined,
            validator: (name) => validators[name],
            ui: {
              async ask(question) {
                asked.push(question.name);
                return ok({
                  kind: "value",
                  value: typeof question.default === "string" ? question.default : "",
                });
              },
              async askMulti() {
                throw new Error("Model configuration has no multi-select prompt.");
              },
            },
          }
        );
        expect(result.isOk()).toBe(true);
        if (enabled) {
          expect(asked).toEqual([
            "foundryProjectEndpoint",
            "foundryModelDeploymentName",
            ...(family === "custom-copilot-rag-azure-ai-search"
              ? ["foundryEmbeddingDeploymentName"]
              : []),
          ]);
        } else {
          expect(asked).toEqual(
            family === "teams-collaborator-agent"
              ? ["azureOpenAIKey"]
              : ["llmService", "azureOpenAIKey"]
          );
        }
      }
    );
  }
});
