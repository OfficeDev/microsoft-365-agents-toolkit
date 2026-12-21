// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import * as path from "path";
import * as semver from "semver";
import { describe, expect, it, vi } from "vitest";
import baseline from "./fixtures/nodeLegacyDigests.json";
import {
  createNodeRuntime,
  embeddingDeployment,
  modelDeployment,
  projectEndpoint,
  textResponse,
  toolCall,
} from "./fixtures/nodeRuntime";
import {
  digests,
  NodeVariant,
  renderNode,
  syntaxErrors,
  variants,
} from "./fixtures/nodeTemplateFiles";

const runnable = variants.filter((variant) => variant.family !== "teams-collaborator-agent");
const general = runnable.filter((variant) => variant.family === "custom-copilot-basic");
const rag = runnable.filter((variant) =>
  ["custom-copilot-rag-customize", "custom-copilot-rag-azure-ai-search"].includes(variant.family)
);
const weather = runnable.filter((variant) => variant.family === "weather-agent");
const customApi = runnable.filter((variant) => variant.family === "custom-copilot-rag-custom-api");
const collaborator = variants.filter((variant) => variant.family === "teams-collaborator-agent");
const legacyCases: Record<string, Record<string, string>> = baseline.cases;

function answerFor(variant: NodeVariant, text: string) {
  if (variant.family === "weather-agent") {
    return JSON.stringify({ contentType: "Text", content: text });
  }
  if (
    variant.family.startsWith("custom-copilot-rag-") &&
    variant.family !== "custom-copilot-rag-custom-api"
  ) {
    return JSON.stringify({ results: [{ answer: text }] });
  }
  return text;
}

function inputText(runtime: ReturnType<typeof createNodeRuntime>, request: any): string {
  return JSON.stringify({
    instructions: request.instructions,
    input: runtime.effectiveInput(request),
  });
}

describe("Foundry Node runtime output (offline, real generated source; no live access claim)", () => {
  it.each(
    runnable.filter(
      (variant) =>
        variant.language === "javascript" &&
        [
          "custom-copilot-basic",
          "custom-copilot-rag-customize",
          "custom-copilot-rag-azure-ai-search",
          "custom-copilot-rag-custom-api",
        ].includes(variant.family)
    )
  )(
    "FP-CREATE-08: the CommonJS bootstrap receives a startable application $key",
    async (variant) => {
      const runtime = createNodeRuntime(variant);
      const application = runtime.start();
      await application.start(3978);
      runtime.replies.push(textResponse(answerFor(variant, "bootstrap-answer")));
      await runtime.message("Hello, agent");
      expect(JSON.stringify(runtime.sent)).toContain("bootstrap-answer");
    }
  );

  it.each(variants)("FP-CREATE-01: immutable pre-feature runtime baseline $key", (variant) => {
    for (const provider of ["azure", "openai"]) {
      expect(digests(renderNode(variant, false, provider))).toEqual(
        legacyCases[`${variant.key}:${provider}`]
      );
    }
  });

  it.each(variants)(
    "FP-CREATE-05: modern SDK dependencies and generated syntax $key",
    (variant) => {
      const files = renderNode(variant, true);
      const pkg = JSON.parse(files.get("package.json")!);
      const dependencies = pkg.dependencies;
      for (const [name, supported] of [
        ["@azure/ai-projects", ">=2.0.0"],
        ["@azure/identity", ">=4.0.0"],
        ["openai", ">=5.0.0"],
      ]) {
        expect(dependencies[name], `${variant.key} must declare ${name}`).toBeTypeOf("string");
        expect(semver.validRange(dependencies[name])).not.toBeNull();
        expect(semver.intersects(dependencies[name], supported)).toBe(true);
      }
      expect(dependencies["@microsoft/teams.ai"]).toBeUndefined();
      expect(dependencies["@microsoft/teams.openai"]).toBeUndefined();
      const channelPackage = ["basic-custom-engine-agent", "weather-agent"].includes(variant.family)
        ? "@microsoft/agents-hosting-express"
        : "@microsoft/teams.apps";
      expect(dependencies[channelPackage], "Preserve the original channel SDK").toBeTypeOf(
        "string"
      );
      if (variant.family === "custom-copilot-rag-azure-ai-search") {
        expect(dependencies["@azure/search-documents"]).toBeTypeOf("string");
      }
      expect(syntaxErrors(files)).toEqual([]);
    }
  );

  it.each(runnable)(
    "FP-CREATE-08: project-backed Responses reaches the channel $key",
    async (variant) => {
      const runtime = createNodeRuntime(variant);
      runtime.replies.push(textResponse(answerFor(variant, "observable-runtime-answer")));
      runtime.start();
      await runtime.message("Hello, agent");
      expect(runtime.requests).toHaveLength(1);
      expect(runtime.projects.length).toBeGreaterThan(0);
      expect(runtime.projects[0].endpoint).toBe(projectEndpoint);
      expect(runtime.requests[0].model).toBe(modelDeployment);
      expect(inputText(runtime, runtime.requests[0])).toContain("Hello, agent");
      expect(JSON.stringify(runtime.sent)).toContain("observable-runtime-answer");
    }
  );

  for (const cloud of [false, true]) {
    it.each(runnable)(
      `${cloud ? "FP-CLOUD-06" : "FP-DEBUG-03"}: only ${cloud ? "managed identity" : "Azure CLI user"} authenticates Foundry $key`,
      async (variant) => {
        const runtime = createNodeRuntime(variant, cloud);
        runtime.replies.push(textResponse(answerFor(variant, "identity-selected")));
        runtime.start();
        await runtime.message("Which identity?");
        expect(runtime.projects.length).toBeGreaterThan(0);
        expect(
          runtime.projects.every(
            (project) => project.credential.kind === (cloud ? "managed" : "cli")
          )
        ).toBe(true);
        expect(runtime.getToken).toHaveBeenCalled();
        expect(runtime.credentialsUsed.every((kind) => kind === (cloud ? "managed" : "cli"))).toBe(
          true
        );
        if (cloud) {
          expect(
            runtime.projects.every(
              (project) => project.credential.options?.clientId === "foundry-model-managed-identity"
            )
          ).toBe(true);
        }
        expect(JSON.stringify(runtime.sent)).toContain("identity-selected");
        expect(JSON.stringify(runtime.sent)).not.toContain("competing-");
        expect(JSON.stringify(runtime.sent)).not.toContain("fake-token");
      }
    );
  }

  it.each(general)(
    "FP-CLOUD-06: managed identity denial never falls back to CLI or keys $key",
    async (variant) => {
      const runtime = createNodeRuntime(variant, true);
      runtime.failCredential(
        Object.assign(new Error("Managed identity access denied (403)"), { status: 403 })
      );
      runtime.start();
      await runtime.message("Request denied");
      expect(runtime.projects.length).toBeGreaterThan(0);
      expect(runtime.projects.every((project) => project.credential.kind === "managed")).toBe(true);
      expect(runtime.credentials).not.toContain("cli");
      expect(JSON.stringify(runtime.sent)).toMatch(/managed identity|403|access|permission/i);
      expect(JSON.stringify(runtime.sent)).not.toContain("fake-token");
    }
  );

  for (const cloud of [false, true]) {
    it.each(runnable)(
      `FP-DEBUG-05 / FP-CLOUD-07: permission recovery names the role and correct identity, cloud=${cloud} $key`,
      async (variant) => {
        const runtime = createNodeRuntime(variant, cloud);
        runtime.failCredential(
          Object.assign(new Error("Foundry access denied (403)"), { status: 403 })
        );
        runtime.start();
        await runtime.message("Request denied");
        const diagnostic = JSON.stringify(runtime.sent);
        expect(diagnostic).toContain("Foundry User");
        expect(diagnostic).toMatch(/RBAC role.*Foundry resource/);
        if (cloud) {
          expect(diagnostic).toContain("managed identity");
          expect(diagnostic).not.toContain("Run az login");
        } else {
          expect(diagnostic).toContain("your account");
          expect(diagnostic).toContain("az login");
          expect(diagnostic).toMatch(/restart local debug.*retry/i);
        }
      }
    );

    it.each(collaborator)(
      `FP-DEBUG-05 / FP-CLOUD-07: collaborator permission recovery is actionable, cloud=${cloud} $key`,
      async (variant) => {
        const runtime = createNodeRuntime(variant, cloud);
        runtime.failCredential(
          Object.assign(new Error("Foundry access denied (403)"), { status: 403 })
        );
        const { ManagerPrompt } = runtime.load(path.join("src", "agent", "manager.ts"));
        const context = {
          text: "Summarize this conversation",
          conversationId: "permission-test",
          userName: "Alice",
          members: [],
          citations: [],
          startTime: "2026-12-08T00:00:00Z",
          endTime: "2026-12-10T00:00:00Z",
          memory: { values: async () => [], clear: async () => undefined },
        };
        const result = await new ManagerPrompt(context, runtime.log).processRequest();
        expect(result.response).toContain("Foundry User");
        expect(result.response).toMatch(/RBAC role.*Foundry resource/);
        if (cloud) {
          expect(result.response).toContain("managed identity");
          expect(result.response).not.toContain("Run az login");
        } else {
          expect(result.response).toContain("your account");
          expect(result.response).toContain("az login");
          expect(result.response).toMatch(/restart local debug.*retry/i);
        }
      }
    );
  }

  it.each([...general, ...rag])(
    "FP-CREATE-08: history is retained without cross-user/conversation leakage $key",
    async (variant) => {
      const runtime = createNodeRuntime(variant);
      runtime.start();
      for (const text of [
        "private-answer-a",
        "follow-up-answer",
        "bob-answer",
        "other-chat-answer",
      ]) {
        runtime.replies.push(textResponse(answerFor(variant, text)));
      }
      await runtime.message("alice-private-question", "shared-chat", "alice");
      await runtime.message("follow up", "shared-chat", "alice");
      await runtime.message("bob-fresh-question", "shared-chat", "bob");
      await runtime.message("alice-other-chat", "different-chat", "alice");
      expect(runtime.requests).toHaveLength(4);
      const continuation = inputText(runtime, runtime.requests[1]);
      expect(continuation).toContain("alice-private-question");
      expect(continuation).toContain("private-answer-a");
      expect(continuation).toContain("follow up");
      for (const fresh of runtime.requests.slice(2)) {
        expect(inputText(runtime, fresh)).not.toContain("alice-private-question");
        expect(inputText(runtime, fresh)).not.toContain("private-answer-a");
      }
    }
  );

  it.each(general)(
    "FP-CREATE-08: personal chat streams deltas and retains AI/feedback metadata $key",
    async (variant) => {
      const runtime = createNodeRuntime(variant);
      runtime.start();
      runtime.replies.push(textResponse("streamed response text"));
      await runtime.message("Stream this", "personal", "alice", false);
      expect(runtime.requests[0].stream).toBe(true);
      expect(runtime.chunks.filter((chunk) => typeof chunk === "string").join("")).toBe(
        "streamed response text"
      );
      expect(runtime.chunks.at(-1)).toMatchObject({ aiGenerated: true, feedback: true });
      expect(runtime.handlers.has("message.submit.feedback")).toBe(true);
      const streamedCount = runtime.chunks.length;
      runtime.replies.push(textResponse("group response"));
      await runtime.message("Now in group", "group-chat", "alice", true);
      expect(runtime.requests[1].stream ?? false).toBe(false);
      expect(runtime.chunks).toHaveLength(streamedCount);
      expect(runtime.sent.at(-1)).toMatchObject({
        text: "group response",
        aiGenerated: true,
        feedback: true,
      });
      runtime.replies.push(textResponse("stream continuation"));
      await runtime.message("Remember the streamed turn", "personal", "alice", false);
      expect(inputText(runtime, runtime.requests[2])).toContain("Stream this");
      expect(inputText(runtime, runtime.requests[2])).toContain("streamed response text");
    }
  );

  it.each(rag)(
    "FP-CREATE-08: generated citations fit the real channel appearance limits $key",
    async (variant) => {
      const runtime = createNodeRuntime(variant);
      runtime.start();
      runtime.replies.push(
        textResponse(
          JSON.stringify({
            results: [
              {
                answer: "Grounded answer",
                citationTitle: "Document title ".repeat(12),
                citationContent: "Source evidence ".repeat(30),
              },
            ],
          })
        )
      );
      await runtime.message("What does PerksPlus cover?");
      const response = runtime.sent.at(-1);
      expect(response.text).toContain("Grounded answer[1]");
      expect(response.citations[0].citation.name.length).toBeLessThanOrEqual(80);
      expect(response.citations[0].citation.abstract.length).toBeLessThanOrEqual(160);
    }
  );

  it.each(rag)(
    "FP-CREATE-08: retrieval reaches Responses and the channel retains citations $key",
    async (variant) => {
      const runtime = createNodeRuntime(variant);
      runtime.start();
      runtime.replies.push(
        textResponse(
          JSON.stringify({
            results: [
              {
                answer: "Grounded answer",
                citationTitle: "Benefits Policy",
                citationContent: "Policy evidence",
              },
            ],
          })
        )
      );
      await runtime.message("What does PerksPlus cover?");
      expect(runtime.requests).toHaveLength(1);
      const grounded = inputText(runtime, runtime.requests[0]);
      if (variant.family === "custom-copilot-rag-customize") {
        expect(grounded).toContain("Gym memberships");
        expect(grounded).toContain("Contoso Electronics_PerkPlus_Program.md");
      } else {
        expect(runtime.embeddingEndpoints.length).toBeGreaterThan(0);
        expect(runtime.embeddings).toHaveBeenCalledWith(
          expect.objectContaining({
            model: embeddingDeployment,
            input: "What does PerksPlus cover?",
          })
        );
        expect(runtime.search).toHaveBeenCalledWith(
          "What does PerksPlus cover?",
          expect.objectContaining({
            vectorSearchOptions: expect.objectContaining({
              queries: expect.arrayContaining([
                expect.objectContaining({ vector: [0.2, 0.4, 0.8] }),
              ]),
            }),
          })
        );
        expect(grounded).toContain("Employees receive 25 days of annual leave.");
        expect(grounded).toContain("Benefits Policy");
      }
      expect(runtime.sent.at(-1)).toMatchObject({
        aiGenerated: true,
        citations: [
          { position: 1, citation: { name: "Benefits Policy", abstract: "Policy evidence" } },
        ],
      });
      expect(runtime.sent.at(-1).text).toContain("Grounded answer[1]");
    }
  );

  it.each(weather)(
    "FP-CREATE-08: weather executes a local tool and normalizes card output $key",
    async (variant) => {
      const runtime = createNodeRuntime(variant);
      runtime.start();
      runtime.replies.push(
        [
          ...toolCall("Date", {}, "date-call"),
          ...toolCall("GetWeather", { date: "2026-12-09", location: "Seattle" }, "weather-call"),
        ],
        textResponse(
          JSON.stringify({
            contentType: "AdaptiveCard",
            content: {
              type: "AdaptiveCard",
              version: "1.5",
              body: [{ type: "TextBlock", text: "Forecast" }],
            },
          })
        )
      );
      await runtime.message("Seattle weather today", "weather-a");
      expect(runtime.requests).toHaveLength(2);
      const toolResult = runtime
        .effectiveInput(runtime.requests[1])
        .find((item) => item.type === "function_call_output" && item.call_id === "weather-call");
      expect(toolResult).toBeDefined();
      expect(JSON.parse(toolResult.output)).toMatchObject({
        Date: "2026-12-09",
        TemperatureC: expect.any(Number),
      });
      expect(
        runtime
          .effectiveInput(runtime.requests[1])
          .find((item) => item.type === "function_call_output" && item.call_id === "date-call")
          ?.output
      ).toMatch(/\d{1,2}\/\d{1,2}\/\d{4}/);
      expect(runtime.sent.at(-1).attachments[0]).toMatchObject({
        contentType: "application/vnd.microsoft.card.adaptive",
        content: { type: "AdaptiveCard", body: [{ text: "Forecast" }] },
      });
      runtime.replies.push(textResponse(answerFor(variant, "Follow-up weather")));
      await runtime.message("And tomorrow?", "weather-a");
      expect(inputText(runtime, runtime.requests[2])).toContain("Seattle weather today");
      runtime.replies.push(textResponse(answerFor(variant, "Other weather")));
      await runtime.message("Different place", "weather-b");
      expect(inputText(runtime, runtime.requests[3])).not.toContain("Seattle weather today");
    }
  );

  it.each(customApi)(
    "FP-CREATE-08: selected custom API executes locally and returns card/tool output $key",
    async (variant) => {
      const runtime = createNodeRuntime(variant);
      runtime.start();
      runtime.replies.push(
        toolCall("getForecast", { query: { city: "Seattle" } }, "api-call"),
        textResponse("Forecast delivered")
      );
      await runtime.message("Show the Seattle forecast");
      expect(runtime.customApi).toHaveBeenCalledExactlyOnceWith({ query: { city: "Seattle" } });
      expect(runtime.requests).toHaveLength(2);
      const output = runtime
        .effectiveInput(runtime.requests[1])
        .find((item) => item.type === "function_call_output" && item.call_id === "api-call");
      expect(output?.output).toBeTruthy();
      expect(JSON.stringify(runtime.sent)).toContain("Seattle");
      expect(runtime.sent.at(-1)).toMatchObject({
        text: "Forecast delivered",
        aiGenerated: true,
        feedback: true,
      });
    }
  );

  for (const cloud of [false, true]) {
    it.each(collaborator)(
      `FP-CREATE-08 / ${cloud ? "FP-CLOUD-06" : "FP-DEBUG-03"}: collaborator delegates search with isolated memory, citations/feedback $key`,
      async (variant) => {
        const runtime = createNodeRuntime(variant, cloud);
        const { ManagerPrompt } = runtime.load(path.join("src", "agent", "manager.ts"));
        const memory = {
          values: vi.fn(async () => [
            { role: "user", content: "prior-collaboration-question" },
            { role: "model", content: "prior-collaboration-answer" },
          ]),
          clear: vi.fn(async () => undefined),
          getFilteredMessages: vi.fn(async () => [
            {
              role: "user",
              activity_id: "original-message",
              name: "Alice",
              content: "Ship on Friday",
              timestamp: "2026-12-09T08:00:00Z",
            },
          ]),
        };
        const context = {
          text: "Find Alice's launch message",
          conversationId: "isolated-collaboration",
          userName: "Bob",
          members: [],
          citations: [],
          startTime: "2026-12-08T00:00:00Z",
          endTime: "2026-12-10T00:00:00Z",
          memory,
        };
        runtime.replies.push(
          toolCall("delegate_to_search", {}, "delegate"),
          toolCall(
            "search_messages",
            { keywords: ["launch"], participants: ["Alice"], max_results: 5 },
            "search"
          ),
          textResponse("Alice said ship Friday"),
          textResponse("Found the launch message")
        );
        const result = await new ManagerPrompt(context, runtime.log).processRequest();
        expect(result.response).toBe("Found the launch message");
        expect(memory.getFilteredMessages).toHaveBeenCalledWith(
          "isolated-collaboration",
          ["launch"],
          context.startTime,
          context.endTime,
          ["Alice"],
          5
        );
        expect(runtime.requests).toHaveLength(4);
        expect(runtime.projects.length).toBeGreaterThan(0);
        expect(
          runtime.projects.every(
            (project) => project.credential.kind === (cloud ? "managed" : "cli")
          )
        ).toBe(true);
        expect(runtime.credentialsUsed.every((kind) => kind === (cloud ? "managed" : "cli"))).toBe(
          true
        );
        expect(inputText(runtime, runtime.requests[0])).toContain("prior-collaboration-question");
        expect(inputText(runtime, runtime.requests[0])).toContain("prior-collaboration-answer");
        expect(inputText(runtime, runtime.requests[2])).toContain("Ship on Friday");
        expect(inputText(runtime, runtime.requests[3])).toContain("Alice said ship Friday");
        const { finalizePromptResponse } = runtime.load(path.join("src", "utils", "utils.ts"));
        const activity = finalizePromptResponse(result.response, context, runtime.log);
        expect(activity).toMatchObject({ aiGenerated: true, feedback: true });
        expect(activity.citations[0].citation.url).toContain("isolated-collaboration");
        expect(activity.citations[0].citation.url).toContain("original-message");
        expect(activity.text).toContain("[1]");
      }
    );
  }
});
