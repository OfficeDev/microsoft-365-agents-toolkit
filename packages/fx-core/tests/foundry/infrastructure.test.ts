// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { describe, expect, it } from "vitest";
import { createInMemoryRuntime } from "../../src/v4/runtime/inMemoryRuntime";
import { scaffold } from "../../src/v4/runtime/scaffold";
import { loadV4Package, text } from "../v4/scenarios/helpers/scenarioHarness";

const matrix = [
  ["basic-custom-engine-agent", ["typescript", "javascript", "python"]],
  ["weather-agent", ["typescript", "javascript"]],
  ["custom-copilot-basic", ["typescript", "javascript", "python"]],
  ["custom-copilot-rag-customize", ["typescript", "javascript", "python"]],
  ["custom-copilot-rag-azure-ai-search", ["typescript", "javascript", "python"]],
  ["custom-copilot-rag-custom-api", ["typescript", "javascript", "python"]],
  ["teams-collaborator-agent", ["typescript"]],
] satisfies Array<[string, string[]]>;

describe("Foundry generated lifecycle and infrastructure", () => {
  it("FP-CLOUD-01/04: all 18 variants wire explicit conditional access and managed identity into cloud provisioning", async () => {
    let variants = 0;
    for (const [templateId, languages] of matrix) {
      const pkg = loadV4Package("create", templateId);
      for (const language of languages) {
        const runtime = createInMemoryRuntime();
        const result = await scaffold(
          {
            descriptor: pkg.descriptor,
            pipeline: {
              pipeline: "default",
              steps: [{ step: "require-empty-target" }],
            },
            content: pkg.content,
            answers: {
              llmService: "llm-service-foundry",
              foundryProjectEndpoint:
                "https://example.services.ai.azure.com/api/projects/test-project",
              foundryModelDeploymentName: "chat",
              foundryEmbeddingDeploymentName: "embeddings",
            },
            callerFloor: { appName: "FoundryAgent", language },
            targetDir: { path: "/out", existing: [] },
          },
          runtime
        );
        expect(result.isOk(), `${templateId}:${language}`).toBe(true);
        const lifecycle = text(runtime.files, "m365agents.yml");
        const bicep = text(runtime.files, "infra/azure.bicep");
        const parameters = text(runtime.files, "infra/azure.parameters.json");
        expect(lifecycle, `${templateId}:${language}`).toContain("foundry/prepare");
        expect(lifecycle).toContain("FOUNDRY_PROJECT_RESOURCE_ID");
        expect(lifecycle).toContain("FOUNDRY_RBAC_MODE");
        expect(bicep).toContain("FOUNDRY_MANAGED_IDENTITY_CLIENT_ID");
        expect(bicep).toContain("FOUNDRY_PRINCIPAL_ID");
        expect(bicep).toContain("foundry-access.bicep");
        expect(bicep).toMatch(
          /module foundryAccess[\s\S]*?name: 'Foundry-access-\$\{uniqueString\(identity\.id\)\}'/
        );
        expect(bicep).not.toContain("AZURE_OPENAI_API_KEY");
        expect(parameters).toContain("FOUNDRY_MANAGE_ROLE_ASSIGNMENTS");
        const access = text(runtime.files, "infra/foundry-access.bicep");
        expect(access).toContain("Microsoft.Authorization/roleAssignments");
        expect(access).toContain("guid(");
        expect(access).toContain("ServicePrincipal");
        variants++;
      }
    }
    expect(variants).toBe(18);
  });
});
