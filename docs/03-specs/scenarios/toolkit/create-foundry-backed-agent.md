# Create Foundry-backed AI template projects

- **Status:** Accepted (requester approved acceptance criteria in chat on 2026-12-09)
- **Domain:** Scaffolding
- **Scenario ID:** `SCN-TOOLKIT-CREATE-FOUNDRY-BACKED-AGENT`
- **Product scenario:** [Create a Foundry-backed agent](../../../01-product/scenarios/toolkit/create-foundry-backed-agent.md)
- **Templates/languages:** The seven existing template ids and 18 language variants enumerated by the product scenario; no new catalog entries

## Composed operations

- [Resolve build target](../../operations/scaffolding/resolve-build-target.md)
- [Collect create inputs](../../operations/scaffolding/collect-create-inputs.md)
- [Build render context](../../operations/scaffolding/build-render-context.md)
- [Run scaffold pipeline](../../operations/scaffolding/run-scaffold-pipeline.md)
- [Prepare Foundry access](../../operations/ai/prepare-foundry-project.md), referenced by generated lifecycle configuration, not executed during create

## Acceptance Criteria

| ID | Runtime | Purpose | Gate | Harness | Given / When | Then |
|---|---|---|---|---|---|---|
| FP-CREATE-01 | L1 | compatibility | required | CompatibilityDiffHarness | Creation flag disabled; render all in-scope variants through legacy and v4 channels | Normalized generated files and existing question defaults match the pre-feature baseline. No modern prerequisite, dependency, role assignment, or config is introduced. |
| FP-CREATE-02 | L1 | scenario | required | InMemoryRuntime | Flag enabled; create each of the 18 advertised language variants | Generate project-SDK model inference, explicit local CLI/deployed managed-identity selection, consistent modern configuration, and no model API-key requirement. |
| FP-CREATE-03 | L1 | scenario | required | InMemoryRuntime | Flag enabled; collect creation inputs through either scaffold channel | Ask project endpoint and model deployment, plus embedding deployment for Azure AI Search; do not ask legacy model provider, key, or resource endpoint. Accept deferral. |
| FP-CREATE-04 | L1 | compatibility | required | CompatibilityDiffHarness | Flag enabled; select C#/VS or unrelated template, or load a legacy generated project | Preserve original output, prompts and lifecycle contract. Do not expose new language choices or migrate a project implicitly. |
| FP-CREATE-05 | L1 | scenario | required | TempDirRuntime | Render enabled Node/Python projects and validate their manifests and source | Declare compatible Foundry/identity/client SDK versions, remove deprecated Teams AI wrappers from modern output, and pass applicable syntax/type checks. Preserve channel SDKs. |
| FP-CREATE-06 | L1 | scenario | required | InMemoryRuntime | Generate a modern project, then disable the creation flag | Generated lifecycle/configuration remains self-describing and continues to support modern debug and provisioning without a creation-flag dependency. |
| FP-CREATE-07 | L1 | surface | required | CliCommandHarness / VsCodeCommandHarness | Compare enabled/disabled creation surfaces, including non-interactive CLI | Show/accept modern configuration only for the applicable enabled creation path; retain disabled legacy flags and excluded platform behavior. Non-interactive input remains deterministic. |
| FP-CREATE-08 | L1 | scenario | required | RuntimeFakeHarness | Exercise modern basic, weather, general, custom-data RAG, search RAG, custom-API RAG and collaborator outputs | Preserve their observable generation, conversation isolation, local tool loops, retrieval/embeddings, streaming, citations/feedback and applicable structured/card output. |
| FP-CREATE-09 | L2/L3 | CLI-E2E / UI | deferred | CLI matrix / VS Code debug | Create and launch representative enabled/disabled projects with authorized test accounts | Match the L1 configuration/output oracle and report live results separately from offline checks. |

## Flow

Use the [product flow](../../../01-product/scenarios/toolkit/create-foundry-backed-agent.md#flow).

## Boundary

This contract does not create Foundry resources, run model inference during
scaffolding, assert live RBAC, or change existing application projects.
Capability-specific choices remain declarative template data or registered
extension-point behavior; the generic v4 engine remains unchanged.

## Invariants

- Feature flag: `TEAMSFX_FOUNDRY_PROJECT_ENABLED`, default `false`.
- Flag-off compatibility is measured against pre-feature output, not merely
  against another modified generator.
- Both template source trees must express the same modern user contract.
- New output must not rely on deprecated `@microsoft/teams.ai`,
  `@microsoft/teams.openai`, `microsoft.teams.ai`, or
  `microsoft.teams.openai` model wrappers.
- Node and Python runtime validation must exercise the selected SDK's actual
  public types/call shape; checking an import string alone is insufficient.
