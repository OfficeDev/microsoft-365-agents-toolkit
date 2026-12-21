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
| FP-CREATE-01 | L1 | compatibility | required | CompatibilityDiffHarness | Choose a legacy provider or omit the provider through either scaffold channel | Normalized generated files and existing defaults match the pre-feature baseline. No modern prerequisite, dependency, role assignment, or config is introduced. |
| FP-CREATE-02 | L1 | scenario | required | InMemoryRuntime | Explicitly choose Foundry for each of the 18 advertised language variants | Generate project-SDK model inference, explicit local CLI/deployed managed-identity selection, consistent modern configuration, and no model API-key requirement. |
| FP-CREATE-03 | L1 | scenario | required | InMemoryRuntime | Choose Foundry through either scaffold channel | Ask project endpoint and model deployment, plus embedding deployment for Azure AI Search; do not ask model keys or resource endpoints. Accept deferral. |
| FP-CREATE-04 | L1 | compatibility | required | CompatibilityDiffHarness | Select C#/VS or unrelated template, or load a legacy generated project | Preserve original output, prompts and lifecycle contract. Do not expose new language choices or migrate a project implicitly. |
| FP-CREATE-05 | L1 | scenario | required | TempDirRuntime | Render explicit-Foundry Node/Python projects and validate their manifests and source | Declare compatible Foundry/identity/client SDK versions, remove deprecated Teams AI wrappers from modern output, and pass applicable syntax/type checks. Preserve channel SDKs. |
| FP-CREATE-06 | L1 | scenario | required | InMemoryRuntime | Use a modern project after removal of the creation flag | Generated lifecycle/configuration remains self-describing and supports modern debug and provisioning. |
| FP-CREATE-07 | L1 | surface | required | CliCommandHarness / VsCodeCommandHarness | Compare provider choices, including non-interactive CLI | Retain legacy provider arguments and append the explicit Foundry choice/configuration. Preserve excluded platform behavior and deterministic non-interactive input. |
| FP-CREATE-08 | L1 | scenario | required | RuntimeFakeHarness | Exercise modern basic, weather, general, custom-data RAG, search RAG, custom-API RAG and collaborator outputs | Preserve their observable generation, conversation isolation, local tool loops, retrieval/embeddings, streaming, citations/feedback and applicable structured/card output. |
| FP-CREATE-09 | L2/L3 | CLI-E2E / UI | deferred | CLI matrix / VS Code debug | Create and launch representative provider selections with authorized accounts | Match the L1 configuration/output oracle and report live results separately from offline checks. |

## Flow

The generated JavaScript bootstrap must receive the application instance from its
CommonJS application module, not an ES-module namespace object. Runtime checks
must exercise this bootstrap contract as well as the message handlers.
Python Responses requests omit an absent previous-response ID; explicitly
sending JSON `null` is rejected by the Foundry project endpoint.
Generated citation appearances respect the channel's document-name (80) and
abstract (160) character limits before sending model-generated citations.

Use the [product flow](../../../01-product/scenarios/toolkit/create-foundry-backed-agent.md#flow).

## Boundary

This contract does not create Foundry resources, run model inference during
scaffolding, assert live RBAC, or change existing application projects.
Capability-specific choices remain declarative template data or registered
extension-point behavior; the generic v4 engine remains unchanged.

## Invariants

- Additive selection is governed by [the connection contract](select-foundry-connection.md).
- Legacy compatibility is measured against pre-feature output, not merely
  against another modified generator.
- Both template source trees must express the same modern user contract.
- Foundry-selected output must not rely on deprecated `@microsoft/teams.ai`,
  `@microsoft/teams.openai`, `microsoft.teams.ai`, or
  `microsoft.teams.openai` model wrappers.
- Node and Python runtime validation must exercise the selected SDK's actual
  public types/call shape; checking an import string alone is insufficient.
