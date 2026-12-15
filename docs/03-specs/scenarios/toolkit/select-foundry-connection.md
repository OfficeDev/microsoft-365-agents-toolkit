# Select an additive Foundry project connection

- **Status:** Accepted (requester approved contracts and AC in chat on 2026-12-14)
- **Domain:** Scaffolding and skill guidance
- **Scenario IDs:** `SCN-TOOLKIT-CREATE-FOUNDRY-BACKED-AGENT`, `SCN-TOOLKIT-MIGRATE-AGENT-TO-FOUNDRY`
- **Product sources:** [Connection choice](../../../01-product/scenarios/toolkit/create-foundry-backed-agent.md), [guided migration](../../../01-product/scenarios/toolkit/migrate-agent-to-foundry.md)
- **Scope:** Existing seven AI template families/18 JS/TS/Python language variants; C#/VS unchanged

## Composed operations

- [Collect create inputs](../../operations/scaffolding/collect-create-inputs.md)
- [Build render context](../../operations/scaffolding/build-render-context.md)
- [Run scaffold pipeline](../../operations/scaffolding/run-scaffold-pipeline.md)
- [Prepare Foundry access](../../operations/ai/prepare-foundry-project.md)

## Acceptance Criteria

| ID | Runtime | Purpose | Gate | Harness | Given / When | Then |
|---|---|---|---|---|---|---|
| FP-CHOICE-01 | L1 | surface | required | Native question walk / legacy question harness | Choose a supported connection in VS Code/CLI and either scaffold channel | Retain Azure OpenAI/OpenAI and append `llm-service-foundry`; Azure OpenAI remains default. Collaborator exposes Azure OpenAI/Foundry only. |
| FP-CHOICE-02 | L1 | compatibility | required | CompatibilityDiffHarness | Provider omitted, Azure OpenAI selected, or OpenAI selected | Match immutable legacy output and existing default/questions; emit no modern module/config/dependency. The removed flag cannot override selection. |
| FP-CHOICE-03 | L1 | scenario | required | InMemoryRuntime | Explicitly choose Foundry for each applicable language variant | Render the existing modern project SDK, Entra, local/cloud configuration and conditional access assets without any creation-flag dependency. |
| FP-CHOICE-04 | L1 | surface | required | CLI command / question harness | Use help, interactive or non-interactive creation | Both legacy and Foundry CLI arguments remain available; the provider choice controls questions and output. C#/VS retains its original choices. |
| FP-CHOICE-05 | L1 | compatibility | required | Existing runtime/lifecycle harness | Open old provider-based or already-generated Foundry projects | Honor persisted lifecycle/configuration; no implicit migration, no dependency on the removed creation flag. |
| FP-CHOICE-06 | L1 | scenario | required | Existing runtime matrix | Exercise explicitly selected Foundry output | Keep the existing identity isolation, role/login guidance, tools, RAG, streaming and conversation tests green. |
| FP-CHOICE-07 | L1 | documentation | required | Local skill/reference checks | Inspect the shipped skill and its migration workflow | Routing and guidance cover actual project detection, optional migration/decline, explicit edit/IAM consent, compatible project URL, manual classic migration, separate identities, admin handoff and behavior validation. Preserve DA routing. |
| FP-CHOICE-08 | L2/L3 | CLI-E2E / UI | deferred | Real CLI / VS Code | Create with each applicable provider and no flag | Verify selection, endpoint guidance and normalized generated output; report live validation separately. |

## Flow

Use the product flows linked above.

## Boundary

No automatic migration command, new C#/VS integration, automatic Foundry
resource conversion, silent API-key fallback or role escalation. Updating the
skill provides guided assistance, not permission to change users' resources.

## Invariants

- Remove `FoundryProjectEnabled` and executable references to its environment flag.
- `llm-service-foundry` / native `llmService` is the explicit creation selection.
- The default and legacy runtime outputs remain authoritative compatibility
  baselines, not another modified path.
- Generic v4 interpreters stay unchanged; choice belongs to template data,
  shared question definitions and their existing surface adapters.
