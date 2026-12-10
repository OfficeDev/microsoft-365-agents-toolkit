# Foundry project-backed agent templates

## Metadata

- Status: approved
- Created: 2026-12-09T08:29:20Z
- Last updated: 2026-12-09T08:29:20Z
- PM owner: summzhan
- Engineer owner: @qinzhouxu
- Owner source: ../owner.md and ../../../.github/CODEOWNERS
- Related request: Chat request on 2026-12-09 to modernize newly created VS Code AI templates behind a default-off feature flag; existing-project, Azure CLI user, automatic-or-administrator RBAC, and creation-only flag choices confirmed in chat.

## Problem

The current AI templates primarily configure model API keys and resource endpoints.
Some Teams templates also depend on deprecated Teams AI wrappers. Developers need
a project-aware Foundry starting point that uses their own identity locally and a
managed identity in Azure without making subscription-level role-assignment
privileges an unexplained provisioning prerequisite.

## Goals

- Generate Foundry project-backed AI applications with no model API keys.
- Preserve the selected template's conversation, tool, retrieval, and Teams
  presentation capabilities.
- Make missing configuration, local identity problems, and cloud RBAC requirements
  understandable and recoverable.
- Preserve legacy projects, disabled-flag behavior, and all C#/Visual Studio flows.

## Non-goals

- Creating Foundry accounts, projects, or model deployments.
- Migrating or rewriting projects created before this feature.
- Adding AI behavior to tabs, echo bots, message extensions, declarative agents,
  connectors, Office add-ins, or blank projects.
- Exposing currently unavailable template/language combinations.
- Changing Azure AI Search authentication or provisioning unrelated resources.
- Automatically granting permissions to the local developer, elevating a caller,
  or silently substituting API keys.
- Changing CLI-only existing-Foundry-agent integration or C#/Visual Studio templates.

## Users and scenario map

Developers create and debug an agent using an existing Foundry project and model.
Application deployers provision the hosting identity and either assign model
access themselves or obtain assistance from a Foundry administrator.

- [Create a Foundry-backed agent](../scenarios/toolkit/create-foundry-backed-agent.md)
- [Debug a Foundry-backed agent locally](../scenarios/toolkit/local-debug-foundry-backed-agent.md)
- [Provision a Foundry-backed agent](../scenarios/toolkit/provision-foundry-backed-agent.md)

## Requirements

| ID | Requirement |
|---|---|
| REQ-FP-01 | A default-off `TEAMSFX_FOUNDRY_PROJECT_ENABLED` flag selects modern output only when creating an applicable new project. Disabled creation preserves existing prompts and generated behavior. |
| REQ-FP-02 | Apply to the seven AI template families and advertised JS/TS/Python combinations listed in the create scenario, in both supported scaffold channels. Shared CLI creation must agree with VS Code. C#/Visual Studio and unrelated templates remain unchanged. |
| REQ-FP-03 | Modern creation collects an existing Foundry project endpoint and model deployment name instead of OpenAI/Azure OpenAI provider, model API-key, and resource-endpoint questions. Inputs may be deferred until use. Azure AI Search additionally retains its embedding-deployment requirement. |
| REQ-FP-04 | Generated applications use the language's Foundry project SDK and Entra authentication for project-backed model inference. Replace deprecated Teams AI wrappers while preserving the original template's observable AI capabilities. Use supported keyless embedding integration where retrieval requires embeddings. |
| REQ-FP-05 | Local execution uses the Azure CLI user's identity, not application secrets or a managed-identity fallback. Before debug, resolve omitted modern configuration and provide targeted login, tenant, and permission recovery guidance. Do not assign user roles automatically. |
| REQ-FP-06 | Deployed applications use their managed identity. Generated Bicep supports automatic least-privilege access assignment at the applicable existing Foundry scope and an explicit administrator-managed mode that does not attempt role creation. |
| REQ-FP-07 | Explain role-assignment privileges before attempting automatic RBAC. Missing privileges produce actionable guidance and an explicit administrator-managed alternative, not an unexplained ARM failure or silent fallback. Administrator-managed provisioning reports outstanding access setup without claiming model access is ready. |
| REQ-FP-08 | Existing generated projects retain their own lifecycle/configuration contract regardless of the new flag. Newly generated modern projects continue to debug and provision after the creation flag is disabled. Never infer migration solely from the current flag value. |
| REQ-FP-09 | VS Code prompts, CLI inputs, deferred configuration, generated env files, local launch configuration, cloud app settings, Bicep, and template documentation use consistent modern configuration. No model API key is requested, persisted, or logged for modern output. |
| REQ-FP-10 | Update generated-project SDK dependencies as required. Verify enabled behavior, disabled compatibility, legacy project compatibility, language coverage, and C#/Visual Studio exclusion before delivery. |

## Success metrics

- All 18 advertised language variants in scope have gated scaffold coverage.
- Modern model configuration contains no OpenAI/Azure OpenAI API-key dependency.
- Local debugging and cloud provisioning have tested recovery for missing
  configuration and missing identity/role-assignment permissions.
- Disabled output and legacy lifecycle behavior pass compatibility tests.
- No C#/Visual Studio template files change.

## Constraints and risks

The developer must already have an accessible Foundry project and deployed models.
Local developer access and deployed managed-identity access are separate grants.
Resource creation privileges do not imply role-assignment privileges. Conditions,
deny assignments, policy, and propagation can still prevent access after an
advisory permission check; final failures must remain explicit and actionable.

Project inference, embeddings, local tools, streaming, and conversation state have
different SDK contracts. Changing endpoints must not remove tool loops, retrieval,
conversation isolation, citations, or feedback. Live identity and cloud deployment
validation require explicitly available credentials and authorized resources;
offline tests are not evidence of live interoperability.

## Open questions

The requester confirmed existing Foundry resources, local Azure CLI identity,
automatic-or-administrator-managed RBAC, and creation-only feature gating.
The requester approved this PRD and all three scenarios in chat on 2026-12-09.
Engineering acceptance criteria require separate review before tests and code.
Approval does not authorize cloud changes or assert PM release approval.
