# Migrate a Code-Based Agent to a Foundry Project Connection

Use this workflow for existing JavaScript, TypeScript or Python Teams/M365
code-based agents. It is guided assistance, not an `atk migrate` command.
Keep DA/TypeSpec routing from the root skill. Do not apply this workflow to
C#/Visual Studio, unrelated applications, or projects already using the
Foundry project SDK.

## 1. Inspect Before Recommending Changes

Read the dependency manifest, actual model-client construction, message handler,
instructions, conversation state, local tools, retrieval/embeddings, streaming,
cards/feedback, `m365agents*.yml`, environment variable **names**, and Bicep.
Do not print secrets or copy model keys into a response.

Distinguish these layers:

| Layer | Keep or change |
|---|---|
| Teams SDK / Microsoft 365 Agents SDK | Keep channel authentication, routing, messages and presentation. |
| Deprecated Teams AI model wrappers | Replace only after approved migration; preserve the behavior they supplied. |
| Direct `openai`, Azure OpenAI, Semantic Kernel or LangChain integration | A non-project connection is not automatically deprecated. Explain the optional project-aware alternative. |
| Foundry project SDK | Node: `@azure/ai-projects`; Python: `azure.ai.projects.aio`. |

Offer migration once in the current workflow. If the user declines, retain their
chosen OpenAI/Azure OpenAI method and continue the original task. A read-only
assessment must not edit files or assign roles.

## 2. Confirm Scope and a Real Compatible Project

Before editing, explain the affected source, dependencies, configuration,
lifecycle and infrastructure and obtain explicit consent. Preserve existing
features; do not scaffold over or replace the application.

Ask only for missing non-secret values:

- The real `FOUNDRY_PROJECT_ENDPOINT`, copied from the target project.
- Existing model deployment name.
- Existing embedding deployment for Azure AI Search, if applicable.
- Tenant/subscription and project ARM resource id when cloud setup is requested.

Do not guess a project URL from an account name or append an invented project
path to a resource endpoint.

### Classic Foundry versus New Foundry

In the Foundry portal, enable **New Foundry**, select a compatible project, and
copy its **project endpoint** from its overview/connection details. A project
endpoint has `/api/projects/<project>` in its path. A resource-level
`/openai/v1` endpoint is not a project endpoint.

Switching the portal view does **not** itself migrate a classic/hub-based project
or convert its resource type. If the existing resource does not support a new
Foundry project, explain the required manual migration or creation of a compatible
resource/project and reuse/redeployment of the model as appropriate. Follow
current official guidance; never promise an in-place conversion or assume a
deployment exists in the new resource.

Do not create, migrate or delete cloud resources without separate explicit
approval. If the user cannot obtain a compatible project, leave their working
connection intact and report this prerequisite instead of performing a broken
endpoint-only migration.

References:
[Create a Foundry project](https://learn.microsoft.com/azure/foundry/how-to/create-projects),
[SDK and endpoint selection](https://learn.microsoft.com/azure/foundry/how-to/develop/sdk-overview).

## 3. Prepare Identities and RBAC

### Local debugging

- Use `AzureCliCredential` for model access as the local Azure CLI user.
- Guide the user to run `az login --tenant <their-tenant-id>` and verify the
  selected account/subscription. Do not capture or persist access tokens.
- Ask an administrator to assign **Foundry User** (formerly **Azure AI User**)
  to that account on the Foundry resource. Role id:
  `53ca6127-db72-4b80-b1b0-d745d6d5456d`.
- Explain that Toolkit Azure sign-in and channel authentication are separate.
  Contributor/Owner alone does not establish model data-plane access.
- After sign-in or role changes, allow propagation, restart local debug, and
  retry the message. Do not fall back to a model API key or another identity.

### Deployed application

- Use an explicit `ManagedIdentityCredential`, configured for the host's
  managed identity. Do not use the developer's CLI identity in Azure.
- Preserve the host/channel identity and grant model access to the intended
  principal, not the provisioning user's account.
- Explain the exact principal, role and scope before any assignment. Require
  separate explicit consent before IAM writes.
- Automatic Bicep assignment requires
  `Microsoft.Authorization/roleAssignments/write` at the intended scope;
  Contributor is insufficient. Conditions, policy and resource-group deployment
  permissions may still prevent it.
- If the caller lacks permission, support administrator-managed access: provision
  the host/identity without a role write, then provide the administrator the
  exact principal id, scope and required role. Do not claim model access is ready.
- Ordinary project inference can use the appropriate project-scoped grant;
  resource-backed embeddings require the applicable account-level access.
  Explain any broader scope rather than silently escalating.

Use [Foundry RBAC guidance](https://learn.microsoft.com/azure/foundry/concepts/rbac-foundry).
Do not create a role assignment simply because a user requested code migration.

## 4. Apply the Approved Migration

Use the language's current compatible public SDK APIs. Check package versions
and the project's runtime support before changing dependency manifests.
Preserve reproducible lockfiles with the owning package manager.

For Node, obtain the authenticated OpenAI-compatible client from
`AIProjectClient.getOpenAIClient()`. For Python async code, use
`azure.ai.projects.aio.AIProjectClient`, obtain `get_openai_client()` and await
Responses operations. Manage async client/credential lifetime correctly.
For project-backed inference use the documented Responses API; do not assume
every Chat Completions helper works merely because the returned type is OpenAI.

Change source and directly dependent configuration together:

- Keep the original channel SDK and channel credential wiring.
- Preserve instructions, isolated history/session state, local tool execution,
  retrieval, streaming and Teams cards/citations/feedback.
- Replace legacy model-key env references with project/model settings in the
  selected env files, local config generation, cloud app settings and Bicep.
- Keep non-model secrets and unrelated service authentication unchanged.
- For existing projects, do not insert lifecycle actions unsupported by their
  Toolkit version. Upgrade prerequisites with approval or use equivalent
  compatible configuration; never silently introduce an unknown action/schema.
- If adding the modern template lifecycle, keep `foundryProject: true` on
  applicable deferred environment actions, `foundry/prepare`, and the matching
  supported YAML schema together.
- For Azure AI Search, preserve index/data behavior. Use a supported keyless
  same-account resource endpoint for embeddings where project routing does not
  support the operation; primary generation remains project-backed.
- Remove only model-key dependencies made obsolete by the approved migration.
  Never log, copy or expose the old key while editing its references.

Do not replace an existing application with a generated sample or hand-roll a
clone of the deprecated Teams prompt abstraction.

## 5. Validate and Report

Run the smallest existing build/tests that cover the changed integration.
Verify tool outputs, history isolation, retrieval, stream translation and
presentation—not just successful imports.

When authorized prerequisites are available, use the project's existing
[Agents Playground](../test-playground/test-playground.md) target for local
validation. No additional debug target is implied for unsupported workloads.
For a 401/403, identify whether the caller is the local CLI user or the deployed
managed identity and give the appropriate role/login recovery.

Report:

- Files/configuration changed and dependency versions selected.
- Checks actually run and behavior preserved.
- Remaining project, role, network or administrator prerequisites.
- Whether live inference was verified; offline tests are not proof of RBAC.
- How to retry or revert the migration without deleting the user's project.

Do not declare a migration complete while required endpoint/authentication
configuration remains unresolved.
