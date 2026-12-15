# Prepare Foundry project access

- **Status:** Accepted (requester approved acceptance criteria in chat on 2026-12-09)
- **Domain:** AI project configuration and lifecycle preparation
- **Product source:** [Foundry project-backed templates](../../../01-product/prd/foundry-project-agent-templates.md)
- **Lifecycle action:** `foundry/prepare`, used only by newly generated modern projects

## Boundary

Own validation of resolved Foundry configuration, explicit local Azure CLI
authentication, and preparation of the cloud automatic/administrator-managed RBAC
choice. The existing environment-file operation owns interactive missing-value
collection and persistence. Generated Bicep owns cloud resource/assignment writes.
The generated application owns inference, retrieval, tool execution, and response
handling.

Do not create a Foundry project/model, grant developer access, elevate callers,
probe arbitrary hosts with Azure tokens, perform inference during scaffolding,
or infer an existing project's provider from the current creation options.

## Inputs and outputs

| Input | Contract |
|---|---|
| Target | `local` or `cloud`; declared by the generated lifecycle |
| Project endpoint | HTTPS Foundry project endpoint with a project path; no credentials, query, or fragment |
| Model deployment | Non-empty existing deployment name |
| Embedding deployment | Required by the Azure AI Search workflow, otherwise absent |
| Project ARM id | Required for cloud; existing Cognitive Services account/project scope, not an HTTPS URL |
| RBAC mode | Cloud only: `automatic` or `administrator-managed` |
| Local credential | Azure CLI user only; never a model key, application secret, or managed-identity fallback |
| Cloud preparation credential | The existing provisioning caller; not the eventual deployed managed identity |
| Interaction | Existing Toolkit UI/logging and cancellation contracts; non-interactive calls never open prompts |

Outputs include validated configuration and an explicit role-assignment decision
for Bicep. An administrator-managed decision is persisted and visibly identifies
the outstanding access task. The generated Bicep outputs the managed-identity
principal and exact assignment scope for administrator handoff after provisioning.
No token or credential is output or persisted. Modern generated
`file/createOrUpdateEnvironmentFile` actions declare `foundryProject: true` to opt
into deferred Foundry validation; older actions without that marker retain their
existing behavior even if they already contain a Foundry-named variable.

## Acceptance Criteria

| ID | Runtime | Purpose | Gate | Harness | Given / When | Then |
|---|---|---|---|---|---|---|
| FP-PREPARE-01 | L1 | operation-integration | required | DriverFakeRuntime | Valid local project/model configuration | Validate it and acquire authentication through the Azure CLI credential, without role writes or model inference. |
| FP-PREPARE-02 | L1 | operation-integration | required | DriverFakeRuntime | Missing/invalid configuration, a non-project URL, or malformed cloud ARM scope | Return a localized actionable user error before credential use or deployment. Never send tokens to an arbitrary endpoint. |
| FP-PREPARE-03 | L1 | operation-integration | required | DriverFakeRuntime | Azure CLI is missing, signed out, or unable to authenticate | Identify the local CLI-user requirement and login/tenant recovery; do not fall back to another identity or an API key. |
| FP-PREPARE-04 | L1 | operation-integration | required | DriverFakeRuntime | Automatic cloud mode and confirmed assignment permission at the intended scope | Preserve automatic mode and enable the conditional Bicep role assignment. No role is written by the preparation action itself. |
| FP-PREPARE-05 | L1 | operation-integration | required | DriverFakeRuntime | Missing or inconclusive assignment permission in an interactive automatic flow | Explain the required permission and offer administrator-managed mode or cancellation. Never silently change mode. |
| FP-PREPARE-06 | L1 | operation-integration | required | DriverFakeRuntime | Missing or inconclusive assignment permission in non-interactive automatic mode | Stop with a user error naming the intended scope and how to select administrator-managed access or obtain permission. |
| FP-PREPARE-07 | L1 | operation-integration | required | DriverFakeRuntime | Explicit administrator-managed mode | Do not require role-assignment permission, enable no role write, and report that managed-identity access remains an administrator task. |
| FP-PREPARE-08 | L1 | operation-integration | required | DriverFakeRuntime | The user cancels interactive recovery | Preserve cancellation and perform no role/deployment writes. |
| FP-PREPARE-09 | L1 | operation-integration | required | DriverFakeRuntime | Permission lookup fails due to authentication, authorization, policy or service failure | Preserve the failure category/context without leaking tokens; never treat lookup failure as proof of assignment capability. |
| FP-PREPARE-10 | L1 | operation-integration | required | DriverFakeRuntime | A project already has a persisted automatic/admin-managed choice | Reuse that choice and preserve idempotent reruns; administrator-managed runs never attempt to grant roles. |
| FP-PREPARE-11 | L1 | operation-integration | required | DriverFakeRuntime | Applicable configuration and diagnostics are emitted | Emit no access token, CLI credential, application secret, or model API key; use existing localized logging/error conventions. |

## Flow

```mermaid
flowchart TD
  Start([Resolved lifecycle configuration]) --> Validate[Validate project, deployment and applicable ARM scope]
  Validate --> Target{Local or cloud?}
  Target -- Local --> Cli[Acquire Azure CLI user credential]
  Cli -- Failure --> LocalError[Explain sign-in or tenant recovery]
  Cli -- Success --> LocalReady([Local authentication prepared])
  Target -- Cloud --> Mode{Assignment mode?}
  Mode -- Administrator-managed --> Pending([Disable role creation; report administrator task])
  Mode -- Automatic --> Permission[Check provisioning caller permission at target scope]
  Permission -- Confirmed --> Automatic([Enable conditional Bicep assignment])
  Permission -- Missing or inconclusive --> Interaction{Interactive?}
  Interaction -- No --> Error[Return actionable permission error]
  Interaction -- Yes --> Choice{Explicit user choice}
  Choice -- Administrator-managed --> Pending
  Choice -- Cancel --> Cancel([Cancel])
```

## Invariants

- Creation options do not control authorization for an existing project.
- No local model authentication uses the Toolkit's separate cached account,
  application secrets, or managed-identity fallback instead of the selected CLI user.
- Permission checks use effective permissions at the target scope, not an
  assumption that Contributor, Owner, or a displayed role name proves access.
- Permission checks are advisory: conditions, denies, policy and propagation can
  still reject assignment or inference. Final errors remain explicit.
- Runtime 401/403 guidance distinguishes the local CLI user from the deployed
  managed identity and does not promise that successful provisioning proves inference.
- Use the existing lifecycle driver/service/error boundaries. No Foundry-specific
  branch belongs in generic scaffold walkers, renderers, or pipeline executors.
