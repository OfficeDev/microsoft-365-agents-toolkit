# Provision a Foundry-backed agent

- **Status:** Accepted (requester approved acceptance criteria in chat on 2026-12-09)
- **Domain:** Cloud provisioning
- **Scenario ID:** `SCN-TOOLKIT-PROVISION-FOUNDRY-BACKED-AGENT`
- **Product scenario:** [Provisioning and RBAC](../../../01-product/scenarios/toolkit/provision-foundry-backed-agent.md)

## Composed operations

- Existing environment resolution
- [Prepare Foundry project access](../../operations/ai/prepare-foundry-project.md)
- Existing `arm/deploy` and application deployment actions

## Acceptance Criteria

| ID | Runtime | Purpose | Gate | Harness | Given / When | Then |
|---|---|---|---|---|---|---|
| FP-CLOUD-01 | L1 | scenario | required | DriverFakeRuntime | Modern automatic mode with assignment privileges | Generated lifecycle passes the resolved existing Foundry scope and access choice into Bicep; Bicep grants required scoped access to the hosting managed identity, not to the developer. |
| FP-CLOUD-02 | L1 | scenario | required | DriverFakeRuntime | Provisioning caller lacks assignment privilege | Explain the privilege requirement and support explicit administrator-managed recovery; non-interactive automatic mode fails with actionable guidance before attempting the role write. |
| FP-CLOUD-03 | L1 | scenario | required | DriverFakeRuntime | Administrator-managed mode is selected | Provision normal hosting/identity with role creation disabled; persist the choice and output principal id, exact scope, required role, and administrator instructions. Mark model access pending rather than ready. |
| FP-CLOUD-04 | L1 | scenario | required | TempDirRuntime / Bicep validation | Render each supported modern infrastructure variant | Bicep compiles, role-assignment names are deterministic, existing/cross-resource-group Foundry scope is explicit, and repeated deployment is idempotent. Runtime receives project/model and managed-identity configuration, never a developer credential or model key. |
| FP-CLOUD-05 | L1 | compatibility | required | CompatibilityDiffHarness | Legacy project, C#/VS, or modern project independently of the current creation options | Legacy/C# provisioning gains no Foundry/RBAC requirement; modern output continues to honor its persisted mode. |
| FP-CLOUD-06 | L1 | scenario | required | RuntimeFakeHarness | Run deployed generated Node/Python code with local/developer credentials also available | Select only the deployed managed identity for Foundry. Report identity/access failure instead of falling back to CLI or API keys. |
| FP-CLOUD-07 | L1 | scenario | required | DriverFakeRuntime | Assignment or inference is rejected after preparation | Preserve actionable authorization/policy/propagation guidance. For runtime permission failures, name the "Foundry User" RBAC role for the deployed managed identity on the Foundry resource; do not suggest local `az login` as a cloud identity fix, silently broaden scope, or change access mode. |
| FP-CLOUD-08 | L2/L3 | CLI-E2E / UI | deferred | Authorized cloud subscription / provisioning UI | Provision and rerun automatic and administrator-managed modes with distinct privilege profiles | Verify actual assignment scope, identity, administrator handoff and permission recovery; report resource changes explicitly. |

## Flow

Use the [product flow](../../../01-product/scenarios/toolkit/provision-foundry-backed-agent.md#flow).

## Boundary

Do not create Foundry accounts/projects/models, alter local developer grants,
claim that a permission preflight proves live inference, or silently retry with
broader permissions.

## Invariants

- Conditional Bicep role assignment, never a catch-and-ignore role-write failure.
- The cross-resource-group Foundry deployment name is stable for one hosting
  identity and distinct for different hosting identities. Concurrent apps must
  not overwrite one shared `Foundry-access` deployment.
- Administrator-managed mode works for a deployer who can create hosting
  resources but cannot create role assignments.
- Explicit managed identity in deployed runtime; no credential-chain fallback.
- Role grants use the least required Foundry scope and permissions; hosting
  Contributor privileges do not automatically imply IAM management rights.
