# Locally debug a Foundry-backed agent

- **Status:** Accepted (requester approved acceptance criteria in chat on 2026-12-09)
- **Domain:** Local lifecycle
- **Scenario ID:** `SCN-TOOLKIT-LOCAL-DEBUG-FOUNDRY-BACKED-AGENT`
- **Product scenario:** [Local debug](../../../01-product/scenarios/toolkit/local-debug-foundry-backed-agent.md)

## Composed operations

- Existing `file/createOrUpdateEnvironmentFile` deferred-variable collection
- [Prepare Foundry project access](../../operations/ai/prepare-foundry-project.md)
- The selected template's existing debug target, deployment and startup actions

## Acceptance Criteria

| ID | Runtime | Purpose | Gate | Harness | Given / When | Then |
|---|---|---|---|---|---|---|
| FP-DEBUG-01 | L1 | scenario | required | DriverFakeRuntime | Modern project omitted model settings during creation; run local lifecycle | Prompt for missing project/model and applicable embedding settings, persist them through existing env conventions, and resolve runtime config before startup. Do not ask for model keys. |
| FP-DEBUG-02 | L1 | scenario | required | DriverFakeRuntime | Deferred input is cancelled, invalid, or missing in non-interactive mode | Cancel or fail explicitly before startup with targeted configuration guidance; do not write an empty success-shaped configuration. |
| FP-DEBUG-03 | L1 | scenario | required | RuntimeFakeHarness | Run generated Node/Python code locally with other credential sources available | Use only the Azure CLI user for Foundry; no developer secret, managed identity or Toolkit-account fallback, and no automatic user-role writes. |
| FP-DEBUG-04 | L1 | compatibility | required | CompatibilityDiffHarness | Run an old project with the flag enabled, or a modern project with it disabled | Old project retains its old prompts/runtime config; modern project retains its project-SDK path and deferred modern prompts. |
| FP-DEBUG-05 | L1 | surface | required | VsCodeCommandHarness / lifecycle harness | Azure CLI login, tenant, or Foundry permission fails | Identify the Azure CLI user, name the "Foundry User" RBAC role on the Foundry resource, and instruct the user to run `az login`, restart local debug, and retry. Do not expose tokens or suggest model-key fallback. |
| FP-DEBUG-06 | L2/L3 | CLI-E2E / UI | deferred | Existing debug targets | Run with authorized and denied Azure CLI user profiles | Verify local identity and permission recovery through real tooling; do not claim live access from fake-credential tests. |

## Flow

Use the [product flow](../../../01-product/scenarios/toolkit/local-debug-foundry-backed-agent.md#flow).

## Boundary

Do not introduce a Playground/debug target for another workload, change channel
authentication, grant developer roles, or migrate an existing project.

## Invariants

- No application startup before required modern configuration is resolved.
- Runtime model state is scoped to the existing conversation/user isolation
  boundary; no shared global response/conversation id across users.
- Local credentials are not persisted to `.env*`, local launch files, or logs.
